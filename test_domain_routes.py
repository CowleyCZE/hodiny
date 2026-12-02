import json

import pytest
from openpyxl import Workbook

import app as app_module
from app import app
from services.database import Database
from config import Config
from services.zalohy_history_service import save_record


@pytest.fixture
def route_client(tmp_path, monkeypatch):
    data_path = tmp_path / "data"
    excel_path = tmp_path / "excel"
    settings_path = data_path / "settings.json"
    config_path = tmp_path / "config.json"

    data_path.mkdir(parents=True, exist_ok=True)
    excel_path.mkdir(parents=True, exist_ok=True)

    monkeypatch.setattr(Config, "DATA_PATH", data_path)
    monkeypatch.setattr(Config, "EXCEL_BASE_PATH", excel_path)
    monkeypatch.setattr(Config, "SETTINGS_FILE_PATH", settings_path)
    monkeypatch.setattr(Config, "CONFIG_FILE_PATH", config_path)

    settings = Config.get_default_settings()
    settings["preferred_employee_name"] = "Jan Test"
    settings_path.write_text(json.dumps(settings), encoding="utf-8")
    (data_path / "employee_config.json").write_text(
        json.dumps(
            {
                "zamestnanci": ["Alpha Worker", "Jan Test"],
                "vybrani_zamestnanci": ["Alpha Worker"],
            }
        ),
        encoding="utf-8",
    )

    template_path = excel_path / Config.EXCEL_TEMPLATE_NAME
    workbook = Workbook()
    weekly_sheet = workbook.active
    weekly_sheet.title = Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME
    weekly_sheet["A1"] = "Ukazka"
    advances_sheet = workbook.create_sheet(Config.EXCEL_ADVANCES_SHEET_NAME)
    advances_sheet["B6"] = Config.DEFAULT_ADVANCE_OPTION_1
    advances_sheet["D6"] = Config.DEFAULT_ADVANCE_OPTION_2
    workbook.save(template_path)

    # Aktivní turnus (nový model souborů – zápisy míří do turnusového souboru)
    monkeypatch.setattr(Config, "TURNUSY_FILE_PATH", data_path / "turnusy.json")
    turnus_data = {
        "active_turnus_id": "turnus_test",
        "edit_turnus_id": None,
        "turnusy": [
            {
                "id": "turnus_test",
                "name": "Test Turnus",
                "firma": "Test Firma",
                "mesto": "Test Mesto",
                "start_date": "2026-01-01",
                "end_date": None,
                "status": "active",
                "created_at": "2026-01-01T00:00:00",
                "closed_at": None,
                "archive_file": None,
                "file_name": Config.EXCEL_TEMPLATE_NAME,
                "start_week": 1,
            }
        ],
    }
    (data_path / "turnusy.json").write_text(json.dumps(turnus_data), encoding="utf-8")

    app.config["TESTING"] = True
    with app.test_client() as client:
        yield client


def test_employee_management_route_is_available(route_client):
    response = route_client.get("/zamestnanci")

    assert response.status_code == 200
    assert "Správa zaměstnanců" in response.get_data(as_text=True)


def test_excel_viewer_route_is_available(route_client):
    response = route_client.get("/excel_viewer")

    assert response.status_code == 200
    assert "Prohlížeč Excel tabulek" in response.get_data(as_text=True)


def test_excel_editor_route_is_available(route_client):
    response = route_client.get("/excel_editor")

    assert response.status_code == 200
    assert "Editor Excel souborů" in response.get_data(as_text=True)


def test_advances_route_is_available(route_client):
    response = route_client.get("/zalohy")

    assert response.status_code == 200
    body = response.get_data(as_text=True)
    assert "Správa záloh" in body
    assert body.index('<option value="Jan Test">Jan Test</option>') < body.index(
        '<option value="Alpha Worker">Alpha Worker</option>'
    )


def test_advances_post_vydaj(route_client):
    response = route_client.post(
        "/zalohy",
        data={
            "form_type": "vydaj",
            "expense_category": "Nafta",
            "expense_amount": "200.00",
            "expense_currency": "EUR",
            "expense_payment_method": "Hotově",
            "expense_description": "Tankování DE",
            "expense_date": "2026-09-28",
        },
        follow_redirects=True,
    )
    assert response.status_code == 200


def test_monthly_report_route_is_available(route_client):
    response = route_client.get("/monthly_report")

    assert response.status_code == 200
    assert "Měsíční Report" in response.get_data(as_text=True)


def test_zalohy_shows_advance_history_and_filters(route_client, tmp_path, monkeypatch):
    audit_path = tmp_path / "logs" / "audit.jsonl"
    audit_path.parent.mkdir(parents=True, exist_ok=True)
    monkeypatch.setattr(Config, "AUDIT_LOG_PATH", audit_path)

    save_record(
        audit_path,
        "zaloha",
        {"employee_name": "Jan Test", "amount": 150.0, "currency": "EUR", "option": "Z1", "date": "2026-09-01"},
    )
    save_record(
        audit_path,
        "zaloha",
        {"employee_name": "Alpha Worker", "amount": 90.0, "currency": "CZK", "option": "Z2", "date": "2026-09-02"},
    )

    response = route_client.get("/zalohy")
    body = response.get_data(as_text=True)
    assert response.status_code == 200
    assert "Jan Test" in body
    assert "Alpha Worker" in body

    filtered = route_client.get("/zalohy?filter_employee=Jan")
    body = filtered.get_data(as_text=True)
    assert filtered.status_code == 200
    assert "Jan Test" in body
    assert "Alpha Worker" not in body.split("Historie a Filtrování")[1]
    assert 'value="Jan"' in body


def test_statistics_invalid_month_redirects(route_client):
    response = route_client.get("/statistics?month=abc", follow_redirects=False)
    assert response.status_code == 302
    assert response.headers["Location"].endswith("/statistics")

    response_13 = route_client.get("/statistics?month=13", follow_redirects=False)
    assert response_13.status_code == 302


def _vytvor_testovaci_databazi(tmp_path, monkeypatch):
    database = Database(tmp_path / "hodiny.sqlite3")
    monkeypatch.setattr(app_module, "database", database)
    return database


def test_zaznamy_shows_work_descriptions(route_client, tmp_path, monkeypatch):
    database = _vytvor_testovaci_databazi(tmp_path, monkeypatch)
    database.record_time_entry(
        "2026-04-15", "07:00", "15:00", 1.0, False, ["Jan Test"], work_description="Smen na stavbe"
    )

    response = route_client.get("/zaznamy?month=4&year=2026")

    assert response.status_code == 200
    page = response.get_data(as_text=True)
    assert "Záznamy pracovní doby" in page
    assert "Smen na stavbe" in page


def test_zaznamy_filters_by_employee(route_client, tmp_path, monkeypatch):
    database = _vytvor_testovaci_databazi(tmp_path, monkeypatch)
    database.record_time_entry(
        "2026-04-15", "07:00", "15:00", 1.0, False, ["Jan Test"], work_description="Popis Jana"
    )
    database.record_time_entry(
        "2026-04-16", "07:00", "15:00", 1.0, False, ["Alpha Worker"], work_description="Popis Alphy"
    )

    response = route_client.get("/zaznamy?month=4&year=2026&employee=Jan")

    assert response.status_code == 200
    page = response.get_data(as_text=True)
    assert "Popis Jana" in page
    assert "Popis Alphy" not in page


def test_calendar_shows_work_description_tooltip(route_client, tmp_path, monkeypatch):
    database = _vytvor_testovaci_databazi(tmp_path, monkeypatch)
    database.record_time_entry(
        "2026-04-15", "07:00", "15:00", 1.0, False, ["Jan Test"], work_description="Smen na stavbe"
    )

    response = route_client.get("/calendar?month=4&year=2026")

    assert response.status_code == 200
    page = response.get_data(as_text=True)
    assert 'title="Smen na stavbe"' in page
