"""Testy nových vylepšení 58–66: úprava/mazání zápisů, přepis, hromadný zápis,
undo, předvolby, souhrn dashboardu, export rozsahu a hlasový dry-run."""

import json

import pytest
from openpyxl import Workbook, load_workbook

import app as app_module
from app import app
from config import Config
from services.database import Database


@pytest.fixture
def client(tmp_path, monkeypatch):
    data_path = tmp_path / "data"
    excel_path = tmp_path / "excel"
    settings_path = data_path / "settings.json"

    data_path.mkdir(parents=True, exist_ok=True)
    excel_path.mkdir(parents=True, exist_ok=True)

    monkeypatch.setattr(Config, "DATA_PATH", data_path)
    monkeypatch.setattr(Config, "EXCEL_BASE_PATH", excel_path)
    monkeypatch.setattr(Config, "SETTINGS_FILE_PATH", settings_path)
    monkeypatch.setattr(Config, "CONFIG_FILE_PATH", tmp_path / "config.json")

    settings = Config.get_default_settings()
    settings["preferred_employee_name"] = "Jan Test"
    settings_path.write_text(json.dumps(settings), encoding="utf-8")
    (data_path / "employee_config.json").write_text(
        json.dumps(
            {
                "zamestnanci": ["Jan Test"],
                "vybrani_zamestnanci": ["Jan Test"],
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

    monkeypatch.setattr(app_module, "database", Database(tmp_path / "hodiny.sqlite3"))

    app.config["TESTING"] = True
    with app.test_client() as test_client:
        yield test_client


def _quick_entry(client, date="2026-04-08", start="07:00", end="15:30", lunch="0.5", **extra):
    payload = {
        "date": date,
        "start_time": start,
        "end_time": end,
        "lunch_duration": lunch,
        "is_free_day": False,
    }
    payload.update(extra)
    return client.post("/api/quick_time_entry", json=payload)


def _week_hours(excel_path, date, week=None):
    from datetime import datetime as dt

    week = week or dt.strptime(date, "%Y-%m-%d").isocalendar().week
    wb = load_workbook(excel_path / Config.EXCEL_TEMPLATE_NAME)
    try:
        sheet = wb[f"{Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME} {week}"]
        weekday = dt.strptime(date, "%Y-%m-%d").weekday()
        return sheet.cell(row=8, column=2 + weekday * 2).value
    finally:
        wb.close()


def test_delete_entry_cleans_excel_and_database(client, tmp_path):
    response = _quick_entry(client)
    assert response.status_code == 200

    entries = app_module.database.list_time_entries("2026-04-08", "2026-04-08")
    assert len(entries) == 1

    response = client.post(
        "/zaznamy/smazat",
        data={"entry_id": entries[0]["id"], "month": "4", "year": "2026"},
    )
    assert response.status_code == 302

    assert app_module.database.list_time_entries("2026-04-08", "2026-04-08") == []
    assert _week_hours(tmp_path / "excel", "2026-04-08") is None

    audit = app_module.database.list_audit()
    assert any(event["action"] == "TIME_ENTRY_DELETED" for event in audit)


def test_update_entry_overwrites_values(client, tmp_path):
    response = _quick_entry(client)
    assert response.status_code == 200
    entry_id = app_module.database.list_time_entries("2026-04-08", "2026-04-08")[0]["id"]

    response = client.post(
        "/zaznam",
        data={
            "edit_id": entry_id,
            "date": "2026-04-08",
            "start_time": "08:00",
            "end_time": "17:00",
            "lunch_duration": "1",
            "is_free_day": "on" if False else "",
        },
    )
    assert response.status_code == 302

    remaining = app_module.database.list_time_entries("2026-04-08", "2026-04-08")
    assert len(remaining) == 1
    assert remaining[0]["start_time"] == "08:00"
    assert remaining[0]["end_time"] == "17:00"
    assert _week_hours(tmp_path / "excel", "2026-04-08") == 8.0

    audit = app_module.database.list_audit()
    assert any(event["action"] == "TIME_ENTRY_UPDATED" for event in audit)


def test_quick_entry_requires_overwrite_confirmation(client):
    assert _quick_entry(client).status_code == 200
    response = _quick_entry(client, start="09:00", end="12:00")

    assert response.status_code == 409
    data = response.get_json()
    assert data["requires_confirmation"] is True

    response = _quick_entry(client, start="09:00", end="12:00", confirm_overwrite=True)
    assert response.status_code == 200
    assert app_module.database.list_time_entries("2026-04-08", "2026-04-08")[0]["start_time"] == "09:00"


def test_repeat_week_writes_remaining_workdays(client, tmp_path):
    # 2026-04-08 je středa → dopíše se čtvrtek a pátek téhož týdne
    response = _quick_entry(client, repeat_week=True)
    assert response.status_code == 200
    message = response.get_json()["message"]
    assert "3 dnů" in message

    assert _week_hours(tmp_path / "excel", "2026-04-08") == pytest.approx(8.0)
    assert _week_hours(tmp_path / "excel", "2026-04-09") == pytest.approx(8.0)
    assert _week_hours(tmp_path / "excel", "2026-04-10") == pytest.approx(8.0)


def test_undo_last_removes_entry(client, tmp_path):
    assert _quick_entry(client).status_code == 200
    assert len(app_module.database.list_time_entries("2026-04-08", "2026-04-08")) == 1

    response = client.post("/api/undo_last", json={})
    assert response.status_code == 200
    assert app_module.database.list_time_entries("2026-04-08", "2026-04-08") == []
    assert _week_hours(tmp_path / "excel", "2026-04-08") is None

    response = client.post("/api/undo_last", json={})
    assert response.status_code == 404


def test_entry_exists_endpoint(client):
    response = client.get("/api/entry_exists?date=2026-04-08")
    assert response.status_code == 200
    assert response.get_json()["exists"] is False

    assert _quick_entry(client).status_code == 200
    response = client.get("/api/entry_exists?date=2026-04-08")
    data = response.get_json()
    assert data["exists"] is True
    assert data["entry"]["start_time"] == "07:00"


def test_recent_presets_endpoint(client):
    assert _quick_entry(client).status_code == 200
    assert _quick_entry(client, date="2026-04-09", start="08:00", end="16:00", lunch="1",
                        confirm_overwrite=True).status_code == 200

    response = client.get("/api/recent_presets")
    presets = response.get_json()["presets"]
    assert {"start": "08:00", "end": "16:00"} in presets
    assert {"start": "07:00", "end": "15:30"} in presets


def test_dashboard_summary_endpoint(client):
    assert _quick_entry(client).status_code == 200
    response = client.get("/api/dashboard_summary")
    data = response.get_json()
    assert data["success"] is True
    assert "period_summary" in data
    assert "data_issues" in data


def test_export_csv_with_date_range(client):
    assert _quick_entry(client).status_code == 200
    assert _quick_entry(client, date="2026-04-09", start="08:00", end="16:00", lunch="1",
                        confirm_overwrite=True).status_code == 200

    response = client.get(
        "/reports/export/csv?date_from=2026-04-01&date_to=2026-04-30"
    )
    assert response.status_code == 200
    body = response.get_data(as_text=True)
    assert "Denní přehled" in body
    assert "2026-04-08" in body
    assert "07:00" in body


def test_export_csv_without_range_keeps_monthly_summary(client):
    assert _quick_entry(client).status_code == 200
    response = client.get("/reports/export/csv?month=4&year=2026")
    assert response.status_code == 200
    body = response.get_data(as_text=True)
    assert "Denní přehled" not in body
    assert "Období" in body


def test_voice_command_dry_run_does_not_write(client):
    response = client.post(
        "/voice-command",
        json={"command": "zapiš 2026-04-08 od 7:30 do 15:30", "dry_run": True},
    )
    assert response.status_code == 200
    data = response.get_json()
    assert data["success"] is True
    assert data["dry_run"] is True
    assert data["entities"]["start_time"] == "07:30"
    assert app_module.database.list_time_entries("2026-04-08", "2026-04-08") == []
