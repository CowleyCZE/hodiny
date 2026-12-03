"""Testy sdíleného zámku a společné cache při souběžných zápisech (opravy-todo bod 5)."""

import json
import threading

import pytest
from openpyxl import Workbook, load_workbook

import app as app_module
from app import app
from config import Config
from services.database import Database


def _make_template(excel_path):
    workbook = Workbook()
    weekly_sheet = workbook.active
    weekly_sheet.title = Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME
    weekly_sheet["A1"] = "Ukazka"
    advances_sheet = workbook.create_sheet(Config.EXCEL_ADVANCES_SHEET_NAME)
    advances_sheet["B80"] = Config.DEFAULT_ADVANCE_OPTION_1
    advances_sheet["D80"] = Config.DEFAULT_ADVANCE_OPTION_2
    workbook.save(excel_path / Config.EXCEL_TEMPLATE_NAME)


@pytest.fixture
def lock_client(tmp_path, monkeypatch):
    data_path = tmp_path / "data"
    excel_path = tmp_path / "excel"
    data_path.mkdir(parents=True)
    excel_path.mkdir(parents=True)

    # Izolovaná SQLite databáze pro test (mirror zápisů nečte data repa).
    monkeypatch.setattr(app_module, "database", Database(tmp_path / "hodiny.sqlite3"))

    monkeypatch.setattr(Config, "DATA_PATH", data_path)
    monkeypatch.setattr(Config, "EXCEL_BASE_PATH", excel_path)
    monkeypatch.setattr(Config, "SETTINGS_FILE_PATH", data_path / "settings.json")
    monkeypatch.setattr(Config, "CONFIG_FILE_PATH", tmp_path / "config.json")
    monkeypatch.setattr(Config, "BACKUP_PATH", tmp_path / "backups")
    monkeypatch.setattr(Config, "AUDIT_LOG_PATH", tmp_path / "audit.jsonl")

    settings = Config.get_default_settings()
    settings["preferred_employee_name"] = "Jan Test"
    (data_path / "settings.json").write_text(json.dumps(settings), encoding="utf-8")
    (data_path / "employee_config.json").write_text(
        json.dumps({"zamestnanci": ["Jan Test"], "vybrani_zamestnanci": ["Jan Test"]}),
        encoding="utf-8",
    )

    _make_template(excel_path)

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
        yield client, excel_path


def _post_quick_time(errors):
    with app.test_client() as client:
        response = client.post(
            "/api/quick_time_entry",
            json={
                "date": "2026-04-08",
                "start_time": "07:00",
                "end_time": "15:00",
                "lunch_duration": "0.5",
                "is_free_day": False,
            },
        )
    if response.status_code != 200:
        errors.append(f"quick_time_entry: {response.status_code} {response.get_data(as_text=True)[:200]}")


def _post_zaloha(errors):
    with app.test_client() as client:
        response = client.post(
            "/zalohy",
            data={
                "form_type": "zaloha",
                "employee_name": "Jan Test",
                "amount": "150",
                "currency": "EUR",
                "option": Config.DEFAULT_ADVANCE_OPTION_1,
                "date": "2026-04-08",
            },
        )
    if response.status_code != 200:
        errors.append(f"zalohy: {response.status_code} {response.get_data(as_text=True)[:200]}")


def test_zaloha_zapsana_pres_sdilenou_cache_neprijde_o_zapis(lock_client):
    client, excel_path = lock_client

    response = client.post(
        "/zalohy",
        data={
            "form_type": "zaloha",
            "employee_name": "Jan Test",
            "amount": "150",
            "currency": "EUR",
            "option": Config.DEFAULT_ADVANCE_OPTION_1,
            "date": "2026-04-08",
        },
    )

    assert response.status_code == 200
    active = load_workbook(excel_path / Config.EXCEL_TEMPLATE_NAME)
    values = [cell.value for row in active[Config.EXCEL_ADVANCES_SHEET_NAME].iter_rows() for cell in row]
    assert 150 in values or "150" in [str(v) for v in values]


def test_soubězne_zapsani_casu_a_zalohy_zachova_obez_zapisy(lock_client):
    _client, excel_path = lock_client
    errors = []

    thread_time = threading.Thread(target=_post_quick_time, args=(errors,))
    thread_zaloha = threading.Thread(target=_post_zaloha, args=(errors,))
    thread_time.start()
    thread_zaloha.start()
    thread_time.join()
    thread_zaloha.join()
    assert not errors, "Souběžné requesty selhaly: " + " | ".join(errors)

    active = load_workbook(excel_path / Config.EXCEL_TEMPLATE_NAME)
    advances_values = [cell.value for row in active[Config.EXCEL_ADVANCES_SHEET_NAME].iter_rows() for cell in row]
    assert 150 in advances_values

    active = load_workbook(excel_path / Config.EXCEL_TEMPLATE_NAME)
    all_values = [cell.value for sheet in active.worksheets for row in sheet.iter_rows() for cell in row]
    assert "Jan Test" in all_values
