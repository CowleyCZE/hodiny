"""Testy invalidace workbook cache při obnově zálohy a uploadu (opravy-todo bod 4)."""

import json

import pytest
from openpyxl import Workbook, load_workbook

from app import app
from config import Config
from excel_manager import ExcelManager
from services.phase2_services import create_backup


def _write_workbook(path, value):
    workbook = Workbook()
    workbook.active["A1"] = value
    workbook.save(path)


def test_invalidate_workbook_zahodi_cache_bez_ukladani(tmp_path):
    template = tmp_path / "Hodiny_Cap.xlsx"
    _write_workbook(template, "A")

    manager = ExcelManager(tmp_path, active_filename="Hodiny_Cap.xlsx")
    with manager._get_workbook() as wb:
        wb.active["A1"] = "B"
    assert str(manager.active_file_path.absolute()) in manager._workbook_cache

    _write_workbook(template, "C")

    manager.invalidate_workbook()
    assert str(manager.active_file_path.absolute()) not in manager._workbook_cache

    with manager._get_workbook() as wb:
        assert wb.active["A1"].value == "C"


def test_close_cached_workbooks_bez_obsahu_cache_neprepise_disk(tmp_path):
    template = tmp_path / "Hodiny_Cap.xlsx"
    _write_workbook(template, "A")

    manager = ExcelManager(tmp_path, active_filename="Hodiny_Cap.xlsx")
    with manager._get_workbook() as wb:
        wb.active["A1"] = "B"
    _write_workbook(template, "C")

    manager.invalidate_workbook()
    manager.close_cached_workbooks()

    assert load_workbook(template).active["A1"].value == "C"


@pytest.fixture
def backup_client(tmp_path, monkeypatch):
    data_path = tmp_path / "data"
    excel_path = tmp_path / "excel"
    backup_path = tmp_path / "backups"
    data_path.mkdir(parents=True)
    excel_path.mkdir(parents=True)

    monkeypatch.setattr(Config, "DATA_PATH", data_path)
    monkeypatch.setattr(Config, "EXCEL_BASE_PATH", excel_path)
    monkeypatch.setattr(Config, "SETTINGS_FILE_PATH", data_path / "settings.json")
    monkeypatch.setattr(Config, "CONFIG_FILE_PATH", tmp_path / "config.json")
    monkeypatch.setattr(Config, "BACKUP_PATH", backup_path)
    monkeypatch.setattr(Config, "AUDIT_LOG_PATH", tmp_path / "audit.jsonl")

    settings = Config.get_default_settings()
    settings["preferred_employee_name"] = "Jan Test"
    (data_path / "settings.json").write_text(json.dumps(settings), encoding="utf-8")
    (data_path / "employee_config.json").write_text(
        json.dumps({"zamestnanci": ["Jan Test"], "vybrani_zamestnanci": ["Jan Test"]}),
        encoding="utf-8",
    )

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

    active = excel_path / Config.EXCEL_TEMPLATE_NAME
    _write_workbook(active, "A")
    backup = create_backup(active, backup_path, "manual")
    _write_workbook(active, "B")

    app.config["TESTING"] = True
    with app.test_client() as client:
        yield client, backup.name, active


def test_restore_zalohy_prezije_ukonceni_requestu(backup_client):
    client, backup_name, active = backup_client

    response = client.post("/backups", data={"action": "restore", "backup_name": backup_name})

    assert response.status_code == 200
    assert "Záloha byla obnovena." in response.get_data(as_text=True)
    assert load_workbook(active).active["A1"].value == "A"
