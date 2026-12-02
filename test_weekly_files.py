"""Testy nového modelu souborů: jeden soubor na celý turnus.

Model:
 - Šablona `Hodiny_Cap_vzor.xlsx` je read-only zdroj, nikdy se do ní nezapisuje.
 - Založení turnusu vytvoří totožnou kopii šablony `Hodiny_Cap_{týden}.xlsx`.
 - Zápis do pozdějšího týdne přejmenuje soubor na `Hodiny_Cap_{start}-{max}.xlsx`
   (při přechodu roku navíc `_{rok}`).
"""

import json
from datetime import date, datetime

import pytest
from openpyxl import Workbook, load_workbook

from config import Config
from excel_manager import ExcelManager
from services.turnus_file_service import (
    NO_TURNUS_MESSAGE,
    create_turnus_file,
)

pytestmark = pytest.mark.integration


@pytest.fixture
def weekly_env(tmp_path, monkeypatch):
    """Izolované prostředí: šablona + adresáře + monkeypatch Config cest."""
    data_path = tmp_path / "data"
    excel_path = tmp_path / "excel"
    data_path.mkdir(parents=True, exist_ok=True)
    excel_path.mkdir(parents=True, exist_ok=True)

    monkeypatch.setattr(Config, "DATA_PATH", data_path)
    monkeypatch.setattr(Config, "EXCEL_BASE_PATH", excel_path)
    monkeypatch.setattr(Config, "BACKUP_PATH", tmp_path / "backups")
    monkeypatch.setattr(Config, "SETTINGS_FILE_PATH", data_path / "settings.json")
    monkeypatch.setattr(Config, "TURNUSY_FILE_PATH", data_path / "turnusy.json")

    template_path = excel_path / Config.EXCEL_TEMPLATE_NAME
    wb = Workbook()
    wb.active.title = Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME
    wb.create_sheet(Config.EXCEL_ADVANCES_SHEET_NAME)
    wb.save(template_path)
    wb.close()

    return {"data_path": data_path, "excel_path": excel_path, "template_path": template_path}


def _write_turnus_json(env, file_name, start_week=2, start_date="2025-01-06"):
    env["data_path"].mkdir(parents=True, exist_ok=True)
    data = {
        "active_turnus_id": "turnus_test",
        "edit_turnus_id": None,
        "turnusy": [
            {
                "id": "turnus_test",
                "name": "Test Turnus",
                "start_date": start_date,
                "end_date": None,
                "status": "active",
                "file_name": file_name,
                "start_week": start_week,
            }
        ],
    }
    (env["data_path"] / "turnusy.json").write_text(json.dumps(data), encoding="utf-8")


def test_zapis_bez_turnusu_je_zamcen(weekly_env):
    """Bez turnusy.json (žádný aktivní ani vybraný turnus) zápis selže s hláškou zámku."""
    manager = ExcelManager(weekly_env["excel_path"])

    with pytest.raises(ValueError) as exc_info:
        manager.ulozit_pracovni_dobu("2025-01-06", "08:00", "16:00", "1.0", ["Test Employee"])

    assert NO_TURNUS_MESSAGE in str(exc_info.value)


def test_zapis_vytvori_list_tyden_z_kopie_sablony(weekly_env):
    """Zápis do turnusového souboru vytvoří list 'Týden N' a zapíše data; šablona zůstane netčná."""
    env = weekly_env
    template_before = env["template_path"].read_bytes()

    filename = create_turnus_file(2)
    assert filename == "Hodiny_Cap_2.xlsx"

    turnus_path = env["excel_path"] / filename
    assert turnus_path.exists()
    assert turnus_path.read_bytes() == template_before, "Kopie šablony musí být totožná."

    _write_turnus_json(env, filename)
    manager = ExcelManager(env["excel_path"])
    assert manager.ulozit_pracovni_dobu("2025-01-06", "08:00", "16:30", "0.5", ["Test Employee"]) is True

    wb = load_workbook(turnus_path)
    try:
        sheet_name = f"{Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME} 2"
        assert sheet_name in wb.sheetnames
        ws = wb[sheet_name]

        b6 = ws.cell(row=6, column=2).value
        if isinstance(b6, datetime):
            b6 = b6.date()
        assert b6 == date(2025, 1, 6)

        assert ws["A8"].value == "Test Employee"
        assert ws["B8"].value == 8.0
    finally:
        wb.close()

    assert env["template_path"].read_bytes() == template_before, "Šablona se při zápise nesmí měnit."


def test_zapis_do_pozdejsiho_tydna_přejmenuje_soubor(weekly_env):
    """Zápis do týdne 3 přejmenuje Hodiny_Cap_2.xlsx na Hodiny_Cap_2-3.xlsx a synchronizuje turnusy.json."""
    env = weekly_env
    filename = create_turnus_file(2)
    _write_turnus_json(env, filename)

    manager = ExcelManager(env["excel_path"])
    assert manager.ulozit_pracovni_dobu("2025-01-06", "08:00", "16:00", "1.0", ["Employee1"]) is True
    assert manager.ulozit_pracovni_dobu("2025-01-13", "09:00", "17:00", "1.0", ["Employee2"]) is True

    new_path = env["excel_path"] / "Hodiny_Cap_2-3.xlsx"
    assert new_path.exists(), "Soubor měl být přejmenován na Hodiny_Cap_2-3.xlsx."
    assert not (env["excel_path"] / "Hodiny_Cap_2.xlsx").exists()

    data = json.loads((env["data_path"] / "turnusy.json").read_text(encoding="utf-8"))
    assert data["turnusy"][0]["file_name"] == "Hodiny_Cap_2-3.xlsx"

    assert manager.ulozit_pracovni_dobu("2025-01-14", "08:00", "16:00", "1.0", ["Employee1"]) is True

    wb = load_workbook(new_path)
    try:
        assert f"{Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME} 3" in wb.sheetnames
    finally:
        wb.close()


def test_nazev_projektu_se_sleve_v_i4(weekly_env):
    """Název projektu se zapíše do I4; další projekt se přidá oddělený ', ', duplicity se nevytváří."""
    env = weekly_env
    filename = create_turnus_file(2)
    _write_turnus_json(env, filename)

    manager = ExcelManager(env["excel_path"])
    turnus_path = env["excel_path"] / filename

    assert manager.ulozit_pracovni_dobu("2025-01-06", "08:00", "16:00", "1.0", ["E1"], project_name="Projekt A") is True

    wb = load_workbook(turnus_path)
    try:
        assert wb["Týden 2"]["I4"].value == "Projekt A"
    finally:
        wb.close()

    assert manager.ulozit_pracovni_dobu("2025-01-07", "08:00", "16:00", "1.0", ["E1"], project_name="Projekt B") is True

    wb = load_workbook(turnus_path)
    try:
        assert wb["Týden 2"]["I4"].value == "Projekt A, Projekt B"
    finally:
        wb.close()

    assert manager.ulozit_pracovni_dobu("2025-01-08", "08:00", "16:00", "1.0", ["E1"], project_name="projekt b") is True

    wb = load_workbook(turnus_path)
    try:
        assert wb["Týden 2"]["I4"].value == "Projekt A, Projekt B"
    finally:
        wb.close()


def test_prechod_roku_doda_rok_do_nazvu_souboru(weekly_env):
    """Přechod roku: start týden 52/2026 + zápis týden 1/2027 -> Hodiny_Cap_52-1_2027.xlsx."""
    env = weekly_env
    filename = create_turnus_file(52)
    assert filename == "Hodiny_Cap_52.xlsx"

    _write_turnus_json(env, filename, start_week=52, start_date="2026-12-21")

    manager = ExcelManager(env["excel_path"])
    assert manager.ulozit_pracovni_dobu("2026-12-21", "08:00", "16:00", "1.0", ["Employee1"]) is True
    assert manager.ulozit_pracovni_dobu("2027-01-04", "08:00", "16:00", "1.0", ["Employee1"]) is True

    new_path = env["excel_path"] / "Hodiny_Cap_52-1_2027.xlsx"
    assert new_path.exists(), "Při přechodu roku má název obsahovat rok: Hodiny_Cap_52-1_2027.xlsx."

    wb = load_workbook(new_path)
    try:
        sheet_name = f"{Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME} 1"
        assert sheet_name in wb.sheetnames
        b6 = wb[sheet_name].cell(row=6, column=2).value
        if isinstance(b6, datetime):
            b6 = b6.date()
        assert b6 == date(2027, 1, 4)
    finally:
        wb.close()

    data = json.loads((env["data_path"] / "turnusy.json").read_text(encoding="utf-8"))
    assert data["turnusy"][0]["file_name"] == "Hodiny_Cap_52-1_2027.xlsx"
