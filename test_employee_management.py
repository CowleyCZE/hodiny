import json

import pytest

from employee_management import EmployeeManager


def test_preferred_employee_is_first_and_auto_selected(tmp_path):
    data_path = tmp_path / "data"
    data_path.mkdir(parents=True, exist_ok=True)
    (data_path / "employee_config.json").write_text(
        json.dumps(
            {
                "zamestnanci": ["Beta Worker", "Jan Test", "Alpha Worker"],
                "vybrani_zamestnanci": ["Alpha Worker"],
            }
        ),
        encoding="utf-8",
    )

    manager = EmployeeManager(data_path, preferred_employee_name="Jan Test")

    assert [employee["name"] for employee in manager.get_all_employees()] == ["Jan Test", "Alpha Worker", "Beta Worker"]
    assert manager.get_vybrani_zamestnanci() == ["Jan Test", "Alpha Worker"]


def test_preferred_employee_cannot_be_removed_from_selected_list(tmp_path):
    data_path = tmp_path / "data"
    data_path.mkdir(parents=True, exist_ok=True)
    (data_path / "employee_config.json").write_text(
        json.dumps(
            {
                "zamestnanci": ["Jan Test", "Alpha Worker"],
                "vybrani_zamestnanci": ["Jan Test", "Alpha Worker"],
            }
        ),
        encoding="utf-8",
    )

    manager = EmployeeManager(data_path, preferred_employee_name="Jan Test")

    assert manager.odebrat_vybraneho_zamestnance("Jan Test") is False
    assert manager.get_vybrani_zamestnanci()[0] == "Jan Test"


def test_corrupt_json_creates_backup(tmp_path):
    data_path = tmp_path / "data"
    data_path.mkdir(parents=True, exist_ok=True)
    config_file = data_path / "employee_config.json"
    config_file.write_text("{ invalid json ...", encoding="utf-8")

    manager = EmployeeManager(data_path, preferred_employee_name="Jan Test")

    assert manager.get_employee_names() == []
    backup_file = data_path / "employee_config.json.bak"
    assert backup_file.exists()
    assert backup_file.read_text(encoding="utf-8") == "{ invalid json ..."


def test_rename_preferred_employee_updates_name(tmp_path):
    data_path = tmp_path / "data"
    data_path.mkdir(parents=True, exist_ok=True)
    (data_path / "employee_config.json").write_text(
        json.dumps(
            {
                "zamestnanci": ["Jan Stary", "Petr Pospisil"],
                "vybrani_zamestnanci": ["Jan Stary"],
            }
        ),
        encoding="utf-8",
    )

    manager = EmployeeManager(data_path, preferred_employee_name="Jan Stary")
    assert manager.upravit_zamestnance_podle_jmena("Jan Stary", "Jan Novy") is True
    assert manager.preferred_employee_name == "Jan Novy"
    assert manager.get_vybrani_zamestnanci()[0] == "Jan Novy"


def test_pridani_zamestnance_s_cislici_vraci_konkretni_hlasku(tmp_path):
    manager = EmployeeManager(tmp_path)

    with pytest.raises(ValueError, match="Neplatné jméno zaměstnance"):
        manager.pridat_zamestnance("Jan2")


def test_duplicitni_zamestnanec_vraci_konkretni_hlasku(tmp_path):
    manager = EmployeeManager(tmp_path)
    assert manager.pridat_zamestnance("Jan Test") is True

    with pytest.raises(ValueError, match="už v evidenci existuje"):
        manager.pridat_zamestnance("Jan Test")


def test_ulozani_konfigurace_je_atomicke_bez_tmp_souboru(tmp_path):
    manager = EmployeeManager(tmp_path)

    assert manager.pridat_zamestnance("Jan Test") is True

    assert (tmp_path / "employee_config.json").exists()
    assert not (tmp_path / "employee_config.json.tmp").exists()
    assert json.loads((tmp_path / "employee_config.json").read_text(encoding="utf-8"))["zamestnanci"] == ["Jan Test"]


def test_paralelni_zapisy_neztrati_zamestnance(tmp_path):
    import threading

    manager = EmployeeManager(tmp_path)

    jmena = ["Alpha", "Beta", "Gama", "Delta", "Epsilon", "Zeta", "Eta", "Theta"]

    def pridej(jmeno):
        assert manager.pridat_zamestnance(jmeno) is True

    vlakna = [threading.Thread(target=pridej, args=(jmeno,)) for jmeno in jmena]
    for vlakno in vlakna:
        vlakno.start()
    for vlakno in vlakna:
        vlakno.join()

    ulozene = json.loads((tmp_path / "employee_config.json").read_text(encoding="utf-8"))["zamestnanci"]
    assert len(ulozene) == 8
