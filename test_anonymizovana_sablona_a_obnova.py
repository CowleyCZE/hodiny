"""Testy anonymizované šablony (HOD-03) a cvičného obnovení zálohy (HOD-04).

Běží jen nad smyšlenými daty v tmp_path; produkční Excel ani zálohy se
nedotýkají.
"""
import re

from openpyxl import load_workbook

from tools.generate_test_template import FICTIONAL_EMPLOYEES, build_test_workbook, main
from tools.restore_drill import read_sample, run_drill


def test_sablona_obsahuje_jen_smyšlene_zamestnance(tmp_path):
    path = tmp_path / "test_vzor.xlsx"
    build_test_workbook().save(path)
    wb = load_workbook(path)
    try:
        week = wb["Týden"]
        names = [week[f"A{row}"].value for row in (8, 9, 10)]
        assert names == FICTIONAL_EMPLOYEES
        assert all("Testovací" in name for name in names)
        # Layout podle AUTORITATIVNI_SABLONA_HODINY_CAP.md
        assert week["B3"].value == 1
        assert "TESTOVACÍ PROJEKT" in week["B4"].value
        assert week["B80"].value is not None  # datum pondělí v řádku 80
        assert week["B8"].value == 8.0        # vzorová směna pondělí
        assert week["P8"].value == 38.0       # součet týdne
        advances = wb["ZÁLOHY"]
        assert advances["A8"].value == FICTIONAL_EMPLOYEES[0]
        assert advances["F8"].value == "=B8+D8"
    finally:
        wb.close()


EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+\.[\w.]+")
# Telefon: aspoň 9 číslic (volitelně s předvolbou a mezerami/pomlčkami).
PHONE_RE = re.compile(r"(?:\+\d{1,3}[\s-]?)?(?:\d[\s-]?){8,}\d")


def test_sablona_bez_osobnich_udaju_ve_vsech_bunkach(tmp_path):
    """Sken všech textových buněk obou listů (pojistka HOD-03).

    Kdyby někdo do generátoru vložil skutečné jméno, e-mail nebo telefon,
    test spadne, i když to bude mimo řádky 8–10.
    """
    path = tmp_path / "test_vzor.xlsx"
    build_test_workbook().save(path)
    wb = load_workbook(path)
    try:
        for sheet in wb.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    value = cell.value
                    if not isinstance(value, str):
                        continue
                    assert not EMAIL_RE.search(value), (
                        f"{sheet.title}!{cell.coordinate}: e-mail v šabloně: {value!r}")
                    assert not PHONE_RE.search(value), (
                        f"{sheet.title}!{cell.coordinate}: telefon v šabloně: {value!r}")
                    if "Zaměstnanec" in value:
                        assert value in FICTIONAL_EMPLOYEES, (
                            f"{sheet.title}!{cell.coordinate}: jméno mimo "
                            f"smyšlený seznam: {value!r}")
        # Jména zaměstnanců v obou listech jsou výhradně smyšlená.
        for sheet_name in ("Týden", "ZÁLOHY"):
            sheet = wb[sheet_name]
            names = [sheet[f"A{row}"].value for row in range(8, 30)
                     if isinstance(sheet[f"A{row}"].value, str)]
            assert names == FICTIONAL_EMPLOYEES
    finally:
        wb.close()


def test_cli_generatoru_zapise_sablonu(tmp_path):
    path = tmp_path / "vygenerovana.xlsx"
    assert main([str(path)]) == 0
    assert path.exists()
    wb = load_workbook(path)
    try:
        assert wb["Týden"]["A8"].value == FICTIONAL_EMPLOYEES[0]
        assert wb["ZÁLOHY"]["A8"].value == FICTIONAL_EMPLOYEES[0]
    finally:
        wb.close()


def test_cvicne_obnoveni_zalohy_data_sedi(tmp_path):
    report = run_drill(tmp_path / "drill")
    assert report["ok"] is True
    assert report["compared_cells"] >= 10
    sample = read_sample(tmp_path / "drill" / "Hodiny_Cap_test.xlsx")
    assert sample[("Týden", "A8")] == FICTIONAL_EMPLOYEES[0]
    assert sample[("Týden", "B8")] == 8.0
