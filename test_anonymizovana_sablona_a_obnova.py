"""Testy anonymizované šablony (HOD-03) a cvičného obnovení zálohy (HOD-04).

Běží jen nad smyšlenými daty v tmp_path; produkční Excel ani zálohy se
nedotýkají.
"""
from openpyxl import load_workbook

from tools.generate_test_template import FICTIONAL_EMPLOYEES, build_test_workbook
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


def test_cvicne_obnoveni_zalohy_data_sedi(tmp_path):
    report = run_drill(tmp_path / "drill")
    assert report["ok"] is True
    assert report["compared_cells"] >= 10
    sample = read_sample(tmp_path / "drill" / "Hodiny_Cap_test.xlsx")
    assert sample[("Týden", "A8")] == FICTIONAL_EMPLOYEES[0]
    assert sample[("Týden", "B8")] == 8.0
