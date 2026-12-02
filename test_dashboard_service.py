"""Testy dashboard kontextu (opravy-todo bod 7)."""

import datetime as dt
from unittest.mock import Mock

import pytest

from services.main_service import _week_hours_across_months, build_dashboard_context


class _StubExcelManager:
    """Stub vrací pevná kalendářní data pro červen a červenec 2026."""

    def __init__(self, raise_on_generate=False):
        self._raise = raise_on_generate

    def generate_calendar_data(self, month, year, employees=None):
        if self._raise:
            raise IOError("poškozený workbook")
        if (year, month) == (2026, 6):
            return {"2026-06-30": {"hours": 8.0, "has_entry": True}}
        if (year, month) == (2026, 7):
            return {"2026-07-01": {"hours": 7.5, "has_entry": True}}
        return {}


@pytest.mark.unit
def test_tyden_pres_hranici_mesice_zahrne_obedny_dny():
    manager = _StubExcelManager()
    reference = dt.date(2026, 6, 30)
    month_data = manager.generate_calendar_data(6, 2026)

    week_hours = _week_hours_across_months(manager, ["Jan Test"], reference, month_data)

    assert reference.isocalendar().week == 27
    assert week_hours == 15.5


@pytest.mark.unit
def test_chybna_kalendar_data_zaloguji_chybu(caplog):
    manager = _StubExcelManager(raise_on_generate=True)
    reference = dt.date(2026, 6, 30)

    week_hours = _week_hours_across_months(manager, ["Jan Test"], reference, {})

    assert week_hours == 0.0
    assert any("Nelze načíst kalendářní data" in record.message for record in caplog.records)


@pytest.mark.unit
def test_chyba_excelu_zaloguje_a_vrati_prazdny_dashboard(caplog, tmp_path, monkeypatch):
    from config import Config
    from services import main_service

    class _BrokenManager:
        def get_current_week_data(self):
            raise IOError("poškozený workbook")

        def get_active_filename(self):
            return "Hodiny_Cap.xlsx"

    monkeypatch.setattr(Config, "EXCEL_BASE_PATH", tmp_path)
    monkeypatch.setattr(Config, "DATA_PATH", tmp_path / "data")
    monkeypatch.setattr(main_service, "optimize_excel_operations", Mock(side_effect=IOError("nelze ověřit excel")))

    context = build_dashboard_context(_BrokenManager(), {"project_info": {}})

    assert context["excel_exists"] is False
    assert any("Chyba při sestavování dashboardu" in record.message for record in caplog.records)
