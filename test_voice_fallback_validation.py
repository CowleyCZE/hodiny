"""Doplňující testy hlasových příkazů (audit HOD-02).

Existující pokrytí: Groq Whisper služba (test_groq_whisper.py), routa
/voice-transcribe úspěch/bez klíče/bez audia a dry-run (test_main_routes.py,
test_nova_vylepseni.py), extrakce času (test_voice_processor.py).

Tento soubor doplňuje chybějící:
- validaci datumů z přepisů (platné/neplatné explicitní datum, přestupný
  rok, ISO formát, včera/zítra přes hranici měsíce a roku),
- validaci překryvu směny (konec <= začátek, přestávka delší než směna)
  v hlasovém procesoru i v save_time_entry, včetně toho, že se při
  neplatném vstupu nic nezapíše do Excelu.
Bez volání externích služeb.
"""

from datetime import datetime
from unittest.mock import Mock

import pytest

import utils.voice_processor as voice_processor_module
from services import main_service
from services.main_service import save_time_entry
from utils.voice_processor import VoiceProcessor


@pytest.fixture
def processor():
    return VoiceProcessor(employee_manager=Mock(get_all_employees=lambda: []))


# --- Validace datumů z přepisů -------------------------------------------------


@pytest.mark.unit
@pytest.mark.parametrize(
    "text,expected",
    [
        ("zapiš práci 12.3.2026 od 7 do 16", "2026-03-12"),
        ("zapiš práci 1/2/2026 od 7 do 16", "2026-02-01"),
        ("zapiš práci 29.2.2024 od 7 do 16", "2024-02-29"),  # přestupný rok
        ("zapiš práci 2026-04-08 od 7:30 do 15:30", "2026-04-08"),  # ISO z přepisu
        ("zapiš práci 31.12.2026 od 7 do 16", "2026-12-31"),
    ],
)
def test_platna_explicitni_data(processor, text, expected):
    result = processor.process_command(text=text)
    assert result["success"] is True
    assert result["date"] == expected


@pytest.mark.unit
@pytest.mark.parametrize(
    "text",
    [
        "zapiš práci 29.2.2025 od 7 do 16",  # 2025 není přestupný
        "zapiš práci 31.2.2026 od 7 do 16",
        "zapiš práci 31.4.2026 od 7 do 16",
        "zapiš práci 2026-02-29 od 7 do 16",
        "zapiš práci 2026-13-01 od 7 do 16",
    ],
)
def test_neplatne_explicitni_datum_nespadne_na_dnesek(processor, text):
    """Neplatné zadané datum se nesmí tiše nahradit dnešním datem."""
    result = processor.process_command(text=text)
    assert result["success"] is False
    assert any("datum" in error.lower() for error in result["errors"])


@pytest.mark.unit
@pytest.mark.parametrize(
    "text",
    [
        "zapiš práci dnes 31.2.2026 od 7 do 16",
        "zapiš práci včera 2026-02-29 od 7 do 16",
        "zapiš práci zítra 31.4.2026 od 7 do 16",
        "dnes 31.2.2026 volno",
        "včera 29.2.2025 volno",
    ],
)
def test_neplatne_explicitni_datum_se_neskryje_za_relativni_slovo(processor, text):
    """Relativní slovo nesmí přebít neplatné explicitní datum."""
    result = processor.process_command(text=text)
    assert result["success"] is False
    assert any("datum" in error.lower() for error in result["errors"])


@pytest.mark.unit
@pytest.mark.parametrize(
    "text,expected",
    [
        ("zapiš práci dnes 12.3.2026 od 7 do 16", "2026-03-12"),
        ("zapiš práci včera 12.3.2026 od 7 do 16", "2026-03-12"),
        ("zapiš práci zítra 2026-03-12 od 7 do 16", "2026-03-12"),
        ("dnes 12.3.2026 volno", "2026-03-12"),
    ],
)
def test_platne_explicitni_datum_ma_prednost_pred_relativnim_slovem(processor, text, expected):
    result = processor.process_command(text=text)
    assert result["success"] is True
    assert result["date"] == expected


@pytest.mark.unit
def test_vcera_a_zitra_pres_hranici_roku(processor, monkeypatch):
    class FrozenDatetime(datetime):
        @classmethod
        def now(cls, tz=None):
            return cls(2026, 1, 1, 8, 0)

    monkeypatch.setattr(voice_processor_module, "datetime", FrozenDatetime)

    assert processor.process_command(text="zapiš práci včera od 7 do 16")["date"] == "2025-12-31"
    assert processor.process_command(text="zapiš práci zítra od 7 do 16")["date"] == "2026-01-02"
    assert processor.process_command(text="zapiš práci dnes od 7 do 16")["date"] == "2026-01-01"


# --- Validace překryvu směny v hlasovém procesoru ------------------------------


@pytest.mark.unit
@pytest.mark.parametrize(
    "text",
    [
        "zapiš práci dnes od 16 do 7",  # konec před začátkem
        "zapiš práci dnes od 7 do 7",  # nulová směna
        "zapiš práci dnes od 7:30 do 7:15",
        "zapiš práci dnes od 7 do 8 oběd 1h",  # přestávka = celá směna
        "zapiš práci dnes od 7 do 9 oběd 2,5h",  # přestávka delší než směna
    ],
)
def test_prekryv_smeny_zamitnut(processor, text):
    result = processor.process_command(text=text)
    assert result["success"] is False
    assert result["errors"]


@pytest.mark.unit
def test_hranicni_platna_smena(processor):
    result = processor.process_command(text="zapiš práci dnes od 0:00 do 23:59 oběd 0h")
    assert result["success"] is True
    assert result["start_time"] == "00:00"
    assert result["end_time"] == "23:59"
    assert result["lunch_duration"] == 0.0


# --- Validace v save_time_entry (poslední pojistka před zápisem) ---------------


@pytest.fixture
def excel_manager(monkeypatch):
    monkeypatch.setattr(main_service, "resolve_edit_filename", lambda: "Hodiny_Cap.xlsx")
    manager = Mock()
    manager.ulozit_pracovni_dobu.return_value = True
    return manager


@pytest.mark.unit
@pytest.mark.parametrize(
    "start,end,lunch",
    [
        ("16:00", "07:00", "0.5"),  # konec před začátkem
        ("07:00", "07:00", "0"),  # nulová směna
        ("07:00", "16:00", "4.5"),  # přestávka nad limit 4 h
        ("07:00", "16:00", "-1"),  # záporná přestávka
        ("25:00", "26:00", "0"),  # neplatný čas
        ("sedm", "16:00", "0"),  # nečíselný čas
        (None, "16:00", "0"),  # chybí začátek
        ("07:00", None, "0"),  # chybí konec
    ],
)
def test_save_time_entry_neplatna_smena_nic_nezapise(excel_manager, start, end, lunch):
    with pytest.raises(ValueError):
        save_time_entry(
            excel_manager,
            Mock(),
            "2026-04-09",
            start,
            end,
            lunch,
            ["Test Zamestnanec"],
            False,
            validate_turnus=False,
        )
    excel_manager.ulozit_pracovni_dobu.assert_not_called()


@pytest.mark.unit
def test_save_time_entry_hranicni_platne_hodnoty(excel_manager, monkeypatch):
    # Zápis do audit logu a mirroru není předmětem testu – odizolovat.
    monkeypatch.setattr(main_service, "write_audit", lambda *args, **kwargs: None)
    monkeypatch.setattr(main_service, "_mirror_entry", lambda *args, **kwargs: None)
    monkeypatch.setattr(main_service, "invalidate_excel_status_cache", lambda: None)

    message = save_time_entry(
        excel_manager,
        Mock(),
        "2026-04-09",
        "00:00",
        "23:59",
        "4",
        ["Test Zamestnanec"],
        False,
        validate_turnus=False,
    )
    assert "Pracovní doba" in message
    excel_manager.ulozit_pracovni_dobu.assert_called_once()
