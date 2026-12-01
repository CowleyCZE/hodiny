"""Testy extrakce času z hlasových/textových příkazů (opravy-todo bod 6)."""

import pytest

from utils.voice_processor import VoiceProcessor


@pytest.fixture
def processor():
    return VoiceProcessor()


@pytest.mark.unit
def test_minuty_jsou_zachovany(processor):
    entities = processor._extract_time("zapiš práci od 7:30 do 16:45")
    assert entities["start_time"] == "07:30"
    assert entities["end_time"] == "16:45"


@pytest.mark.unit
def test_cele_hodiny_bez_dvojtecky(processor):
    entities = processor._extract_time("zapiš práci dnes od 7 do 16 oběd 0.5")
    assert entities["start_time"] == "07:00"
    assert entities["end_time"] == "16:00"


@pytest.mark.unit
def test_slovni_cislovky(processor):
    entities = processor._extract_time("zapiš práci od sedmi do šestnácti")
    assert entities["start_time"] == "07:00"
    assert entities["end_time"] == "16:00"


@pytest.mark.unit
def test_rozsah_s_pomlckou_s_minutami(processor):
    entities = processor._extract_time("práce 6:15-14:45")
    assert entities["start_time"] == "06:15"
    assert entities["end_time"] == "14:45"


@pytest.mark.unit
def test_nevalidni_minuty_zahodi_match(processor):
    assert processor._extract_time("práce od 7:99 do 16:00") == {}


@pytest.mark.unit
def test_kombinace_cele_hodiny_a_minut(processor):
    entities = processor._extract_time("práce od 7 do 7:30")
    assert entities["start_time"] == "07:00"
    assert entities["end_time"] == "07:30"
