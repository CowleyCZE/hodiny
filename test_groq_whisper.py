"""Testy Groq Whisper přepisu hlasových příkazů (bez živého API)."""

import io
import json
import urllib.error

import pytest

from services import groq_whisper_service as groq
from services.groq_whisper_service import GroqWhisperError, GroqWhisperNotConfigured, transcribe_audio


class FakeResponse:
    def __init__(self, payload):
        self._body = json.dumps(payload).encode("utf-8")

    def read(self):
        return self._body

    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False


@pytest.mark.unit
def test_bez_klice_je_nenastaveno(monkeypatch):
    monkeypatch.delenv("GROQ_API_KEY", raising=False)
    with pytest.raises(GroqWhisperNotConfigured):
        transcribe_audio(b"audio", "prikaz.webm")


@pytest.mark.unit
def test_uspesny_prepis_posila_multipart_a_klic_jen_v_hlavicce():
    captured = {}

    def fake_opener(request, timeout):
        captured["url"] = request.full_url
        captured["headers"] = dict(request.header_items())
        captured["body"] = request.data
        captured["timeout"] = timeout
        return FakeResponse({"text": "zapiš práci dnes od 7:00 do 16:00"})

    result = transcribe_audio(
        b"fake-audio-bytes",
        "../../prikaz.webm",
        "audio/webm",
        api_key="test-klic",
        opener=fake_opener,
    )

    assert result["text"] == "zapiš práci dnes od 7:00 do 16:00"
    assert result["model"] == "whisper-large-v3-turbo"
    assert result["language"] == "cs"
    assert captured["url"] == "https://api.groq.com/openai/v1/audio/transcriptions"
    assert captured["headers"]["Authorization"] == "Bearer test-klic"
    assert b'name="model"' in captured["body"]
    assert b"whisper-large-v3-turbo" in captured["body"]
    assert b'name="language"' in captured["body"]
    assert b"fake-audio-bytes" in captured["body"]
    assert b"../../prikaz.webm" not in captured["body"]
    assert b"test-klic" not in captured["body"]


@pytest.mark.unit
def test_nepodporovany_format_a_prazdna_nahravka():
    with pytest.raises(ValueError):
        transcribe_audio(b"audio", "prikaz.txt", api_key="klic")
    with pytest.raises(ValueError):
        transcribe_audio(b"", "prikaz.webm", api_key="klic")


@pytest.mark.unit
def test_prilis_velka_nahravka(monkeypatch):
    monkeypatch.setenv("GROQ_WHISPER_MAX_BYTES", "1024")
    with pytest.raises(ValueError):
        transcribe_audio(b"x" * 2048, "prikaz.webm", api_key="klic")


@pytest.mark.unit
def test_429_respektuje_retry_after_a_neprozradi_klic():
    def fake_opener(request, timeout):
        raise urllib.error.HTTPError(
            request.full_url,
            429,
            "Too Many Requests",
            {"retry-after": "42"},
            io.BytesIO(json.dumps({"error": {"message": "limit pro test-klic"}}).encode("utf-8")),
        )

    with pytest.raises(GroqWhisperError) as excinfo:
        transcribe_audio(b"audio", "prikaz.webm", api_key="test-klic", opener=fake_opener)

    assert excinfo.value.status_code == 429
    assert excinfo.value.retry_after == 42
    assert excinfo.value.code == "rate_limited"
    assert "test-klic" not in str(excinfo.value)


@pytest.mark.unit
def test_neplatny_klic_a_prazdny_prepis():
    def unauthorized(request, timeout):
        raise urllib.error.HTTPError(
            request.full_url,
            401,
            "Unauthorized",
            {},
            io.BytesIO(b'{"error": {"message": "invalid"}}'),
        )

    with pytest.raises(GroqWhisperError) as excinfo:
        transcribe_audio(b"audio", "prikaz.webm", api_key="spatny", opener=unauthorized)
    assert excinfo.value.status_code == 503
    assert excinfo.value.code == "groq_not_configured"

    with pytest.raises(GroqWhisperError) as empty:
        transcribe_audio(
            b"audio",
            "prikaz.webm",
            api_key="klic",
            opener=lambda request, timeout: FakeResponse({"text": "  "}),
        )
    assert empty.value.status_code == 422


@pytest.mark.unit
def test_vypadek_site_je_502():
    def broken(request, timeout):
        raise urllib.error.URLError("offline")

    with pytest.raises(GroqWhisperError) as excinfo:
        transcribe_audio(b"audio", "prikaz.webm", api_key="klic", opener=broken)
    assert excinfo.value.status_code == 502
    assert excinfo.value.code == "groq_unavailable"


@pytest.mark.unit
def test_neplatny_model_a_jazyk_padaji_na_vychozi(monkeypatch):
    monkeypatch.setenv("GROQ_WHISPER_MODEL", "neexistujici-model")
    monkeypatch.setenv("GROQ_WHISPER_LANGUAGE", "cesky!")
    result = transcribe_audio(
        b"audio",
        "prikaz.ogg",
        api_key="klic",
        opener=lambda request, timeout: FakeResponse({"text": "dnes volno"}),
    )
    assert result["model"] == groq.DEFAULT_MODEL
    assert result["language"] == "cs"
