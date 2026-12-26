import json

import pytest
from openpyxl import Workbook

import app as app_module
from app import app
from config import Config
from services.database import Database


@pytest.fixture
def main_client(tmp_path, monkeypatch):
    data_path = tmp_path / "data"
    excel_path = tmp_path / "excel"
    settings_path = data_path / "settings.json"
    config_path = tmp_path / "config.json"

    data_path.mkdir(parents=True, exist_ok=True)
    excel_path.mkdir(parents=True, exist_ok=True)

    monkeypatch.setattr(Config, "DATA_PATH", data_path)
    monkeypatch.setattr(Config, "EXCEL_BASE_PATH", excel_path)
    monkeypatch.setattr(Config, "SETTINGS_FILE_PATH", settings_path)
    monkeypatch.setattr(Config, "CONFIG_FILE_PATH", config_path)

    # Izolovaná SQLite databáze pro test (mirror zápisů nečte data repa).
    monkeypatch.setattr(app_module, "database", Database(tmp_path / "hodiny.sqlite3"))

    settings = Config.get_default_settings()
    settings["preferred_employee_name"] = "Jan Test"
    settings_path.write_text(json.dumps(settings), encoding="utf-8")
    (data_path / "employee_config.json").write_text(
        json.dumps(
            {
                "zamestnanci": ["Alpha Worker", "Jan Test"],
                "vybrani_zamestnanci": ["Alpha Worker"],
            }
        ),
        encoding="utf-8",
    )

    template_path = excel_path / Config.EXCEL_TEMPLATE_NAME
    workbook = Workbook()
    weekly_sheet = workbook.active
    weekly_sheet.title = Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME
    weekly_sheet["A1"] = "Ukazka"
    advances_sheet = workbook.create_sheet(Config.EXCEL_ADVANCES_SHEET_NAME)
    advances_sheet["B6"] = Config.DEFAULT_ADVANCE_OPTION_1
    advances_sheet["D6"] = Config.DEFAULT_ADVANCE_OPTION_2
    workbook.save(template_path)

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
        yield client


def test_dashboard_route_is_available(main_client):
    response = main_client.get("/")

    assert response.status_code == 200
    assert "Evidence pracovní doby" in response.get_data(as_text=True)


def test_record_time_route_is_available(main_client):
    response = main_client.get("/zaznam")

    assert response.status_code == 200
    assert "Záznam pracovní doby" in response.get_data(as_text=True)
    body = response.get_data(as_text=True)
    assert "Jan Test, Alpha Worker" in body


def test_quick_time_entry_api_accepts_valid_payload(main_client):
    response = main_client.post(
        "/api/quick_time_entry",
        json={
            "date": "2026-04-08",
            "start_time": "07:00",
            "end_time": "15:30",
            "lunch_duration": "0.5",
            "is_free_day": False,
        },
    )

    assert response.status_code == 200
    data = response.get_json()
    assert data["success"] is True
    assert "Pracovní doba" in data["message"]


def test_quick_time_entry_writes_project_name_to_i4(main_client):
    from datetime import datetime as dt
    from openpyxl import load_workbook

    entry_date = "2026-04-08"
    week_number = dt.strptime(entry_date, "%Y-%m-%d").isocalendar().week

    from pathlib import Path
    import shutil
    shutil.copy2(Path("config.json"), Config.CONFIG_FILE_PATH)

    response = main_client.post(
        "/api/quick_time_entry",
        json={
            "date": entry_date,
            "start_time": "07:00",
            "end_time": "15:30",
            "lunch_duration": "0.5",
            "is_free_day": False,
            "project_name": "Projekt Alfa",
        },
    )
    assert response.status_code == 200
    assert response.get_json()["success"] is True

    wb = load_workbook(Config.EXCEL_BASE_PATH / Config.EXCEL_TEMPLATE_NAME)
    try:
        assert wb[f"{Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME} {week_number}"]["I4"].value == "Projekt Alfa"
    finally:
        wb.close()

    settings = json.loads(Config.SETTINGS_FILE_PATH.read_text(encoding="utf-8"))
    assert settings["last_project_name"] == "Projekt Alfa"

    prefill = main_client.get("/zaznam").get_data(as_text=True)
    assert 'value="Projekt Alfa"' in prefill


def test_voice_command_route_processes_record_time_command(main_client):
    response = main_client.post("/voice-command", json={"command": "zapiš práci dnes od 7:00 do 15:00"})

    assert response.status_code == 200
    data = response.get_json()
    assert data["success"] is True
    assert data["entities"]["action"] == "record_time"
    assert "operation_result" in data


def test_punch_endpoint_returns_server_time(main_client):
    response = main_client.post("/api/punch", json={"action": "arrival"})

    assert response.status_code == 200
    data = response.get_json()
    assert data["success"] is True
    assert data["time"]
    assert data["date"]


def test_punch_endpoint_rejects_unknown_action(main_client):
    response = main_client.post("/api/punch", json={"action": "unknown"})

    assert response.status_code == 400
    assert response.get_json()["success"] is False


def test_calendar_route_is_available(main_client):
    response = main_client.get("/calendar?month=4&year=2026")

    assert response.status_code == 200
    assert "Kalendář hodin" in response.get_data(as_text=True)


def test_voice_transcribe_route_returns_dry_run_preview(main_client, monkeypatch):
    import io

    import blueprints.main as main_blueprint

    monkeypatch.setattr(
        main_blueprint,
        "transcribe_audio",
        lambda audio, filename, mimetype: {
            "text": "zapiš práci dnes od 7:00 do 15:00",
            "model": "whisper-large-v3-turbo",
            "language": "cs",
            "provider": "groq_whisper",
        },
    )
    response = main_client.post(
        "/voice-transcribe",
        data={"audio": (io.BytesIO(b"fake-audio"), "hlasovy-prikaz.webm")},
        content_type="multipart/form-data",
    )

    assert response.status_code == 200
    data = response.get_json()
    assert data["success"] is True
    assert data["dry_run"] is True
    assert data["transcript"] == "zapiš práci dnes od 7:00 do 15:00"
    assert data["entities"]["action"] == "record_time"
    assert data["transcription"]["provider"] == "groq_whisper"
    assert "operation_result" not in data


def test_voice_transcribe_without_key_is_503_for_browser_fallback(main_client, monkeypatch):
    import io

    monkeypatch.delenv("GROQ_API_KEY", raising=False)
    response = main_client.post(
        "/voice-transcribe",
        data={"audio": (io.BytesIO(b"fake-audio"), "hlasovy-prikaz.webm")},
        content_type="multipart/form-data",
    )

    assert response.status_code == 503
    assert response.get_json()["code"] == "groq_not_configured"


def test_voice_transcribe_requires_audio(main_client):
    response = main_client.post("/voice-transcribe", data={}, content_type="multipart/form-data")

    assert response.status_code == 400
    assert response.get_json()["code"] == "missing_audio"


# --- Audit HOD-02: záložní řešení při výpadku Groq (signály pro fallback
# na Web Speech API ve frontendu) a hraniční vstupy routy /voice-transcribe.


def _post_audio(client, payload=b"fake-audio", filename="hlasovy-prikaz.webm"):
    import io

    return client.post(
        "/voice-transcribe",
        data={"audio": (io.BytesIO(payload), filename)},
        content_type="multipart/form-data",
    )


def test_voice_transcribe_groq_rate_limit_je_429_s_retry_after(main_client, monkeypatch):
    import blueprints.main as main_blueprint
    from services.groq_whisper_service import GroqWhisperError

    def rate_limited(audio, filename, mimetype):
        raise GroqWhisperError(
            "Groq Whisper je dočasně vyčerpaný (limit free tarifu).",
            status_code=429,
            retry_after=42,
            code="rate_limited",
        )

    monkeypatch.setattr(main_blueprint, "transcribe_audio", rate_limited)
    response = _post_audio(main_client)

    assert response.status_code == 429
    data = response.get_json()
    assert data["success"] is False
    assert data["code"] == "rate_limited"
    assert data["retry_after"] == 42


def test_voice_transcribe_vypadek_groqu_je_502_pro_fallback(main_client, monkeypatch):
    import blueprints.main as main_blueprint
    from services.groq_whisper_service import GroqWhisperError

    def unavailable(audio, filename, mimetype):
        raise GroqWhisperError("Groq Whisper je momentálně nedostupný.", status_code=502)

    monkeypatch.setattr(main_blueprint, "transcribe_audio", unavailable)
    response = _post_audio(main_client)

    assert response.status_code == 502
    assert response.get_json()["code"] == "groq_unavailable"


def test_voice_transcribe_nepodporovany_format_je_400(main_client, monkeypatch):
    import blueprints.main as main_blueprint

    def invalid(audio, filename, mimetype):
        raise ValueError("Nepodporovaný formát nahrávky.")

    monkeypatch.setattr(main_blueprint, "transcribe_audio", invalid)
    response = _post_audio(main_client, filename="prikaz.txt")

    assert response.status_code == 400
    assert response.get_json()["code"] == "invalid_audio"


def test_voice_transcribe_prilis_velka_nahravka_je_413(main_client, monkeypatch):
    import blueprints.main as main_blueprint

    monkeypatch.setattr(main_blueprint, "max_audio_bytes", lambda: 4)
    response = _post_audio(main_client, payload=b"x" * 10)

    assert response.status_code == 413
    assert response.get_json()["code"] == "audio_too_large"


def test_voice_transcribe_nerozpoznany_prikaz_vraci_prepis_a_400(main_client, monkeypatch):
    import blueprints.main as main_blueprint

    monkeypatch.setattr(
        main_blueprint,
        "transcribe_audio",
        lambda audio, filename, mimetype: {
            "text": "něco úplně jiného",
            "model": "whisper-large-v3-turbo",
            "language": "cs",
            "provider": "groq_whisper",
        },
    )
    response = _post_audio(main_client)

    assert response.status_code == 400
    data = response.get_json()
    assert data["success"] is False
    assert data["transcript"] == "něco úplně jiného"
    assert "operation_result" not in data
