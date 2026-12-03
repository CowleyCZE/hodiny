"""Testy MCP vrstvy: API token guard pro zapisové endpointy a helperů MCP serveru."""

import datetime as dt
import io
import json
import urllib.error

import pytest
from openpyxl import Workbook

from app import app
from config import Config

mcp_server = pytest.importorskip("mcp_server", reason="mcp SDK není nainstalováno")


@pytest.fixture
def api_client(tmp_path, monkeypatch):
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

    settings_path.write_text(json.dumps(Config.get_default_settings()), encoding="utf-8")
    (data_path / "employee_config.json").write_text(
        json.dumps({"zamestnanci": ["Test Zamestnanec"], "vybrani_zamestnanci": ["Test Zamestnanec"]}),
        encoding="utf-8",
    )

    template_path = excel_path / Config.EXCEL_TEMPLATE_NAME
    workbook = Workbook()
    weekly_sheet = workbook.active
    weekly_sheet.title = Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME
    weekly_sheet["A1"] = "Ukazka"
    advances_sheet = workbook.create_sheet(Config.EXCEL_ADVANCES_SHEET_NAME)
    advances_sheet["B80"] = Config.DEFAULT_ADVANCE_OPTION_1
    advances_sheet["D80"] = Config.DEFAULT_ADVANCE_OPTION_2
    workbook.save(template_path)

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


@pytest.fixture
def token(monkeypatch):
    monkeypatch.setenv("HODINY_API_TOKEN", "tajny-token-123")
    return "tajny-token-123"


def test_post_endpoints_open_without_token_by_default(api_client, monkeypatch):
    monkeypatch.delenv("HODINY_API_TOKEN", raising=False)
    response = api_client.post("/api/v1/employees/selected", json={"employees": ["Test Zamestnanec"]})
    assert response.status_code == 200


def test_time_entry_requires_token_when_configured(api_client, token):
    response = api_client.post(
        "/api/v1/time-entry",
        json={"date": "2026-04-08", "start_time": "07:00", "end_time": "15:00"},
    )
    assert response.status_code == 401
    assert response.get_json()["error"]["code"] == "UNAUTHORIZED"


def test_time_entry_accepts_valid_token(api_client, token):
    response = api_client.post(
        "/api/v1/time-entry",
        json={"date": "2026-04-08", "start_time": "07:00", "end_time": "15:00"},
        headers={"X-API-Token": token},
    )
    assert response.status_code == 200


def test_selected_employees_requires_token_when_configured(api_client, token):
    response = api_client.post("/api/v1/employees/selected", json={"employees": ["Test Zamestnanec"]})
    assert response.status_code == 401


def test_selected_employees_accepts_valid_token(api_client, token):
    response = api_client.post(
        "/api/v1/employees/selected",
        json={"employees": ["Test Zamestnanec"]},
        headers={"X-API-Token": token},
    )
    assert response.status_code == 200


def test_turnus_start_requires_token_when_configured(api_client, token):
    response = api_client.post("/api/v1/turnus/start", json={"name": "Novy", "start_date": "2026-04-06"})
    assert response.status_code == 401


def test_turnus_start_accepts_valid_token(api_client, token):
    today = dt.date.today()
    future_monday = today + dt.timedelta(days=(7 - today.weekday()) % 7 or 7)
    closed = api_client.post("/api/v1/turnus/close", json={}, headers={"X-API-Token": token})
    assert closed.status_code == 200
    response = api_client.post(
        "/api/v1/turnus/start",
        json={"name": "Novy", "start_date": future_monday.isoformat()},
        headers={"X-API-Token": token},
    )
    assert response.status_code == 200


def test_turnus_close_requires_token_when_configured(api_client, token):
    response = api_client.post("/api/v1/turnus/close", json={})
    assert response.status_code == 401


def test_settings_post_requires_token_when_configured(api_client, token):
    response = api_client.post("/api/v1/settings", json={"start_time": "07:00"})
    assert response.status_code == 401


def test_settings_post_accepts_valid_token(api_client, token):
    response = api_client.post(
        "/api/v1/settings",
        json={"start_time": "07:00"},
        headers={"X-API-Token": token},
    )
    assert response.status_code == 200


def test_get_endpoints_stay_open_with_token_configured(api_client, token):
    assert api_client.get("/api/v1/health").status_code == 200
    assert api_client.get("/api/v1/employees").status_code == 200
    assert api_client.get("/api/v1/turnus").status_code == 200


def test_wrong_token_is_rejected(api_client, token):
    response = api_client.post(
        "/api/v1/employees/selected",
        json={"employees": ["Test Zamestnanec"]},
        headers={"X-API-Token": "spatny-token"},
    )
    assert response.status_code == 401


def test_mcp_build_url_formats_params():
    assert mcp_server._build_url("/health") == "http://localhost:5000/api/v1/health"
    url = mcp_server._build_url("/time-entries", {"week": 0, "employee": "Jan"})
    assert url == "http://localhost:5000/api/v1/time-entries?employee=Jan"
    url = mcp_server._build_url("/statistics/monthly", {"month": 4, "year": 2026})
    assert url == "http://localhost:5000/api/v1/statistics/monthly?month=4&year=2026"


def test_mcp_api_call_reports_connection_error(monkeypatch):
    monkeypatch.setattr(mcp_server, "BASE_URL", "http://localhost:59999")
    result = json.loads(mcp_server._api_call("GET", "/health"))
    assert result["success"] is False
    assert "Nelze se p\u0159ipojit" in result["error"]


def test_mcp_api_call_returns_error_body_on_http_error(monkeypatch):
    def fake_urlopen(request, timeout=None):
        raise urllib.error.HTTPError(
            request.full_url, 401, "Unauthorized", {}, io.BytesIO(b'{"success": false}')
        )

    monkeypatch.setattr(mcp_server.urllib.request, "urlopen", fake_urlopen)
    result = json.loads(mcp_server._api_call("POST", "/time-entry", payload={"date": "2026-04-08"}))
    assert result["success"] is False
    assert result["http_status"] == 401


def test_mcp_api_call_sends_token_header(monkeypatch):
    captured = {}

    def fake_urlopen(request, timeout=None):
        captured["headers"] = dict(request.header_items())
        captured["method"] = request.get_method()
        captured["body"] = request.data
        return io.BytesIO(b'{"success": true}')

    monkeypatch.setattr(mcp_server, "API_TOKEN", "mcp-token")
    monkeypatch.setattr(mcp_server.urllib.request, "urlopen", fake_urlopen)
    result = json.loads(mcp_server._api_call("POST", "/time-entry", payload={"date": "2026-04-08"}))
    assert result == {"success": True}
    assert captured["method"] == "POST"
    headers = {k.lower(): v for k, v in captured["headers"].items()}
    assert headers.get("x-api-token") == "mcp-token"
    assert headers.get("content-type") == "application/json"
    assert json.loads(captured["body"]) == {"date": "2026-04-08"}
