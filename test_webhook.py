"""Testy zabezpečení GitHub webhooku (HMAC-SHA256 podpis)."""

import hashlib
import hmac

import pytest

from app import app


@pytest.fixture
def client():
    app.config["TESTING"] = True
    with app.test_client() as test_client:
        yield test_client


def _sign(secret, body):
    return "sha256=" + hmac.new(secret.encode("utf-8"), body, hashlib.sha256).hexdigest()


def test_webhook_bez_secret_vraci_503(client, monkeypatch):
    monkeypatch.delenv("GITHUB_WEBHOOK_SECRET", raising=False)
    response = client.post("/webhook/github", data=b"{}")
    assert response.status_code == 503


def test_webhook_bez_podpisu_vraci_403(client, monkeypatch):
    monkeypatch.setenv("GITHUB_WEBHOOK_SECRET", "tajne-heslo")
    response = client.post("/webhook/github", data=b"{}")
    assert response.status_code == 403


def test_webhook_s_spatnym_podpisem_vraci_403(client, monkeypatch):
    monkeypatch.setenv("GITHUB_WEBHOOK_SECRET", "tajne-heslo")
    headers = {"X-Hub-Signature-256": "sha256=" + "0" * 64, "X-GitHub-Event": "push"}
    response = client.post("/webhook/github", data=b"{}", headers=headers)
    assert response.status_code == 403


def test_webhook_platny_podpis_ne_push_event_ignoruje(client, monkeypatch):
    monkeypatch.setenv("GITHUB_WEBHOOK_SECRET", "tajne-heslo")
    body = b'{"ref": "refs/heads/main"}'
    headers = {
        "X-Hub-Signature-256": _sign("tajne-heslo", body),
        "X-GitHub-Event": "ping",
        "Content-Type": "application/json",
    }
    response = client.post("/webhook/github", data=body, headers=headers)
    assert response.status_code == 200
    assert response.get_json()["status"] == "ignored"


def test_webhook_podpis_pro_jiny_secret_vraci_403(client, monkeypatch):
    monkeypatch.setenv("GITHUB_WEBHOOK_SECRET", "tajne-heslo")
    body = b'{"ref": "refs/heads/main"}'
    headers = {
        "X-Hub-Signature-256": _sign("jiny-secret", body),
        "X-GitHub-Event": "push",
        "Content-Type": "application/json",
    }
    response = client.post("/webhook/github", data=body, headers=headers)
    assert response.status_code == 403


def test_produkcni_varovani_pri_chabejicim_secret_key(caplog, monkeypatch):
    from app import warn_if_unstable_secret_key
    from config import Config

    monkeypatch.setattr(Config, "IS_PYTHONANYWHERE", True)
    monkeypatch.setattr(Config, "SECRET_KEY_IS_PERSISTENT", False)
    warn_if_unstable_secret_key()
    assert any("trvalého SECRET_KEY" in record.message for record in caplog.records)


def test_dev_bez_varovani_pri_nahodnem_secret_key(caplog, monkeypatch):
    from app import warn_if_unstable_secret_key
    from config import Config

    monkeypatch.setattr(Config, "IS_PYTHONANYWHERE", False)
    monkeypatch.setattr(Config, "SECRET_KEY_IS_PERSISTENT", False)
    warn_if_unstable_secret_key()
    assert not any("trvalého SECRET_KEY" in record.message for record in caplog.records)
