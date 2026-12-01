"""Testy open redirect ochrany v /auth/login (opravy-todo bod 9)."""

import pytest

from app import app
from services.database import Database


@pytest.fixture
def auth_client(tmp_path, monkeypatch):
    database = Database(tmp_path / "auth_test.sqlite3")
    database.create_user("admin", "heslo123", "admin")
    monkeypatch.setattr("app.database", database)
    app.config["TESTING"] = True
    with app.test_client() as client:
        yield client


def test_login_s_externim_next_presmeruje_do_aplikace(auth_client):
    response = auth_client.post(
        "/auth/login?next=https%3A%2F%2Fevil.example%2Fphish",
        data={"username": "admin", "password": "heslo123"},
        follow_redirects=False,
    )

    assert response.status_code == 302
    location = response.headers.get("Location", "")
    assert location.startswith("/")
    assert "evil.example" not in location


def test_login_s_lokalnim_next_zachova_cestu(auth_client):
    response = auth_client.post(
        "/auth/login?next=%2Fzaznam",
        data={"username": "admin", "password": "heslo123"},
        follow_redirects=False,
    )

    assert response.status_code == 302
    assert response.headers.get("Location", "").endswith("/zaznam")
