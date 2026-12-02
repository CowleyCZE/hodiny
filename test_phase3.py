import sqlite3

import pytest

import app as app_module
from config import Config
from services.database import Database


@pytest.fixture
def secured_client(tmp_path, monkeypatch):
    database = Database(tmp_path / "hodiny.sqlite3")
    monkeypatch.setattr(app_module, "database", database)
    monkeypatch.setattr(Config, "AUTH_REQUIRED", True)
    app_module.app.config.update(TESTING=True, WTF_CSRF_ENABLED=False)
    with app_module.app.test_client() as client:
        yield client, database


def test_database_hashes_password_and_supports_roles(tmp_path):
    database = Database(tmp_path / "db.sqlite3")
    database.create_user("Admin", "tajneheslo", "admin")
    assert database.authenticate("admin", "tajneheslo")["role"] == "admin"
    assert database.authenticate("admin", "spatne") is None
    with database.connection() as connection:
        password_hash = connection.execute("SELECT password_hash FROM users").fetchone()[0]
    assert "tajneheslo" not in password_hash


def test_first_setup_login_and_protected_sync_api(secured_client):
    client, database = secured_client
    response = client.get("/api/v1/sync/status")
    assert response.status_code == 302
    assert client.get("/auth/setup").status_code == 200
    response = client.post("/auth/setup", data={"username": "admin", "password": "tajneheslo"})
    assert response.status_code == 302
    assert database.user_count() == 1
    client.post("/auth/login", data={"username": "admin", "password": "tajneheslo"})
    response = client.get("/api/v1/sync/status")
    assert response.status_code == 200
    assert response.get_json()["success"] is True


def test_health_is_public_and_sets_security_headers(secured_client):
    client, _ = secured_client
    response = client.get("/api/v1/health")
    assert response.status_code == 200
    assert response.headers["X-Content-Type-Options"] == "nosniff"
    assert response.headers["Permissions-Policy"]


def test_record_time_entry_persists_work_description(tmp_path):
    database = Database(tmp_path / "db.sqlite3")
    database.record_time_entry("2026-04-15", "07:00", "15:00", 1.0, False, ["Jan"], work_description="Smen na stavbe")
    database.record_time_entry("2026-04-16", "07:00", "15:00", 0.0, False, ["Eva"], work_description="   ")

    entries = database.list_time_entries("2026-04-01", "2026-04-30")
    assert [entry["entry_date"] for entry in entries] == ["2026-04-16", "2026-04-15"]
    assert entries[0]["work_description"] == ""
    assert entries[1]["work_description"] == "Smen na stavbe"
    assert database.list_time_entries("2026-04-01", "2026-04-30", employee="Jan")[0]["employee_names"] == "Jan"


def test_migration_adds_work_description_to_existing_database(tmp_path):
    db_path = tmp_path / "stara.sqlite3"
    connection = sqlite3.connect(db_path)
    connection.execute(
        "CREATE TABLE time_entries ("
        "id INTEGER PRIMARY KEY AUTOINCREMENT, entry_date TEXT NOT NULL, start_time TEXT, end_time TEXT, "
        "lunch_duration REAL NOT NULL DEFAULT 0, is_free_day INTEGER NOT NULL DEFAULT 0, "
        "employee_names TEXT NOT NULL, source TEXT NOT NULL DEFAULT 'excel', synced_at TEXT NOT NULL)"
    )
    connection.execute(
        "INSERT INTO time_entries(entry_date,start_time,end_time,lunch_duration,is_free_day,employee_names,"
        "source,synced_at) VALUES('2026-04-15','07:00','15:00',1,0,'Jan','excel','2026-04-15T12:00:00')"
    )
    connection.commit()
    connection.close()

    database = Database(db_path)
    old_entries = database.list_time_entries("2026-04-01", "2026-04-30")
    assert old_entries[0]["work_description"] == ""

    database.record_time_entry("2026-04-16", "08:00", "16:00", 0, False, ["Eva"], work_description="Popis prace")
    entries = database.list_time_entries("2026-04-01", "2026-04-30")
    assert entries[0]["work_description"] == "Popis prace"
    assert entries[1]["work_description"] == ""
