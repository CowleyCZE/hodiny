"""Testy zálohy a obnovy runtime dat při webhook deployi."""

import subprocess

import pytest

from app import (
    _RUNTIME_BACKUP_DIRNAME,
    _backup_runtime_data,
    _restore_runtime_data,
    _tracked_runtime_files,
)


def _git(repo_path, *args):
    subprocess.run(["git", "-C", str(repo_path), *args], check=True, capture_output=True)


@pytest.fixture
def repo(tmp_path):
    _git(tmp_path, "init", "-q")
    _git(tmp_path, "config", "user.email", "test@example.com")
    _git(tmp_path, "config", "user.name", "Test")
    return tmp_path


def _commit_file(repo_path, rel_path, content):
    path = repo_path / rel_path
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")
    _git(repo_path, "add", rel_path)
    _git(repo_path, "commit", "-q", "-m", f"add {rel_path}")


def test_tracked_runtime_files_vraci_json_a_xlsx(repo):
    _commit_file(repo, "data/employee_config.json", "{}")
    _commit_file(repo, "excel/Hodiny_Cap.xlsx", "workbook")
    _commit_file(repo, "app.py", "print('x')")
    _commit_file(repo, "data/README.md", "doc")

    tracked = _tracked_runtime_files(str(repo))

    assert sorted(tracked) == ["data/employee_config.json", "excel/Hodiny_Cap.xlsx"]


def test_backup_a_restore_zachova_obsah_po_smazani(repo):
    _commit_file(repo, "data/employee_config.json", '{"zamestnanci": ["Jan Test"]}')

    files = _tracked_runtime_files(str(repo))
    saved = _backup_runtime_data(str(repo), files)
    assert saved == ["data/employee_config.json"]

    (repo / "data/employee_config.json").unlink()
    _restore_runtime_data(str(repo), saved)

    assert (repo / "data/employee_config.json").read_text(encoding="utf-8") == '{"zamestnanci": ["Jan Test"]}'


def test_backup_preskoci_neexistujici_soubor(repo):
    _commit_file(repo, "data/settings.json", "{}")
    files = _tracked_runtime_files(str(repo)) + ["data/neexistuje.json"]

    saved = _backup_runtime_data(str(repo), files)

    assert saved == ["data/settings.json"]


def test_restore_bez_zalohy_nepadne(repo):
    _restore_runtime_data(str(repo), ["data/employee_config.json"])
    assert not (repo / "data/employee_config.json").exists()


def test_backup_dir_neni_sledovany_git_ignorem(repo):
    (repo / ".gitignore").write_text(f"{_RUNTIME_BACKUP_DIRNAME}/\n", encoding="utf-8")
    _commit_file(repo, "data/settings.json", "{}")
    _backup_runtime_data(str(repo), _tracked_runtime_files(str(repo)))

    status = subprocess.run(
        ["git", "-C", str(repo), "status", "--porcelain"],
        capture_output=True,
        text=True,
        check=True,
    ).stdout

    assert _RUNTIME_BACKUP_DIRNAME not in status
