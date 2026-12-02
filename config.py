# config.py
import logging
import os
import secrets
import shutil
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook


_ENV_SECRET_KEY = os.environ.get("SECRET_KEY")


class Config:
    IS_PYTHONANYWHERE = "PYTHONANYWHERE_SITE" in os.environ
    SECRET_KEY = _ENV_SECRET_KEY or secrets.token_hex(32)
    # True, pokud klíč trvale pochází z prostředí (jinak je náhodný per process).
    SECRET_KEY_IS_PERSISTENT = _ENV_SECRET_KEY is not None

    BASE_DIR = Path(
        os.path.expanduser("~/hodiny") if IS_PYTHONANYWHERE else os.environ.get("HODINY_BASE_DIR", ".")
    ).resolve()
    DATA_PATH = Path(os.environ.get("HODINY_DATA_PATH", BASE_DIR / "data"))
    EXCEL_BASE_PATH = Path(os.environ.get("HODINY_EXCEL_PATH", BASE_DIR / "excel"))
    EXCEL_TEMPLATE_NAME = "Hodiny_Cap.xlsx"
    EXCEL_AUTHORITATIVE_TEMPLATE_NAME = "Hodiny_Cap:vzor.xlsx"
    SETTINGS_FILE_PATH = DATA_PATH / "settings.json"
    TURNUSY_FILE_PATH = DATA_PATH / "turnusy.json"
    CONFIG_FILE_PATH = BASE_DIR / "config.json"
    BACKUP_PATH = Path(os.environ.get("HODINY_BACKUP_PATH", BASE_DIR / "backups"))
    AUDIT_LOG_PATH = Path(os.environ.get("HODINY_AUDIT_LOG_PATH", BASE_DIR / "logs" / "audit.jsonl"))
    DATABASE_PATH = Path(os.environ.get("HODINY_DATABASE_PATH", DATA_PATH / "hodiny.sqlite3"))
    AUTH_REQUIRED = os.environ.get("HODINY_AUTH_REQUIRED", "0").lower() in {"1", "true", "yes"}
    DEPLOY_REPO_PATH = Path(os.environ.get("HODINY_DEPLOY_REPO_PATH", BASE_DIR))
    WSGI_TOUCH_PATH = os.environ.get("HODINY_WSGI_TOUCH_PATH", "/var/www/Cowley_pythonanywhere_com_wsgi.py")

    SMTP_SERVER = os.environ.get("SMTP_SERVER", "smtp.gmail.com")
    SMTP_PORT = int(os.environ.get("SMTP_PORT", 465))
    SMTP_USERNAME = os.environ.get("SMTP_USERNAME")
    SMTP_PASSWORD = os.environ.get("SMTP_PASSWORD")
    RECIPIENT_EMAIL = os.environ.get("RECIPIENT_EMAIL")

    DEFAULT_APP_NAME = "Evidence pracovní doby"
    SMTP_TIMEOUT = 60
    MAX_ROWS_TO_DISPLAY_EXCEL_VIEWER = 500
    MAX_CONTENT_LENGTH = 25 * 1024 * 1024
    ADMIN_USERNAME = os.environ.get("HODINY_ADMIN_USERNAME")
    ADMIN_PASSWORD = os.environ.get("HODINY_ADMIN_PASSWORD")
    EXCEL_EMPLOYEE_START_ROW = 8
    EXCEL_WEEK_SHEET_TEMPLATE_NAME = "Týden"
    EXCEL_ADVANCES_SHEET_NAME = "Zálohy"
    DEFAULT_ADVANCE_OPTION_1 = "Option 1"
    DEFAULT_ADVANCE_OPTION_2 = "Option 2"
    DEFAULT_ADVANCE_OPTION_3 = "Option 3"
    DEFAULT_ADVANCE_OPTION_4 = "Option 4"
    EMPLOYEE_NAME_VALIDATION_REGEX = r"^[\w\s\-.ěščřžýáíéúůďťňĚŠČŘŽÝÁÍÉÚŮĎŤŇ]+$"
    EMPLOYEE_NAME_MAX_LENGTH = 100

    @dataclass
    class TimeConfig:
        start_time: str = "07:00"
        end_time: str = "18:00"
        lunch_duration: float = 1.0

    DEFAULT_TIME_CONFIG = TimeConfig()

    @dataclass
    class ProjectConfig:
        name: str = ""
        start_date: str = ""
        end_date: str = ""
        firma: str = ""
        mesto: str = ""

    DEFAULT_PROJECT_CONFIG = ProjectConfig()

    @classmethod
    def get_default_settings(cls):
        return {
            "start_time": cls.DEFAULT_TIME_CONFIG.start_time,
            "end_time": cls.DEFAULT_TIME_CONFIG.end_time,
            "lunch_duration": cls.DEFAULT_TIME_CONFIG.lunch_duration,
            "preferred_employee_name": "",
            "project_info": {
                "name": cls.DEFAULT_PROJECT_CONFIG.name,
                "start_date": cls.DEFAULT_PROJECT_CONFIG.start_date,
                "end_date": cls.DEFAULT_PROJECT_CONFIG.end_date,
                "firma": cls.DEFAULT_PROJECT_CONFIG.firma,
                "mesto": cls.DEFAULT_PROJECT_CONFIG.mesto,
            },
            "last_archived_week": 0,
        }

    @classmethod
    def init_app(cls, app):
        cls.DATA_PATH.mkdir(parents=True, exist_ok=True)
        cls.EXCEL_BASE_PATH.mkdir(parents=True, exist_ok=True)
        cls.BACKUP_PATH.mkdir(parents=True, exist_ok=True)
        cls.DATABASE_PATH.parent.mkdir(parents=True, exist_ok=True)

        template_path = cls.EXCEL_BASE_PATH / cls.EXCEL_TEMPLATE_NAME
        if not template_path.exists():
            try:
                authoritative_template_path = cls.EXCEL_BASE_PATH / cls.EXCEL_AUTHORITATIVE_TEMPLATE_NAME
                if authoritative_template_path.exists():
                    shutil.copy(authoritative_template_path, template_path)
                else:
                    wb = Workbook()
                    wb.create_sheet(cls.EXCEL_WEEK_SHEET_TEMPLATE_NAME)
                    zalohy_sheet = wb.create_sheet(cls.EXCEL_ADVANCES_SHEET_NAME)
                    zalohy_sheet["B80"] = cls.DEFAULT_ADVANCE_OPTION_1
                    zalohy_sheet["D80"] = cls.DEFAULT_ADVANCE_OPTION_2
                    zalohy_sheet["F80"] = cls.DEFAULT_ADVANCE_OPTION_3
                    zalohy_sheet["H80"] = cls.DEFAULT_ADVANCE_OPTION_4
                    if "Sheet" in wb.sheetnames:
                        wb.remove(wb["Sheet"])
                    wb.save(template_path)
            except Exception as e:
                logging.error("Nepodařilo se vytvořit šablonu %s: %s", template_path, e, exc_info=True)

        log_dir = cls.BASE_DIR / "logs"
        log_dir.mkdir(exist_ok=True)

        app.config.update(
            SECRET_KEY=cls.SECRET_KEY,
            UPLOAD_FOLDER=str(cls.EXCEL_BASE_PATH),
            SESSION_COOKIE_SECURE=not app.debug,
            SESSION_COOKIE_HTTPONLY=True,
            SESSION_COOKIE_SAMESITE="Lax",
            PERMANENT_SESSION_LIFETIME=3600,
            PROPAGATE_EXCEPTIONS=cls.IS_PYTHONANYWHERE,
            PREFERRED_URL_SCHEME="https" if cls.IS_PYTHONANYWHERE else "http",
            MAX_CONTENT_LENGTH=cls.MAX_CONTENT_LENGTH,
        )
        return app
