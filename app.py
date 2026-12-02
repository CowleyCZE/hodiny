"""Bootstrap Flask aplikace a request lifecycle pro projekt Hodiny."""

import datetime as dt
import hashlib
import hmac
import os
import shutil
import subprocess
import time
from importlib import import_module
from threading import Lock

from api_endpoints import api_bp
from blueprints.auth import auth_bp
from blueprints.configuration import configuration_bp
from blueprints.employees import employees_bp
from blueprints.excel import excel_bp
from blueprints.main import main_bp
from blueprints.reports import reports_bp
from blueprints.settings import settings_bp
from blueprints.turnus import turnus_bp
from config import Config
from employee_management import EmployeeManager
from excel_manager import ExcelManager
from hodiny2025_manager import Hodiny2025Manager
from performance_optimizations import cleanup_old_data, initialize_performance_optimizations
from security import csrf_token, validate_csrf
from services.database import Database
from services.settings_service import load_app_settings, save_app_settings
from services.turnus_service import get_active_turnus
from utils.logger import setup_logger
from zalohy_manager import ZalohyManager

# Načtení Flasku dynamicky umožní analyzátoru pracovat i bez jeho stubů v IDE.
_flask = import_module("flask")
Flask = _flask.Flask
g = _flask.g
jsonify = _flask.jsonify
redirect = _flask.redirect
request = _flask.request
session = _flask.session
url_for = _flask.url_for

logger = setup_logger("app")


def warn_if_unstable_secret_key():
    """V produkci upozorní, pokud SECRET_KEY není trvalý (session po restartu neplatí)."""
    if Config.IS_PYTHONANYWHERE and not Config.SECRET_KEY_IS_PERSISTENT:
        logger.error(
            "Produkce běží bez trvalého SECRET_KEY – session a CSRF tokeny budou "
            "po restartu workerů neplatné. Nastavte proměnnou prostředí SECRET_KEY."
        )


app = Flask(__name__)
app.secret_key = Config.SECRET_KEY
Config.init_app(app)
app.jinja_env.globals["csrf_token"] = csrf_token
app.jinja_env.globals["now"] = dt.datetime.now

warn_if_unstable_secret_key()


_shared_managers = {}
_shared_employee_managers = {}
_shared_managers_lock = Lock()
_last_cleanup_time = 0.0


def _get_shared_employee_manager():
    """Jedna instance EmployeeManager na cestu data/ (ne nové per request)."""
    key = str(Config.DATA_PATH)
    with _shared_managers_lock:
        manager = _shared_employee_managers.get(key)
        if manager is None:
            manager = EmployeeManager(Config.DATA_PATH)
            _shared_employee_managers[key] = manager
    return manager


def _reset_shared_employee_managers():
    """Zahodí sdílené EmployeeManager instancí (po obnově runtime dat z webhooku)."""
    with _shared_managers_lock:
        _shared_employee_managers.clear()


def _get_shared_excel_managers():
    """Jedna instance Excel manažerů na cestu excel/ (ne nové per request)."""
    key = str(Config.EXCEL_BASE_PATH)
    with _shared_managers_lock:
        managers = _shared_managers.get(key)
        if managers is None:
            hodiny2025_manager = Hodiny2025Manager(Config.EXCEL_BASE_PATH)
            excel_manager = ExcelManager(Config.EXCEL_BASE_PATH, hodiny2025_manager=hodiny2025_manager)
            zalohy_manager = ZalohyManager(Config.EXCEL_BASE_PATH, excel_manager=excel_manager)
            managers = (hodiny2025_manager, excel_manager, zalohy_manager)
            _shared_managers[key] = managers
    return managers


def _run_cleanup_old_data_if_due():
    """cleanup_old_data jen jednou za 5 minut, ne při každém requestu."""
    global _last_cleanup_time
    now = time.time()
    if now - _last_cleanup_time >= 300:
        _last_cleanup_time = now
        cleanup_old_data()


@app.before_request
def before_request_handler():
    """Jeden handler pro všechno - autentizace, webhook, middleware."""
    # ===== KROK 1: Webhook musí projít bez autentizace =====
    if request.path.startswith("/webhook/"):
        return None

    # ===== KROK 2: Bezpečnost a CSRF =====
    validate_csrf()
    if Config.ADMIN_USERNAME and Config.ADMIN_PASSWORD and request.endpoint != "health_check":
        if not session.get("authenticated"):
            auth = request.authorization
            if not auth or not (auth.username == Config.ADMIN_USERNAME and auth.password == Config.ADMIN_PASSWORD):
                return ("Přístup odepřen", 401, {"WWW-Authenticate": 'Basic realm="hodiny"'})

    # ===== KROK 3: Setup pro ostatní requesty =====
    g.database = database
    g.current_user = database.get_user(session["user_id"]) if session.get("user_id") else None
    if Config.AUTH_REQUIRED and request.endpoint != "static" and not request.path.startswith("/auth/"):
        if request.path == "/api/v1/health":
            return None
        if database.user_count() == 0:
            return redirect(url_for("auth.setup"))
        if g.current_user is None:
            return (
                redirect(url_for("auth.login", next=request.path))
                if not request.path.startswith("/api/")
                else ({"success": False, "error": "Přihlášení je vyžadováno."}, 401)
            )
    settings = load_app_settings()
    if session.get("settings") != settings:
        session["settings"] = settings
    g.employee_manager = _get_shared_employee_manager()
    g.employee_manager.set_preferred_employee(settings.get("preferred_employee_name", ""))
    g.hodiny2025_manager, g.excel_manager, g.zalohy_manager = _get_shared_excel_managers()
    active_turnus = get_active_turnus()
    if active_turnus:
        desired_project_name = active_turnus.get("name", "")
        desired_start = active_turnus.get("start_date", "")
        desired_end = active_turnus.get("end_date", "") or ""
    else:
        project_info = settings.get("project_info", {})
        desired_project_name = project_info.get("name", "")
        desired_start = project_info.get("start_date", "")
        desired_end = project_info.get("end_date", "")
    if g.excel_manager.current_project_name != (desired_project_name or None):
        g.excel_manager.update_project_info(desired_project_name, desired_start, desired_end)

    _run_cleanup_old_data_if_due()


app.register_blueprint(api_bp)
app.register_blueprint(auth_bp)
app.register_blueprint(configuration_bp)
app.register_blueprint(employees_bp)
app.register_blueprint(excel_bp)
app.register_blueprint(main_bp)
app.register_blueprint(reports_bp)
app.register_blueprint(settings_bp)
app.register_blueprint(turnus_bp)

initialize_performance_optimizations()
database = Database(Config.DATABASE_PATH)


@app.after_request
def security_headers(response):
    """Základní hlavičky proti běžným webovým útokům."""
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    response.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
    response.headers.setdefault("Permissions-Policy", "camera=(), microphone=(), geolocation=()")
    return response


def initialize_archived_state():
    """Run one archive check at process startup, not once per HTTP request."""
    settings = load_app_settings()
    manager = ExcelManager(Config.EXCEL_BASE_PATH, hodiny2025_manager=Hodiny2025Manager(Config.EXCEL_BASE_PATH))
    current_week = dt.datetime.now().isocalendar().week
    if manager.archive_if_needed(current_week, settings):
        save_app_settings(settings)
    manager.close_cached_workbooks()


initialize_archived_state()


@app.teardown_request
def teardown_request(_exception=None):
    """Uzavře případné otevřené workbooky po dokončení requestu."""
    if hasattr(g, "excel_manager") and g.excel_manager:
        g.excel_manager.close_cached_workbooks()


# ============================================================================
# GitHub Webhook Endpoint
# ============================================================================

_RUNTIME_TRACKED_PATHS = ("data", "excel")
_RUNTIME_DATA_SUFFIXES = (".json", ".xlsx")
_RUNTIME_BACKUP_DIRNAME = ".runtime_backup"


def _tracked_runtime_files(repo_path):
    """Runtime soubory (data/*.json, excel/*.xlsx) sledované v aktuálním HEAD."""
    result = subprocess.run(
        ["git", "-C", repo_path, "ls-files", "--", *_RUNTIME_TRACKED_PATHS],
        capture_output=True,
        text=True,
        timeout=30,
        check=True,
    )
    return [f for f in result.stdout.split() if f.endswith(_RUNTIME_DATA_SUFFIXES)]


def _backup_runtime_data(repo_path, files):
    """Zálohuje runtime soubory do .runtime_backup; vrátí seznam zazálohovaných cest."""
    backup_dir = os.path.join(repo_path, _RUNTIME_BACKUP_DIRNAME)
    saved = []
    for rel in files:
        src = os.path.join(repo_path, rel)
        if not os.path.isfile(src):
            continue
        dst = os.path.join(backup_dir, rel)
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        shutil.copy2(src, dst)
        saved.append(rel)
    return saved


def _restore_runtime_data(repo_path, saved):
    """Obnoví zazálohovaná runtime data nad pracovní adresář (po git reset)."""
    backup_dir = os.path.join(repo_path, _RUNTIME_BACKUP_DIRNAME)
    for rel in saved:
        src = os.path.join(backup_dir, rel)
        dst = os.path.join(repo_path, rel)
        if os.path.isfile(src):
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(src, dst)


@app.route("/webhook/github", methods=["POST"])
def github_webhook():
    """
    GitHub webhook pro automatický deployment

    Tento endpoint se spouští automaticky, když se pushne do main branche.
    Provede git fetch a reset na nejnovější verzi kódu z GitHub.
    Vyžaduje platný HMAC-SHA256 podpis (X-Hub-Signature-256) vypočtený
    z GITHUB_WEBHOOK_SECRET nastaveného v proměnných prostředí.
    """
    secret = os.environ.get("GITHUB_WEBHOOK_SECRET")
    if not secret:
        logger.error("Webhook rejected - GITHUB_WEBHOOK_SECRET is not set")
        message = "Webhook není nakonfigurován (chybí GITHUB_WEBHOOK_SECRET)."
        return jsonify({"status": "error", "message": message}), 503

    signature_header = request.headers.get("X-Hub-Signature-256", "")
    body = request.get_data()
    expected_signature = "sha256=" + hmac.new(secret.encode("utf-8"), body, hashlib.sha256).hexdigest()
    if not signature_header or not hmac.compare_digest(signature_header, expected_signature):
        logger.warning("Webhook rejected - invalid or missing X-Hub-Signature-256")
        return jsonify({"status": "error", "message": "Neplatný podpis webhooku."}), 403

    event = request.headers.get("X-GitHub-Event")

    logger.info(f"GitHub webhook received: event={event}")

    # Pokud to není push event, ignoruj
    if event != "push":
        logger.info("Webhook ignored - not a push event")
        return jsonify({"status": "ignored", "message": "Not a push event"}), 200

    try:
        repo_path = str(Config.DEPLOY_REPO_PATH)

        logger.info(f"Starting deployment from {repo_path}")

        # 0. Záloha runtime dat (seznamy zaměstnanců, nastavení, hodiny) –
        #    git reset --hard by je jinak přepsal verzí z repozitáře.
        tracked_runtime = _tracked_runtime_files(repo_path)
        saved_runtime = _backup_runtime_data(repo_path, tracked_runtime)
        logger.info(f"Runtime data backed up: {saved_runtime}")

        # 1. Fetch z GitHub
        logger.info("Running: git fetch origin main")
        fetch_result = subprocess.run(
            ["git", "-C", repo_path, "fetch", "origin", "main"],
            capture_output=True,
            text=True,
            timeout=30,
            check=True
        )
        logger.info(f"Fetch result: {fetch_result.stdout}")

        # 2. Reset na nejnovější verzi z GitHub
        logger.info("Running: git reset --hard origin/main")
        reset_result = subprocess.run(
            ["git", "-C", repo_path, "reset", "--hard", "origin/main"],
            capture_output=True,
            text=True,
            timeout=30,
            check=True
        )
        logger.info(f"Reset result: {reset_result.stdout}")

        # 3. Obnova runtime dat nad verzi z repozitáře
        _restore_runtime_data(repo_path, saved_runtime)
        _reset_shared_employee_managers()
        logger.info("Runtime data restored after reset")

        # 4. Reload WSGI aplikace (pro PythonAnywhere)
        logger.info("Reloading WSGI application")
        subprocess.run(
            ["touch", Config.WSGI_TOUCH_PATH],
            timeout=10
        )

        response = {
            "status": "success",
            "message": "Deployment completed successfully",
            "fetch_output": fetch_result.stdout,
            "reset_output": reset_result.stdout
        }
        logger.info(f"Deployment successful: {response}")
        return jsonify(response), 200

    except subprocess.CalledProcessError as e:
        error_msg = f"Git command failed: {e.stderr or e.stdout}"
        logger.error(error_msg)
        return jsonify({"status": "error", "message": error_msg}), 500

    except subprocess.TimeoutExpired as e:
        error_msg = f"Deployment timeout: {str(e)}"
        logger.error(error_msg)
        return jsonify({"status": "error", "message": error_msg}), 504

    except Exception as e:
        error_msg = f"Deployment error: {str(e)}"
        logger.error(error_msg, exc_info=True)
        return jsonify({"status": "error", "message": error_msg}), 500


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)
