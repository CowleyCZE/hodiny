"""Hlavní dashboard, ruční záznam a rychlé zadání pracovní doby."""

import datetime as dt
import smtplib

from config import Config
from flask import Blueprint, flash, g, jsonify, redirect, render_template, request, session, url_for

from performance_optimizations import invalidate_excel_status_cache, timing_decorator
from services.entry_edit_service import delete_entry, update_entry
from services.main_service import (
    build_dashboard_context,
    build_dashboard_summary,
    get_existing_entry,
    get_next_workday,
    save_time_entry,
    send_active_excel_email,
)
from services.phase2_services import write_audit
from services.settings_service import save_app_settings
from services.groq_whisper_service import GroqWhisperError, GroqWhisperNotConfigured, max_audio_bytes, transcribe_audio
from services.voice_service import process_voice_command
from services.sync_service import sync_status
from services.turnus_file_service import NO_TURNUS_MESSAGE, resolve_edit_filename
from utils.logger import setup_logger

logger = setup_logger("main_routes")

main_bp = Blueprint("main", __name__)


def _remember_last_project_name(project_name):
    """Uloží poslední použitý název projektu (předvyplnění formuláře příště)."""
    if not project_name:
        return
    settings = session.get("settings", {}).copy()
    if settings.get("last_project_name") == project_name:
        return
    settings["last_project_name"] = project_name
    if save_app_settings(settings):
        session["settings"] = settings


@main_bp.route("/")
@timing_decorator
def index():
    """Úvodní stránka s rychlými informacemi a rychlým zadáním času."""
    selected_employees = g.employee_manager.get_vybrani_zamestnanci()
    context = build_dashboard_context(g.excel_manager, session.get("settings", {}), selected_employees)
    context["sync_status"] = sync_status(g.database)
    return render_template("index.html", **context)


@main_bp.route("/send_email", methods=["POST"])
def send_email():
    """Odešle aktivní Excel jako přílohu na konfigurovaný e-mail."""
    try:
        send_active_excel_email(g.excel_manager)
        flash("Email byl úspěšně odeslán.", "success")
    except (ValueError, smtplib.SMTPException, FileNotFoundError) as exc:
        logger.error("Chyba při odesílání emailu: %s", exc, exc_info=True)
        flash("Chyba při odesílání emailu.", "error")
    return redirect(url_for("main.index"))


def _store_undo_info(date, work_description="", project_name=""):
    """Uloží parametry posledního zápisu do session pro akci „Zpět“."""
    entry_id = None
    try:
        entries = g.database.list_time_entries(date, date)
        entry_id = entries[0]["id"] if entries else None
    except (OSError, RuntimeError, AttributeError) as error:
        logger.warning("Nelze uložit undo informaci pro %s: %s", date, error)
    session["last_entry"] = {
        "entry_id": entry_id,
        "date": date,
        "work_description": work_description,
        "project_name": project_name,
    }


@main_bp.route("/zaznam", methods=["GET", "POST"])
def record_time():
    """Formulář pro zápis, úpravu nebo volný den pracovní doby."""
    selected_employees = g.employee_manager.get_vybrani_zamestnanci()
    if not selected_employees:
        flash("Nejsou vybráni žádní zaměstnanci.", "warning")
        return redirect(url_for("employees.manage_employees"))

    current_date = request.args.get("next_date", dt.datetime.now().strftime("%Y-%m-%d"))
    settings = session.get("settings", {})
    start_time = settings.get("start_time", "07:00")
    end_time = settings.get("end_time", "18:00")
    lunch_duration = str(settings.get("lunch_duration", 1.0))
    is_free_day = False
    work_description = ""

    editing_entry = None
    edit_id = request.values.get("edit_id", "").strip()
    if edit_id:
        try:
            editing_entry = g.database.get_time_entry(int(edit_id))
        except (TypeError, ValueError):
            editing_entry = None
        if not editing_entry:
            flash("Záznam k úpravě nebyl nalezen.", "error")
            return redirect(url_for("reports.zaznamy_view"))
        current_date = editing_entry["entry_date"]
        start_time = editing_entry.get("start_time") or start_time
        end_time = editing_entry.get("end_time") or end_time
        lunch_duration = str(editing_entry.get("lunch_duration", lunch_duration))
        is_free_day = bool(editing_entry.get("is_free_day"))
        work_description = editing_entry.get("work_description") or ""

    if request.method == "POST":
        if not resolve_edit_filename():
            flash(NO_TURNUS_MESSAGE, "error")
            return redirect(url_for("turnus.turnusy_view"))

        current_date = request.form.get("date", current_date)
        start_time = request.form.get("start_time", start_time)
        end_time = request.form.get("end_time", end_time)
        lunch_duration = request.form.get("lunch_duration", lunch_duration)
        is_free_day = request.form.get("is_free_day") == "on"
        work_description = request.form.get("work_description", "").strip()
        project_name = request.form.get("project_name", "").strip()
        repeat_week = request.form.get("repeat_week") == "on"
        confirm_overwrite = request.form.get("confirm_overwrite") == "on"
        edit_id = request.form.get("edit_id", "").strip()

        existing_entry = None if edit_id else get_existing_entry(g.database, current_date)
        if existing_entry and not confirm_overwrite:
            existing_label = (
                f"{existing_entry.get('start_time') or '00:00'}–{existing_entry.get('end_time') or '00:00'}"
            )
            flash(
                f"Tento den už má záznam ({existing_label}). Potvrďte prosím přepis.",
                "warning",
            )
            return render_template(
                "record_time.html",
                selected_employees=selected_employees,
                current_date=current_date,
                start_time=start_time,
                end_time=end_time,
                lunch_duration=lunch_duration,
                is_free_day=is_free_day,
                project_name=project_name or session.get("settings", {}).get("last_project_name", ""),
                work_description=work_description,
                turnus_locked=False,
                editing_entry=None,
                overwrite_required=True,
                repeat_week=False,
            )

        try:
            entry_date = dt.datetime.strptime(current_date, "%Y-%m-%d").date()
            if edit_id:
                update_entry(
                    g.excel_manager,
                    g.database,
                    int(edit_id),
                    save_time_entry,
                    current_date,
                    start_time,
                    end_time,
                    lunch_duration,
                    is_free_day,
                    work_description=work_description,
                    project_name=project_name,
                )
                flash("Záznam byl úspěšně upraven.", "success")
                return redirect(url_for("reports.zaznamy_view"))

            message = save_time_entry(
                g.excel_manager,
                g.hodiny2025_manager,
                current_date,
                start_time,
                end_time,
                lunch_duration,
                selected_employees,
                is_free_day,
                work_description,
                project_name=project_name,
                repeat_week=repeat_week,
            )
            if existing_entry:
                write_audit(
                    Config.AUDIT_LOG_PATH,
                    "TIME_ENTRY_OVERWRITTEN",
                    {"date": current_date, "previous_entry_id": existing_entry["id"]},
                )
            _remember_last_project_name(project_name)
            _store_undo_info(current_date, work_description, project_name)
            flash(message, "success")
            return redirect(url_for("main.record_time", next_date=get_next_workday(entry_date).strftime("%Y-%m-%d")))
        except (ValueError, IOError, FileNotFoundError) as exc:
            flash(str(exc), "error")

    return render_template(
        "record_time.html",
        selected_employees=selected_employees,
        current_date=current_date,
        start_time=start_time,
        end_time=end_time,
        lunch_duration=lunch_duration,
        is_free_day=is_free_day,
        work_description=work_description,
        project_name=session.get("settings", {}).get("last_project_name", ""),
        turnus_locked=resolve_edit_filename() is None,
        editing_entry=editing_entry,
        overwrite_required=False,
        repeat_week=False,
    )


@main_bp.route("/api/quick_time_entry", methods=["POST"])
def quick_time_entry():
    """API endpoint pro rychlé zadání pracovní doby z hlavní stránky."""
    try:
        data = request.get_json() or {}
        date = data.get("date")
        start_time = data.get("start_time")
        end_time = data.get("end_time")
        lunch_duration = data.get("lunch_duration", "1.0")
        is_free_day = data.get("is_free_day", False)
        project_name = str(data.get("project_name", "") or "").strip()
        repeat_week = bool(data.get("repeat_week", False))
        confirm_overwrite = bool(data.get("confirm_overwrite", False))

        if not date:
            return jsonify({"success": False, "error": "Chybí datum"}), 400

        selected_employees = g.employee_manager.get_vybrani_zamestnanci()
        if not selected_employees:
            return jsonify({"success": False, "error": "Nejsou vybráni žádní zaměstnanci"}), 400

        existing_entry = None if confirm_overwrite else get_existing_entry(g.database, date)
        if existing_entry:
            return (
                jsonify(
                    {
                        "success": False,
                        "requires_confirmation": True,
                        "error": (
                            f"Tento den už má záznam "
                            f"({existing_entry.get('start_time') or '00:00'}–"
                            f"{existing_entry.get('end_time') or '00:00'}). Přepsat?"
                        ),
                        "existing_entry": {
                            "id": existing_entry["id"],
                            "start_time": existing_entry.get("start_time"),
                            "end_time": existing_entry.get("end_time"),
                        },
                    }
                ),
                409,
            )

        try:
            dt.datetime.strptime(date, "%Y-%m-%d")
            message = save_time_entry(
                g.excel_manager,
                g.hodiny2025_manager,
                date,
                start_time,
                end_time,
                lunch_duration,
                selected_employees,
                is_free_day,
                project_name=project_name,
                repeat_week=repeat_week,
            )
            if project_name:
                _remember_last_project_name(project_name)
            _store_undo_info(date)
            return jsonify({"success": True, "message": message})
        except ValueError as exc:
            return jsonify({"success": False, "error": f"Neplatné datum nebo čas: {exc}"}), 400

    except Exception as exc:
        logger.error("Chyba při rychlém zadání času: %s", exc, exc_info=True)
        return jsonify({"success": False, "error": str(exc)}), 500


@main_bp.route("/api/entry_exists", methods=["GET"])
def entry_exists():
    """Ověří, zda daný den už má záznam (pro potvrzení přepisu v UI)."""
    date = request.args.get("date", "").strip()
    try:
        dt.datetime.strptime(date, "%Y-%m-%d")
    except ValueError:
        return jsonify({"success": False, "error": "Neplatné datum."}), 400
    existing = get_existing_entry(g.database, date)
    if not existing:
        return jsonify({"success": True, "exists": False})
    return jsonify(
        {
            "success": True,
            "exists": True,
            "entry": {
                "id": existing["id"],
                "start_time": existing.get("start_time"),
                "end_time": existing.get("end_time"),
                "is_free_day": bool(existing.get("is_free_day")),
            },
        }
    )


@main_bp.route("/api/dashboard_summary", methods=["GET"])
def dashboard_summary():
    """Lehký souhrn hodin a kontrol pro aktualizaci dashboardu bez reloadu."""
    selected_employees = g.employee_manager.get_vybrani_zamestnanci()
    summary = build_dashboard_summary(g.excel_manager, session.get("settings", {}), selected_employees)
    return jsonify({"success": True, **summary})


@main_bp.route("/api/undo_last", methods=["POST"])
def undo_last():
    """Vrátí (smaže) poslední zápis uložený v session."""
    info = session.pop("last_entry", None)
    if not info:
        return jsonify({"success": False, "error": "Není co vracet."}), 404
    try:
        if info.get("entry_id"):
            delete_entry(g.excel_manager, g.database, info["entry_id"], action="TIME_ENTRY_UNDO")
        else:
            cleared = g.excel_manager.smazat_pracovni_dobu(info["date"], g.employee_manager.get_vybrani_zamestnanci())
            invalidate_excel_status_cache()
            write_audit(
                Config.AUDIT_LOG_PATH,
                "TIME_ENTRY_UNDO",
                {"date": info["date"], "excel_cleared": cleared},
            )
    except (ValueError, IOError, FileNotFoundError) as exc:
        return jsonify({"success": False, "error": str(exc)}), 400
    return jsonify({"success": True, "message": f"Záznam pro {info['date']} byl vrácen zpět."})


@main_bp.route("/api/recent_presets", methods=["GET"])
def recent_presets():
    """Nejnovější unikátní páry času z historie pro dynamické předvolby."""
    try:
        presets = g.database.recent_time_presets(limit=3)
    except (OSError, RuntimeError, AttributeError):
        presets = []
    return jsonify({"success": True, "presets": presets})


@main_bp.route("/api/punch", methods=["POST"])
def punch():
    """Vrátí aktuální čas pro rychlé tlačítko příchodu/odchodu/přestávky."""
    data = request.get_json(silent=True) or {}
    action = data.get("action")
    if action not in {"arrival", "departure", "break_start", "break_end"}:
        return jsonify({"success": False, "error": "Neplatná rychlá akce."}), 400
    now = dt.datetime.now().replace(second=0, microsecond=0)
    return jsonify(
        {
            "success": True,
            "action": action,
            "time": now.strftime("%H:%M"),
            "date": now.strftime("%Y-%m-%d"),
            "message": {
                "arrival": "Příchod zaznamenán do formuláře.",
                "departure": "Odchod zaznamenán do formuláře.",
                "break_start": "Začátek přestávky zaznamenán.",
                "break_end": "Konec přestávky zaznamenán.",
            }[action],
        }
    )


@main_bp.route("/voice-command", methods=["POST"])
def voice_command():
    """Zpracuje textový hlasový příkaz z homepage voice handleru."""
    try:
        data = request.get_json() or {}
        command_text = (data.get("command") or "").strip()
        if not command_text:
            return jsonify({"success": False, "error": "Chybí text příkazu"}), 400

        payload, status_code = process_voice_command(
            command_text,
            g.employee_manager,
            g.excel_manager,
            g.hodiny2025_manager,
            save_time_entry,
            dry_run=bool(data.get("dry_run", False)),
        )
        return jsonify(payload), status_code
    except ValueError as exc:
        return jsonify({"success": False, "error": str(exc)}), 400
    except Exception as exc:
        logger.error("Chyba při zpracování hlasového příkazu: %s", exc, exc_info=True)
        return jsonify({"success": False, "error": "Interní chyba při zpracování hlasového příkazu"}), 500


@main_bp.route("/voice-transcribe", methods=["POST"])
def voice_transcribe():
    """Přepíše nahrané audio přes Groq Whisper a vrátí náhled příkazu (dry-run).

    Nahrávka se nikam neukládá; odešle se jen Groqu k přepisu. Zápis do
    evidence proběhne až po potvrzení náhledu přes /api/quick_time_entry,
    stejně jako u textového hlasového příkazu.
    """
    audio = request.files.get("audio")
    if audio is None or not audio.filename:
        return jsonify({"success": False, "error": "Chybí nahrávka (pole audio).", "code": "missing_audio"}), 400

    limit = max_audio_bytes()
    audio_bytes = audio.read(limit + 1)
    if len(audio_bytes) > limit:
        return (
            jsonify(
                {
                    "success": False,
                    "error": f"Nahrávka je příliš velká (max. {limit // (1024 * 1024)} MB).",
                    "code": "audio_too_large",
                }
            ),
            413,
        )

    try:
        transcription = transcribe_audio(audio_bytes, audio.filename, audio.mimetype)
    except GroqWhisperNotConfigured:
        return (
            jsonify(
                {
                    "success": False,
                    "error": "Groq Whisper není nastavený (chybí GROQ_API_KEY).",
                    "code": "groq_not_configured",
                }
            ),
            503,
        )
    except GroqWhisperError as exc:
        payload = {"success": False, "error": str(exc), "code": exc.code}
        if exc.retry_after is not None:
            payload["retry_after"] = exc.retry_after
        return jsonify(payload), exc.status_code
    except ValueError as exc:
        return jsonify({"success": False, "error": str(exc), "code": "invalid_audio"}), 400
    except Exception as exc:  # pragma: no cover - pojistka proti pádu routy
        logger.error("Chyba při přepisu hlasového příkazu: %s", exc, exc_info=True)
        return jsonify({"success": False, "error": "Interní chyba při přepisu nahrávky", "code": "internal"}), 500

    transcript = transcription["text"]
    try:
        payload, status_code = process_voice_command(
            transcript,
            g.employee_manager,
            g.excel_manager,
            g.hodiny2025_manager,
            save_time_entry,
            dry_run=True,
        )
    except ValueError as exc:
        payload, status_code = {"success": False, "error": str(exc)}, 400
    payload["transcript"] = transcript
    payload["original_text"] = transcript
    payload["transcription"] = {
        "provider": transcription["provider"],
        "model": transcription["model"],
        "language": transcription["language"],
    }
    return jsonify(payload), status_code
