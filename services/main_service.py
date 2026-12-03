"""Služby pro hlavní dashboard, záznam pracovní doby a odesílání e-mailu."""

import datetime as dt
import logging
import smtplib
import time
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

from config import Config
from performance_optimizations import invalidate_excel_status_cache, optimize_excel_operations, perf_monitor
from services.phase2_services import create_backup, find_data_issues, prune_backups, write_audit
from services.sync_service import sync_excel_state
from services.turnus_file_service import NO_TURNUS_MESSAGE, resolve_edit_filename
from services.turnus_service import get_active_turnus, validate_date_for_entry

logger = logging.getLogger(__name__)


def cleanup_temp_files(base_path):
    """Odstraní dočasné upload soubory starší než jednu hodinu."""
    current_time = time.time()
    for temp_file in base_path.glob("temp_*.xlsx"):
        try:
            if current_time - temp_file.stat().st_mtime > 3600:
                temp_file.unlink()
        except OSError:
            pass


def _week_hours_across_months(excel_manager, employees, reference_date, month_data):
    """Sečte hodiny ISO týdne i když týden překlápí dva měsíce."""
    week_start = reference_date - dt.timedelta(days=reference_date.weekday())
    week_end = week_start + dt.timedelta(days=6)

    calendar_cache = {(reference_date.year, reference_date.month): month_data}
    for year, month in {(week_start.year, week_start.month), (week_end.year, week_end.month)}:
        if (year, month) not in calendar_cache:
            try:
                calendar_cache[(year, month)] = excel_manager.generate_calendar_data(month, year, employees)
            except Exception:
                logger.exception("Nelze načíst kalendářní data pro %s-%s.", year, month)
                calendar_cache[(year, month)] = {}

    total = 0.0
    day = week_start
    while day <= week_end:
        day_data = calendar_cache.get((day.year, day.month), {}).get(day.isoformat(), {})
        total += day_data.get("hours", 0.0) or 0.0
        day += dt.timedelta(days=1)
    return round(total, 2)


def get_existing_entry(database, date):
    """Vrátí první záznam daného dne z SQLite mirroru, jinak None."""
    if not database or not date:
        return None
    try:
        entries = database.list_time_entries(date, date)
    except (OSError, RuntimeError, AttributeError) as error:
        logger.warning("Nelze ověřit existující záznamy pro %s: %s", date, error)
        return None
    return entries[0] if entries else None


def build_dashboard_summary(excel_manager, settings, employees=None):
    """Sestaví lehký souhrn dashboardu pro aktualizaci bez reloadu stránky."""
    del settings
    current_datetime = dt.datetime.now()
    period_summary = {"today_hours": 0.0, "week_hours": 0.0, "month_hours": 0.0, "today_free": False}
    data_issues = []
    current_week_data = None

    try:
        if optimize_excel_operations():
            current_week_data = excel_manager.get_current_week_data()
            month_data = excel_manager.generate_calendar_data(current_datetime.month, current_datetime.year, employees)
            month_report = excel_manager.generate_monthly_report(
                current_datetime.month, current_datetime.year, employees
            )
            today = month_data.get(current_datetime.date().isoformat(), {})
            period_summary["today_hours"] = today.get("hours", 0.0)
            period_summary["today_free"] = today.get("free_days", 0) > 0 and today.get("hours", 0.0) == 0
            period_summary["month_hours"] = round(sum(item["total_hours"] for item in month_report.values()), 2)
            period_summary["week_hours"] = _week_hours_across_months(
                excel_manager, employees, current_datetime.date(), month_data
            )
            month_start = current_datetime.date().replace(day=1)
            active_turnus_for_issues = get_active_turnus()
            turnus_start_for_issues = (
                dt.date.fromisoformat(active_turnus_for_issues["start_date"])
                if active_turnus_for_issues
                else None
            )
            data_issues = find_data_issues(
                month_data, employees or [], month_start, current_datetime.date(),
                turnus_start=turnus_start_for_issues
            )
    except Exception:
        logger.exception("Chyba při sestavování souhrnu dashboardu – Excel data nebudou zobrazena.")
        return {
            "excel_exists": False,
            "week_number": current_datetime.isocalendar().week,
            "current_date": current_datetime.strftime("%Y-%m-%d"),
            "period_summary": period_summary,
            "data_issues": [],
            "current_week_data": None,
        }

    return {
        "excel_exists": True,
        "week_number": current_datetime.isocalendar().week,
        "current_date": current_datetime.strftime("%Y-%m-%d"),
        "period_summary": period_summary,
        "data_issues": data_issues,
        "current_week_data": current_week_data,
    }


def build_dashboard_context(excel_manager, settings, employees=None):
    """Sestaví data pro úvodní dashboard."""
    cleanup_temp_files(Config.EXCEL_BASE_PATH)

    request_start_time = time.time()
    current_datetime = dt.datetime.now()
    excel_exists = False
    current_week_data = None
    period_summary = {"today_hours": 0.0, "week_hours": 0.0, "month_hours": 0.0, "today_free": False}
    data_issues = []

    try:
        excel_exists = optimize_excel_operations()
        if excel_exists:
            current_week_data = excel_manager.get_current_week_data()
            month_data = excel_manager.generate_calendar_data(current_datetime.month, current_datetime.year, employees)
            month_report = excel_manager.generate_monthly_report(
                current_datetime.month, current_datetime.year, employees
            )
            today = month_data.get(current_datetime.date().isoformat(), {})
            period_summary["today_hours"] = today.get("hours", 0.0)
            period_summary["today_free"] = today.get("free_days", 0) > 0 and today.get("hours", 0.0) == 0
            period_summary["month_hours"] = round(sum(item["total_hours"] for item in month_report.values()), 2)
            period_summary["week_hours"] = _week_hours_across_months(
                excel_manager, employees, current_datetime.date(), month_data
            )
            month_start = current_datetime.date().replace(day=1)
            active_turnus_for_issues = get_active_turnus()
            turnus_start_for_issues = (
                dt.date.fromisoformat(active_turnus_for_issues["start_date"])
                if active_turnus_for_issues
                else None
            )
            data_issues = find_data_issues(
                month_data, employees or [], month_start, current_datetime.date(),
                turnus_start=turnus_start_for_issues
            )
    except Exception:
        logger.exception("Chyba při sestavování dashboardu – Excel data nebudou zobrazena.")
        excel_exists = False

    active_turnus = get_active_turnus()
    default_project_name = settings.get("project_info", {}).get("name", "Nepojmenovaný projekt")
    turnus_project_name = active_turnus["name"] if active_turnus else default_project_name

    context = {
        "active_filename": excel_manager.get_active_filename(),
        "has_editable_turnus": resolve_edit_filename() is not None,
        "week_number": current_datetime.isocalendar().week,
        "current_date": current_datetime.strftime("%Y-%m-%d"),
        "current_date_formatted": current_datetime.strftime("%d.%m.%Y"),
        "excel_exists": excel_exists,
        "project_name": turnus_project_name,
        "active_turnus": active_turnus,
        "current_week_data": current_week_data,
        "start_time": settings.get("start_time", "07:00"),
        "end_time": settings.get("end_time", "18:00"),
        "lunch_duration": settings.get("lunch_duration", 1.0),
        "period_summary": period_summary,
        "selected_employees": employees or [],
        "data_issues": data_issues,
    }

    perf_monitor.record_request("index", time.time() - request_start_time)
    return context


def send_active_excel_email(excel_manager):
    """Odešle aktivní Excel soubor na konfigurovaný příjemce."""
    recipient = Config.RECIPIENT_EMAIL or ""
    sender = Config.SMTP_USERNAME or ""

    if not all([recipient, sender, Config.SMTP_PASSWORD, Config.SMTP_SERVER, Config.SMTP_PORT]):
        raise ValueError("SMTP údaje nejsou kompletní.")

    message = MIMEMultipart()
    message["Subject"] = f'Výkaz práce - {dt.datetime.now().strftime("%Y-%m-%d")}'
    message["From"] = sender
    message["To"] = recipient
    message.attach(MIMEText("V příloze zasílám výkaz práce.", "plain", "utf-8"))

    with open(excel_manager.get_active_file_path(), "rb") as excel_file:
        attachment = MIMEApplication(
            excel_file.read(),
            _subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        attachment.add_header("Content-Disposition", "attachment", filename=excel_manager.active_filename)
        message.attach(attachment)

    with smtplib.SMTP_SSL(Config.SMTP_SERVER, Config.SMTP_PORT, timeout=Config.SMTP_TIMEOUT) as smtp:
        smtp.login(sender, Config.SMTP_PASSWORD if Config.SMTP_PASSWORD is not None else "")
        smtp.send_message(message)


def _remaining_week_workdays(date_str):
    """Vrátí pracovní dny (Po–Pá) ISO týdne daného data, které jsou po něm."""
    base = dt.date.fromisoformat(date_str)
    monday = base - dt.timedelta(days=base.weekday())
    return [
        (monday + dt.timedelta(days=offset)).isoformat()
        for offset in range(5)
        if monday + dt.timedelta(days=offset) > base
    ]


def _save_entry_for_date(excel_manager, date, start_time, end_time, lunch_duration, employees,
                         is_free_day, work_description, project_name, validate_turnus,
                         with_backup=True):
    """Zapíše jeden den docházky (volný den nebo pracovní dobu) a vrátí hlášku."""
    if validate_turnus:
        is_valid, validation_error, _ = validate_date_for_entry(date)
        if not is_valid:
            logger.warning("Zápis docházky zamítnut pro datum %s: %s", date, validation_error)
            raise ValueError(validation_error)

    if with_backup:
        active_path = excel_manager.get_active_file_path()
        if isinstance(active_path, (str, Path)):
            try:
                create_backup(active_path, Config.BACKUP_PATH, "before_entry")
                prune_backups(Config.BACKUP_PATH, keep=50)
            except (FileNotFoundError, OSError) as error:
                # Záloha nesmí zabránit běžnému zápisu, pokud soubor ještě neexistuje.
                logger.warning("Automatickou zálohu se nepodařilo vytvořit: %s", error)

    if is_free_day:
        success = excel_manager.ulozit_pracovni_dobu(
            date, "00:00", "00:00", "0", employees, work_description=work_description
        )
        if not success:
            raise IOError("Nepodařilo se uložit volný den do Excel souboru.")
        invalidate_excel_status_cache()
        write_audit(Config.AUDIT_LOG_PATH, "FREE_DAY_CREATED", {"date": date, "employees": employees})
        _mirror_entry(date, "00:00", "00:00", 0, True, employees, excel_manager, work_description)
        return f"Volný den pro {date} byl zaznamenán pro {len(employees)} zaměstnanců"

    if not start_time or not end_time:
        raise ValueError("Chybí čas začátku nebo konce")

    try:
        start = dt.datetime.strptime(start_time, "%H:%M")
        end = dt.datetime.strptime(end_time, "%H:%M")
        lunch = float(str(lunch_duration).replace(",", "."))
    except (TypeError, ValueError) as error:
        raise ValueError("Čas musí být ve formátu HH:MM a přestávka číslo.") from error
    if end <= start:
        raise ValueError("Čas odchodu musí být později než čas příchodu.")
    if not 0 <= lunch <= 4:
        raise ValueError("Přestávka musí být v rozmezí 0 až 4 hodin.")
    if (end - start).total_seconds() / 3600 - lunch > 24:
        raise ValueError("Pracovní doba je neobvykle dlouhá.")

    success = excel_manager.ulozit_pracovni_dobu(
        date, start_time, end_time, lunch_duration, employees, work_description=work_description,
        project_name=project_name,
    )
    if not success:
        raise IOError("Nepodařilo se uložit pracovní dobu do Excel souboru.")
    invalidate_excel_status_cache()
    write_audit(
        Config.AUDIT_LOG_PATH,
        "TIME_ENTRY_CREATED",
        {
            "date": date,
            "start": start_time,
            "end": end_time,
            "lunch": lunch_duration,
            "employees": employees,
            "work_description": work_description,
        },
    )
    _mirror_entry(date, start_time, end_time, lunch_duration, False, employees, excel_manager, work_description)
    return f"Pracovní doba pro {date} byla zaznamenána pro {len(employees)} zaměstnanců"


def save_time_entry(
    excel_manager,
    hodiny2025_manager,
    date,
    start_time,
    end_time,
    lunch_duration,
    employees,
    is_free_day,
    work_description="",
    project_name="",
    validate_turnus=True,
    repeat_week=False,
):
    """Zapíše pracovní dobu nebo volný den do všech relevantních workbooků.

    S `repeat_week=True` se stejná doba zapíše i pro zbývající pracovní dny
    (Po–Pá) ISO týdne zadaného data – každé datum se zvlášť validuje proti
    turnusu; první neplatný den zápis ukončí (částečný úspěch se zachová).
    """
    del hodiny2025_manager

    if not resolve_edit_filename():
        # Bez aktivního ani vybraného turnusu jsou zápisy zamčené –
        # uživatel musí založit turnus nebo vybrat uzavřený turnus k úpravě.
        raise ValueError(NO_TURNUS_MESSAGE)

    dates = [date]
    if repeat_week:
        dates += _remaining_week_workdays(date)

    written_dates = []
    for index, entry_date in enumerate(dates):
        try:
            _save_entry_for_date(
                excel_manager, entry_date, start_time, end_time, lunch_duration, employees,
                is_free_day, work_description, project_name, validate_turnus,
                with_backup=(index == 0),
            )
        except ValueError as error:
            if index == 0:
                raise
            logger.warning("Hromadný zápis pro %s přeskočen: %s", entry_date, error)
            break
        written_dates.append(entry_date)

    if len(written_dates) == 1:
        if is_free_day:
            return f"Volný den pro {written_dates[0]} byl zaznamenán pro {len(employees)} zaměstnanců"
        return f"Pracovní doba pro {written_dates[0]} byla zaznamenána pro {len(employees)} zaměstnanců"
    return (
        f"Zaznamenáno {len(written_dates)} dnů ({written_dates[0]}–{written_dates[-1]}) "
        f"pro {len(employees)} zaměstnanců"
    )


def _mirror_entry(date, start_time, end_time, lunch_duration, is_free_day, employees, excel_manager,
                  work_description=""):
    """Best-effort zrcadlení do SQLite; Excel zůstává zpětně kompatibilním výkazem."""
    try:
        from flask import g, has_request_context

        if has_request_context() and hasattr(g, "database"):
            g.database.record_time_entry(
                date, start_time, end_time, lunch_duration, is_free_day, employees,
                source="excel", work_description=work_description
            )
            sync_excel_state(g.database, excel_manager, employees)
    except (OSError, RuntimeError, AttributeError, TypeError) as error:
        logger.warning("SQLite zrcadlení se nepodařilo dokončit: %s", error)


def get_next_workday(current_date):
    """Vrátí nejbližší další pracovní den."""
    next_day = current_date + dt.timedelta(days=1)
    while next_day.weekday() >= 5:
        next_day += dt.timedelta(days=1)
    return next_day
