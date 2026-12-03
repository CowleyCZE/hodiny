"""Routy pro zálohy, reporty, statistiky a exporty."""

import calendar
import datetime as dt
import io

from flask import Blueprint, flash, g, redirect, render_template, request, send_file, url_for

from config import Config
from services.entry_edit_service import delete_entry
from services.export_service import build_csv, build_pdf, summarize_entries
from services.turnus_file_service import NO_TURNUS_MESSAGE, resolve_edit_filename
from services.turnus_service import get_active_turnus, validate_date_for_entry
from services.zalohy_history_service import get_record_by_id, label_for_record, load_records, save_record
from utils.logger import setup_logger
from services.phase2_services import (
    build_statistics,
    create_backup,
    delete_all_backups,
    delete_backup,
    find_data_issues,
    list_backups,
    prune_backups,
    read_audit,
    restore_backup,
    write_audit,
)

reports_bp = Blueprint("reports", __name__)

logger = setup_logger("reports_routes")


def _month_date_range(year, month):
    """Vrátí první a poslední den daného měsíce jako ISO texty."""
    start = dt.date(year, month, 1)
    end = (start + dt.timedelta(days=32)).replace(day=1) - dt.timedelta(days=1)
    return start.isoformat(), end.isoformat()


def _month_work_descriptions(year, month):
    """Seskupí popisy práce z SQLite podle data pro tooltip v kalendáři."""
    if not (hasattr(g, "database") and g.database):
        return {}
    start, end = _month_date_range(year, month)
    descriptions = {}
    try:
        for entry in g.database.list_time_entries(start, end):
            description = (entry.get("work_description") or "").strip()
            if description:
                descriptions.setdefault(entry["entry_date"], []).append(description)
    except Exception:
        return {}
    return {date_key: " | ".join(items) for date_key, items in descriptions.items()}


CZECH_MONTHS = (
    "",
    "leden",
    "únor",
    "březen",
    "duben",
    "květen",
    "červen",
    "červenec",
    "srpen",
    "září",
    "říjen",
    "listopad",
    "prosinec",
)


def _parse_amount(raw):
    """Parses amount from form; throws ValueError with an understandable message."""
    try:
        return float(str(raw).replace(",", "."))
    except (TypeError, ValueError) as error:
        raise ValueError("Částka musí být číslo (např. 150,50).") from error


@reports_bp.route("/zalohy", methods=["GET", "POST"])
def zalohy():
    """Správa záloh, výdajů a výběrů z bankomatu (příjmů)."""
    if request.method == "POST":
        if request.form.get("form_type", "zaloha") == "zaloha" and not resolve_edit_filename():
            flash(NO_TURNUS_MESSAGE, "error")
            return redirect(url_for("turnus.turnusy_view"))

        try:
            form = request.form
            form_type = form.get("form_type", "zaloha")
            record_id = form.get("record_id", "").strip() or None

            target_date = (
                form.get("expense_date")
                if form_type == "vydaj"
                else form.get("prijem_date")
                if form_type == "prijem"
                else form.get("date")
            )
            if target_date:
                is_valid, error_msg, _ = validate_date_for_entry(target_date)
                if not is_valid:
                    raise ValueError(error_msg)

            if form_type == "vydaj":
                old_record = get_record_by_id(Config.AUDIT_LOG_PATH, "vydaj", record_id) if record_id else None
                category = form.get("expense_category", "").strip()
                amount = _parse_amount(form.get("expense_amount"))
                currency = form.get("expense_currency", "EUR")
                payment_method = form.get("expense_payment_method", "Hotově")
                description = form.get("expense_description", "")
                date_str = form.get("expense_date", "")

                hodiny_mgr = g.hodiny2025_manager
                hodiny_mgr.zapis_vydaje(
                    category=category,
                    amount=amount,
                    currency=currency,
                    payment_method=payment_method,
                    date_str=date_str,
                    description=description,
                    old_record=old_record,
                )
                record_vydaj = {
                    "category": category, "amount": amount, "currency": currency,
                    "payment_method": payment_method, "description": description, "date": date_str,
                }
                save_record(Config.AUDIT_LOG_PATH, "vydaj", record_vydaj, record_id=record_id)
                msg = "Výdaj byl úspěšně upraven." if record_id else "Výdaj byl úspěšně uložen."
                flash(msg, "success")

            elif form_type == "prijem":
                old_record = get_record_by_id(Config.AUDIT_LOG_PATH, "prijem", record_id) if record_id else None
                amount = _parse_amount(form.get("prijem_amount"))
                currency = form.get("prijem_currency", "EUR")
                date_str = form.get("prijem_date", "")
                source = form.get("prijem_source", "Bankomat")  # Bankomat / V kanceláři / Od kolegy
                colleague = form.get("prijem_colleague", "") if source == "Od kolegy" else ""
                description = f"Příjem – {source}" + (f" ({colleague})" if colleague else "")

                hodiny_mgr = g.hodiny2025_manager
                hodiny_mgr.zapis_vydaje(
                    category="Bankomat" if source == "Bankomat" else "Příjem",
                    amount=amount,
                    currency=currency,
                    payment_method="Hotově",
                    date_str=date_str,
                    description=description,
                    old_record=old_record,
                )
                record_prijem = {
                    "amount": amount, "currency": currency, "date": date_str,
                    "source": source, "colleague": colleague, "description": description,
                }
                save_record(Config.AUDIT_LOG_PATH, "prijem", record_prijem, record_id=record_id)
                if record_id:
                    msg = f"Příjem ({source}) byl úspěšně upraven."
                else:
                    msg = f"Příjem ({source}) byl úspěšně uložen."
                flash(msg, "success")

            else:  # zaloha
                old_record = get_record_by_id(Config.AUDIT_LOG_PATH, "zaloha", record_id) if record_id else None
                amount = _parse_amount(form.get("amount"))
                employee_name = form.get("employee_name", "").strip()
                currency = form.get("currency", "EUR")
                option = form.get("option", "")
                date_str = form.get("date", "")
                g.zalohy_manager.add_or_update_employee_advance(
                    employee_name, amount, currency, option, date_str, old_record=old_record
                )
                record_zaloha = {
                    "employee_name": employee_name, "amount": amount,
                    "currency": currency, "option": option, "date": date_str,
                }
                save_record(Config.AUDIT_LOG_PATH, "zaloha", record_zaloha, record_id=record_id)
                msg = "Záloha byla úspěšně upravena." if record_id else "Záloha byla úspěšně uložena."
                flash(msg, "success")
        except (ValueError, IOError, KeyError) as exc:
            flash(str(exc), "error")

    # Načti historii pro všechny tři sekce (pro dropdown "vybrat uložený záznam")
    def _history(section):
        records = load_records(Config.AUDIT_LOG_PATH, section)
        return [{"label": label_for_record(section, r), "data": r} for r in records]

    advance_history = load_records(Config.AUDIT_LOG_PATH, "zaloha")
    filter_query = request.args.get("filter_employee", "").strip()
    if filter_query.lower():
        needle = filter_query.lower()
        advance_history = [
            record for record in advance_history if needle in str(record.get("employee_name", "")).lower()
        ]

    return render_template(
        "zalohy.html",
        employees=g.employee_manager.get_employee_names(),
        options=g.zalohy_manager.get_option_names(),
        turnus_locked=resolve_edit_filename() is None,
        current_date=dt.datetime.now().strftime("%Y-%m-%d"),
        zaloha_history=_history("zaloha"),
        vydaj_history=_history("vydaj"),
        prijem_history=_history("prijem"),
        advance_history=advance_history,
        filter_employee=filter_query,
    )


@reports_bp.route("/monthly_report", methods=["GET", "POST"])
def monthly_report_route():
    """Generuje měsíční agregace z týdenních listů podle zvolených zaměstnanců."""
    report_data = None
    selected_employees_post = []
    if request.method == "POST":
        try:
            month = int(request.form["month"])
            year = int(request.form["year"])
            selected_employees_post = request.form.getlist("employees")
            report_data = g.excel_manager.generate_monthly_report(month, year, selected_employees_post or None)
            if not report_data:
                flash("Nebyly nalezeny žádné záznamy.", "info")
        except (ValueError, KeyError, FileNotFoundError) as exc:
            flash(str(exc), "error")

    employee_names = [employee["name"] for employee in g.employee_manager.get_all_employees()]
    return render_template(
        "monthly_report.html",
        employee_names=employee_names,
        report_data=report_data,
        selected_employees_post=selected_employees_post,
        current_month=dt.datetime.now().month,
        current_year=dt.datetime.now().year,
    )


def _report_filters():
    today = dt.date.today()
    try:
        month = int(request.args.get("month", request.form.get("month", today.month)))
        year = int(request.args.get("year", request.form.get("year", today.year)))
    except (TypeError, ValueError) as error:
        raise ValueError("Neplatný měsíc nebo rok.") from error
    employees = request.args.getlist("employee") or request.form.getlist("employees") or None
    return month, year, employees


def _export_range_data():
    """Rozparsuje volitelný rozsah date_from/date_to a vrátí (data, denní záznamy, popisek období)."""
    date_from = request.args.get("date_from", "").strip()
    date_to = request.args.get("date_to", "").strip()
    if not date_from and not date_to:
        return None, None, ""
    if not (date_from and date_to):
        raise ValueError("Zadejte obě data rozsahu (od i do) nebo žádné.")
    try:
        start = dt.date.fromisoformat(date_from)
        end = dt.date.fromisoformat(date_to)
    except ValueError as error:
        raise ValueError("Neplatný formát data rozsahu (očekáváno RRRR-MM-DD).") from error
    if end < start:
        raise ValueError("Datum konce musí být po datu začátku.")
    if not (hasattr(g, "database") and g.database):
        raise ValueError("Databáze záznamů není dostupná.")
    entries = g.database.list_time_entries(start.isoformat(), end.isoformat())
    label = f"{start:%d.%m.%Y} – {end:%d.%m.%Y}"
    return summarize_entries(entries), entries, label


@reports_bp.route("/reports/export/csv")
def export_csv():
    """Stáhne měsíční report jako UTF-8 CSV."""
    try:
        month, year, employees = _report_filters()
        range_data, daily_entries, period_label = _export_range_data()
        if range_data is None:
            range_data = g.excel_manager.generate_monthly_report(month, year, employees)
        payload = build_csv(
            range_data, month, year, g.excel_manager.current_project_name or "",
            daily_entries=daily_entries, period_label=period_label,
        )
        write_audit(
            Config.AUDIT_LOG_PATH, "REPORT_EXPORTED_CSV",
            {"month": month, "year": year, "range": period_label or None},
        )
        return send_file(io.BytesIO(payload), mimetype="text/csv; charset=utf-8", as_attachment=True,
                         download_name=f"report_{year}_{month:02d}.csv")
    except (ValueError, FileNotFoundError) as error:
        flash(str(error), "error")
        return redirect(url_for("reports.monthly_report_route"))


@reports_bp.route("/reports/export/pdf")
def export_pdf():
    """Stáhne měsíční report jako PDF."""
    try:
        month, year, employees = _report_filters()
        range_data, daily_entries, period_label = _export_range_data()
        if range_data is None:
            range_data = g.excel_manager.generate_monthly_report(month, year, employees)
        payload = build_pdf(
            range_data, month, year, g.excel_manager.current_project_name or "",
            daily_entries=daily_entries, period_label=period_label,
        )
        write_audit(
            Config.AUDIT_LOG_PATH, "REPORT_EXPORTED_PDF",
            {"month": month, "year": year, "range": period_label or None},
        )
        return send_file(io.BytesIO(payload), mimetype="application/pdf", as_attachment=True,
                         download_name=f"report_{year}_{month:02d}.pdf")
    except (ValueError, FileNotFoundError) as error:
        flash(str(error), "error")
        return redirect(url_for("reports.monthly_report_route"))


@reports_bp.route("/statistics")
def statistics():
    """Zobrazí detailní statistiky vybraného měsíce."""
    try:
        month, year, employees = _report_filters()
        dt.date(year, month, 1)
    except (TypeError, ValueError):
        flash("Neplatný měsíc nebo rok.", "error")
        return redirect(url_for("reports.statistics"))
    report = g.excel_manager.generate_monthly_report(month, year, employees)
    daily = g.excel_manager.generate_calendar_data(month, year, employees)
    return render_template(
        "statistics.html", statistics=build_statistics(daily, report, month, year), month=month, year=year
    )


@reports_bp.route("/issues")
def issues():
    """Zobrazí kontrolu chybějících a podezřelých záznamů."""
    today = dt.date.today()
    employees = g.employee_manager.get_vybrani_zamestnanci()
    daily = g.excel_manager.generate_calendar_data(today.month, today.year, employees)
    active_turnus = get_active_turnus()
    turnus_start = dt.date.fromisoformat(active_turnus["start_date"]) if active_turnus else None
    return render_template(
        "issues.html",
        issues=find_data_issues(daily, employees, today.replace(day=1), today, turnus_start=turnus_start),
        month=today.month,
        year=today.year,
    )


@reports_bp.route("/calendar")
def calendar_view():
    """Zobrazí denní souhrny v přehledném měsíčním kalendáři."""
    today = dt.date.today()
    try:
        month = int(request.args.get("month", today.month))
        year = int(request.args.get("year", today.year))
        selected_month = dt.date(year, month, 1)
    except (TypeError, ValueError):
        flash("Neplatný měsíc nebo rok.", "error")
        return redirect(url_for("reports.calendar_view"))

    employees = g.employee_manager.get_vybrani_zamestnanci()
    return render_template(
        "calendar.html",
        month=month,
        year=year,
        month_name=CZECH_MONTHS[month],
        weeks=calendar.monthcalendar(year, month),
        daily_data=g.excel_manager.generate_calendar_data(month, year, employees),
        day_descriptions=_month_work_descriptions(year, month),
        previous_month=selected_month - dt.timedelta(days=1),
        next_month=(selected_month + dt.timedelta(days=32)).replace(day=1),
        today=today.isoformat(),
    )


@reports_bp.route("/zaznamy")
def zaznamy_view():
    """Zobrazí uložené záznamy pracovní doby z SQLite včetně popisu práce."""
    today = dt.date.today()
    try:
        month = int(request.args.get("month", today.month))
        year = int(request.args.get("year", today.year))
        selected_month = dt.date(year, month, 1)
    except (TypeError, ValueError):
        flash("Neplatný měsíc nebo rok.", "error")
        return redirect(url_for("reports.zaznamy_view"))

    employee = request.args.get("employee", "").strip()
    entries = []
    if hasattr(g, "database") and g.database:
        start, end = _month_date_range(year, month)
        entries = g.database.list_time_entries(start, end, employee=employee or None)
    return render_template(
        "zaznamy.html",
        month=month,
        year=year,
        month_name=CZECH_MONTHS[month],
        entries=entries,
        filter_employee=employee,
        previous_month=selected_month - dt.timedelta(days=1),
        next_month=(selected_month + dt.timedelta(days=32)).replace(day=1),
        today=today.isoformat(),
    )


@reports_bp.route("/zaznamy/smazat", methods=["POST"])
def delete_entry_route():
    """Smaže existující záznam pracovní doby (Excel buňky + SQLite mirror)."""
    month = request.form.get("month", dt.date.today().month)
    year = request.form.get("year", dt.date.today().year)
    try:
        entry_id = int(request.form.get("entry_id", ""))
        result = delete_entry(g.excel_manager, g.database, entry_id)
        cleared = result["excel_cleared"]
        if cleared:
            flash(f"Záznam byl smazán (vymazáno {cleared} řádků v Excelu).", "success")
        else:
            flash("Záznam byl smazán z evidence.", "success")
    except (TypeError, ValueError) as exc:
        flash(str(exc), "error")
    except (IOError, OSError, FileNotFoundError) as exc:
        logger.error("Chyba při mazání záznamu: %s", exc, exc_info=True)
        flash("Záznam se nepodařilo smazat.", "error")
    return redirect(url_for("reports.zaznamy_view", month=month, year=year))


@reports_bp.route("/backups", methods=["GET", "POST"])
def backups():
    """Správa vytvoření, bezpečné obnovy a mazání XLSX záloh."""
    if request.method == "POST":
        action = request.form.get("action")
        try:
            if action == "create":
                backup = create_backup(g.excel_manager.get_active_file_path(), Config.BACKUP_PATH, "manual")
                prune_backups(Config.BACKUP_PATH, keep=50)
                write_audit(Config.AUDIT_LOG_PATH, "BACKUP_CREATED", {"name": backup.name})
                flash("Záloha byla vytvořena.", "success")
            elif action == "restore":
                backup_name = request.form.get("backup_name", "")
                create_backup(g.excel_manager.get_active_file_path(), Config.BACKUP_PATH, "before_restore")
                restore_backup(Config.BACKUP_PATH, backup_name, g.excel_manager.get_active_file_path())
                g.excel_manager.invalidate_workbook()
                write_audit(Config.AUDIT_LOG_PATH, "BACKUP_RESTORED", {"name": backup_name})
                flash("Záloha byla obnovena.", "success")
            elif action == "delete":
                backup_name = request.form.get("backup_name", "")
                delete_backup(Config.BACKUP_PATH, backup_name)
                write_audit(Config.AUDIT_LOG_PATH, "BACKUP_DELETED", {"name": backup_name})
                flash(f"Záloha {backup_name} byla smazána.", "success")
            elif action == "delete_all":
                count = delete_all_backups(Config.BACKUP_PATH)
                write_audit(Config.AUDIT_LOG_PATH, "ALL_BACKUPS_DELETED", {"count": count})
                flash(f"Všechny zálohy ({count}) byly smazány.", "success")
        except (ValueError, FileNotFoundError, OSError) as error:
            flash(str(error), "error")
    return render_template("backups.html", backups=list_backups(Config.BACKUP_PATH))


@reports_bp.route("/audit")
def audit():
    """Zobrazí poslední auditní události."""
    events = g.database.list_audit() or read_audit(Config.AUDIT_LOG_PATH)
    return render_template("audit.html", events=events)
