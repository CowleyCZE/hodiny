"""Služby pro úpravu, mazání a zrušení (undo) existujících záznamů pracovní doby."""

from config import Config
from performance_optimizations import invalidate_excel_status_cache
from services.phase2_services import write_audit
from utils.logger import setup_logger

logger = setup_logger("entry_edit_service")


def _employees_from_entry(entry):
    return [name.strip() for name in (entry.get("employee_names") or "").split(",") if name.strip()]


def delete_entry(excel_manager, database, entry_id, action="TIME_ENTRY_DELETED"):
    """Smaže záznam z SQLite a z turnusového Excel souboru.

    Excel buňky čistí jen tehdy, když jde o poslední záznam daného dne
    (časy příchodu/odchodu jsou ve šabloně sdílené pro celý den).
    """
    entry = database.get_time_entry(entry_id)
    if not entry:
        raise ValueError("Záznam nebyl nalezen.")

    employees = _employees_from_entry(entry)
    remaining_ids = [
        item["id"]
        for item in database.list_time_entries(entry["entry_date"], entry["entry_date"])
        if item["id"] != entry_id
    ]

    excel_cleared = 0
    if not remaining_ids and not entry["is_free_day"]:
        try:
            excel_cleared = excel_manager.smazat_pracovni_dobu(entry["entry_date"], employees)
        except (ValueError, IOError, FileNotFoundError) as error:
            logger.warning("Excel buňky pro %s se nepodařilo vymazat: %s", entry["entry_date"], error)

    deleted = database.delete_time_entry(entry_id)
    invalidate_excel_status_cache()
    write_audit(
        Config.AUDIT_LOG_PATH,
        action,
        {
            "entry_id": entry_id,
            "date": entry["entry_date"],
            "start": entry.get("start_time"),
            "end": entry.get("end_time"),
            "employees": employees,
            "excel_cleared": excel_cleared,
        },
    )
    return {"entry": entry, "excel_cleared": excel_cleared, "deleted": deleted}


def update_entry(excel_manager, database, entry_id, save_entry_fn, date, start_time, end_time,
                 lunch_duration, is_free_day, work_description="", project_name=""):
    """Uloží upravený záznam a odstraní původní řádek z SQLite mirroru.

    Nejprve se zapíšou nové hodnoty (přes save_time_entry – selhání nic nerozbije),
    poté se smaže starý záznam. Když se změnilo datum, vymažou se i buňky
    původního dne (pokud šlo o poslední záznam onoho data).
    """
    old_entry = database.get_time_entry(entry_id)
    if not old_entry:
        raise ValueError("Záznam nebyl nalezen.")

    employees = _employees_from_entry(old_entry)
    if not employees:
        raise ValueError("Záznam neobsahuje žádné zaměstnance.")

    message = save_entry_fn(
        excel_manager,
        None,
        date,
        start_time,
        end_time,
        lunch_duration,
        employees,
        is_free_day,
        work_description=work_description,
        project_name=project_name,
    )

    if old_entry["entry_date"] != date and not old_entry["is_free_day"]:
        other_ids = [
            item["id"]
            for item in database.list_time_entries(old_entry["entry_date"], old_entry["entry_date"])
            if item["id"] != entry_id
        ]
        if not other_ids:
            try:
                excel_manager.smazat_pracovni_dobu(old_entry["entry_date"], employees)
            except (ValueError, IOError, FileNotFoundError) as error:
                logger.warning("Původní den %s se nepodařilo vymazat: %s", old_entry["entry_date"], error)

    database.delete_time_entry(entry_id)
    invalidate_excel_status_cache()
    write_audit(
        Config.AUDIT_LOG_PATH,
        "TIME_ENTRY_UPDATED",
        {
            "entry_id": entry_id,
            "old_date": old_entry["entry_date"],
            "new_date": date,
            "start": start_time,
            "end": end_time,
            "employees": employees,
        },
    )
    return message
