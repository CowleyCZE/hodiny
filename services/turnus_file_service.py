"""Služby pro správu turnusových Excel souborů (jeden soubor na celý turnus).

Nový model souborů:
 - Šablona `Hodiny_Cap_vzor.xlsx` je výhradně read-only zdroj – nikdy se do ní nezapisuje.
 - Při založení turnusu vznikne totožná kopie šablony pojmenovaná
   `Hodiny_Cap_{číslo týdne zadané při zakládání turnusu}.xlsx`.
 - Při zápisu do pozdějšího týdne se soubor přejmenuje na
   `Hodiny_Cap_{startovní týden}-{nejvyšší týden v souboru}.xlsx`;
   při přechodu roku navíc `_{rok nejvyššího týdne}` (např. `Hodiny_Cap_52-1_2027.xlsx`).
"""

import re
import shutil
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

from config import Config
from services.file_locks import EXCEL_FILES_LOCK
from utils.logger import setup_logger

logger = setup_logger("turnus_file_service")

NO_TURNUS_MESSAGE = "Založte nebo vyberte turnus k úpravě."

TURNUS_FILENAME_REGEX = re.compile(r"^Hodiny_Cap_(\d+)(?:-(\d+))?(?:_(\d{4}))?\.xlsx$")


def build_turnus_filename(start_week, max_week=None, max_year=None):
    """Sestaví název turnusového souboru.

    - Jeden týden: `Hodiny_Cap_{w}.xlsx`
    - Více týdnů ve stejném roce: `Hodiny_Cap_{start}-{max}.xlsx`
    - Přechod roku (rok max. týdne se liší od roku startovního týdne):
      `Hodiny_Cap_{start}-{max}_{rok max. týdne}.xlsx`
    """
    if not isinstance(start_week, int) or start_week < 1:
        raise ValueError("Neplatné číslo startovního týdne turnusu.")
    if max_week is None:
        return f"Hodiny_Cap_{start_week}.xlsx"
    if max_year:
        # Přechod roku: max. týden může být i nižší číslo (např. 52 -> 1 nového roku).
        return f"Hodiny_Cap_{start_week}-{max_week}_{max_year}.xlsx"
    if max_week <= start_week:
        return f"Hodiny_Cap_{start_week}.xlsx"
    return f"Hodiny_Cap_{start_week}-{max_week}.xlsx"


def parse_turnus_filename(filename):
    """Rozparsuje název turnusového souboru, vrátí dict nebo None pro cizí názvy."""
    match = TURNUS_FILENAME_REGEX.match(str(filename or ""))
    if not match:
        return None
    return {
        "start_week": int(match.group(1)),
        "max_week": int(match.group(2)) if match.group(2) else None,
        "max_year": int(match.group(3)) if match.group(3) else None,
    }


def resolve_edit_filename():
    """Název turnusového souboru k úpravě, nebo None pokud není co upravovat.

    Priorita: aktivní turnus -> turnus vybraný k úpravě (edit_turnus_id v turnusy.json).
    """
    from services.turnus_service import get_active_turnus, get_turnus_by_id, load_turnus_data

    active = get_active_turnus()
    if active:
        return active.get("file_name") or None

    data = load_turnus_data()
    edit_id = data.get("edit_turnus_id")
    if edit_id:
        turnus = get_turnus_by_id(edit_id)
        if turnus:
            return turnus.get("file_name") or None
    return None


def compute_max_week(workbook):
    """Nejvyšší uložený týden v souboru jako {'week', 'year'} nebo None.

    Vychází z listů `Týden N` a data v řádku 6 (Config.EXCEL_WEEK_DATE_ROW).
    Dvojice (ISO rok, týden) řeší i přechod roku (týden 1 nového roku > týden 52).
    """
    prefix = f"{Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME} "
    best_key = None
    best = None
    for sheet_name in workbook.sheetnames:
        if not sheet_name.startswith(prefix):
            continue
        try:
            week_number = int(sheet_name[len(prefix):])
        except ValueError:
            continue
        sheet = workbook[sheet_name]
        date_value = sheet.cell(row=Config.EXCEL_WEEK_DATE_ROW, column=2).value
        if isinstance(date_value, datetime):
            iso = date_value.date().isocalendar()
        elif isinstance(date_value, date):
            iso = date_value.isocalendar()
        else:
            iso = None
        if iso:
            key = (iso.year, iso.week)
        else:
            key = (0, week_number)
        if best_key is None or key > best_key:
            best_key = key
            best = {"week": week_number, "year": key[0] if key[0] else None}
    return best


def _read_start_year(path, start_week):
    """Rok startovního týdne z data v řádku 6 listu `Týden N`, jinak None."""
    try:
        workbook = load_workbook(filename=str(path), read_only=True, data_only=True)
    except Exception as exc:
        logger.warning("Nelze otevřít %s pro zjištění roku startu: %s", path.name, exc)
        return None
    try:
        sheet_name = f"{Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME} {start_week}"
        if sheet_name not in workbook.sheetnames:
            return None
        date_value = workbook[sheet_name].cell(row=Config.EXCEL_WEEK_DATE_ROW, column=2).value
        if isinstance(date_value, datetime):
            return date_value.date().isocalendar().year
        if isinstance(date_value, date):
            return date_value.isocalendar().year
        return None
    finally:
        workbook.close()


def _find_advances_sheet(workbook):
    wanted = (Config.EXCEL_ADVANCES_SHEET_NAME or "").lower()
    for sheet_name in workbook.sheetnames:
        if sheet_name.lower() == wanted:
            return workbook[sheet_name]
    return None


def _write_option_names(path, option_names):
    """Zapíše názvy možností záloh do buněk B6/D6 listu ZÁLOHY (vzorce přežijí)."""
    if not option_names:
        return
    workbook = load_workbook(filename=str(path))
    try:
        sheet = _find_advances_sheet(workbook)
        if sheet is None:
            logger.warning("List '%s' v %s nenalezen – názvy možností se nezapsaly.",
                           Config.EXCEL_ADVANCES_SHEET_NAME, path.name)
            return
        for column, name in zip((2, 4), list(option_names)[:2]):
            cell = sheet.cell(row=6, column=column)
            if not isinstance(cell, MergedCell):
                cell.value = (str(name).strip() or None)
        workbook.save(str(path))
    finally:
        workbook.close()


def create_turnus_file(start_week, option_names=None, template_path=None):
    """Vytvoří turnusový soubor jako totožnou kopii šablony; vrátí jeho název."""
    base_path = Config.EXCEL_BASE_PATH
    template = Path(template_path) if template_path else (base_path / Config.EXCEL_TEMPLATE_NAME)
    filename = build_turnus_filename(start_week)
    target = base_path / filename

    with EXCEL_FILES_LOCK:
        if not target.exists():
            if not template.exists():
                raise FileNotFoundError(f"Šablona '{template.name}' nenalezena.")
            shutil.copy2(template, target)
            logger.info("Vytvořen turnusový soubor %s kopírováním šablony %s", filename, template.name)
            _write_option_names(target, option_names)
    return filename


def update_turnus_filename(old_filename, new_filename):
    """Aktualizuje file_name turnusů v turnusy.json po přejmenování souboru na disku.

    Bez této synchronizace by resolve_edit_filename() vrátilo už neexistující
    název a každý další zápis do turnusu selhal na FileNotFoundError.
    """
    from services.turnus_service import load_turnus_data, save_turnus_data

    if old_filename == new_filename:
        return

    data = load_turnus_data()
    changed = False
    for turnus in data.get("turnusy", []):
        if turnus.get("file_name") == old_filename:
            turnus["file_name"] = new_filename
            changed = True
    if changed:
        save_turnus_data(data)
        logger.info("file_name turnusů aktualizován: %s -> %s", old_filename, new_filename)


def rename_turnus_file_if_needed(filename, base_path=None):
    """Přejmenuje turnusový soubor dle nejvyššího uloženého týdne.

    Vrací tuple (platný_název_souboru, došlo_k_přejmenování). Cizí názvy (ne turnusové)
    ponechá beze změny.
    """
    parsed = parse_turnus_filename(filename)
    if not parsed:
        return filename, False

    base_path = Path(base_path) if base_path else Config.EXCEL_BASE_PATH
    path = base_path / filename
    if not path.exists():
        return filename, False

    start_week = parsed["start_week"]
    try:
        workbook = load_workbook(filename=str(path), read_only=True, data_only=True)
    except Exception as exc:
        logger.error("Nelze otevřít %s pro přejmenování: %s", filename, exc, exc_info=True)
        return filename, False
    try:
        max_info = compute_max_week(workbook)
    finally:
        workbook.close()

    if not max_info or not max_info.get("week"):
        return filename, False

    start_year = _read_start_year(path, start_week)
    max_week = max_info["week"]
    max_year = max_info.get("year")
    year_suffix = max_year if (start_year and max_year and max_year != start_year) else None
    new_name = build_turnus_filename(start_week, max_week, year_suffix)

    if new_name == filename:
        return filename, False

    with EXCEL_FILES_LOCK:
        target = base_path / new_name
        if target.exists():
            logger.error("Cílový soubor %s již existuje – přejmenování %s přeskočeno.", new_name, filename)
            return filename, False
        path.replace(target)

    invalidate_workbook_cache(filename, base_path=base_path)
    logger.info("Turnusový soubor přejmenován: %s -> %s", filename, new_name)
    return new_name, True


def invalidate_workbook_cache(*filenames, base_path=None):
    """Zahodí zapsané workbooks ze sdílené cache (po přejmenování souboru na disku)."""
    from excel_manager import _SHARED_WORKBOOK_CACHE

    cache_base = Path(base_path) if base_path else Config.EXCEL_BASE_PATH
    for filename in filenames:
        try:
            cache_key = str((cache_base / filename).absolute())
        except Exception:
            continue
        with EXCEL_FILES_LOCK:
            workbook = _SHARED_WORKBOOK_CACHE.pop(cache_key, None)
        if workbook is not None:
            try:
                workbook.close()
            except Exception:
                logger.warning("Nelze zavřít invalidovaný workbook %s", cache_key, exc_info=True)
