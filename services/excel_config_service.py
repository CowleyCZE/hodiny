"""Sdílené helpery pro čtení dynamické Excel konfigurace."""

import json
import re

from openpyxl.utils import coordinate_to_tuple

from config import Config
from utils.logger import setup_logger

logger = setup_logger("excel_config_service")


def _template_family(filename):
    """Rodina souborů – společný prefix názvu bez čísla turnusu ('Hodiny_Cap')."""
    stem = str(filename).rsplit(".", 1)[0]
    stem = re.sub(r"_(vzor|template)$", "", stem)
    return re.split(r"[_-]\d", stem)[0]


def _file_matches(configured_file, active_filename):
    """Vrátí True, pokud konfigurace souboru platí i pro aktivní turnusový soubor.

    Konfigurace se píše pro šablonu ('Hodiny_Cap.xlsx' nebo 'Hodiny_Cap_vzor.xlsx');
    platí i pro odvozené turnusové soubory téže rodiny (např. 'Hodiny_Cap_49.xlsx').
    """
    if not configured_file or not active_filename:
        return configured_file == active_filename
    if configured_file == active_filename:
        return True
    return _template_family(configured_file) == _template_family(active_filename)


def _sheet_matches(configured_sheet, requested_sheet, dynamic_rule=None):
    """Vrátí True, pokud konfigurace listu platí i pro dynamickou variantu.

    dynamic_rule:
      - None: jen přímá shoda + pravidlo pro týdenní listy ("Týden 40" atd.)
      - "monthly_hod": pravidlo pro měsíční listy typu MMhod26 – konfigurace platí
        pro jakýkoliv list se stejným suffixem za "hod" (např. 01hod26, 05hod26)
    """
    if not configured_sheet or not requested_sheet:
        return configured_sheet == requested_sheet

    # Názvy listů porovnávat citlivě na velikost písmen (šablona má "ZÁLOHY").
    if configured_sheet.lower() == requested_sheet.lower():
        return True

    if configured_sheet == requested_sheet:
        return True

    if configured_sheet == Config.EXCEL_WEEK_SHEET_TEMPLATE_NAME:
        return requested_sheet == configured_sheet or requested_sheet.startswith(f"{configured_sheet} ")

    if dynamic_rule == "monthly_hod" and "hod" in configured_sheet and "hod" in requested_sheet:
        return configured_sheet.split("hod")[-1] == requested_sheet.split("hod")[-1]

    return False


def load_dynamic_excel_config(config_path=None):
    """Načte dynamickou Excel konfiguraci z JSON souboru."""
    target_path = config_path or Config.CONFIG_FILE_PATH
    if not target_path.exists():
        return {}

    try:
        with open(target_path, "r", encoding="utf-8") as config_file:
            loaded_config = json.load(config_file)
            return loaded_config if isinstance(loaded_config, dict) else {}
    except (json.JSONDecodeError, IOError) as exc:
        logger.error("Chyba při načítání dynamické Excel konfigurace: %s", exc, exc_info=True)
        return {}


def get_configured_cells(
    config_section, field_key, active_filename, sheet_name=None, config_path=None, dynamic_rule=None
):
    """Vrátí seznam souřadnic z dynamické konfigurace pro konkrétní field."""
    config = load_dynamic_excel_config(config_path)
    field_configs = config.get(config_section, {}).get(field_key, [])

    coordinates = []
    for field_config in field_configs:
        if not _file_matches(field_config.get("file"), active_filename):
            continue

        configured_sheet = field_config.get("sheet")
        if sheet_name and not _sheet_matches(configured_sheet, sheet_name, dynamic_rule):
            logger.warning(
                "Konfigurace pro %s/%s odkazuje na jiný list: %s (očekáván %s)",
                config_section,
                field_key,
                configured_sheet,
                sheet_name,
            )
            continue

        cell = field_config.get("cell")
        if not cell:
            continue

        try:
            coordinates.append(coordinate_to_tuple(cell))
        except ValueError as exc:
            logger.error("Neplatná buňka v konfiguraci pro %s/%s: %s - %s", config_section, field_key, cell, exc)

    return coordinates
