"""Správa listu záloh (Zálohy) v hlavním Excel souboru.

Funkce:
 - validace vstupů (částka, měna, datum, jméno)
 - kumulativní přičítání částek do správného měnového sloupce dle vybrané "option"
 - zápis data poslední transakce do dedikovaného sloupce
"""
import logging
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from config import Config
from services.excel_config_service import get_configured_cells
from services.file_locks import EXCEL_FILES_LOCK
from services.turnus_file_service import NO_TURNUS_MESSAGE, resolve_edit_filename

try:
    from utils.logger import setup_logger

    logger = setup_logger("zalohy_manager")
except ImportError:
    logging.basicConfig(level=logging.INFO)
    logger = logging.getLogger("zalohy_manager")


class ZalohyManager:
    """Spravuje a aktualizuje list 'Zálohy' v hlavním Excel souboru."""

    def __init__(self, base_path, excel_manager=None, active_filename=None):
        """base_path: adresář s turnusovými Excel soubory a šablonou.

        excel_manager: pokud je předán, zápisy do turnusového souboru jdou přes
        sdílenou workbook cache ExcelManageru (jedna cache = žádné ztracené zápisy).
        active_filename: volitelný pevný název souboru (testy/integrace).
        """
        self.base_path = Path(base_path)
        self.excel_manager = excel_manager
        self._active_filename_override = active_filename
        self.zalohy_sheet_name = Config.EXCEL_ADVANCES_SHEET_NAME
        self.employee_start_row = Config.EXCEL_EMPLOYEE_START_ROW
        self.valid_currencies = ["EUR", "CZK"]
        self.date_column_index = 26
        logger.info("ZalohyManager inicializován pro adresář: %s", self.base_path)

    @property
    def active_filename(self):
        """Název aktuálně upravovaného souboru (turnusový soubor, fallback šablona pro čtení)."""
        if self._active_filename_override:
            return self._active_filename_override
        return resolve_edit_filename() or Config.EXCEL_TEMPLATE_NAME

    @property
    def active_file_path(self):
        """Cesta k aktuálně upravovanému Excel souboru."""
        return self.base_path / self.active_filename

    def _resolve_target_filename(self):
        """Název souboru pro zápis; None pokud není co upravovat."""
        if self._active_filename_override:
            return self._active_filename_override
        return resolve_edit_filename()

    def _load_dynamic_config(self):
        """Načte dynamickou konfiguraci pro ukládání do XLSX souborů."""
        from services.excel_config_service import load_dynamic_excel_config

        return load_dynamic_excel_config()

    def _get_cell_coordinates(self, field_key, sheet_name=None):
        """Vrátí seznam (row, col) souřadnic pro daný field z dynamické konfigurace.

        Args:
            field_key: Klíč pole z konfigurace (např. 'employee_name', 'amount_eur')
            sheet_name: Název listu, pokud chceme ověřit shodu

        Returns:
            list: Seznam (row, col) souřadnic nebo prázdný seznam pokud není nakonfigurováno
        """
        return get_configured_cells("advances", field_key, self.active_filename, sheet_name=sheet_name)

    def _get_active_workbook(self, read_only=False):
        if not self.active_file_path.exists():
            raise FileNotFoundError(f"Soubor '{self.active_filename}' neexistuje.")
        try:
            # data_only=False pri zapisu – jinak openpyxl pri ulozeni prepise vzorce hodnotami.
            return load_workbook(filename=self.active_file_path, read_only=read_only, data_only=read_only)
        except Exception as e:
            raise IOError(f"Nepodařilo se otevřít soubor '{self.active_filename}'.") from e

    def _save_workbook(self, workbook):
        try:
            workbook.save(self.active_file_path)
        except Exception as e:
            raise IOError(f"Nepodařilo se uložit změny do souboru '{self.active_filename}'.") from e

    def _validate_inputs(self, employee_name, amount, currency, date_str):
        if not isinstance(amount, (int, float)) or amount <= 0:
            raise ValueError("Částka musí být kladné číslo.")
        if currency not in self.valid_currencies:
            raise ValueError("Neplatná měna.")
        if not isinstance(employee_name, str) or not employee_name.strip():
            raise ValueError("Jméno zaměstnance nemůže být prázdné.")
        try:
            datetime.strptime(date_str, "%Y-%m-%d")
        except ValueError as e:
            raise ValueError("Neplatný formát data.") from e

    @staticmethod
    def _resolve_option_coordinate(option_coords, option_index):
        if option_index < len(option_coords):
            return option_coords[option_index]
        return None

    @staticmethod
    def _resolve_option_index(option, options):
        """Vrátí index volby; staré záznamy 'Option N' převede na pozici, i když se názvy změnily."""
        if option in options:
            return options.index(option)
        normalized = (option or "").strip()
        if normalized.lower().startswith("option"):
            suffix = normalized.rsplit(" ", 1)[-1]
            try:
                position = int(suffix) - 1
            except ValueError:
                return None
            if 0 <= position < len(options):
                return position
        return None

    def _get_real_sheet_name(self, workbook, requested_name):
        for s in workbook.sheetnames:
            if s.lower() == requested_name.lower():
                return s
        return requested_name

    def _write_advance_to_sheet(self, workbook, employee_name, amount, currency, option, date, old_amount=None):
        real_sheet_name = self._get_real_sheet_name(workbook, self.zalohy_sheet_name)
        if real_sheet_name not in workbook.sheetnames:
            return False
        sheet = workbook[real_sheet_name]
        options = self.get_option_names()
        option_index = self._resolve_option_index(option, options)
        if option_index is None:
            raise ValueError(f"Neplatná volba zálohy: {option}")

        row = self._get_or_create_employee_row(sheet, employee_name)

        # Zkus použít dynamickou konfiguraci pro částky
        amount_field = f"amount_{currency.lower()}"
        amount_coords = self._get_cell_coordinates(amount_field, self.zalohy_sheet_name)

        if amount_coords:
            target_coordinate = self._resolve_option_coordinate(amount_coords, option_index)
            if target_coordinate:
                amount_row, amount_col = target_coordinate
                actual_row = row if amount_row <= self.employee_start_row else amount_row
                self._update_advance_cell(sheet, actual_row, amount_col, amount, old_amount=old_amount)
                logger.info(
                    "Částka %s %s zapsána do buňky %s%d (dynamická konfigurace)",
                    amount,
                    currency,
                    chr(64 + amount_col),
                    actual_row,
                )
            else:
                raise ValueError(f"Chybí mapping pro volbu zálohy {option} a měnu {currency}.")
        else:
            # Fallback na původní logiku
            column_index = 2 + (option_index * 2) + (1 if currency == "CZK" else 0)
            self._update_advance_cell(sheet, row, column_index, amount, old_amount=old_amount)
            logger.info(
                "Částka %s %s zapsána na řádek %d, sloupec %d (původní logika)", amount, currency, row, column_index
            )

        self._update_date_cell(sheet, row, date)
        return True

    def add_or_update_employee_advance(self, employee_name, amount, currency, option, date, old_record: dict = None):
        """Přičte nebo aktualizuje zálohu zaměstnanci (vytvoří řádek pokud chybí)."""
        workbook = None
        try:
            self._validate_inputs(employee_name, amount, currency, date)
            old_amount = float(old_record["amount"]) if old_record and "amount" in old_record else None

            if not self._resolve_target_filename():
                raise ValueError(NO_TURNUS_MESSAGE)

            # 1. Zápis do turnusového souboru
            if self.excel_manager is not None:
                with EXCEL_FILES_LOCK, self.excel_manager.workbook(self.active_filename) as cached_workbook:
                    self._write_advance_to_sheet(
                        cached_workbook, employee_name, amount, currency, option, date, old_amount=old_amount
                    )
            else:
                with EXCEL_FILES_LOCK:
                    workbook = self._get_active_workbook(read_only=False)
                    self._write_advance_to_sheet(
                        workbook, employee_name, amount, currency, option, date, old_amount=old_amount
                    )
                    self._save_workbook(workbook)
                    workbook.close()
                    workbook = None

            # 3. Synchronizace do souboru Hodiny2026.xlsx (list XXcash26)
            try:
                shared_hodiny_mgr = self.excel_manager.hodiny2025_manager if self.excel_manager else None
                hodiny_mgr = shared_hodiny_mgr or self._create_hodiny_manager()
                hodiny_mgr.zapis_vydaje(
                    category="Záloha",
                    amount=amount,
                    currency=currency,
                    payment_method="Hotově",
                    date_str=date,
                    description=f"Záloha - {employee_name} ({option})",
                    old_record=old_record
                )
            except Exception as sync_err:
                logger.error("Chyba při synchronizaci zálohy do Hodiny2026.xlsx: %s", sync_err)

            return True
        except (FileNotFoundError, ValueError, IOError) as e:
            logger.error("Chyba při ukládání zálohy: %s", e, exc_info=True)
            raise
        finally:
            if workbook:
                workbook.close()

    def _get_or_create_employee_row(self, sheet, employee_name):
        # Zkus použít dynamickou konfiguraci pro pozici jména zaměstnance
        employee_name_coords = self._get_cell_coordinates("employee_name", self.zalohy_sheet_name)

        if employee_name_coords:
            # Pokud je nakonfigurováno, použij konfigurovanou pozici
            config_row, config_col = employee_name_coords[0]  # Použij první lokaci
            start_r = config_row
            max_r = max(config_row, sheet.max_row + 1)
            for row in range(start_r, max_r + 1):
                cell = sheet.cell(row=row, column=config_col)
                if cell.value == employee_name:
                    return row
                if cell.value is None:
                    cell.value = employee_name
                    logger.info("Zaměstnanec %s přidán na řádek %d (dynamická konfigurace)", employee_name, row)
                    return row
        else:
            # Fallback na původní logiku
            start_r = self.employee_start_row
            max_r = max(self.employee_start_row, sheet.max_row + 1)
            for row in range(start_r, max_r + 1):
                cell = sheet.cell(row=row, column=1)
                if cell.value == employee_name:
                    return row
                if cell.value is None:
                    cell.value = employee_name
                    logger.info("Zaměstnanec %s přidán na řádek %d (původní logika)", employee_name, row)
                    return row

        return max(self.employee_start_row, sheet.max_row + 1)

    def _update_advance_cell(self, sheet, row, column, amount, old_amount=None):
        target_cell = sheet.cell(row=row, column=column)
        if isinstance(target_cell, MergedCell):
            return

        current_value = 0.0
        try:
            if target_cell.value is not None:
                current_value = float(target_cell.value)
        except (ValueError, TypeError):
            current_value = 0.0

        if old_amount is not None:
            # Režim úpravy existujícího záznamu: odečti starou hodnotu a přičti novou
            new_value = max(0.0, current_value - float(old_amount) + amount)
        else:
            # Nový záznam: kumulativně přičti
            new_value = current_value + amount

        target_cell.value = new_value
        target_cell.number_format = "#,##0.00"

    def _update_date_cell(self, sheet, row, date_str):
        # Zkus použít dynamickou konfiguraci pro datum
        date_coords = self._get_cell_coordinates("date", self.zalohy_sheet_name)

        if date_coords:
            date_row, date_col = date_coords[0]
            actual_row = row if date_row <= self.employee_start_row else date_row
            date_cell = sheet.cell(row=actual_row, column=date_col)
            if not isinstance(date_cell, MergedCell):
                date_cell.value = datetime.strptime(date_str, "%Y-%m-%d").date()
                date_cell.number_format = "DD.MM.YYYY"
                logger.info("Datum zapsáno do buňky %s%d (dynamická konfigurace)", chr(64 + date_col), actual_row)
        else:
            # Fallback na původní logiku
            date_cell = sheet.cell(row=row, column=self.date_column_index)
            if not isinstance(date_cell, MergedCell):
                date_cell.value = datetime.strptime(date_str, "%Y-%m-%d").date()
                date_cell.number_format = "DD.MM.YYYY"
                logger.info("Datum zapsáno na řádek %d, sloupec %d (původní logika)", row, self.date_column_index)

    def ulozit_nazvy_moznosti(self, names):
        """Zapíše názvy možností záloh do buněk B6/D6 listu ZÁLOHY turnusového souboru."""
        workbook = None
        try:
            if not self._resolve_target_filename():
                return False
            clean_names = [(str(name).strip() if name else "") for name in list(names)[:2]]
            while len(clean_names) < 2:
                clean_names.append("")
            if self.excel_manager is not None:
                with EXCEL_FILES_LOCK, self.excel_manager.workbook(self.active_filename) as workbook:
                    self._write_option_names_to_sheet(workbook, clean_names)
            else:
                with EXCEL_FILES_LOCK:
                    workbook = self._get_active_workbook(read_only=False)
                    self._write_option_names_to_sheet(workbook, clean_names)
                    self._save_workbook(workbook)
                    workbook.close()
                    workbook = None
            return True
        except (FileNotFoundError, ValueError, IOError) as e:
            logger.error("Chyba při zápisu názvů možností záloh: %s", e, exc_info=True)
            return False
        finally:
            if workbook:
                workbook.close()

    def _write_option_names_to_sheet(self, workbook, names):
        real_sheet_name = self._get_real_sheet_name(workbook, self.zalohy_sheet_name)
        if real_sheet_name not in workbook.sheetnames:
            raise ValueError(f"List '{self.zalohy_sheet_name}' v souboru '{self.active_filename}' neexistuje.")
        sheet = workbook[real_sheet_name]
        for column, name in zip((2, 4), names):
            cell = sheet.cell(row=6, column=column)
            if not isinstance(cell, MergedCell):
                cell.value = name or None

    def get_option_names(self):
        """Názvy 2 možností čtené z buněk B6/D6 (fallback na default)."""
        default_options = (
            Config.DEFAULT_ADVANCE_OPTION_1,
            Config.DEFAULT_ADVANCE_OPTION_2,
        )
        workbook = None
        try:
            workbook = self._get_active_workbook(read_only=True)
            real_sheet_name = self._get_real_sheet_name(workbook, self.zalohy_sheet_name)
            if real_sheet_name in workbook.sheetnames:
                sheet = workbook[real_sheet_name]
                option_type_coords = self._get_cell_coordinates("option_type", self.zalohy_sheet_name)
                if option_type_coords:
                    options = []
                    for index, default in enumerate(default_options):
                        option_coordinate = self._resolve_option_coordinate(option_type_coords, index)
                        if not option_coordinate:
                            options.append(default)
                            continue
                        option_row, option_col = option_coordinate
                        options.append(str(sheet.cell(row=option_row, column=option_col).value or default).strip())
                    return tuple(options)
                return tuple(
                    str(sheet[cell].value or default).strip()
                    for cell, default in zip(["B6", "D6"], default_options)
                )
            return default_options
        except (FileNotFoundError, IOError) as e:
            logger.error("Chyba při čtení názvů možností: %s", e, exc_info=True)
            return default_options
        finally:
            if workbook:
                workbook.close()

    def _create_hodiny_manager(self):
        """Vytvoří Hodiny2025Manager pro tento base_path (fallback, když není sdílená instance)."""
        from hodiny2025_manager import Hodiny2025Manager

        return Hodiny2025Manager(self.base_path)
