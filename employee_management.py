"""Správa seznamu zaměstnanců a výběru pro zápis docházky.

Odděleno od Excel logiky – perzistence do JSON souboru `employee_config.json`.
"""

import json
import os
import re
import threading
from pathlib import Path

from config import Config
from utils.logger import setup_logger

logger = setup_logger("employee_management")

# Serializuje načtení/úpravu/uložení konfigurace mezi vlákny (requesty).
_config_lock = threading.RLock()


class EmployeeManager:
    def __init__(self, data_path, preferred_employee_name=None):
        self.data_path = Path(data_path)
        self.config_file = self.data_path / "employee_config.json"
        self.zamestnanci = []
        self.vybrani_zamestnanci = []
        self.neaktivni_zamestnanci = set()
        self.preferred_employee_name = (preferred_employee_name or "").strip()
        self.load_config()
        logger.info("EmployeeManager inicializován.")

    def _employee_sort_key(self, name):
        preferred_name = self.preferred_employee_name
        return (name != preferred_name, name)

    def _sort_employee_names(self, employee_names):
        return sorted(employee_names, key=self._employee_sort_key)

    def _sync_preferred_employee_selection(self):
        if (
            self.preferred_employee_name in self.zamestnanci
            and self.preferred_employee_name not in self.vybrani_zamestnanci
        ):
            self.vybrani_zamestnanci.append(self.preferred_employee_name)

    def _sort_selected_employees(self):
        """Preferuje uživatelem zadané jméno na začátku vybraného seznamu."""
        self._sync_preferred_employee_selection()
        self.vybrani_zamestnanci = self._sort_employee_names(self.vybrani_zamestnanci)

    def set_preferred_employee(self, name):
        """Nastaví preferované jméno a synchronizuje/seřadí výběr (pro sdílenou instanci)."""
        self.preferred_employee_name = (name or "").strip()
        self._sort_selected_employees()

    def load_config(self):
        """Načte konfiguraci (tichý fallback na prázdné seznamy)."""
        with _config_lock:
            return self._load_config_locked()

    def _load_config_locked(self):
        """Vlastní načtení konfigurace; volat pouze pod _config_lock."""
        if not self.config_file.exists():
            logger.warning("Konfigurační soubor %s nenalezen.", self.config_file)
            return

        try:
            with open(self.config_file, "r", encoding="utf-8") as f:
                config = json.load(f)

            self.zamestnanci = self._sort_employee_names(config.get("zamestnanci", []))
            self.vybrani_zamestnanci = config.get("vybrani_zamestnanci", [])
            self.neaktivni_zamestnanci = set(config.get("neaktivni_zamestnanci", []))

            self._sort_selected_employees()
        except json.JSONDecodeError as e:
            logger.error("Chyba při načítání konfigurace (poškozený JSON): %s", e, exc_info=True)
            if self.config_file.exists():
                backup_path = self.config_file.with_suffix(".json.bak")
                try:
                    import shutil
                    shutil.copy2(self.config_file, backup_path)
                    logger.warning("Poškozený konfigurační soubor byl zálohován do %s", backup_path)
                except Exception as backup_err:
                    logger.error("Nepodařilo se vytvořit zálohu: %s", backup_err)
            self.zamestnanci, self.vybrani_zamestnanci = [], []
        except Exception as e:
            logger.error("Chyba při načítání konfigurace: %s", e, exc_info=True)
            self.zamestnanci, self.vybrani_zamestnanci, self.neaktivni_zamestnanci = [], [], set()

    def _validate_employee_name(self, name):
        """Trim + validace délky a povolených znaků dle Config.EMPLOYEE_NAME_VALIDATION_REGEX."""
        name = name.strip()
        valid_chars = re.fullmatch(Config.EMPLOYEE_NAME_VALIDATION_REGEX, name)
        if not (2 <= len(name) <= 100) or any(ch.isdigit() for ch in name) or not valid_chars:
            raise ValueError("Neplatné jméno zaměstnance. Jméno musí mít 2–100 znaků bez číslic.")
        return name

    def save_config(self):
        """Uloží konfiguraci atomicky (dočasný soubor + os.replace) pod zámekem."""
        try:
            with _config_lock:
                self._sort_selected_employees()
                self.data_path.mkdir(parents=True, exist_ok=True)
                tmp_file = self.config_file.with_suffix(".json.tmp")
                with open(tmp_file, "w", encoding="utf-8") as f:
                    json.dump(
                        {
                            "zamestnanci": self._sort_employee_names(self.zamestnanci),
                            "vybrani_zamestnanci": self.vybrani_zamestnanci,
                            "neaktivni_zamestnanci": sorted(self.neaktivni_zamestnanci),
                        },
                        f,
                        ensure_ascii=False,
                        indent=4,
                    )
                os.replace(tmp_file, self.config_file)
            return True
        except Exception as e:
            logger.error("Chyba při ukládání konfigurace: %s", e, exc_info=True)
            return False

    def pridat_zamestnance(self, zamestnanec):
        """Přidá zaměstnance; při neplatném jménu nebo duplicitě vyhodí ValueError s důvodem."""
        zamestnanec = self._validate_employee_name(zamestnanec)
        if zamestnanec in self.zamestnanci:
            raise ValueError(f"Zaměstnanec '{zamestnanec}' už v evidenci existuje.")
        self.zamestnanci.append(zamestnanec)
        if zamestnanec == self.preferred_employee_name:
            self.vybrani_zamestnanci.append(zamestnanec)
        self.save_config()
        return True

    def pridat_vybraneho_zamestnance(self, zamestnanec):
        if zamestnanec in self.zamestnanci and zamestnanec not in self.vybrani_zamestnanci:
            self.vybrani_zamestnanci.append(zamestnanec)
            return self.save_config()
        return False

    def odebrat_vybraneho_zamestnance(self, zamestnanec):
        if zamestnanec == self.preferred_employee_name:
            logger.warning("Nelze odebrat preferovaného zaměstnance z výběru.")
            return False
        if zamestnanec in self.vybrani_zamestnanci:
            self.vybrani_zamestnanci.remove(zamestnanec)
            return self.save_config()
        return False

    def upravit_zamestnance_podle_jmena(self, old_name, new_name):
        """Přejmenuje zaměstnance; neexistující jméno vrátí False, validační chybu vyhodí jako ValueError."""
        validated_new_name = self._validate_employee_name(new_name)
        if validated_new_name in self.zamestnanci:
            raise ValueError(f"Zaměstnanec '{validated_new_name}' již existuje.")

        if old_name in self.zamestnanci:
            self.zamestnanci[self.zamestnanci.index(old_name)] = validated_new_name
            if old_name in self.vybrani_zamestnanci:
                self.vybrani_zamestnanci[self.vybrani_zamestnanci.index(old_name)] = validated_new_name
            if old_name == self.preferred_employee_name:
                self.preferred_employee_name = validated_new_name
            return self.save_config()
        return False

    def smazat_zamestnance_podle_jmena(self, zamestnanec):
        if zamestnanec in self.zamestnanci:
            self.zamestnanci.remove(zamestnanec)
            if zamestnanec in self.vybrani_zamestnanci:
                self.vybrani_zamestnanci.remove(zamestnanec)
            return self.save_config()
        return False

    def get_all_employees(self):
        """Vrací seznam slovníků se stavem výběru (pro UI)."""
        return [
            {
                "name": name,
                "selected": name in self.vybrani_zamestnanci,
                "active": name not in self.neaktivni_zamestnanci,
            }
            for name in self._sort_employee_names(self.zamestnanci)
        ]

    def get_vybrani_zamestnanci(self):
        """Seznam aktuálně vybraných zaměstnanců (preferenční řazení)."""
        return self._sort_employee_names(self.vybrani_zamestnanci)

    def get_employee_names(self):
        """Vrací jména zaměstnanců v preferovaném pořadí."""
        return self._sort_employee_names(self.zamestnanci)

    def get_active_employee_names(self):
        """Vrací pouze aktivní zaměstnance pro nové záznamy."""
        return self._sort_employee_names(
            [name for name in self.zamestnanci if name not in self.neaktivni_zamestnanci]
        )

    def deactivate_employee(self, name):
        """Deaktivuje zaměstnance bez odstranění historického jména."""
        if name not in self.zamestnanci:
            return False
        self.neaktivni_zamestnanci.add(name)
        if name in self.vybrani_zamestnanci:
            self.vybrani_zamestnanci.remove(name)
        return self.save_config()

    def activate_employee(self, name):
        """Znovu aktivuje dříve deaktivovaného zaměstnance."""
        if name not in self.zamestnanci:
            return False
        self.neaktivni_zamestnanci.discard(name)
        return self.save_config()

    def set_vybrani_zamestnanci(self, employees_list):
        """Nastaví seznam vybraných zaměstnanců."""
        if not isinstance(employees_list, list):
            raise ValueError("Seznam zaměstnanců musí být typu list")

        # Validace - všichni zaměstnanci musí být v seznamu dostupných zaměstnanců
        for employee in employees_list:
            if employee not in self.zamestnanci:
                logger.warning("Zaměstnanec '%s' není v seznamu dostupných zaměstnanců", employee)

        # Filtruj pouze platné zaměstnance
        valid_employees = [emp for emp in employees_list if emp in self.zamestnanci]

        self.vybrani_zamestnanci = valid_employees
        self._sort_selected_employees()
        return self.save_config()
