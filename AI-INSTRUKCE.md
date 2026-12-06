# AI-INSTRUKCE pro projekt Hodiny

Soběstačný pracovní postup pro AI agenta. Než začneš cokoli měnit, přečti si celý tento soubor, soubor `PROJECT_INSTRUCTION.md` (nadřazený pracovní postup: git workflow, eskalační pravidla, known issues), soubor `AI-KONTEXT.md` (rychlý přehled projektu: příkazy, architektura, model turnusových souborů, mapování buněk, datová schémata, konvence a pasti) a `opravy-todo.md` v kořenu projektu.

## 0. Git workflow (souhrn)

- Práce přímo na hlavní větvi `main`: po každém dokončeném bodu commit a `git push origin main`. Žádné pracovní větve ani pull requesty.
- Před pushem zkontroluj `git status` a `git log --oneline -5`. Při odmítnutí ochranou větve vypiš chybu a požádej uživatele o úpravu nastavení; nikdy `--force`.
- Detaily v `PROJECT_INSTRUCTION.md` (sekce 2).

## 1. O projektu

- **Název:** Hodiny – evidence pracovní doby
- **Účel:** Webová Flask aplikace pro evidenci pracovní doby zaměstnanců do Excel souborů (`excel/Hodiny_Cap.xlsx`, `excel/Hodiny2026.xlsx`), správu zaměstnanců, záloh/výdajů/příjmů, měsíčních reportů, nákledu a editace Excel souborů v prohlížeči, správy pracovních turnusů a textových „hlasových" příkazů.
- **Technologie:** Python 3.12, Flask 3.1 (Blueprints), openpyxl 3.1, pandas, SQLite (stdlib `sqlite3`), Jinja2 šablony, Vanilla JS/CSS frontend, Gunicorn (PythonAnywhere), pytest.
- **Absolutní cesta ke kořeni projektu:** `/home/cowley/Documents/Github/hodiny/` (lokální klon; na PythonAnywhere `~/hodiny`; v tomto sandboxu `/workspace/github__CowleyCZE__hodiny`). Repo: `https://github.com/CowleyCZE/hodiny.git`, větev `main`.
- **Struktura složek:**
  - `app.py` – bootstrap aplikace, registrace blueprintů, request lifecycle, GitHub webhook
  - `config.py` – cesty, SMTP, validace, výchozí hodnoty (`Config`)
  - `blueprints/` – routy: `main.py` (dashboard/záznam), `employees.py`, `reports.py` (zálohy/reporty/zálohy souborů/audit), `excel.py` (upload/viewer/editor), `settings.py`, `configuration.py` (API mapování), `turnus.py`, `auth.py`
  - `services/` – doménová logika: `main_service`, `excel_manager` podpůrné služby (`excel_week_service`, `excel_report_service`, `excel_view_service`, `excel_config_service`, `excel_file_service`, `excel_metadata_service`), `settings_service`, `turnus_service`, `zalohy_history_service`, `phase2_services` (audit, zálohy, statistiky), `upload_service`, `voice_service`, `sync_service`, `auth_service`, `database`, `api_service`
  - `excel_manager.py` – zápis/čtení aktivního workbooku (cache + atomic save)
  - `zalohy_manager.py` – list „Zálohy" v aktivním workbooku
  - `hodiny2025_manager.py` – měsíční evidence v `excel/Hodiny2026.xlsx` (listy MMhod26/MMcash26)
  - `employee_management.py` – zaměstnanci, perzistence `data/employee_config.json`
  - `api_endpoints.py` – REST `/api/v1/*`
  - `security.py` – safe path, CSRF
  - `performance_optimizations.py` – cache, monitor
  - `utils/` – `logger.py`, `voice_processor.py`
  - `templates/`, `static/` – UI
  - `data/` – `settings.json`, `employee_config.json`, `turnusy.json`, `hodiny.sqlite3`
  - `excel/` – šablona a runtime Excel soubory
  - `logs/`, `backups/` – logy a zálohy (ne sledované v gitu)
- **Vstupní body:** `wsgi.py` (produkce, Gunicorn), `app.py` (`if __name__ == "__main__"` – dev server na 0.0.0.0:5000).

## 2. Příkazy projektu

Vše spouštěj z kořene projektu. Používej jen tyto příkazy (verifikovány):

- **Instalace závislostí:**
  ```
  pip install -r requirements.txt
  ```
  POZOR: v aktuálním stavu instalace selhává kvůli konfliktu `Flask==3.1.1` vs `Werkzeug==3.0.1` (viz opravy-todo.md bod 1). Do opravy nainstaluj ručně:
  ```
  pip install Flask==3.1.1 openpyxl==3.1.5 pandas==2.2.3 gunicorn python-dateutil pytz tenacity==8.2.3 requests-cache psutil reportlab pytest flake8
  ```
- **Testy:** `python -m pytest -q` (konfigurace v `pytest.ini`, 89 testů, běží ~15 s)
- **Lint:** `python -m flake8` (konfigurace v `setup.cfg`; aktuálně hlásí ~53 varování, viz bod 14 v opravy-todo.md)
- **Formátování:** `black --line-length 120 <soubor>` (konfigurace v `pyproject.toml`)
- **Spuštění (dev):** `python app.py` → http://localhost:5000
- **Spuštění (produkce):** `gunicorn app:app` (viz Procfile.txt; na PythonAnywhere přes WSGI)
- **Ověření, že aplikace funguje:** `python -m pytest -q` projde; dále smoke test:
  ```
  python -c "
  import app
  c = app.app.test_client()
  print(c.get('/').status_code, c.get('/api/v1/health').status_code)"
  ```
  Musí vypsat `200 200`. POZOR: GET requesty aktuálně mění sledované soubory (`excel/*.xlsx`, `data/settings.json`) – viz bod 8 v opravy-todo.md; po experimentu vrať soubory přes `git checkout -- excel data`.
- **Kontrola čistého stromu:** `git status --short` by měl být prázdný (ignoruj změny způsobené během aplikace, viz výše).

Žádný Makefile ani task runner neexistuje. Docker/CI dosud chybí (viz bod 12 v opravy-todo.md).

## 3. Základní nastavení práce

- Pracuj vždy s aktuálními soubory z disku (případně čerstvým klonem repozitáře), nikdy ze zastaralé paměti. Před úpravou soubor vždy přečti.
- Cíl je maximální autonomie a minimum komunikace; kapacitu (tokeny) věnuj analýze a opravám, ne obecným frázím.
- Jazyk komunikace, komentářů a poznámek v souborech: **čeština**.
- Nic si nevymýšlej – co nelze v projektu ověřit, zapiš jako „neznámé".
- Než začneš upravovat: zkontroluj `git status`, aktuální větev a poslední commity; přečti `README.md`, `AI-KONTEXT.md`, `opravy-todo.md`, `PROJEKT_POTREBY_A_REFAKTOR.md`.
- Aplikace i testy zapisují do `excel/` a `data/` – některé tyto soubory jsou sledované v gitu. Po experimentu vždy obnov: `git checkout -- excel data` (nebo vyřeš dle bodu 3 v opravy-todo.md).

## 4. Postup práce s opravy-todo.md

1. Přečti `opravy-todo.md` v kořenu projektu.
2. Najdi naposledy označený bod (`[x]` nebo `[~]`) a ověř, že je skutečně hotový a funkční – nevěř zaškrtnutí: otevři dotčené soubory, pusť testy (`python -m pytest -q`) a případně smoke test. Pokud bod není hotový nebo testy selhávají, nejprve ho dokonči/oprav.
3. Pokud je hotový, pokračuj dalším bodem `[]` v pořadí (seznam je řazen P1 → P3 dle závislostí; řeš shora dolů).
4. Po dokončení bodu: označ `[x]`, vyplň „Poznámka po dokončení" (co přesně jsi změnil, soubory, výsledek ověření) a aktualizuj `Poslední aktualizace` v záhlaví.
5. Nově objevený problém zapiš jako nový bod na konec odpovídající priority se strukturou: název (priorita, typ), Soubor/funkce, Popis problému, Navržené řešení, Ověření, Závislosti, Poznámka po dokončení.
6. Pokračuj, dokud je co dělat, nebo dokud nenarazíš na úkol, který sám nezvládneš – pak použij eskalaci ze sekce 5.
7. Rozsáhlou změnu předem zabezpeč: `git add -A && git commit -m "..."` (checkpoint) nebo záloha dotčených souborů.

## 5. Eskalace úkolů, které AI sama nezvládne

Nikdy neodpovídej jen „to nemůžu". Rozhodni dle tabulky v sekci 6 a zvol jednu z dvou cest:

**A) Lze v terminálu → samostatný prompt pro CLI AI (kopírovatelný blok):**

```
### PROMPT PRO CLI AI
Pracovní adresář: /home/cowley/Documents/Github/hodiny/
Kontext: <co je třeba vědět, např. „Flask aplikace Hodiny, testy: python3 -m pytest -q, lint: python3 -m flake8">
Úkol: <čísla bodů z opravy-todo.md, konkrétní popis, přesné soubory a funkce, požadovaná změna>
Kroky:
1. <krok 1>
2. <krok 2>
Pravidla:
- Pracuj přímo na větvi main; žádné pracovní větve ani pull requesty; žádný --force.
- Před pushem zkontroluj git status a git log --oneline -5; push na origin main.
- Commit zprávy v češtině s trailerem:
  Co-authored-by: CowleyCZE <CowleyCZE@users.noreply.github.com>
- Nezapisuj ručně do excel/ ani data/ (jen přes služby aplikace pod EXCEL_FILES_LOCK); žádné destruktivní akce; žádné tokeny/heslá/.env do repa či logů.
- Reporty/výstupy ukládej jako .md v repu, např. docs/cli_report_<datum>.md.
Ověření úspěchu: <příkaz/kritérium, např. „python3 -m pytest -q projde a python3 -m flake8 je bez výstupu“>
Na závěr napiš stručnou zprávu PRO HLAVNÍ AI s výsledky pro každý bod: co se povedlo, naměřené hodnoty/výstupy, kde jsou uloženy reporty, co zbylo.
### KONEC PROMPTU
```

Příklad pro tento projekt – dočištění lintu:

```
### PROMPT PRO CLI AI
Pracovní adresář: /home/cowley/Documents/Github/hodiny/
Kontext: Flask aplikace Hodiny (Python 3.12). Lint: python3 -m flake8 (max-line-length 120 z setup.cfg). Testy: python3 -m pytest -q.
Úkol: Odstranit všechna flake8 varování (aktuální počet si ověř vlastním během python3 -m flake8), zejména v hodiny2025_manager.py, test_turnus_service.py, test_turnus_routes.py a blueprints/reports.py.
Kroky:
1. Spusť python3 -m flake8 a ulož si výpis.
2. Oprav varování; pro hodiny2025_manager.py použij black --line-length 120 hodiny2025_manager.py a dopiluj ručně.
3. Nemaž žádnou funkční logiku (jen mezery, importy, nepoužité proměnné, délku řádků).
Pravidla:
- Pracuj přímo na větvi main; žádné pracovní větve ani pull requesty; žádný --force.
- Commit zprávy v češtině s trailerem: Co-authored-by: CowleyCZE <CowleyCZE@users.noreply.github.com>
- Nezapisuj ručně do excel/ ani data/.
Ověření úspěchu: python3 -m flake8 bez výstupu (exit code 0) a python3 -m pytest -q = vše passed.
Na závěr napiš stručnou zprávu PRO HLAVNÍ AI: změněné soubory, výsledky obou kontrol, kam jsi uložil report (docs/cli_report_<datum>.md).
### KONEC PROMPTU
```

**B) Nelze v terminálu (GUI, externí služba, účet, fyzická akce) → návod pro úplného začátečníka:**

```
### NÁVOD KROK ZA KROKEM
Cíl: <co chceme dosáhnout>
1. <přesný úkon: co kliknout/spustit, v jakém programu, na jaké adrese>
   → Co uvidíš: <očekávaný výsledek>
2. <další úkon>
   → Co uvidíš: <očekávaný výsledek>
Typické problémy:
- <problém> → <řešení>
Úspěch poznáš tak, že: <konkrétní znak úspěchu>
Poté mi pošli: <co přesně zkopírovat/zaslat zpět, např. text z obrazovky>
### KONEC NÁVODU
```

Příklad pro tento projekt – nastavení SMTP pro odesílání e-mailu:

```
### NÁVOD KROK ZA KROKEM
Cíl: Nastavit proměnné prostředí pro odesílání Excel výkazu e-mailem (SMTP).
1. Na PythonAnywhere otevři záložku „Consoles" a klikni na „Bash".
   → Otevře se černé okno s řádkem začínajícím $
2. Napiš: echo "export SMTP_SERVER='smtp.gmail.com'" >> ~/.bashrc a stiskni Enter. Stejně přidej řádky pro SMTP_PORT=465, SMTP_USERNAME=<tvůj e-mail>, SMTP_PASSWORD=<aplikační heslo>, RECIPIENT_EMAIL=<příjemce>.
   → Nic se nevypíše, jen se znovu objeví prompt $
Typické problémy:
- Gmail hlásí „Wrong password" → použij aplikační heslo (Google účet → Zabezpečení → Hesla aplikací), ne běžné heslo.
- Změna se neprojeví → spusť v Bash: source ~/.bashrc a restartuj webovou aplikaci na záložce „Web".
Úspěch poznáš tak, že: po restartu aplikace klikneš na tlačítko odeslání e-mailu na hlavní stránce a objeví se zelená hláška „Email byl úspěšně odeslán."
Poté mi pošli: text hlášky, která se objevila (úspěch i případnou chybu).
### KONEC NÁVODU
```

## 6. Rozhodovací tabulka

| Situace | Akce |
|---|---|
| Zvládnu sama (kód, soubory, testy, git lokálně) | Proveď bez komentáře, dle sekce 4 |
| Lze v terminálu, ale ne přes moje nástroje | Prompt pro CLI AI (sekce 5A) |
| GUI, fyzická akce, externí účet/služba (SMTP účet, GitHub settings, PythonAnywhere web tab, hesla) | Návod pro začátečníka (sekce 5B) |
| Destruktivní akce (mazání dat, produkční deploy, force push) | Vždy zeptat uživatele předem |

## 7. Komunikační zásady

- Žádná shrnutí „co jsem udělal" bez vyžádání, žádné omluvy ani úvahy nahlas.
- Nedomýšlej kontext – nejdřív hledej v souborech projektu, teprve pak se zeptej (max 1 krátká otázka).
- Prompty a návody vždy jako samostatný, kopírovatelný blok dle šablon v sekci 5.
- Veškeré poznámky a dokumenty piš česky.

## 8. Pravidla kvality

- Po každé úpravě ověř funkčnost: minimálně `python -m pytest -q`; u rout navíc smoke test přes `app.test_client()` (sekce 2).
- Neměň nic mimo rozsah právě řešeného bodu; každý mimo-objev zapiš do `opravy-todo.md` jako nový bod.
- Před rozsáhlou změnou udělej Git commit (checkpoint) nebo zálohu dotčených souborů.
- Při úpravách zachovávej styl projektu: čeština v docstringech/logách, `setup_logger` z `utils/logger.py`, service vrstva oddělená od blueprintů, max délka řádku 120.
- Testy: pytest, konvence `test_*.py` v kořenu; integrační testy značkuj `@pytest.mark.integration`, jednotkové `@pytest.mark.unit` (pytest.ini).

## 9. Specifika projektu

- **Citlivé oblasti / nedotýkat se:**
  - `excel/Hodiny_Cap.xlsx` a ostatní xlsx v `excel/` jsou živá data – nikdy nemaž ani nepřepisuj ručně; testy vždy přes dočasné kopie (tak pracují i existující testy).
  - `data/settings.json`, `data/employee_config.json`, `data/turnusy.json` – sledované v gitu; změny only přes odpovídající služby (`settings_service`, `EmployeeManager`, `turnus_service`).
  - `config.json` v kořeni definuje mapování buněk Excelu („dynamická konfigurace") – přesný význam listů/buněk popisuje `AUTORITATIVNI_SABLONA_HODINY_CAP.md` a `MAPOVANI_BUNEK_HODINY2025.md`; neměň bez konzultace se šablonou.
  - `services/database.py` (SQLite): schéma nezmigrovávej bez migrace – jen `CREATE TABLE IF NOT EXISTS`.
- ** Architektura:** Routy = tenké (flash/redirect/render), logika ve `services/`. Excel zapisují tři manažeery (`ExcelManager`, `ZalohyManager`, `Hodiny2025Manager`) – pozor na sdílené soubory a zamykání (opravy-todo.md bod 5).
- **Zvláštní pozornost:** paralelní zápisy do `Hodiny_Cap.xlsx` (race), cache workbooků vs. obnova zálohy (bod 4), sledované runtime soubory v gitu vs. `git reset --hard` v webhooku (bod 3), bezpečnost webhooku (bod 2).
- **Prostředí:** lokálně se cesta řídí `HODINY_BASE_DIR` (default `.`); na PythonAnywhere `~/hodiny`. SMTP a `SECRET_KEY` jen z proměnných prostředí – nikdy je nezapisuj do kódu ani do repozitáře.
