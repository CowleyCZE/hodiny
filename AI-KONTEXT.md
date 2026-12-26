# AI-KONTEXT – rychlý přehled projektu Hodiny

Účel: jeden dokument se všemi informacemi, které AI obvykle hledá před začátkem práce (příkazy, architektura, mapování buněk, datová schémata, konvence, pasti). Zdrojové detaily zůstávají v odkazovaných souborech. Poslední aktualizace: 2026-12-26 (bod 67 – Groq Whisper přepis hlasových příkazů).

> Pracovní postup a pravidla jsou v `AI-INSTRUKCE.md`, seznam úkolů v `opravy-todo.md`. Tento soubor je jen faktický kontext – po každé větší změně ho aktualizuj.

## 1. Rychlé fakty

- **Aplikace:** Hodiny – evidence pracovní doby (Flask, server-rendered HTML + Vanilla JS/CSS).
- **Stack:** Python 3.12, Flask 3.1.1, openpyxl 3.1.5, pandas 2.2.3, Werkzeug 3.1.3, SQLite (stdlib `sqlite3`), Gunicorn (PythonAnywhere), pytest + flake8 (max řádek 120, `setup.cfg`).
- **Příkazy** (vše z kořene projektu):
  - Testy: `python -m pytest -q` (aktuálně 162 testů; konfigurace `pytest.ini`)
  - Lint: `python -m flake8` (musí být bez výstupu)
  - Dev server: `python app.py` → http://localhost:5000
  - Formátování: `black --line-length 120 <soubor>`
- **Cesty k repo:** lokálně `/home/cowley/Documents/Github/hodiny/`, PythonAnywhere `~/hodiny`, GitHub `https://github.com/CowleyCZE/hodiny.git` (větev `main`).
- **Cesty v kódu:** řídí se env `HODINY_BASE_DIR` (+ `HODINY_DATA_PATH`, `HODINY_EXCEL_PATH`, `HODINY_DATABASE_PATH`), defaulty v `config.py`.
- **API token:** pokud je nastaven env `HODINY_API_TOKEN`, zapisové `/api/v1` endpointy (time-entry, employees/selected, settings POST, turnus/start|close, sync/run) vyžadují hlavičku `X-API-Token` (`check_api_token` v `api_endpoints.py`); GET endpointy zůstávají otevřené.
- **Žádný** Makefile/Docker/CI. Deploy = push na `main` + GitHub webhook (`app.py::github_webhook`), produkce na PythonAnywhere (WSGI `wsgi.py`).

## 2. Architektura – kdo co dělá

- `app.py` – bootstrap, before_request (načte settings do session, nastaví `g.excel_manager`/`g.zalohy_manager`/`g.hodiny2025_manager`/`g.database`, `update_project_info` dle aktivního turnusu), webhook.
- `blueprints/` – **tenké** routy (flash/redirect/render + try/except): `main` (dashboard `/`, záznam `/zaznam`, quick entry `/api/quick_time_entry`, uprava záznamu `GET/POST /zaznam?edit_id=`, `GET /api/entry_exists`, `GET /api/dashboard_summary`, `GET /api/recent_presets`, `POST /api/undo_last`, `POST /voice-command`, `POST /voice-transcribe` – multipart audio → Groq Whisper → dry-run náhled, CSRF přes meta `csrf-token` v base.html), `employees`, `reports` (zálohy, reporty, audit, mazání `POST /zaznamy/smazat`, export CSV/PDF od–do), `excel` (upload/viewer/editor), `settings`, `configuration` (mapování buněk), `turnus` (turnusy `/turnusy`), `auth`.
- `services/` – doménová logika:
  - `main_service.save_time_entry` – centrální vstupní bod zápisu docházky (validace turnusu, záloha, audit, mirror do SQLite; `repeat_week` hromadný zápis celého pracovního týdne).
  - `main_service.build_dashboard_summary` – lehký souhrn dashboardu pro refresh bez reloadu (karty, výstrahy, data týdne).
  - `entry_edit_service` – `update_entry`/`delete_entry` (smazání SQLite řádku, čištění Excel buněk jen pokud jde o poslední zápis dne, audit `TIME_ENTRY_UPDATED`/`TIME_ENTRY_DELETED`).
  - `turnus_service` – CRUD turnusů (`data/turnusy.json`), `validate_date_for_entry`, `select_turnus_for_edit`.
  - `turnus_file_service` – správa turnusových Excel souborů (viz sekce 3).
  - `excel_week_service` – kopie listu `Týden` a zápis docházky do listů `Týden N`.
  - `excel_config_service` – dynamické mapování buněk z `config.json` (case-insensitive soubory i listy).
  - `settings_service` – `settings.json` (TTL cache 3 s, whitelist klíčů v `_merge_app_settings` – **nový klíč tam musí být**, jinak se při uložení zahodí!).
  - `excel_report_service`, `excel_view_service`, `zalohy_history_service`, `phase2_services` (audit/zálohy/statistiky), `voice_service` (podporuje `dry_run=True` náhled bez zápisu), `groq_whisper_service` (přepis audia přes Groq Whisper, jen stdlib urllib, klíč z env `GROQ_API_KEY`, bez klíče/limitu frontend padá na Web Speech API), `sync_service`, `auth_service`, `database` (metody `get_time_entry`/`delete_time_entry`/`recent_time_presets`), `export_service` (`summarize_entries`, `build_csv`/`build_pdf` s `daily_entries`/`period_label`).
- Excel manažeři (v kořeni):
  - `excel_manager.py` (`ExcelManager`) – zápis docházky do turnusového souboru, cache workbooků (`_SHARED_WORKBOOK_CACHE`, klíč = absolutní cesta), atomic save, `update_project_info`.
  - `zalohy_manager.py` (`ZalohyManager`) – list `ZÁLOHY` (zálohy zaměstnanců, 2 možnosti B6/D6).
  - `hodiny2025_manager.py` (`Hodiny2025Manager`) – měsíční evidence `excel/Hodiny2026.xlsx` (listy `MMhod26`, `MMcash26`), mirror po každém zápisu.
  - `employee_management.py` (`EmployeeManager`) – zaměstnanci, `data/employee_config.json`.
- `mcp_server.py` – MCP server (AI integrace, `requirements-mcp.txt`, SDK `mcp<2`); tenký HTTP wrapper nad `/api/v1/*` (16 nástrojů), env `HODINY_MCP_BASE_URL`/`HODINY_MCP_TOKEN`; nikdy nepřistupuje k Excelu přímo.
- `security.py` – `safe_excel_path`, CSRF; `performance_optimizations.py` – cache/timing; `utils/logger.py` – `setup_logger` (vždy používat).

## 3. Model „jeden soubor na turnus“ (klíčové!)

- **Šablona** `excel/Hodiny_Cap_vzor.xlsx` – výhradně read-only, nikdy se do ní nezapisuje; verzovaná v gitu (výjimka v `.gitignore`).
- **Založení turnusu** (`turnus_service.create_turnus`) → `shutil.copy2` šablony pod zámkem → soubor `Hodiny_Cap_{ISO týden startu}.xlsx`; název se uloží do záznamu turnusu (`file_name`) + `start_week`; přenesou se názvy možností záloh do B6/D6 listu ZÁLOHY.
- **Zápis docházky** jde výhradně do turnusového souboru (aktivního, nebo vybraného k úpravě přes `edit_turnus_id`).
- **Přejmenování** (`turnus_file_service.rename_turnus_file_if_needed`, voláno po každém zápisu):
  - jeden týden: `Hodiny_Cap_2.xlsx`
  - více týdnů: `Hodiny_Cap_2-3.xlsx` (start–max ISO týden)
  - přechod roku: `Hodiny_Cap_52-1_2027.xlsx` (rok jen když `max_year != start_year`)
  - max týden se počítá z listů `Týden N` + data v řádku 6 jako dvojice (ISO rok, týden) – `compute_max_week`
  - po přejmenování: invalidace workbook cache + synchronizace `file_name` v `turnusy.json` (`update_turnus_filename`) – **bez toho další zápis padá na FileNotFoundError**
- **Názvy listů pracovní doby:** `Týden N` (kopie listu `Týden` vždy hlubokou kopií; šablonový list `Týden` se nikdy nepřejmenovává).
- **Zámek bez turnusu:** bez aktivního ani vybraného turnusu jsou zápisy zamčené – `NO_TURNUS_MESSAGE = "Založte nebo vyberte turnus k úpravě."` (guard v `save_time_entry`, `ulozit_pracovni_dobu`, `ZalohyManager`); UI ukazuje banner s odkazem na `/turnusy` (založení nebo „Vybrat k úpravě“ uzavřeného turnusu).
- **Resolvování cílového souboru:** `turnus_file_service.resolve_edit_filename()` = `file_name` aktivního turnusu → jinak turnusu dle `edit_turnus_id` → jinak `None`. `ExcelManager`/`ZalohyManager` mají `active_filename` property + volitelný konstruktorový override (`active_filename=`, pro testy).

## 4. Mapování šablony Hodiny_Cap_vzor.xlsx

Detailní popis: `AUTORITATIVNI_SABLONA_HODINY_CAP.md`, `Popis_Hodiny_Cap.md`, `MAPOVANI_BUNEK_HODINY2025.md`; strojové mapování: `config.json` (read přes `excel_config_service`).

- **List `Týden`** (šablona pro kopie): B3/D3 merged = číslo týdne („Týden N“), B4 = popisek „NÁZEV PROJEKTU :“, I4 = merged I4:P4 slot názvu projektu, řádek 5 = názvy dnů, **řádek 6 = data B6–N6** (`Config.EXCEL_WEEK_DATE_ROW = 6`, sloupce 2–14 po dvou), řádek 7 = časy (příchod/odchod), řádek 8+ = zaměstnanci (A8 = jméno), P8 = `=SUM(B8:O8)`.
- **List `ZÁLOHY`** (`Config.EXCEL_ADVANCES_SHEET_NAME`, vždy case-insensitive): B6/D6 = názvy možností 1/2 (řeší nastavení, fallback „Option 1/2“), řádek 7 = hlavičky, A8+ = zaměstnanci, B8/D8 = částky EUR, C8/E8 = částky Kč, F8 = `=B8+D8`, G8 = `=C8+E8`, Z8 = datum, F5:F7/G5:G7 = merged €/Kč CELKEM.
- **Hodiny2026.xlsx:** listy `MMhod26`/`MMcash26` (měsíční mirror, spravuje `Hodiny2025Manager`).
- **Přepis záznamu:** `POST /api/quick_time_entry` a formulář `/zaznam` vracejí/vyžadují potvrzení při existujím zápisu (409 `requires_confirmation` + `confirm_overwrite`); existence zápisu se kontroluje přes `GET /api/entry_exists`.
- Undo posledního zápisu: info v session (`last_entry` s `entry_id` z SQLite), `POST /api/undo_last` (fallback mazání Excel buněk + audit `TIME_ENTRY_UNDO`).
- Zápisové cesty otevírají workbook s `data_only=False` (jinak openpyxl při uložení zničí vzorce!); čtecí/reportovací cesty read-only s `data_only=True`.

## 5. Datová schémata

- **`data/turnusy.json`** (`turnus_service`): `{ "active_turnus_id": "id|null", "edit_turnus_id": "id|null", "turnusy": [ { "id", "name", "firma", "mesto", "start_date" (RRRR-MM-DD), "end_date|null", "status": "active|closed", "created_at", "closed_at|null", "archive_file|null", "file_name": "Hodiny_Cap_*.xlsx", "start_week": int } ] }` – ukládání atomické, vždy přes `save_turnus_data`.
- **`data/settings.json`** (`settings_service`): `start_time`, `end_time`, `lunch_duration`, `preferred_employee_name`, `last_archived_week`, `advance_options` [2 názvy], `last_project_name`, `project_info` {name, start_date, end_date, firma, mesto}.
- **`data/employee_config.json`** (`EmployeeManager`): `zamestnanci`, `vybrani_zamestnanci`.
- **SQLite `data/hodiny.sqlite3`** (`services/database.py`): mirror docházky + popis práce; schéma jen `CREATE TABLE IF NOT EXISTS`, bez migrací.
- **`config.json`** (kořen): dynamické mapování buněk; `file` uvádí `"Hodiny_Cap.xlsx"` – porovnává se přes „rodinu šablony“ (`_file_matches`/_template_family), takže sedí na jakýkoli `Hodiny_Cap*` soubor.

## 6. Zámky, cache, race conditions

- `services/file_locks.py::EXCEL_FILES_LOCK` (RLock) – **všechny** Excel zápisy i read-modify-write cykly pod ním.
- Workbook cache `_SHARED_WORKBOOK_CACHE` (klíč = absolutní cesta): po externí změně/přejmenování souboru cache invalidovat (`invalidate_workbook_cache`, `ExcelManager.invalidate_workbook`), jinak stará instance přepíše nový soubor.
- Načítání `resolve_edit_filename()` používá lazy importy (záměr – break cyklického importu mezi `turnus_service` ↔ `turnus_file_service`).

## 7. Konvence

- Čeština v docstringech, komentářích, log hláškách, flash zprávách i dokumentaci.
- Logika ve `services/`, blueprinty tenké; logování výhradně přes `setup_logger` z `utils/logger.py`.
- Testy: `test_*.py` v kořeni; `@pytest.mark.integration` (reálné soubory přes `tmp_path` + monkeypatch `Config.*_PATH`) vs. `@pytest.mark.unit`; fixtures píšou vlastní `turnusy.json`/šablonu a nikdy nedotýkají `excel/` v repu.
- Po experimentech, které zapsaly do sledovaných runtime souborů: `git checkout -- excel data`.
- Po každém bodu: testy + flake8, update `opravy-todo.md` (`[x]` + „Poznámka po dokončení“), záznam přes `git add -A`.

## 8. Typické pasti (uvědomit si před úpravou)

1. **Vzorce v xlsx:** zápis přes `data_only=True` vzorce zničí – vždy `data_only=False` pro RW.
2. **Whitelist settings:** nový klíč do `settings.json` zapomeň přidat do `_merge_app_settings` → po prvním uložení zmizí.
3. **MergedCell:** zápis do merged buňky jen do levé horní (pomoc `_write_sheet_cell`/kontrola `isinstance(cell, MergedCell)`).
4. **Rodina souborů:** názvy `Hodiny_Cap*` se matchují přes rodinu, ne přes přesný název – přejmenování turnusového souboru nesmí rozbít mapování.
5. **TTL cache settings (3 s):** po přímém zápisu na disk (mimo service) volat `invalidate_settings_cache()`.
6. **Webhook `git reset --hard`:** sledované `excel/` a `data/` soubory se při deployi přepisují repem – runtime data, ne ukládat tam jedinečné věci bez vědomí o tom.
7. **Číslo týdne v názvu listu vs. ISO:** pro přechod roku vždy pracovat s dvojicí (ISO rok, týden), nikdy s holým číslem týdne.

## 9. Kde co hledat

| Téma | Soubor |
|---|---|
| Pracovní postup AI, eskalace, šablony promptů | `AI-INSTRUKCE.md` |
| Seznam úkolů / historie oprav | `opravy-todo.md` |
| Popis šablony Hodiny_Cap (bunky, význam) | `AUTORITATIVNI_SABLONA_HODINY_CAP.md`, `Popis_Hodiny_Cap.md` |
| Mapování Hodiny2026.xlsx | `MAPOVANI_BUNEK_HODINY2025.md` |
| Mapování buněk (strojové) | `config.json` |
| Uživatelský popis projektu | `README.md`, `PROJEKT_POTREBY_A_REFAKTOR.md` |
| Konstanty/cesty | `config.py` |
