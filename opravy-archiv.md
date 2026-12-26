# Archiv oprav a vylepšení – Hodiny (evidence pracovní doby)

Archivováno 2026-12-26 při rozdělení backlogu (audit HOD-01): všech 67 bodů je hotových, proto je celý původní `opravy-todo.md` převzat níže beze změny. Otevřené položky (aktuálně žádné) jsou v [opravy-todo.md](opravy-todo.md).

---

# Opravy a vylepšení – Hodiny (evidence pracovní doby)

Poslední aktualizace: 2026-12-26 (body 1–67 hotovo – bod 67: Groq Whisper přepis hlasových příkazů s fallbackem na Web Speech API; 157 testů + 1 skipped, flake8 čistý)
Legenda: [] nehotovo | [~] rozpracováno | [x] hotovo
Priority: P1 kritické | P2 důležité | P3 vylepšení

## Souhrn

Flask aplikace pro evidenci pracovní doby do Excelu je provozně funkční: všech 89 testů prochází, všech 15 hlavních rout vrací HTTP 200, aplikace se importuje a mapuje 56 rout. Hlavní rizika: (1) `requirements.txt` je v neřešitelném konfliktu verzí (instalace selhává), (2) neautentizovaný webhook endpoint spouští `git reset --hard` nad sledovanými runtime daty (Excel soubory i `data/*.json` jsou v gitu), což při deployi zahodí reálná data zapsaná aplikací, (3) paralelní zápisy do `Hodiny_Cap.xlsx` mimo sdílený zámek ExcelManageru a (4) obnova zálohy se tiše přepíše zastaralým workbookem z cache. Významná je i nesrovnalost hlasových příkazů s README (minuty času se zahazují, slovní formáty „od sedmi do šestnácti" nejsou podporovány).

## Body

1. [x] Opravit konflikt závislostí v requirements.txt (P1, typ: chyba kódu)

    Soubor/funkce: requirements.txt:4 (Werkzeug==3.0.1)

    Popis problému: Flask==3.1.1 vyžaduje Werkzeug>=3.1, ale requirements.txt pinuje Werkzeug==3.0.1. Příkaz `pip install -r requirements.txt` končí chybou `ResolutionImpossible` – čerstvá instalace projektu není možná (ověřeno v tomto sandboxu).

    Navržené řešení: Změnit pin na `Werkzeug==3.1.3` (nebo `Werkzeug>=3.1,<4`). Zkontrolovat kompatibilitu zbývajících pinů (click 8.1.7 je OK pro Flask 3.1).

    Ověření: `pip install -r requirements.txt` skončí bez chyby; `python -c "import flask; print(flask.__version__)"` vypíše 3.1.x; `python -m pytest -q` projde.

    Závislosti: žádné

    Poznámka po dokončení: requirements.txt:4 – pin změněn na `Werkzeug==3.1.3`. Ověřeno: `pip install -r requirements.txt` proběhl úspěšně (Flask 3.1.1, Werkzeug 3.1.3), `python -m pytest -q` = 89 passed.

2. [x] Zabezpečit GitHub webhook endpoint (P1, typ: bezpečnost)

    Soubor/funkce: app.py:163 (`github_webhook`), app.py:50 (výjimka z auth v `before_request_handler`)

    Popis problému: Endpoint `POST /webhook/github` je zcela neautentizovaný (before_request vrátí `None` pro všechny cesty `/webhook/`), neověřuje podpis `X-Hub-Signature-256` a spouští `git reset --hard` + restart WSGI. Kdokoli s dosahem na aplikaci může spustit deployment (reset na origin/main) a logovat výstup. Jde o unauthenticated remote trigger.

    Navržené řešení: (a) Načíst `GITHUB_WEBHOOK_SECRET` z proměnných prostředí; (b) ověřit HMAC-SHA256 podpis těla requestu pomocí `hmac.compare_digest`; (c) při neplatném podpisu vrátit 403; (d) pokud secret není nastaven, endpoint vrátí 503 (nikoli tiché provádění).

    Ověření: Test s pytest klientem – POST bez podpisu → 403, POST s platným podpisem vypočteným přes `hmac.new(secret, body, hashlib.sha256)` → 200/ignorováno dle eventu.

    Závislosti: žádné

    Poznámka po dokončení: app.py (`github_webhook`) – přidáno načtení `GITHUB_WEBHOOK_SECRET` z env, ověření HMAC-SHA256 podpisu z hlavičky `X-Hub-Signature-256` přes `hmac.compare_digest`; chybějící secret → 503, neplatný podpis → 403. Nový test Webhook soubor `test_webhook.py` (5 testů) – všechny prošly; plná sada testů viz ověření v bodě 3.

3. [x] Deployment nesmí přepisovat runtime data (git reset --hard nad sledovanými Excel/JSON daty) (P1, typ: chyba logiky)

    Soubor/funkce: app.py:191–202 (`github_webhook` – `git reset --hard origin/main`); git index: `excel/*.xlsx`, `data/settings.json`, `data/employee_config.json`, `data/turnusy.json`

    Popis problému: Runtime soubory, do kterých aplikace průběžně zapisuje (Hodiny_Cap.xlsx, Hodiny2026.xlsx, týdenní soubory, settings.json), jsou sledované v gitu (byly přidány i proti `.gitignore` pravidlu `*.xlsx`). Webhook provede `git reset --hard origin/main`, takže každý deploy tiše SMAŽE všechna data zapsaná aplikací od posledního commitu. Navíc commit „track and update settings, employee config and turnusy in git" (9aae0df) závazně sleduje soubory, které `.gitignore` má ignorovat – stav je nekonzistentní.

    Navržené řešení: Vyjmout runtime data ze sledování (`git rm --cached excel/*.xlsx data/*.json`, ponechat lokální kopie) a v `.gitignore` je výslovně vyjmenovat; sledovat jen šablonu/vzor. Webhook ponechat pouze pro kód (reset už data nepřepíše, protože nebudou v repu). Alternativa: webhook udělá `git stash` + `git pull --rebase` + `git stash pop` – nedoporučeno, konflikty při deployi.

    Ověření: `git ls-files | grep -E '^(data|excel)/'` neobsahuje runtime xlsx a runtime JSON; ruční zápis do Excelu → `git status` nezobrazuje změnu; deploy nezmění obsah `excel/Hodiny_Cap.xlsx`.

    Závislosti: 2

    Poznámka po dokončení: `git rm --cached` pro excel/Hodiny2025.xlsx, Hodiny2026.xlsx, Hodiny_Cap.xlsx, Hodiny_Cap_Tyden_38.xlsx, Hodiny_Cap_Tyden_40.xlsx a data/settings.json, employee_config.json, turnusy.json (lokální soubory zůstávají). `.gitignore` nyní výslovně vyjmenovává runtime JSON. Ve sledování zůstaly jen excel/MMcash26_v2.md a MMhod26_v2.md. Webhook (git reset --hard) už runtime data nepřepíše, protože nejsou v repu.

4. [x] Obnova zálohy je přepsána zastaralým workbookem z cache ExcelManageru (P1, typ: chyba logiky)

    Soubor/funkce: blueprints/reports.py:262–267 (`backups`, akce `restore`); excel_manager.py:279–290 (`close_cached_workbooks`); app.py:119–123 (`teardown_request`)

    Popis problému: `restore_backup()` přepíše `Hodiny_Cap.xlsx` na disku, ale `g.excel_manager` drží starý workbook v `_workbook_cache`. Po skončení requestu `teardown_request` → `close_cached_workbooks()` atomicky uloží zastaralý obsah cache zpět nad právě obnovený soubor. Obnova zálohy se tím ztratí. Totéž hrozí po uploadu/overwrite (`upload_confirm`) – načtené workbooky v cache už neodpovídají novému souboru.

    Navržené řešení: V route `backups` po úspěšné akci `restore` (a v `upload_file`/`upload_confirm` po přepsání) zavolat `g.excel_manager.close_cached_workbooks()`, ideálně přes novou metodu `invalidate_workbook(filename)` která jen zahodí cache záznam bez ukládání. Pro `ZalohyManager`/`Hodiny2025Manager` (bez cache) není třeba.

    Ověření: Nový pytest test: vytvoř workbook se znakem A, ulož, uprav buňku (zaplní cache), vytvoř zálohu s hodnotou B, obnov zálohu, přečti soubor z disku – musí obsahovat B i po ukončení requestu (test přes `app.test_client()`).

    Závislosti: žádné

    Poznámka po dokončení: excel_manager.py – nová metoda `invalidate_workbook(filename)` (zahodí cache záznam bez ukládání, pod `self._file_lock`). Zavoláno v blueprints/reports.py (`backups`, akce `restore`), blueprints/excel.py (`upload_file` po `save_uploaded_file` a `upload_confirm` po `confirm_overwrite`). Nový test soubor `test_cache_invalidation.py` (3 testy včetně route testu přes `app.test_client()`): obnovená záloha hodnota „A“ přežije teardown requestu. Plná sada: 97 passed.

5. [x] Sjednotit zápisy do Hodiny_Cap.xlsx pod společný zámek (race condition) (P1, typ: chyba logiky)

    Soubor/funkce: zalohy_manager.py:87–100 (`_get_active_workbook`/`_save_workbook`), hodiny2025_manager.py (`zapis_vydaje`); vs. excel_manager.py:63–105 (`_get_workbook` cache) a app.py:119 (`teardown` save)

    Popis problému: `ZalohyManager` i `Hodiny2025Manager` si otevírají `Hodiny_Cap.xlsx` vlastním `load_workbook()` a ukládají ho, bez sdíleného zámku s `ExcelManager`, který tentýž soubor drží otevřený v `_workbook_cache` a ukládá ho při teardown requestu. Dva requesty nebo kombinace „záloha + záznam času" mohou vést ke ztrátě zápisu (poslední save přepíše cizí změny). Každý request navíc vytváří nové instance manažerů (v logu smoke testu se manažery tvoří 2–3× per request), takže instanční `RLock` chrání jen uvnitř jedné instance.

    Navržené řešení: Zavést modulový sdílený zámek (např. `threading.RLock` v novém `services/file_locks.py` nebo file lock na úrovni souboru `flock`) a použít ho ve všech třech manažerech pro open/read/save `Hodiny_Cap.xlsx`. Dlouhodobě přesunout i `ZalohyManager` na cache `ExcelManageru`.

    Ověření: Nový test: dvě vlákna s `app.test_client()` provedou souběžně `/api/quick_time_entry` a `/zalohy` POST; po dokončení obsah souboru obsahuje oba zápisy (součet záznamů = 2).

    Závislosti: žádné

    Poznámka po dokončení: Nový `services/file_locks.py` s modulovým `EXCEL_FILES_LOCK` (RLock). ExcelManager používá modulový zámek + sdílenou workbook cache (`_SHARED_WORKBOOK_CACHE`) a nový veřejný context manager `workbook()`. ZalohyManager přijímá `excel_manager` (app.py předává `g.excel_manager`) a zapisuje hlavní i týdenní soubory přes sdílenou cache (atomické ukládání pod zámkem); fallback bez cache zůstává pod zámkem. Hodiny2025Manager zapisuje `zapis_vydaje`/`zapis_pracovni_doby` pod zámkem. Navíc opraveno: `ulozit_pracovni_dobu` (týdenní soubor) ukládá atomicky přes `_atomic_save` pod zámkem, `get_or_create_weekly_file` vytváří soubor pod zámkem, `save_turnus_data` zapisuje atomicky (torn read při souběžném vytvoření turnusy.json). Nový test `test_file_locks.py` (2 testy, včetně souběžného zápisu /api/quick_time_entry + /zalohy ze dvou vláken – oba zápisy přežijí). Plná sada 99 passed (13 opakovaných běhů bez flaku).

6. [x] Hlasové příkazy: zachovat minuty času a podporovat formáty slíbené v README (P1, typ: chyba funkce)

    Soubor/funkce: utils/voice_processor.py:141–152 (`_extract_time`); README.md sekce „Hlasové/textové příkazy"

    Popis problému: Regexy zachytí `7:30–16:45`, ale výsledek se formátuje jako `{start:02d}:00` – minuty se tiše ZAHAZÍ (zapsáno 07:00–16:00). Dále README slibuje podporu „od 7 do 17" (bez dvojtečky) i slovní čísla „od sedmi do šestnácti" – `_extract_time` podporuje jen formát `H:MM`, takže běžné diktování „od 7 do 16" selže s chybou „Chybí čas začátku nebo konce".

    Navržené řešení: Přepsat `_extract_time`: (a) zachytávat minuty (`f"{start:02d}:{m1:02d}"`); (b) přidat vzor `od\s+(\d{1,2})\s+do\s+(\d{1,2})\b` pro celé hodiny; (c) přidat mapu slovných číslovek (sedmi…osmnácti) pro vzor `od\s+(slovo)\s+do\s+(slovo)`. Validovat rozsahy 0–23 h / 0–59 min.

    Ověření: Rozšířit/unit testy: „od 7:30 do 16:45" → 07:30/16:45; „od 7 do 16" → 07:00/16:00; „od sedmi do šestnácti" → 07:00/16:00; „od 7 do 7:30" -> chyba/validní dle pravidel. `python -m pytest -q` projde.

    Závislosti: žádné

    Poznámka po dokončení: utils/voice_processor.py – přepsána `_extract_time`: (a) minuty se zachovávají (`od 7:30 do 16:45` → 07:30/16:45, i formát `7:30-16:45`); (b) nový vzor pro celé hodiny `od 7 do 16`; (c) nový vzor pro kombinaci `od 7 do 7:30`; (d) mapa slovných číslovek (nula…osmnácti) pro `od sedmi do šestnácti`; validace rozsahů 0–23 h / 0–59 min přes `_is_valid_time`. Nový test soubor `test_voice_processor.py` (6 unit testů). Plná sada: 105 passed; flake8 na upravených souborech bez nových varování.

7. [x] Dashboard: duplicitní výpočet kalendáře a špatný týdenní součet při překladu měsíce (P2, typ: chyba logiky)

    Soubor/funkce: services/main_service.py:50–76 (`build_dashboard_context`)

    Popis problému: (a) `generate_calendar_data` je voláno dvakrát se stejnými argumenty (proměnné `month_data` a `week_data`) – dvojnásobná práce při každém načtení homepage. (b) `week_hours` se počítá pouze z dat aktuálního měsíce; když týden překlápí dva měsíce, dny z druhého měsíce se nezapočítají (a dny z překrývajícího se minulého měsíce také ne). (c) Celý blok je v `try/except Exception: excel_exists = False` bez logování – chyby (např. poškozený workbook) se tiše zahodí a UI jen zobrazí „Excel neexistuje".

    Navržené řešení: Volat `generate_calendar_data` jen jednou a výsledek použít pro obě sumace; týdenní součet počítat z denních dat posledních ~7 dnů (nebo z ISO týdne napříč měsíci – načíst i sousední měsíc, když ISO týden spadá do dvou); nahradit `except Exception` za logování `logger.exception(...)`.

    Ověření: Unit test se stubem ExcelManager: kalendář obsahuje 30.6. a 1.7., týden ISO 27 – `week_hours` zahrnuje oba dny; chybějící soubor zaloguje chybu (caplog).

    Závislosti: žádné

    Poznámka po dokončení: services/main_service.py – `generate_calendar_data` voláno jen jednou; nová funkce `_week_hours_across_months` počítá ISO týden napříč měsíci (dopočte chybějící sousední měsíc s vlastním ošetřením chyb); holé `except Exception` nahrazeno `logger.exception`. Nový test `test_dashboard_service.py` (3 testy).

8. [x] Odstranit zápis do Excelu a přetěžování při každém GET requestu (P2, typ: vylepšení)

    Soubor/funkce: app.py:53–115 (`before_request_handler`); excel_manager.py:385 (`update_project_info` – jen nastaví atribut, ale cache se uloží při teardown)

    Popis problému: Smoke test ukázal, že i čistě čtecí GET (/, /statistics, …) modifikuje sledované soubory (`excel/Hodiny_Cap.xlsx`, `data/settings.json` – změřeno přes `git status`). Důvody: `before_request` na každý request vytváří 4 nové manažery, čte settings z disku a zapisuje je do session, `update_project_info` naplní cache workbook, který teardown uloží, a `cleanup_old_data()` běží per request. Vede k I/O zátěži, „špinavému" gitu a riziku konfliktů (viz bod 5).

    Navržené řešení: (a) Instancovat manažery jednou (app-level, ne per-request) a držet je v `g` jen jako referenci; (b) `update_project_info` volat jen při změně turnusu/settings (porovnat s `current_project_name`), ne každý request; (c) `session["settings"]` číst z `load_app_settings()` bez zápisu do session; (d) `cleanup_old_data()` volat časovačem/raré (např. jednou za N minut) místo per request.

    Ověření: `app.test_client().get("/")` 3× → `git status --short` prázdný; log neobsahuje opakované „inicializován" řádky per request; `python -m pytest -q` projde.

    Závislosti: 5

    Poznámka po dokončení: app.py `before_request` – sdílené Excel manažery přes `_get_shared_excel_managers()` (cache key = `str(Config.EXCEL_BASE_PATH)`, kompatibilní s testy patchujícími Config); `session["settings"]` zapsán jen při skutečné změně; `update_project_info` volán jen při změně názvu projektu; `cleanup_old_data()` přes `_run_cleanup_old_data_if_due()` (max. jednou za 5 minut). Ověřeno: 3× GET `/` nezanechává změny v `excel/` ani `data/` (`git status --short` prázdný).

9. [x] Opravit open redirect v /auth/login (P2, typ: bezpečnost)

    Soubor/funkce: blueprints/auth.py:29 (`redirect(request.args.get("next") or url_for("main.index"))`)

    Popis problému: Parametr `next` se použije bez validace – URL `https://podvodnik.example/…` po přihlášení přesměruje mimo aplikaci (klasický open redirect).

    Navržené řešení: Použít `werkzeug.urls.url_has_allowed_host_and_scheme(next, request.host)`; při neplatné hodnotě přesměrovat na `url_for("main.index")`.

    Ověření: Test: GET `/auth/login?next=https://evil.com` s platným POST přihlášením → Location začíná `/` (nikoli evil.com).

    Závislosti: žádné

    Poznámka po dokončení: blueprints/auth.py – nová funkce `_is_safe_redirect_url` (povolí jen relativní cesty; `url_has_allowed_host_and_scheme` už neexistuje ve Werkzeug 3.1, proto lokální kontrola přes `urllib.parse.urlsplit`). Neplatné `next` → redirect na index. Nový test `test_auth_redirect.py` (2 testy: blokace evil.com, zachování lokální cesty).

1

10. [x] Povinný/perzistentní SECRET_KEY v produkci (P2, typ: bezpečnost)

    Soubor/funkce: config.py:12 (`SECRET_KEY = os.environ.get("SECRET_KEY", secrets.token_hex(32))`)

    Popis problému: Bez nastavené proměnné prostředí se klíč generuje náhodně při importu modulu. Pod gunicornem s více workery má každý worker jiný klíč → session/CSRF tokeny náhodně neplatí (občasné chyby 400 „Neplatný CSRF token"). Při restartu se odhlší všichni uživatelé. Na PythonAnywhere se klíč posílá v cookie chráněný náhodným klíčem – existuje riziko, že se nikde nastavený nemá.

    Navržené řešení: V produkci (IS_PYTHONANYWHERE nebo DEBUG=False) vyžadovat env `SECRET_KEY` a při chybějícím klíči zalogovat chybu / selhat startup; pro lokální dev ponechat fallback. Dokumentovat nastavení v README.

    Ověření: Start s `IS_PYTHONANYWHERE=1` a bez `SECRET_KEY` → jasná chyba v logu; se dvěma gunicorn workery funguje login+POST formulář bez chyby CSRF.

    Závislosti: žádné

    Poznámka po dokončení: config.py – `SECRET_KEY` z env `_ENV_SECRET_KEY`, nový příznak `SECRET_KEY_IS_PERSISTENT`; app.py – `warn_if_unstable_secret_key()` zaloguje ERROR při nestabilním klíči (produkce bez env SECRET_KEY). README doplněno o nastavení SECRET_KEY i GITHUB_WEBHOOK_SECRET. Ověřeno 2 novými testy v test_webhook.py (celkem 7).

11. [x] Retence automatických záloh (P2, typ: chybějící funkce)

    Soubor/funkce: services/main_service.py:100–105 (`save_time_entry` → `create_backup` „before_entry"); services/phase2_services.py:117–127 (`create_backup`)

    Popis problému: Před každým zápisem pracovní doby se vytvoří nová timestampovaná kopie Excelu v `backups/` a nic se nemaže – složka rohne neomezeně (při denním zapisování stovky souborů ročně, každý kopie celého workbooku).

    Navržené řešení: Po `create_backup` spustit `prune_backups(backup_dir, keep=50)` (smazat nejstarší `*_before_entry*` nad limit, manuální zálohy `*_manual*` a `*_before_restore*` zachovat nebo limitovat zvlášť). Zavolat z `save_time_entry` a `backups` route.

    Ověření: Test: vytvořit 60 falešných záloh s upravenými mtime → po zápisu zbývá max 50 `before_entry` souborů; `backups/` GET stránka funguje.

    Závislosti: žádné

    Poznámka po dokončení: services/phase2_services.py – nová `prune_backups(backup_dir, keep=50, reason="before_entry")` (maže nejstarší `*_before_entry*` nad limit). Voláno z `save_time_entry` (main_service) po `create_backup` a z route `backups` (create) v blueprints/reports.py. Test přidán do test_phase2.py.

12. [x] Přidat CI pipeline (pytest + flake8) (P2, typ: chybějící funkce)

    Soubor/funkce: chybí `.github/workflows/` (není v repu); pytest.ini, setup.cfg existují

    Popis problému: Projekt má 89 testů a lint konfiguraci, ale žádné CI – regrese se odhalují jen ručně. (Pozn.: po opravě bodu 14 bude flake8 čistý a lze ho zařadit do CI jako povinný.)

    Navržené řešení: Vytvořit `.github/workflows/ci.yml`: Python 3.12, `pip install -r requirements.txt`, `python -m pytest -q`, `python -m flake8` (konfigurace už je v setup.cfg). Spouštět na push i PR do main.

    Ověření: Workflow na GitHubu zezelená; failing test workflow zčervená (vyzkoušet naschvál lokálně stejnými příkazy).

    Závislosti: 1, 14

    Poznámka po dokončení: Nový `.github/workflows/ci.yml` – Python 3.12, `pip install -r requirements.txt`, `python -m flake8`, `python -m pytest -q`; spouští se na push i PR do main. Lokálně ověřeno stejnými příkazy (flake8 0 varování, 115 passed).

13. [x] Sjednotit duplicitní načítání dynamické konfigurace (P3, typ: vylepšení)

    Soubor/funkce: hodiny2025_manager.py:88–100 (`_load_dynamic_config`, `_get_cell_coordinates`, `_sheet_matches`) vs. services/excel_config_service.py:27–96

    Popis problému: `Hodiny2025Manager` má vlastní kopii čtení `config.json` a vlastní pravidlo `_sheet_matches` (speciální pravidlo pro „hod" listy), které se liší od verze v `excel_config_service` (pravidlo pro „Týden" listy). Dvě kopie logiky se budou rozcházet při úpravách konfigurace.

    Navržené řešení: Převést `Hodiny2025Manager` na `services.excel_config_service` (přidat do `_sheet_matches` i pravidlo pro „hod" listy jako parametr), vlastní kopie smazat.

    Ověření: `python -m pytest -q` (test_hodiny2025_manager.py) projde; záloha se zapisuje do Hodiny2026.xlsx stejně jako předtím (integrační test test_zalohy_manager.py).

    Závislosti: žádné

    Poznámka po dokončení: hodiny2025_manager.py – `_get_cell_coordinates` deleguje na `services.excel_config_service.get_configured_cells(..., dynamic_rule="monthly_hod")`; vlastní `_load_dynamic_config`/`_sheet_matches` smazány; `_sheet_matches` v service rozšířena o parametr `dynamic_rule`. Odstraněny nepoužité importy (`json`, `coordinate_to_tuple`). Testy prošly.

14. [x] Vyčistit flake8 varování (39× hodiny2025_manager, drobnosti v testech) (P3, typ: vylepšení)

    Soubor/funkce: hodiny2025_manager.py (E221/E241/E128/E501/W293, F841 `last_row` ř. 223), test_turnus_routes.py:51 (F841), test_turnus_service.py:4,7 (F401), blueprints/reports.py:117 (E501), zalohy_manager.py, services/zalohy_history_service.py, services/turnus_service.py, services/main_service.py, services/excel_view_service.py, services/phase2_services.py

    Popis problému: `flake8` (konfigurace v setup.cfg, dle PROJEKT_POTREBY_A_REFAKTOR.md dříve čistý) nyní hlásí 53 varování, převážna část v hodiny2025_manager.py (vícenásobné mezery u operátorů, dlouhé řádky, mrtvá proměnná `last_row`).

    Navržené řešení: Spustit `black --line-length 120 hodiny2025_manager.py` + ručně odebrat nepoužité importy/proměnné v testech; opravit E501 v blueprints/reports.py:117.

    Ověření: `python -m flake8` vrátí 0 varování; `python -m pytest -q` projde.

    Závislosti: žádné

    Poznámka po dokončení: `black --line-length 120 hodiny2025_manager.py` + ruční opravy E501/W293/W391/E302/F841/F401 v app.py, blueprints/reports.py, services (excel_view_service, excel_week_service, turnus_service, zalohy_history_service, phase2_services), zalohy_manager.py a testech. `python -m flake8` = 0 varování, `python -m pytest -q` projde.

15. [x] EmployeeManager: sdělit důvod odmítnutí a odstranit nepoužitý validační regex (P3, typ: chyba funkce)

    Soubor/funkce: employee_management.py:97–112 (`pridat_zamestnance`, `_validate_employee_name`); config.py:45 (`EMPLOYEE_NAME_VALIDATION_REGEX`)

    Popis problému: `pridat_zamestnance` vrací jen `False` bez rozlišení, zda zamítl duplicitu, nebo neplatné jméno – UI nemůže zobrazit konkrétní důvod (blueprints/employees.py tak hlásí generickou chybu). `Config.EMPLOYEE_NAME_VALIDATION_REGEX` je definovaný, ale nikde nepoužitý (mrtvá konfigurace) a `_validate_employee_name` číslice pozná jen ručně.

    Navržené řešení: Nechat `ValueError` propagovat z `_validate_employee_name` (zachytit až v blueprintu s flash zprávou) a duplicitu hlásit vlastní zprávou; regex buď začít používat v `_validate_employee_name`, nebo odstranit z config.py.

    Ověření: Test: přidání zaměstnance s číslicí vrátí konkrétní hlášku, duplicita druhou hlášku; UI /zamestnanci POST zobrazí flash s důvodem.

    Závislosti: žádné

    Poznámka po dokončení: employee_management.py – `pridat_zamestnance` bez try/except: duplicita → `ValueError("Zaměstnanec '...' už v evidenci existuje.")`, neplatné jméno → `ValueError("Neplatné jméno zaměstnance. Jméno musí mít 2–100 znaků bez číslic.")`; `_validate_employee_name` používá `re.fullmatch(Config.EMPLOYEE_NAME_VALIDATION_REGEX, ...)` doplněný o explicitní kontrolu číslic (regex `\w` je zahrnuje, proto by "Jan2" jinak prošel). blueprints/employees.py – flash success při přidání, ValueError zachycen v blueprintu. Nové testy v test_employee_management.py (celkem 6).

16. [x] Opravit rozbitý odkaz v README (P3, typ: vylepšení)

    Soubor/funkce: README.md (odkaz na AUTORITATIVNI_SABLONA_HODINY_CAP.md s absolutní cestou `/home/cowley/Dokumenty/projekty/hodiny/...`)

    Popis problému: Odkaz míří na absolutní lokální cestu konkrétního počítače; v repozitáři je soubor vedle README, takže relativní odkaz funguje všude.

    Navržené řešení: Změnit na `[AUTORITATIVNI_SABLONA_HODINY_CAP.md](AUTORITATIVNI_SABLONA_HODINY_CAP.md)`.

    Ověření: Otevřít README na GitHubu – odkaz vede na soubor v repu.

    Závislosti: žádné

    Poznámka po dokončení: README.md – odkaz na AUTORITATIVNI_SABLONA_HODINY_CAP.md změněn na relativní cestu.
17. [x] Webhook deploy nesmí přepsat runtime data verzí z repozitáře (P1, typ: chyba logiky)

    Soubor/funkce: app.py (`github_webhook` – `git fetch` + `git reset --hard origin/main`)

    Popis problému: Uživatel hlásil, že po každém pushi se v aplikaci vrátí stará verze seznamu zaměstnanců a vybraných zaměstnanců. Příčina: `main` v repozitáři (před sloučením PR #17) stále sleduje `data/employee_config.json`, `data/settings.json`, `data/turnusy.json` i runtime Excel soubory a webhook provede `git reset --hard origin/main`, který pracovní adresář serveru přepíše verzí z gitu – ruční úpravy na webu se tak každým deploiem ztratí. Navíc i po sloučení PR #17 (odstranění sledování) by první reset --hard nesledované soubory z pracovního adresáře smazal.

    Navržené řešení: Webhook před resetem zazálohuje runtime soubory sledované v HEAD (`git ls-files -- data excel`, přípony .json/.xlsx) do `.runtime_backup/` a po resetu je obnoví nad pracovní adresář. Po sloučení PR #17 soubory zůstanou nesledované (ignorované .gitignorem) a další resety se jich už nedotknou.

    Ověření: Nové testy `test_webhook_deploy.py` (5 testů: výběr sledovaných runtime souborů, zachování obsahu po smazání a obnově, přeskočení neexistujících souborů, restore bez zálohy, `.runtime_backup/` ignorován gitem). `python -m pytest -q` = 120 passed; `python -m flake8` čistý. Produkční ověření: push do main → obsah `data/*.json` a `excel/*.xlsx` na serveru zůstane beze změny.

    Závislosti: 2, 3

    Poznámka po dokončení: app.py – nové `_tracked_runtime_files`, `_backup_runtime_data`, `_restore_runtime_data`; `github_webhook` před fetch zálohuje a po resetu obnoví runtime data. `.gitignore` doplněn o `.runtime_backup/`. Finální vyřešení pro produkci vyžaduje sloučení PR #17 do main (odstranění runtime dat ze sledování).

---

## 🔴 Kritické (audit 2026-12-02)

18. [x] [Bug]
    Soubor/funkce: templates/record_time.html (řádky 86–88) + blueprints/main.py::record_time
    Popis problému: Formulář záznamu času obsahuje pole `work_description` (popis práce), ale route `record_time` ho nikdy nepřečte a `save_time_entry` ho nepředává. Uživatel vyplní popis, ten se tiše zahodí – data se ztrácejí. `ExcelManager.ulozit_pracovni_dobu` parametr `work_description` (a `category`) podporuje, jen se k němu cesta ztratí.
    Navržené řešení: V `record_time` načíst `request.form.get("work_description")` (a volitelně `category`), vést parametr přes `save_time_entry` až do `ulozit_pracovni_dobu`, a zobrazit popis i v přehledu dne/kalendáři.
    Ověření: Nový test – zápis s popisem se objeví v Excelu/přehledu; zápis bez popisu funguje dál.
    Závislosti: nic

    Poznámka po dokončení: `save_time_entry` (services/main_service.py) má nový parametr `work_description=""` – route `record_time` ho načte z formuláře (strip) a předává; API vrstva (`services/api_service.py`) mapuje `notes` → `work_description`. Popis se předává do `ExcelManager.ulozit_pracovni_dobu(work_description=...)` (týdenní i aktivní workbook) a zapisuje se do audit logu (TIME_ENTRY_CREATED). Volný den popis také přijímá. Pozn.: vrstva `write_time_entry_to_sheet` popis zatím jen loguje – zápis do konkrétní buňky šablony i zobrazení v přehledu vyžaduje mapování v config.json (viz nový bod 41). Ověření: `python -m pytest -q` = 121 passed (nový test `test_save_time_entry_passes_work_description_to_excel`), `python -m flake8` čistý, smoke POST /zaznam → 200.

19. [x] [Bug]
    Soubor/funkce: templates/zalohy.html (ř. 254) + blueprints/reports.py::zalohy
    Popis problému: Šablona iteruje `advance_history`, který route nikdy nepředá (ověřeno: GET /zalohy → 200, ale tabulka historie trvale ukazuje „Žádná historie nebyla nalezena"). Zároveň GET filtr `filter_employee` ze selectu route nikdy nečte – výběr zaměstnance nemá žádný efekt.
    Navržené řešení: V `reports.zalohy` načíst historii předloh (např. přes `zalohy_manager`) a předat ji jako `advance_history`; aplikovat filtr `filter_employee` na výběr. Pokud historie neexistuje, odstranit blok ze šablony místo falešného prázdného stavu.
    Ověření: Test GET /zalohy obsahuje záznamy historie; filtr zaměstnance změní výpis.
    Závislosti: nic


    Poznámka po dokončení: Historie záloh (`advance_history`) se nyní načítá z audit logu (`load_records("zaloha")`) a GET filtr `filter_employee` se aplikuje (case-insensitive substring) + předvyplní v inputu. Test `test_zalohy_shows_advance_history_and_filters`.

20. [x] [Bug/UX]
    Soubor/funkce: templates/base.html (ř. 48) + static/modern-enhancements.js (ř. 50–74)
    Popis problému: Tlačítko `#theme-switcher` v hlavičce nemá v JS žádný binding (mrtvý prvek – kliká a nic se neděje). Zároveň `modern-enhancements.js` programově vytváří a připojuje k `<body>` vlastní duplicitní přepínač motivu. Uživatel vidí dvě tlačítka, jedno nefunkční.
    Navržené řešení: Navázat ThemeManager na `#theme-switcher` v base.html a programové vkládání duplicitního tlačítka odstranit (nebo naopak sloučit do jednoho prvku v šabloně).
    Ověření: Klik na tlačítko v hlavičce přepne motiv, na stránce je jen jeden přepínač.
    Závislosti: nic


    Poznámka po dokončení: ThemeManager se naváže na existující `#theme-switcher` v base.html (klik + keydown); programové vytváření tlačítka zůstává jen jako fallback pro stránky bez hlavičky.

21. [x] [Bug]
    Soubor/funkce: blueprints/reports.py::_report_filters + route statistics
    Popis problému: `_report_filters` vyhazuje ValueError při nevalidním vstupu (ověřeno: GET /statistics?month=abc → 500, ?month=13 → 500). Route chybu nechytá, takže uživatel dostane interní chybu serveru místo flash hlášky nebo přesměrování. Správný vzor už existuje u /calendar (302 při ?month=13).
    Navržené řešení: Zavést vzor jako v kalendáři – validovat month/year, při nevalidním vstupu `flash("Neplatný měsíc.")` + `redirect` na defaultní zobrazení. Ošetřit ve všech routách využívajících `_report_filters` (statistics, calendar i případné další).
    Ověření: GET /statistics?month=abc i ?month=13 vrací 200/302 s flash hláškou, nikdy 500.
    Závislosti: nic


    Poznámka po dokončení: `statistics` validuje výstup `_report_filters` + `dt.date(year, month, 1)`; nevalidní vstup → flash „Neplatný měsíc nebo rok.“ + 302 (test `test_statistics_invalid_month_redirects`).

22. [x] [Security]
    Soubor/funkce: static/voice-handler.js (ř. 139–175)
    Popis problému: Výsledek hlasového příkazu se vkládá do `innerHTML` bez escapování (`data.original_text`, `data.error`, rozpoznané entity). Uživatelem/SLU generovaný text se tak dostane do DOM jako HTML – riziko XSS.
    Navržené řešení: Všechna dynamická data vkládat jako `textContent`, nebo zavést helper `escapeHtml()` a používat ho pro každý interpolovaný řetězec.
    Ověření: Test – odezva s textem `<img src=x onerror=alert(1)>` se zobrazí jako text, nespustí skript.
    Závislosti: nic


    Poznámka po dokončení: Nový `escapeHtml()` v voice-handler.js; všechny interpolované hodnoty (entity, chyba, original_text, stats) jsou escapované.

23. [x] [Race condition / Data integrity]
    Soubor/funkce: employee_management.py::save_config (+ services/settings_service.save_app_settings, services/excel_metadata_service.save_metadata)
    Popis problému: JSON configy se ukládají `open(..., "w")` – neatomický zápis (při pádu vznikne prázdný/poškozený soubor) a bez zámku. `EmployeeManager` se navíc vytváří **na každý request** (before_request_handler), zatímco Excel manažery jsou sdílené – dva paralelní requesty mohou přepsat změny druhého (lost update).
    Navržené řešení: (a) sdílet `EmployeeManager` stejným mechanismem jako Excel manažery v `_get_shared_excel_managers()`, (b) ukládat přes dočasný soubor + `os.replace()` (atomický zápis) pod existujícím zámekem (services/file_locks.py), (c) aplikovat stejný vzor i na save_app_settings a save_metadata.
    Ověření: Test se dvěma vlákny provádějícími paralelní úpravy zaměstnanců – obě změny přetrvají; test přerušeného zápisu neponechá poškozený JSON.
    Závislosti: nic


    Poznámka po dokončení: `EmployeeManager` je sdílený per `data/` cesta (app.py, `_get_shared_employee_manager`), `save_config` zapisuje atomicky (tmp + `os.replace()`) pod `threading.RLock`; nová `set_preferred_employee()` synchronizuje výběr; webhook po obnově runtime dat resetuje sdílené instance. Atomický zápis i v `settings_service.save_app_settings` a `excel_metadata_service.save_metadata`. Testy: atomický zápis bez .tmp souboru a 8 paralelních zápisů neztratí zaměstnance.

## 🟡 Doporučené (audit 2026-12-02)

24. [x] [UX]
    Soubor/funkce: employee_management.py::upravit_zamestnance_podle_jmena / smazat_zamestnance_podle_jmena
    Popis problému: Obě funkce při neúspěchu (jméno nenalezeno) vrací `False` bez flash hlášky – uživatel klikne na „Uložit/Smazat“ a nic se nestane, žádná zpětná vazba.
    Navržené řešení: Vracet rozlišený výsledek (nenalezeno vs. chyba) a v route zobrazit `flash("Zaměstnanec „X“ nebyl nalezen.", "warning")` + přesměrování.
    Ověření: Úprava/smazání neexistujícího jména zobrazí srozumitelnou hlášku.
    Závislosti: 23


    Poznámka po dokončení: Edit/mazání zaměstnanců zobrazují success/warning flash; `upravit_zamestnance_podle_jmena` propaguje ValueError (validační chyby viditelné v UI místo ticha).

25. [x] [DRY/Architektura]
    Soubor/funkce: blueprints/main.py, api_endpoints.py, blueprints/excel.py (přímé `Hodiny2025Manager(...)` na 3 místech)
    Popis problému: Manažer se instancuje přímo na více místech místo použití sdílených instancí z `app.py::_get_shared_excel_managers()` – nekonzistentní s běžnou architekturou, duplikuje konfiguraci a drahé otevírání workbooků.
    Navržené řešení: Vystavit `get_hodiny_manager()` helper vedle stávajících getterů sdílených manažerů a nahradit všechna přímá volání.
    Ověření: `grep -rn "Hodiny2025Manager("` najde instancování jen v app.py/produkcích manažerů; 120 testů prochází.
    Závislosti: nic


    Poznámka po dokončení: reports.py používá sdílený `g.hodiny2025_manager`; synchronizace v `zalohy_manager` jde přes `excel_manager.hodiny2025_manager` s fallbackem `_create_hodiny_manager()`.

26. [x] [Dead code]
    Soubor/funkce: static/nastaveni.js (854 řádků) + static/sw.js (STATIC_ASSETS)
    Popis problům: `nastaveni.js` není načten v žádné šabloně (funkční nastavení obstarává `nastaveni-*.js`/nastaveni.js v jiné variantě) – 854 řádků mrtvého kódu; navíc je v `sw.js` v seznamu STATIC_ASSETS, takže se zbytečně předcachuje.
    Navržené řešení: Potvrdit grepem (`nastaveni.js` bez matchů v templates/) a soubor smazat, odstranit z STATIC_ASSETS. Pokud je určen pro budoucí použití, přemístit do docs/ jako návrh.
    Ověření: Grep potvrdí neúžívání; aplikace i service worker fungují beze změny.
    Závislosti: nic


    Poznámka po dokončení: `static/js/nastaveni.js` (855 řádků) smazán a odstraněn ze `sw.js` STATIC_ASSETS (nikde nenačten, potvrzeno grepem).

27. [x] [Error handling]
    Soubor/funkce: blueprints/main.py::voice_command
    Popis problému: Route chytá všechny výjimky a vrací 500 „Interní chyba serveru". `ValueError` z `save_time_entry` (např. zamčený turnus, nevalidní hodnota) je ale validační chyba vstupu – patří 400 s českou hláškou, ne 500.
    Navržené řešení: Nejdřív `except ValueError as e: return jsonify(error=str(e)), 400`, teprve pak obecný `except Exception` → 500 (a log traceback pro debugging).
    Ověření: Test hlasového zápisu s nevalidní hodnotou vrací 400 + čitelnou hlášku v UI.
    Závislosti: nic


    Poznámka po dokončení: `voice_command`: `except ValueError` → 400 s českou hláškou; obecná výjimka → 500 s logem tracebacku.

28. [x] [UX]
    Soubor/funkce: templates/index.html (rychlý zápis – submit)
    Popis problému: Po odeslání rychlého zápisu není tlačítko disabled; do reloadu (~1 s) lze formulář odeslat znovu → duplicitní záznam času.
    Navržené řešení: Při submitu `button.disabled = true` + text „Ukládám…"; případně dvojfázová ochrana server-side (idempotency klíč nebo check stejného záznamu v rámci minuty).
    Ověření: Rychlé dvojité kliknutí vytvoří jen jeden záznam.
    Závislosti: nic


    Poznámka po dokončení: Submit tlačítko rychlého zápisu je během odesílání `disabled` (re-enable při chybě) – dvojité odeslání znemožněno.

29. [x] [UX/Error handling]
    Soubor/funkce: blueprints/reports.py::zalohy (POST)
    Popis problému: Přístup `form["expense_amount"]` vyhodí KeyError při chybějícím poli a `float(...)` ValueError – uživatel pak v flash vidí ošklivou hlášku `'expense_amount'` místo srozumitelného textu.
    Navržené řešení: Použít `request.form.get(...)` s defaultem, validovat číslo (`try/except ValueError → flash("Neplatná částka.")` + redirect).
    Ověření: POST bez částky a s textem v částce zobrazí čitelnou hlášku, žádný traceback.
    Závislosti: nic


    Poznámka po dokončení: Nový helper `_parse_amount()` s českou hláškou; `form.get()` s defaulty místo `form[...]` – ošklivé hlášky typu `'expense_amount'` zmizely (ověřeno smoke testem s amount=abc).

30. [x] [Výkon]
    Soubor/funkce: services/excel_view_service.py (ř. 57–63)
    Popis problému: Čtení řádků po jednom – `next(cached_sheet.iter_rows(min_row=i, max_row=i))` v cyklu pro každý řádek. openpyxl tím projde list od začátku pro každý řádek → O(n²); u měsíčních listů s desítkami řádků × více zaměstnanci viditelně zpomalí viewer.
    Navržené řešení: Načíst požadovaný rozsah jedním voláním `iter_rows(min_row=start, max_row=end)` a pak indexovat.
    Ověření: Test vieweru – výstup identický; časový benchmark na listu s 200+ řádky výrazně rychlejší.
    Závislosti: nic


    Poznámka po dokončení: Viewer čte cached řádky jedním průchodem `iter_rows(min_row=1, max_row=MAX)` – O(n²) odstraněno; výstup identický (testy prochází).

31. [x] [Výkon/DRY]
    Soubor/funkce: services/voice_service.py (ř. 8)
    Popis problému: `VoiceProcessor()` se vytváří na každý hlasový příkaz; `lru_cache` na instanční metodě `_load_employees` tak nikdy nezachytí (každá instance má vlastní cache) – zaměstnanci se načítají znovu a znovu.
    Navržené řešení: Vytvořit jeden sdílený `VoiceProcessor` (modul-level nebo přes factory v app.py); `_load_employees` invalidovat při změně zaměstnanců (event/callback nebo jednoduchý TTL).
    Ověření: Dva po sobě jdoucí hlasové příkazy – načtení zaměstnanců jen jednou (log/count assert).
    Závislosti: 23


    Poznámka po dokončení: Sdílený `VoiceProcessor` (lazy, modul-level) s injektovaným `employee_manager` z requestu; nefunkční `@lru_cache` na instanční metodě odstraněna – zaměstnanci se vždy čtou čerstvě ze sdíleného manažera.

32. [x] [Architektura/Cache]
    Soubor/funkce: static/sw.js + static/modern-enhancements.js
    Popis problému: Service worker se registruje na dvou místech (duplicitní registrace, soupeření handlerů). Navíc sw.js cachuje `/` strategií cache-first – po deployi se uživatelům stále servíruje stará homepage, dokud SW explicitně neaktualizuje.
    Navržené řešení: Ponechat registraci jen v modern-enhancements.js (nebo dedikovaném souboru); pro `/` a HTML použít network-first (cache jako fallback offline), statické assety cache-first s verzovaným názvem cache.
    Ověření: Po pushi nové verze se po refreshi zobrazí nová homepage bez manuálního vyčištění cache.
    Závislosti: 26


    Poznámka po dokončení: Duplicitní registrace SW odstraněna z modern-enhancements.js (registrace zůstává v base.html). Pozn.: `/` je ve sw.js ve skutečnosti NETWORK_FIRST, nikoli cache-first – tvrzení v popisu bodu bylo nepřesné, změna strategie nebyla nutná.

33. [x] [Konfigurace]
    Soubor/funkce: app.py (ř. 280 `repo_path = "/home/Cowley/hodiny"`, ř. 316 WSGI touch path)
    Popis problému: Hardcoded produkční cesty ve zdrojovém kódu – webhook deploy i WSGI restart fungují jen na jednom stroji a jen pod daným uživatelem; lokální vývoj/testy musí cesty obcházet.
    Navržené řešení: Přesunout do `config.py` / env proměnných (`REPO_PATH`, `WSGI_TOUCH_PATH`) s rozumnými defaulty; testy čtou config stejně jako produkce.
    Ověření: Aplikace startuje s cestami z env; testy nezávisí na /home/Cowley.
    Závislosti: nic

41. [x] [Doplňek bodu 18 – perzistence popisu]
    Soubor/funkce: services/excel_week_service.py::write_time_entry_to_sheet + config.json (weekly_time) + services/database.py (time_entries)
    Popis problému: Po bodu 18 se popis práce (`work_description`) z formuláře dostane až do vrstvy zápisu, ale `write_time_entry_to_sheet` ho jen zaloguje – šablona nemá mapovanou buňku pro popis a SQLite mirror (`time_entries`) nemá sloupec pro popis. Popis tedy stále není plně perzistentní ani viditelný v přehledu.
    Navržené řešení: Po konzultaci se šablonou (`AUTORITATIVNI_SABLONA_HODINY_CAP.md`) doplnit do `config.json` koordinát buňky pro popis/kategorii a v `write_time_entry_to_sheet` ji zapsat; volitelně rozšířit SQLite mirror o sloupec `work_description` (pouze jako samostatná migrace dle pravidel projektu). Poté zobrazit popis v přehledu dne/kalendáři.
    Ověření: Zápis s popisem se objeví v buňce šablony i v přehledu; 120+ testů prochází.
    Závislosti: 18, konzultace se šablonou (AI-INSTRUKCE §9 – config.json neměnit bez konzultace)

    Poznámka po dokončení (2026-12-03): Rozhodnuto s uživatelem – popis se NEukládá do Excel šablony, jen do SQLite + UI. Implementováno: idempotentní migrace `ALTER TABLE time_entries ADD COLUMN work_description` (spouští se v `Database.initialize`), `record_time_entry` ukládá popis, `_mirror_entry` jej předává z `save_time_entry`. Nová route `/zaznamy` (sekce Záznamy, měsíční filtr + filtr zaměstnance) a tooltip popisu v kalendáři (`title` + zkrácený náhled pod hodinami). 5 nových testů (perzistence, migrace staré databáze, route testy); celkem 131 testů, flake8 čistý.


    Poznámka po dokončení: Nové `Config.DEPLOY_REPO_PATH` (env `HODINY_DEPLOY_REPO_PATH`, default BASE_DIR) a `Config.WSGI_TOUCH_PATH` (env `HODINY_WSGI_TOUCH_PATH`); app.py už nemá hardcoded cesty.

## 🟢 Drobnosti (audit 2026-12-02)

34. [x] [Dead code]
    Soubor/funkce: excel_manager.py::_find_previous_weekly_file, _get_monthly_sheets, _process_sheet_for_report, _load_dynamic_config; performance_optimizations.py::get_system_performance_info; hodiny2025_manager.py::create_test_data, validate_data_integrity, get_monthly_summary, get_daily_record
    Popis problému: Nepoužívané metody (ověřeno grepem – žádná reference mimo definici). Zvyšují plochu kódu a matou při čtení.
    Navržené řešení: Smazat; pokud některé patří do veřejného API manažeru pro budoucí použití, označit v dokumentaci.
    Ověření: Grep po smazání nenajde reference; 120 testů prochází.
    Závislosti: nic


    Poznámka po dokončení: Smazány mrtvé metody `_load_dynamic_config`, `_find_previous_weekly_file`, `_get_monthly_sheets`, `_process_sheet_for_report` (excel_manager) a `get_system_performance_info` (performance_optimizations). Metody hodiny2025_manager (create_test_data, validate_data_integrity, get_monthly_summary, get_daily_record) ponechány – veřejné API kryté testy test_hodiny2025_manager.

35. [x] [UX]
    Soubor/funkce: utils/voice_processor.py + static/voice-handler.js (zobrazení spolehlivosti)
    Popis problému: Server posílá konstantní confidence 1.0, UI zobrazuje „spolehlivost: 100,0 %" – hodnota je vymyšlená a může uživatele uvést v omyl (nedůvěra při chybě / falešný pocit jistoty).
    Navržené řešení: Buď skutečné skóre ze SLU, pokud ho API vrací, nebo spolehlivost v UI úplně skrýt.
    Ověření: UI nezobrazuje falešných 100 %.
    Závislosti: 22


    Poznámka po dokončení: Konstantní `confidence: 1.0` odstraněn z API (voice_service) i z UI – zobrazuje se jen „Úspěšně zpracováno“.

36. [x] [UX]
    Soubor/funkce: static/voice-handler.js (klávesová zkratka)
    Popis problému: Zkratka Ctrl+Shift+V koliduje s nativní „vložit jako čistý text“ v prohlížečích – v textových polích se místo hlasu vloží schránka.
    Navržené řešení: Změnit na Ctrl+Shift+H (hlas) nebo Alt+V, a zkratku zobrazit v tooltipu tlačítka.
    Ověření: Zkratka spustí hlasový vstup i v textovém poli.
    Závislosti: nic


    Poznámka po dokončení: Zkratka změněna na Ctrl+Shift+H, tooltip na tlačítku hlasového ovládání.

37. [x] [Security]
    Soubor/funkce: blueprints/excel.py::download_specific_file
    Popis problému: Endpoint servíruje libovolný soubor z excel/ adresáře – včetně metadata.json a dočasných souborů (~lock apod.), které nemají být ke stažení.
    Navržené řešení: Povolit jen .xlsx s příponovou whitelistou; metadata/temp ignorovat 404.
    Ověření: GET downloadu metadata.json vrátí 404; .xlsx stahuje dál.
    Závislosti: nic


    Poznámka po dokončení: `download_specific_file`: whitelist `.xlsx`, blok `~lock` a `.tmp` souborů (flash + redirect).

38. [x] [Bug/UX]
    Soubor/funkce: templates/index.html (výpočet konce přestávky z localStorage)
    Popis problému: Zbývající čas přestávky se počítá z localStorage hodnoty bez data – po přechodu přes půlnoc (nebo otevření další den) `Math.max(0, ...)` zobrazí 0, i když přestávka běží.
    Navržené řešení: Ukládat s koncovým timestampem (Date.now()+minuty*60000) a porovnávat proti němu; po překročení zobrazit stav „přestávka ukončena“.
    Ověření: Nastavit přestávku, posunout systémový čas/načíst další den – zobrazení korektní.
    Závislosti: nic


    Poznámka po dokončení: Přestávka ukládá JSON `{date, time}` a délka se počítá z Date objektů – správně i přes půlnoc; poškozená data jsou ignorována.

39. [x] [Výkon]
    Soubor/funkce: services/settings_service + employee_management (čtení JSON na každý request)
    Popis problému: settings.json a employee_config.json se čtou z disku při každém requestu (before_request + jednotlivé služby).
    Navržené řešení: Jednoduchá in-memory cache s TTL (např. 2–5 s) a invalidací při zápisu (viz 23) – sníží I/O bez rizika starých dat v UI.
    Ověření: Benchmark 100 requestů s/bez cache; test invalidace po zápisu.
    Závislosti: 23


    Poznámka po dokončení: TTL cache (3 s) pro `load_app_settings` s invalidací při zápisu (`invalidate_settings_cache`); employee_config je řešen sdílenou instancí z bodu 23. Test chování cache.

40. [x] [Drobnost]
    Soubor/funkce: templates/base.html (ř. 96) + templates/index.html (ř. 478)
    Popis problému: Footer má napevno „© 2024–2025“; index.html načítá confirmations.js dvakrát (duplicitní `<script>` include).
    Navržené řešení: Rok generovat server-side (`now().year`) nebo z konfigurace; odstranit jeden z duplicitních include.
    Ověření: Footer zobrazuje aktuální rok; confirmations.js se načítá jednou (Network tab).
    Závislosti: nic


    Poznámka po dokončení: Footer rok generován server-side (`now().year`, jinja global v app.py); confirmations.js se načítá jen jednou (base.html), duplicitní include odstraněny.


## 🔴 Kritické (zadání: šablona Hodiny_Cap – 2026-12-03)

42. [x] [Nový model souborů – excel_week_service.py / excel_manager.py]
    Popis problému: Dnes se na každý týden vytváří samostatný soubor `Hodiny_Cap_Tyden_{week}.xlsx` (kopie aktivního souboru) a data se navíc duplikátně zapisují i do aktivního `Hodiny_Cap.xlsx`. Nové zadání: JEDEN soubor na celý turnus – kopie šablony, název `Hodiny_Cap_{číslo týdne zadaného při založení turnusu}.xlsx`; když uživatel zapíše pracovní dobu do pozdějšího týdne, soubor se přejmenuje na `Hodiny_Cap_{startovní týden}-{nejvyšší týden uložený v souboru}.xlsx`.
    Navržené řešení: Nová služba `services/turnus_file_service.py`: resolve/vytvoření/přejmenování turnusového souboru (regex `Hodiny_Cap_(\d+)(?:-(\d+))?\.xlsx`), max. týden z názvu + ověření proti názvům listů `Týden N`. `create_turnus` soubor vytvoří, `ulozit_pracovni_dobu` zapisuje výhradně do něj. Přejmenování pod `EXCEL_FILES_LOCK` + invalidace workbook cache (`ExcelManager._workbook_cache` je klíčovaná názvem souboru – po přejmenování by jinak stará cache přepsala nový soubor při close).
    Ověření: Založení turnusu → vznikne soubor totožný se šablonou (formátování, barvy, sloupce, vzorce); zápis do dalšího týdne → soubor přejmenován podle zadání; souběžné zápisy neztratí data.
    Závislosti: 43, 44, 45, 46, 47

    Poznámka po dokončení (2026-12-02): Nová služba `services/turnus_file_service.py` (resolve/vytvoření/přejmenování turnusového souboru, `compute_max_week` dle dvojice (ISO rok, týden)); zápisy výhradně do turnusového souboru; přejmenování pod `EXCEL_FILES_LOCK` + invalidace cache a synchronizace `file_name` v turnusy.json (`update_turnus_filename`). `test_weekly_files.py` přepsán na nový model (4 testy včetně přechodu roku).

43. [x] [Šablona – config.py / excel/]
    Popis problému: Nahraná šablona (listy `ZÁLOHY` + `Týden`) má být jediným zdrojem, do kterého se NIKDY nezapisuje; nové soubory musí být její totožnou kopií. Současný `Config.EXCEL_AUTHORITATIVE_TEMPLATE_NAME = "Hodiny_Cap:vzor.xlsx"` obsahuje neplatný znak `:` (na Windows nevytváří soubor) a takový soubor neexistuje. V `excel/` navíc leží stará runtime data `Hodiny_Cap.xlsx` a `Hodiny_Cap_Tyden_0.xlsx`, které mají být podle zadání smazány (v projektu zůstane jen `Hodiny2026.xlsx` + nová šablona).
    Navržené řešení: Uložit nahranou šablonu jako `excel/Hodiny_Cap_vzor.xlsx` (výhradně read-only zdroj, kopírovat přes `shutil.copy2` pod zámkem); opravit config konstantu; smazat z gitu `excel/Hodiny_Cap.xlsx`, `excel/Hodiny_Cap_Tyden_0.xlsx`, `excel/temp_test_existing.xlsx`; zkontrolovat `.gitignore`, `app.py::_restore_runtime_data` (webhook) a `excel/metadata.json`, ať staré názvy souborů nezůstávají nikde odkazované.
    Ověření: V `excel/` zůstane jen `Hodiny2026.xlsx`, `Hodiny_Cap_vzor.xlsx` (+ metadata.json, popisy .md); aplikace i testy startují.
    Závislosti: nic

    Poznámka po dokončení (2026-12-02): Šablona uložena jako `excel/Hodiny_Cap_vzor.xlsx` (název odsouhlasen uživatelem), verzovaná přes výjimku v .gitignore; staré `Hodiny_Cap.xlsx`, `Hodiny_Cap_Tyden_0.xlsx`, `temp_test_existing.xlsx` smazány – v excel/ zůstává jen `Hodiny2026.xlsx` + šablona.

44. [x] [Tvorba turnusu – turnus_service.create_turnus / close_turnus]
    Popis problému: `create_turnus` dnes jen zapíše záznam do `turnusy.json` – žádný soubor se nevytvoří. Zadání: při založení turnusu vznikne JEDEN soubor (kopie šablony) pojmenovaný podle týdne zadaného při zakládání, a to všechna data uživatele se do něj zapisují. `close_turnus` dnes archivuje `Config.EXCEL_TEMPLATE_NAME` (aktivní soubor), nikoli turnusový soubor.
    Navržené řešení: V `create_turnus` vytvořit turnusový soubor (viz 42), uložit jeho název do záznamu turnusu (`file_name`) i ISO týden startu; zároveň zapsat do listu `ZÁLOHY` názvy možností ze settings (viz 48), aby nový turnus odpovídal nastavení. `close_turnus` archivuje turnusový soubor a invaliduje cache.
    Ověření: Založení turnusu se startem v týdnu W → vznikne `Hodiny_Cap_W.xlsx` totožný se šablonou; ukončení vytvoří archiv z tohoto souboru.
    Závislosti: 42, 43, 48

    Poznámka po dokončení (2026-12-02): `create_turnus` vytváří kopii šablony `Hodiny_Cap_{ISO týden startu}.xlsx` (uloží `file_name` + `start_week`, zapíše názvy možností do listu ZÁLOHY), `close_turnus` archivuje turnusový soubor; nové `select_turnus_for_edit` (edit_turnus_id) umožňuje editaci uzavřeného turnusu.

45. [x] [Zápis pracovní doby – excel_manager.ulozit_pracovni_dobu / excel_week_service.ensure_week_sheet]
    Popis problému: Zápis dnes jde do týdenního souboru i duplikátně do aktivního souboru. Nově se má zapisovat jen do turnusového souboru; listy pro pracovní dobu se kopírují z listu `Týden` a jmenují se `Týden (číslo týdne)`. Dvě pasti: (a) `ensure_week_sheet` dnes šablonu `Týden` PŘEJMENOVÁVÁ na `Týden N` pro první týden – tím by šablona listu z turnusového souboru zmizela; (b) data dnů v řádku 6 se při kopii nezapisují – zůstala by pevná data ze šablony (31.8.–6.9.2026) i pro jiné týdny.
    Navržené řešení: Odstranit duplicitní zápis do aktivního souboru; `ensure_week_sheet` vždy KOPIRUJE list `Týden` (deep copy se styly – existuje `copy_worksheet_deep`), šablonu nikdy nepřejmenovává; při vytvoření listu `Týden N` přepsat číslo týdne (B3/C3) a všech 7 dat v řádku 6 (B6–N6) podle cílového týdne; zachovat vzorec `P8 =SUM(B8:O8)`.
    Ověření: Zápis pro týden W vytvoří list `Týden W` se správnými daty, formáty, barvami a vzorcem; list `Týden` zůstane nezměněný.
    Závislosti: 42, 46

    Poznámka po dokončení (2026-12-02): Jediný zápis do turnusového souboru; `ensure_week_sheet` VŽDY kopíruje list `Týden` (nikdy ho nepřejmenovává), přepisuje číslo týdne (B3) a všech 7 dat v řádku 6; vzorce přežívají (data_only=False, bod 46).

46. [x] [Formule ničeny při zápisu – excel_manager.py:118 (`data_only=not read_only`) / zalohy_manager.py:68 (`data_only=True`)]
    Popis problému: Zapisovací cesty otevírají workbook s `data_only=True` – openpyxl pak při uložení VZORCE NAHRADÍ jejich vypočtenými hodnotami. Nová šablona je plná vzorců (`Týden` P8 `=SUM(B8:O8)`, `ZÁLOHY` F8 `=B8+D8`), které by první zápis zničil → podmínka „vytvořený soubor musí být totožný“ by se porušila hned při prvním zápisu.
    Navržené řešení: Všechny read-modify-write cesty otevírat s `data_only=False`; vypočtené hodnoty pro reporty číst odděleně read-only s `data_only=True` (vzor: `excel_view_service`).
    Ověření: Test: zápis do souboru obsahujícího vzorce → vzorce přežijí.
    Závislosti: nic (nutný předpoklad 42/44/45/47)

    Poznámka po dokončení (2026-12-03): `excel_manager._get_workbook` i `zalohy_manager._get_active_workbook` nyní otevírají writable s `data_only=False` (`data_only=read_only`), takže vzorce přežijí; reporty čtou vypočtené hodnoty odděleně. Nový test `test_write_preserves_formulas` ověřuje, že vzorec `=C8+E8` přežije zápis zálohy.

47. [x] [Zálohy – zalohy_manager.add_or_update_employee_advance]
    Popis problému: Zálohy se dnes zapisují do aktivního souboru a hledají navíc staré týdenní soubory podle vzorů `Hodiny_Cap_Tyden_{week}.xlsx` / `Hodiny_Cap_Tyden_ČT.xlsx`. Nový model jednoho turnusového souboru tyto vzory nenaplňuje. Název listu je v nové šabloně `ZÁLOHY` (verzálky), config.json má `Zálohy` – case-insensitive lookup existuje jen v `zalohy_manager._get_real_sheet_name`, ne v `excel_config_service`.
    Navržené řešení: Zápis záloh směřovat do turnusového souboru (resolve přes 42); duplicity do týdenních kopií odstranit/harmonizovat; sjednotit case-insensitive práci s názvem listu `ZÁLOHY` napříč službami (případně config.json přepsat na skutečný název listu).
    Ověření: Záloha se zapíše do správného sloupce turnusového souboru, bez duplicitních zápisů; funguje i s názvem listu `ZÁLOHY`.
    Závislosti: 42, 43

    Poznámka po dokončení (2026-12-02): Zálohy se zapisují jen do turnusového souboru (guard → NO_TURNUS_MESSAGE), duplicitní zápis do týdenních souborů odstraněn; `_sheet_matches` case-insensitive, config.json sjednocen na `ZÁLOHY`.

## 🟡 Doporučené (zadání: šablona Hodiny_Cap – 2026-12-03)

48. [x] [Nastavení – blueprints/settings.py / services/settings_service / templates/settings_page.html]
    Popis problému: Chybí možnost zadat hodnoty buněk B6 a D6 v listu `ZÁLOHY` (názvy možností záloh). Zadání: nastavitelné v Nastavení. (Možnosti 3/4 zrušeny – viz 50.)
    Navržené řešení: Nová sekce „Možnosti záloh (list ZÁLOHY)“ se 2 poli; uložit do `settings.json` (např. `advance_options: [2 hodnoty]`); při uložení zapsat hodnoty do buněk B6/D6 turnusového souboru; při vytvoření nového turnusu (44) je přenést i do jeho kopie šablony.
    Ověření: Vyplněné názvy se objeví v buňkách šablony i v rozbalovacím seznamu na Zálohách.
    Závislosti: 42, 44

    Poznámka po dokončení (2026-12-02): Nová karta „Možnosti záloh (list ZÁLOHY)“ v Nastavení (2 pole → settings `advance_options`), po uložení zápis do B6/D6 (`ulozit_nazvy_moznosti`), hodnoty se přenášejí i do nově založeného turnusu.

49. [x] [Výběr možností – zalohy_manager.get_option_names / templates/zalohy.html]
    Popis problému: Dnes `get_option_names` vrací právě 2 možnosti (B6/D6) – dle rozhodnutí v bodu 50 už neexistují možnosti 3/4. Zbývá doriešit chování, když uživatel B6/D6 nevyplní (fallback na „Option 1/2“ dnes funguje – ponechat).
    Navržené řešení: Ponechat fallback na „Option 1/2“ pro prázdné B6/D6; dropdown zobrazuje přesně 2 možnosti; staré záznamy „Option 3/4“ v historii se odmítnou s českou chybou (implementováno: `_resolve_option_index` → ValueError).
    Ověření: Formulář nabízí 2 možnosti; zápis zrušené možnosti skončí srozumitelnou chybou.
    Závislosti: 48

    Poznámka po dokončení (2026-12-02): Dropdown nabízí přesně 2 možnosti (B6/D6) s fallbackem „Option 1/2“ pro prázdné buňky; zápis zrušených „Option 3/4“ končí srozumitelnou českou chybou (ValueError).

50. [x] [Konflikt šablony – list ZÁLOHY, buňky F6/H6]
    Popis problému: V nahrané šabloně jsou F5:F7 a G5:G7 SLOUPČENÉ buňky s hlavičkami „€ CELKEM €“ / „Kč CELKEM Kč“ a F8 obsahuje vzorec `=B8+D8` (součet EUR za zaměstnance). Plánované buňky pro možnost 3 (F6) a 4 (H6) tedy kolidují: zápis do F6 narazí na MergedCell a koncept přepíše logiku součtů. (G8 přitom vzorec `=C8+E8` nemá – nesymetrie.)
    Navržené řešení: NEJDŘÍV rozhodnout s uživatelem: (a) přestěhovat sloupce CELKEM jinam (např. J/K) a možnosti 3/4 umístit do F/G a H/I dle původního zadání částek, (b) možnosti 3/4 umístit úplně jinam, nebo (c) při vyplnění F6/H6 v Nastavení odsloučit buňky a přesunout součty. Současně doplnit/odebrat vzorec G8.
    Ověření: Zápis možností 3/4 nesmaže sloupce CELKEM; součty fungují.
    Závislosti: 48, 49 (blokuje je pro možnosti 3/4)

    Poznámka po rozhodnutí (2026-12-03): Uživatel rozhodl – možnosti 3 a 4 ÚPLNĚ zrušit, ponechat jen 1 a 2 (B6/D6, částky EUR B/D, Kč C/E). Sloupce CELKEM (F5:F7/G5:G7, vzorec F8 `=B8+D8`) zůstávají beze změny – konflikt odpadl. Implementováno: config.json (option_type B6/D6, amount_eur B8/D8, amount_czk C8/E8), config.py jen 2 defaulty, zalohy_manager jen 2 možnosti; zápis zrušené „Option 3/4“ → ValueError. Test `test_cancelled_options_rejected` + `test_advance_options_and_currencies` upraven.

51. [x] [Přechod roku – excel_week_service / turnus_file_service]
    Popis problému: „Nejvyšší číslo týdne v souboru“ podle ISO týdne selže při přechodu roku – týden 1 nového roku je menší než 52/53 a název `Hodiny_Cap_52-1` je matoucí/nesmyslný.
    Navržené řešení: Interně sledovat dvojici (ISO rok, týden) (např. z listů `Týden N` + data v řádku 6); název souboru buď ponechat bez roku (s jasnou definicí max týdne), nebo rozšířit o rok – odsouhlasit s uživatelem.
    Ověření: Turnus začínající v týdnu 52 + zápis do týdne 1 následujícího roku.
    Závislosti: 42, 45

    Poznámka po dokončení (2026-12-02): Rozhodnutí uživatele: rok v názvu jen při přechodu roku (`Hodiny_Cap_52-1_2027.xlsx`). Opraven bug v `build_turnus_filename` (cross-year nepodléhá podmínce max_week <= start_week). Test `test_prechod_roku_doda_rok_do_nazvu_souboru`.

52. [x] [Stav bez aktivního turnusu – app.py / blueprints]
    Popis problému: Dnes veškeré čtení, reporty i zálohy vycházejí z aktivního `Hodiny_Cap.xlsx`. Po smazání starých souborů (43) a přechodu na turnusové soubory (42) bez aktivního turnusu žádný zapisovaný soubor neexistuje – UI by padalo na FileNotFoundError.
    Navržené řešení: Dashboard, reporty, kalendář i zálohy zobrazí informativní stav „Není aktivní turnus – založte nejprve turnus“ (flash + prázdný stav), validace vstupů záznamů bez aktivního turnusu.
    Ověření: Čistá instalace bez turnusu → žádná 500, srozumitelná výzva k založení turnusu.
    Závislosti: 42, 43

    Poznámka po dokončení (2026-12-02): Rozhodnutí uživatele: bez aktivního/vybraného turnusu jsou zápisy zamčené hláškou „Založte nebo vyberte turnus k úpravě.“; UI (Dashboard, Zapsat dobu, Zálohy, Turnusy) ukazuje banner s odkazem na založení turnusu a výběr uzavřeného turnusu k úpravě (POST /turnusy/vybrat). Test `test_close_turnus_and_block_subsequent_entries` upraven dle nového chování.

53. [x] [Reporty a preview – excel_view_service / main_service.build_dashboard_context / api_service]
    Popis problému: `get_current_week_data`, excel viewer i REST API čtou z aktivního souboru / starých názvů souborů.
    Navržené řešení: Přesměrovat na aktuální týden turnusového souboru (nejvyšší existující list `Týden N`, resp. rozsah z názvu souboru).
    Ověření: Dashboard, viewer i API zobrazují data z turnusového souboru.
    Závislosti: 42

    Poznámka po dokončení (2026-12-02): Dashboard, viewer, API i reporty čtou přes dynamické `active_filename`/`resolve_edit_filename()` z aktivního nebo vybraného turnusového souboru (max. existující list `Týden N`).

## 🟢 Drobnosti (zadání: šablona Hodiny_Cap – 2026-12-03)

54. [x] [config.json – projects.project_name]
    Popis problému: Mapuje `B4`, což je v nové šabloně popisek „NÁZEV PROJEKTU :“ (zápis ho přepíše kombinovaným textem). Skutečný slot pro název projektu je merged `I4:P4` (I4 prázdný).
    Navržené řešení: Doplnit/přehodit mapping na `I4` (kód už I4 zapisuje „čistě“ bez prefixu).
    Ověření: Název projektu z turnusu se objeví v I4, popisek B4 zůstane.
    Závislosti: 43

    Poznámka po dokončení (2026-12-02): config.json `projects.project_name` přemapováno na `I4` (merged I4:P4); popisek B4 zůstává zachován.

55. [x] [Šablona ZÁLOHY – chybějící vzorec G8]
    Popis problému: F8 má vzorec EUR CELKEM `=B8+D8`, ale G8 (Kč CELKEM) vzorec `=C8+E8` nemá.
    Navržené řešení: Doplnit `=C8+E8` do šablony `Hodiny_Cap_vzor.xlsx` při jejím zavedení (bod 43), ať kopie pro turnusy obsahují správné součty.
    Ověření: Součty EUR i Kč v šabloně a jejích kopiích fungují.
    Závislosti: 43

    Poznámka po dokončení (2026-12-02): Do šablony `Hodiny_Cap_vzor.xlsx` doplněn chybějící vzorec G8 `=C8+E8` (kopie pro turnusy ho dědí).

56. [x] [Názvy listů – config.EXCEL_ADVANCES_SHEET_NAME = "Zálohy" vs. šablona "ZÁLOHY"]
    Popis problému: Konstanta i config.json používají „Zálohy“, šablona má „ZÁLOHY“; case-insensitive převod umí jen `zalohy_manager._get_real_sheet_name`, zbytek (excel_manager, excel_config_service, excel_week_service) ne.
    Navržené řešení: Sjednotit – buď config/konstantu přepsat na „ZÁLOHY“, nebo zavést centrální helper pro case-insensitive lookup listu.
    Ověření: Žádná služba nepadá na názvu listu v jiné velikosti písmen.
    Závislosti: 43, 47

    Poznámka po dokončení (2026-12-02): `Config.EXCEL_ADVANCES_SHEET_NAME = "ZÁLOHY"`, config.json sjednocen (8×), case-insensitive lookup v `_sheet_matches` i `_find_advances_sheet` – služby nespadnou na jiné velikosti písmen.

57. [x] [Pole názvu projektu při zápisu pracovní doby – blueprints/main.py / services/excel_week_service.py / templates/record_time.html]
    Popis problému: Při zadávání pracovní doby chybí pole pro název projektu. V jednom týdnu se může pracovat na více projektech – uživatel potřebuje snadno zaznamenat všechny projekty daného týdnu do buňky I4 listu `Týden N` (podle data zápisu).
    Navržené řešení: Přidat pole `project_name` do formuláře „Záznam pracovní doby“ (předvyplněné posledním použitým názvem, persistovaným v `settings.json` → `last_project_name`); název se zapisuje do I4 s logikou slévání: prázdná buňka → zápis, stejný název → nic, jiný obsah → přidat odděleně ", ". Zpropagovat parametr `project_name` přes `save_time_entry` → `ulozit_pracovni_dobu` → `write_time_entry_to_sheet`; volitelně podpořit i `project_name` v quick_time_entry API.
    Ověření: Zápis dvou různých projektů do jednoho týdne → I4 = "Projekt A, Projekt B"; opakovaný zápis stejného projektu → beze změny; předvyplnění formuláře posledním názvem.
    Závislosti: 42, 45, 54

    Poznámka po dokončení (2026-12-02): Implementováno – nový helper `_merge_project_name` (slévání I4 bez duplicit, case-insensitive), parametr `project_name` v `ulozit_pracovni_dobu`/`save_time_entry`, pole ve formuláři Záznam pracovní doby (skryté u volného dne) i volitelné pole v quick_time_entry API, perzistence `last_project_name` v settings.json (whitelist v `_merge_app_settings`). Volný den projekt nezapisuje (chování zachováno). Testy: `test_nazev_projektu_se_sleve_v_i4` + `test_quick_time_entry_writes_project_name_to_i4` (I4, perzistence, předvyplnění). 135 testů, flake8 čistý.

## 🚀 Nová vylepšení

(zadání: uživatel – výběr z návrhů produktového review; vybrány body 1, 2, 3, 4, 5, 7, 8, 9, 11)

58. - [x] Úprava a mazání existujících záznamů
    Soubor/funkce: blueprints/reports.py (`zaznamy_view`), templates/zaznamy.html, templates/calendar.html, services/main_service.py, services/database.py
    Přínos: Oprava překlepu v čase/popisu práce jedním kliknutím (dnes jen znovuzápis nebo ruční editace v Excel editoru); seznam Záznamy i kalendář přestanou být read-only.
    Princip: Nové routy `POST /zaznamy/upravit` a `POST /zaznamy/smazat`; úprava volá `save_time_entry` (přepis), mazání = nová služba, která vyčistí buňky řádku daného dne v listu `Týden N` (pod `EXCEL_FILES_LOCK`, `data_only=False`) + delete v SQLite mirroru + `write_audit("TIME_ENTRY_DELETED", ...)`.

    Poznámka po dokončení: Nová služba `services/entry_edit_service.py` (`delete_entry`, `update_entry`) + `excel_manager.smazat_pracovni_dobu` (mazání buňkem dne v listu `Týden N` pod `EXCEL_FILES_LOCK`, `data_only=False`) + `clear_time_entry_from_sheet` v `excel_week_service`. Routy `POST /zaznamy/smazat` (reports.py) a editační režim `/zaznam?edit_id=` (record_time). Záznamy mají v tabulce tlačítka Upravit/Smazat. Mazání čistí Excel jen když jde o poslední záznam daného dne (sdílené časy).

59. - [x] Potvrzení přepisu existujícího záznamu
    Soubor/funkce: templates/index.html, templates/record_time.html, blueprints/main.py, services/main_service.py
    Přínos: Zápis na den, který už má záznam, nejdřív upozorní „Tento den už má záznam – přepsat?" místo tichého přepisu; přepis bude vidět v auditu.
    Princip: Read-only check endpoint (SQLite mirror nebo `excel_view_service`) volaný JS před odesláním formuláře + serverový parametr `confirm_overwrite=True` jako pojistka, audit `TIME_ENTRY_OVERWRITTEN`.

    Poznámka po dokončení: `GET /api/entry_exists` + kontrola v `quick_time_entry` (409 `requires_confirmation`) i v `record_time` POST (flash + re-render). JS `confirm()` v index.html (409 → dotaz → resend s `confirm_overwrite`) i record_time.html (`/api/entry_exists` před odesláním). Audit `TIME_ENTRY_OVERWRITTEN` při přepisu.

60. - [x] Hromadný zápis celého týdne (kopírování záznamu na další dny)
    Soubor/funkce: services/main_service.py (`save_time_entry`), templates/record_time.html, templates/index.html
    Přínos: Stejná doba pro Po–Pá uložena jedním kliknutím místo 5 zápisů.
    Princip: Volitelný parametr `repeat_days` v `save_time_entry` – iterace po pracovních dnech ISO týdne s validací turnusu pro každé datum, jedna souhrnná flash zpráva a jeden audit záznam.

    Poznámka po dokončení: `save_time_entry` refaktorován na `_save_entry_for_date` + parametr `repeat_week` (doplňuje Po–Pá zbývající dny ISO týdne, každé datum validováno proti turnusu, neplatný den ukončí dávkový zápis, záloha jen před prvním dnem). Checkbox „Zapsat stejnou dobu i pro zbývající pracovní dny“ v `/zaznam` a parametr v quick entry API.

61. - [x] Chytré časové předvolby z historie zápisů
    Soubor/funkce: blueprints/main.py (nový `GET /api/recent_presets`), templates/record_time.html (statická `time-preset` tlačítka), templates/index.html, services/database.py
    Přínos: Místo tří pevných presetů (7:00–15:30…) se zobrazí chips s nejnovějšími/nejčastějšími reálně použitými časy – záznam jedním kliknutím.
    Princip: Dotaz do SQLite mirroru (DISTINCT start/end, ORDER BY date DESC, LIMIT 3–5), JS dynamicky vykreslí chips.

    Poznámka po dokončení: `GET /api/recent_presets` (3 nejnovější unikátní páry z SQLite, `database.recent_time_presets`), record_time.html dynamicky doplní chips k statickým předvolbám.

62. - [x] Dashboard bez reloadu po uložení
    Soubor/funkce: templates/index.html (`window.location.reload()`), blueprints/main.py (nový `GET /api/dashboard_summary`), services/main_service.py
    Přínos: Po uložení rychlého zápisu se aktualizují karty a týdenní tabulka na místě (bez bliknutí, ztráty scroll pozice a nového průchodu všemi manažery) – ideální pro „zapsat a hned další den".
    Princip: Endpoint vrací `period_summary` + `data_issues` (+ volitelně řádky týdenní tabulky); JS po úspěšném zápisu fetchem přepíše hodnoty místo reloadu.

    Poznámka po dokončení: `GET /api/dashboard_summary` (nová `build_dashboard_summary` v main_service) – po uložení rychlého zápisu se aktualizují karty Dnes/Týden/Měsíc i karta kontrol bez `window.location.reload()`; undo bar zůstává viditelný.

63. - [x] Potvrzení hlasového příkazu náhledem (dry-run)
    Soubor/funkce: services/voice_service.py (`process_voice_command`), static/js/voice-handler.js
    Přínos: Špatně rozpoznaný hlasový příkaz nezapisuje okamžitě – uživatel vidí náhled („12.3. 07:00–16:00, přestávka 1 h") a potvrdí nebo zruší.
    Princip: Parametr `dry_run` v `process_voice_command` – vrátí `entities` bez volání `save_time_entry`; frontend modal s Potvrdit/Zrušit, zápis přes existující `/api/quick_time_entry`.

    Poznámka po dokončení: `process_voice_command(..., dry_run=True)` vrací entity bez zápisu; voice-handler.js zobrazí náhled („Rozpoznáno: datum časy“) s tlačítky Potvrdit/Zrušit; Potvrdit odešle zápis přes `/api/quick_time_entry` s `confirm_overwrite: true`.

64. - [x] „Zpět" (undo) posledního zápisu
    Soubor/funkce: blueprints/main.py (nový `POST /api/undo_last`), templates/index.html (toast), services/main_service.py
    Přínos: Po uložení se v toastu objeví akce „Zpět" vracející poslední zápis – uživatel nemusí hledat zálohy ani Excel editor.
    Princip: Session-scoped „last entry" (parametry zápisu, TTL) naplněné při každém úspěšném zápisu; endpoint zavolá mazací službu z bodu 58 + `write_audit("TIME_ENTRY_UNDO", ...)`.

    Poznámka po dokončení: `_store_undo_info` ukládá poslední zápis do session; `POST /api/undo_last` volá `delete_entry` (audit `TIME_ENTRY_UNDO`), fallback = mazání Excel buněk; UI: „Zpět“ tlačítko v undo baru na dashboardu.

65. - [x] Export reportu s rozsahem dat a detaily dnů
    Soubor/funkce: services/export_service.py (`build_csv`, `build_pdf`), blueprints/reports.py (`/reports/export/csv`, `/reports/export/pdf`), templates/monthly_report.html
    Přínos: Výkaz pro zákazníka obsáhne i období od–do (místo pevného kalendářního měsíce), název projektu a přehled dnů (datum, zaměstnanci, čas, přestávka, popis, projekt) – bez ručních úprav v Excelu.
    Princip: Rozšíření `build_csv`/`build_pdf` o nepovinný druhý blok s denními řádky z SQLite mirroru a parametry `date_from`/`date_to` v exportních routách.

    Poznámka po dokončení: `build_csv`/`build_pdf` rozšířeny o `daily_entries` + `period_label`, nová `summarize_entries`; exportní routy podporují `date_from`/`date_to` (součty z SQLite mirroru + Denní přehled). monthly_report.html má formulář Export od–do (CSV i PDF).

66. - [x] Chybějící zápisy: rychlé doplnění z výstrahy
    Soubor/funkce: services/phase2_services.py (`find_data_issues`), templates/index.html (karta „Vyžaduje pozornost")
    Přínos: Kliknutím na konkrétní problém („Chybí záznam za 5.12.") se uživatel dostane rovnou do předvyplněného formuláře daného dne – oprava na dvě kliknutí.
    Princip: `find_data_issues` doplnit o datum/druh problému ve struktuře; issues vykreslit jako odkazy na `url_for('main.record_time', next_date=...)`, resp. na úpravu záznamu (bod 58).


    Poznámka po dokončení: `find_data_issues` již vrací `date` + `message` – dashboard karta „Vyžaduje pozornost“ nyní uvádí až 3 problémy jako odkazy na předvyplněný formulář (`/zaznam?next_date=...`); JS refresh kartu s odkazy i aktualizuje.
67. - [x] Groq Whisper – přepis skutečného audia hlasových příkazů
    Soubor/funkce: services/groq_whisper_service.py, blueprints/main.py (`POST /voice-transcribe`), static/js/voice-handler.js
    Přínos: Hlasové ovládání funguje i bez Web Speech API (Firefox/Safari) a s kvalitnějším českým přepisem; zápis dál až po potvrzení dry-run náhledu.
    Princip: MediaRecorder (max. 60 s) → multipart na server → Groq `whisper-large-v3-turbo` (jazyk cs, prompt pro časy) jen přes stdlib urllib, klíč výhradně z env `GROQ_API_KEY`; bez klíče / při 429 / výpadku frontend padá zpět na rozpoznávání v prohlížeči. Nahrávka se neukládá, klíč se neloguje.
    Ověření: 11 nových testů (test_groq_whisper.py + routy v test_main_routes.py, mockovaný Groq endpoint – živé API bez klíče uživatele neověřeno), plná sada 157 passed + 1 skipped, flake8 čistý, smoke `/` + `/api/v1/health` = 200 200. Free limity ověřeny 2026-12-26 v oficiální dokumentaci Groqu: 10/min, 100/den, 1 800 audio s/hod, 7 200 audio s/den, max. 25 MB/soubor.

    Poznámka po dokončení (2026-12-26): Implementováno a doručeno jedním commitem do main. Zbývá na uživateli: účet/klíč na console.groq.com, `GROQ_API_KEY` jen do lokálního .env / prostředí PythonAnywhere, ověřit limity organizace v konzoli a jeden živý test příkazu „zapiš práci dnes od 7 do 16“.
