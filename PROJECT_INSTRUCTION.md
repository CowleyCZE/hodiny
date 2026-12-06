# PROJECT INSTRUCTION – HODINY (evidence pracovní doby)

Název projektu: Hodiny – evidence pracovní doby (Flask webová aplikace).

## HLAVIČKA

- Repo: https://github.com/CowleyCZE/hodiny.git | hlavní větev: main.
- Popis: evidence pracovní doby zaměstnanců do Excel souborů, správa turnusů (jeden Excel soubor na celý turnus, kopie šablony excel/Hodiny_Cap_vzor.xlsx), zaměstnanců, záloh (list ZÁLOHY), měsíčních reportů, CSV/PDF exportu, náhledu a editace Excelu v prohlížeči, textových „hlasových“ příkazů, SQLite mirror a auditní historie. Deploy na PythonAnywhere (Gunicorn, wsgi.py) přes GitHub webhook (app.py::github_webhook).
- Tech stack: Python 3.12, Flask 3.1.1, openpyxl 3.1.5, pandas 2.2.3, Werkzeug 3.1.3, SQLite (stdlib sqlite3), Jinja2, Vanilla JS/CSS, Gunicorn, pytest, flake8, black.
- Klíčová omezení prostředí: CI (GitHub Actions, .github/workflows – push/PR do main spouští flake8 + pytest, obě musí projít). Žádný Docker, žádný Makefile, žádný task runner. Cesty v kódu řídí env HODINY_BASE_DIR (defaulty v config.py). Žádné tokeny/hesla/.env hodnoty do repa, logů ani výstupů.
- Pracovní adresáře: lokálně na stroji uživatele /home/cowley/Documents/Github/hodiny/ (PythonAnywhere ~/hodiny); v AI sandboxu /workspace/github__CowleyCZE__hodiny.
- Komunikace a poznámky: výhradně česky.

==================================================

## 1. START NOVÉ SESSION (vždy provést nejdřív)

1. Synchronizace: git pull --ff-only origin main. Pak zkontroluj, zda od poslední session pracovala AI v CLI: git log --oneline -10 (hledej nové commity, případné cli_report soubory), aby se neřešila už hotová práce.
2. Povinná četba (v tomto pořadí, dle potřeby jen relevantní části):
   a) PROJECT_INSTRUCTION.md – tento soubor (nadřazený pracovní postup)
   b) AI-INSTRUKCE.md – pravidla práce, eskalace, šablony promptů pro CLI AI
   c) AI-KONTEXT.md – architektura, model „jeden soubor na turnus“, mapování buněk, datová schémata, pasti
   d) opravy-todo.md – ověř stav naposledy označeného bodu ([x]/[~]); neveruj zaškrtnutí – ověř v kódech na disku a testy (python3 -m pytest -q). Je-li hotový, plynule navaž dalším bodem [].
3. Kontrola: git status (čistý pracovní strom) a git log --oneline -5.
4. Vyhledej v opravy-todo.md rozpracované body ([~]) a ověř jejich skutečný stav přímo v kódu na disku.
5. Ještě před zahájením práce vyhodnoď TODO seznam dle pravidel v sekcích 5 (rozhodnutí uživatele), 6 (body pro AI v CLI) a 7 (žádost o informace) – pokud podmínky splňují, nejprve vypiš rozhodovací otázky / prompt pro CLI AI a počkej na odpověď či výsledek.
6. Všechny odpovědi, poznámky a dokumentaci piš česky.

==================================================

## 2. POSTUP PRÁCE A GIT

- Práce přímo na hlavní větvi main: po každém dokončeném bodu commit a git push origin main. NIKDY nevytvářet pracovní větve ani pull requesty; git push vždy míří do main.
- Před každým pushe zkontroluj git status a git log --oneline -5. Při odmítnutí pushněte ochranou větve („protected branch“) vypiš přesnou chybu a požádej uživatele o úpravu nastavení (Settings > Branches); nikdy nepoužívej --force ani necívej na main jinak.
- Postupné zpracování bodů z opravy-todo.md (seznam je řazen P1 → P3, řeš shora dolů):
  1. Dokonči bod podle zadání (Soubor/funkce, Popis problému, Navržené řešení).
  2. Ověř: python3 -m pytest -q (vše musí projít), python3 -m flake8 (bez výstupu), u rout navíc smoke test (sekce 3).
  3. Označ bod [x], vyplň „Poznámka po dokončení“ s datem, změněnými soubory a důkazy (výsledky testů/smoke), aktualizuj „Poslední aktualizace“ v záhlaví.
  4. Commitni (styl viz sekce 8) a pushni do main; pak pokračuj dalším bodem.
- Nová zjištění mimo rozsah aktuálního bodu NEŘEŠ bokem – zapiš je jako nový bod na konec odpovídající priority v opravy-todo.md se strukturou: název (priorita, typ), Soubor/funkce, Popis problému, Navržené řešení, Ověření, Závislosti, Poznámka po dokončení.
- Manuální body nebo body vyžadující externí zásah (GUI, externí účet/služba, SMTP, GitHub settings, PythonAnywhere web tab, fyzická akce) neřeš automaticky – připrav NÁVOD KROK ZA KROKEM pro začátečníka (šablona v AI-INSTRUKCE.md sekci 5B) a popsat, co přesně je potřeba od uživatele.
- Před rozsáhlou změnou udělej checkpoint commit nebo zálohu dotčených souborů.

==================================================

## 3. PŘÍKAZY

Vše spouštěj z kořene projektu. Používej JEN tyto (verifikovány):

- Instalace: pip install -r requirements.txt (konflikt verzí je opraven – bod 1 hotový).
- Testy: python3 -m pytest -q (konfigurace pytest.ini, ~162 testů, běží ~15 s; vše musí projít).
- Lint: python3 -m flake8 (konfigurace setup.cfg, max-line-length 120; musí být bez výstupu).
- Formátování: black --line-length 120 <soubor>.
- Dev server: python app.py → http://localhost:5000. Produkce: gunicorn app:app (Procfile.txt; na PythonAnywhere přes WSGI wsgi.py).
- Smoke test po každé změně kódu:

  python3 -c "import app; c=app.app.test_client(); print(c.get('/').status_code, c.get('/api/v1/health').status_code)"

  → musí vypsat: 200 200
- Obnova dat po experimentech s Excel: git checkout -- excel data (data/ je v gitu nesledované, týká se hlavně sledované šablony excel/Hodiny_Cap_vzor.xlsx).
- Kontrola čistého stromu: git status --short.

NEPOUŠTĚT:

- Žádné ruční zapisování do excel/Hodiny_Cap_vzor.xlsx ani do živých dat (excel/, data/) mimo služby aplikace pod zámek EXCEL_FILES_LOCK (services/file_locks.py).
- git push --force, git reset --hard (ručně), gh pr merge, mazání větví, vytváření větví/PR.
- Destruktivní akce (mazání souborů, reset dat, DB migrace) – vždy se nejdřív zeptej.
- python3 -m pylint (nesourodá konfigurace, není součástí brány kvality).

==================================================

## 4. ZNÁMÉ PRE-EXISTING PROBLÉMY

- Stav k poslední aktualizaci (2026-12-03, po bodu 66 + MCP server): žádné známé otevřené problémy. Všech 66 bodů v opravy-todo.md je [x], ~162 testů prochází, flake8 je čistý. Historicky vyřešené P1 rizika (konflikt requirements, nezabezpečený webhook, přepis runtime dat deployem, race condition zápisů do Excelu, ničení vzorců cache) – detaily v opravy-todo.md.
- Ověření proti čistému stromu: pokud po spuštění testů/smoke testu narazíš na chybu, ověř, zda existuje i na čistém stromu: git stash && <reprodukční příkaz> && git stash pop. Pozor: aplikace i testy mohou zapsat do excel/ a data/ – před porovnáním vždy git checkout -- excel data (data/ je nesledované, případné změny tam ignoruj).
- Poznámka: počty testů a stav flake8 se můžou posunout; aktuální čísla vždy ber z poslední „Poznámka po dokončení“ a z vlastního běhu, ne z paměti.

==================================================

## 5. BODY VYŽADUJÍCÍ ROZHODNUTÍ UŽIVATELE

Pravidlo: Když opravy-todo.md obsahuje 3 body, u kterých je potřeba rozhodnutí uživatele (např. volba designu, zásah do šablony, zrušení funkce – viz historický bod 50), AI VYPIŠE pro každý bod:

- číslo bodu,
- stručný polopatický popis problému (co se děje a proč se to musí rozhodnout),
- možnosti odpovědí (A, B, C…), přičemž možnost „A“ vždy obsahuje doporučenou volbu AI se stručným zdůvodněním (dopad, riziko, námaha).

AI PŘERUŠÍ práci a počká na odpovědi uživatele, než tyto body začne řešit. Rozhodnutí následně zdokumentuj u dokončeného bodu v opravy-todo.md (formát: „Poznámka po rozhodnutí (datum): uživatel zvolil X – implementováno …“).
Destruktivní nebo rizikové kroky (mazání dat, migrace, produkční deploy, přepsání živých Excel souborů) vždy schvaluj předem, i když body v seznamu nejsou.

==================================================

## 6. BODY PRO AI V CLI (které nemůžeš dokončit)

Pravidlo: Když opravy-todo.md obsahuje 3 body, které nemůžeš dokončit z jakéhokoliv důvodu (sandbox limit, chybějící přístup, dlouhý běh), ale jsou proveditelné v terminálu na stroji uživatele, sestav JEDEN samostatný kopírovatelný prompt s instrukcemi pro AI v CLI, která tyto tři body dokončí.

Prompt MUSÍ obsahovat:

- pracovní adresář /home/cowley/Documents/Github/hodiny/ a čísla bodů,
- přesné příkazy a cesty k výstupním souborům (reporty ukládat jako .md v repu, např. docs/cli_report_<datum>.md),
- projektová a git pravidla: práce jen na main, žádné větve/PR, zákaz --force, zákaz ručního zápisu do excel/ a data/ mimo služby pod EXCEL_FILES_LOCK, commit zprávy v češtině s trailerem Co-authored-by: CowleyCZE <CowleyCZE@users.noreply.github.com>,
- ověřovací bránu: python3 -m pytest -q + python3 -m flake8 bez výstupu,
- jasný požadavek, aby AI v CLI na závěr napsala stručnou zprávu PRO TEBE (hlavní AI) s výsledky pro každý bod: co se povedlo, naměřené hodnoty/výstupy, kde jsou uloženy reporty, co zbylo.

Šablona promptu: AI-INSTRUKCE.md sekce 5A.
Po dokončení práce AI v CLI VŽDY: git pull --ff-only origin main, přečti vygenerované reporty, ověř testy a skutečný stav kódu – teprve poté označ body jako hotové (případně je dodělej/oprav).

==================================================

## 7. ŽÁDOST O INFORMACE PŘES AI V CLI

Pravidlo: Pokud potřebuješ informace, ke kterým nemáš přístup ani možnost je získat, ale AI v CLI na stroji uživatele ano (lokální SQLite data/hodiny.sqlite3, logy v logs/, živé služby, výstupy terminálových příkazů, stav na PythonAnywhere), vyžádej si je UVNITŘ promptu pro AI v CLI (viz bod 6).

- Přesně uveď: jaká data, odkud (soubory/příkazy) a v jakém formátu potřebuješ.
- AI v CLI má požadované informace zapsat do souboru .md v repozitáři (např. docs/cli_report_<datum>.md) a commitnout na main (žádné tajné hodnoty – tokeny, hesla, .env!).
- Po git pull --ff-only si soubor přečti a teprve pak pokračuj v práci s vyhodnocenými daty.

==================================================

## 8. TECHNICKÉ ZVYKY

- Jazyk: čeština ve všech komentářích, docstringech, log hláškách, flash zprávách, commit zprávách i dokumentaci.
- Minimální rozsah změn: neměň nic mimo rozsah právě řešeného bodu; zachovávej styl projektu.
- Architektura: routy (blueprints/) tenké (flash/redirect/render + try/except), logika ve services/. Logování výhradně přes setup_logger z utils/logger.py. Max délka řádku 120 (flake8/black).
- Commit zprávy: česky, stručně popisují co a proč, s trailerem:

  Co-authored-by: CowleyCZE <CowleyCZE@users.noreply.github.com>

  Na GitHubu vytvořené commity navíc znač „(PR #N)“ v merge zprávě, pokud se přes merge dostáváš na main.
- Excel a data:
  - Šablona excel/Hodiny_Cap_vzor.xlsx je výhradně read-only; nové turnusy jsou její kopie (Hodiny_Cap_<týden>.xlsx).
  - Všechny zápisy do Excelu pod modulovým zámkem EXCEL_FILES_LOCK (services/file_locks.py); žádné přímé ruční zápisy do excel/ a data/.
  - Zápis do workbooku vždy s data_only=False (jinak openpyxl při uložení zničí vzorce!); čtecí/reportovací cesty read-only s data_only=True.
  - Merged buňky: zapisovat jen do levé horní (pomoc _write_sheet_cell / kontrola MergedCell).
  - Názvy Hodiny_Cap* matchuj přes „rodinu souborů“ (_file_matches), ne přes přesný název; čísla týdnů řeš jako dvojici (ISO rok, týden), nikdy holé číslo.
  - settings.json: nový klíč MUSÍ být i ve whitelistu _merge_app_settings v services/settings_service.py, jinak se při uložení zahodí; po přímém zápisu na disk volej invalidate_settings_cache().
  - Po externí změně/přejmenování Excel souboru invaliduj workbook cache (invalidate_workbook_cache / ExcelManager.invalidate_workbook).
  - SQLite (services/database.py): jen CREATE TABLE IF NOT EXISTS, žádné migrace bez zeptání.
- Bezpečnost: SECRET_KEY, SMTP a HODINY_API_TOKEN jen z proměnných prostředí; nikdy je nezapisuj do kódu, repa, logů ani výstupů. Testy: test_*.py v kořeni, značky @pytest.mark.integration / @pytest.mark.unit; fixtures pracují přes tmp_path + monkeypatch Config.*_PATH a nikdy nedotýkají excel/ v repu.

==================================================

## 9. DOKUMENTACE

- opravy-todo.md – po KAŽDÉM dokončeném bodu: [x], „Poznámka po dokončení“ s datem a důkazy, „Poslední aktualizace“ v záhlaví; nové problémy jako nové body.
- AI-KONTEXT.md – po každé větší změně (nová služba, routa, datové schéma, past): aktualizuj odpovídající sekci a „Poslední aktualizace“.
- README.md – při změně uživatelsky viditelného chování (nová funkce, nová routa, změna příkazů/hlasových příkazů, závislostí).
- AI-INSTRUKCE.md – při změně pracovního postupu, konvencí nebo eskalačních šablon.
- Nové reporty od AI v CLI ukládat do docs/cli_report_<datum>.md (složku docs/ vytvoř, pokud neexistuje).

==================================================
