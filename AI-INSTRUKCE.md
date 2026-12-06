# PROJECT INSTRUCTION – HODINY (evidence pracovní doby)

HLAVIČKA
- Hodiny – Flask aplikace pro evidenci pracovní doby do Excelu: turnusy (z šablony excel/Hodiny_Cap_vzor.xlsx), zaměstnanci, zálohy, reporty, export, editace Excelu v prohlížeči, „hlasové“ příkazy, SQLite mirror, audit. Deploy: PythonAnywhere (Gunicorn).
- Repo: https://github.com/CowleyCZE/hodiny.git | hlavní větev: main.
- Stack: Python 3.12, Flask 3.1.1, openpyxl 3.1.5, pandas, SQLite (stdlib), Jinja2, Vanilla JS/CSS, Gunicorn, pytest, flake8, black.
- Prostředí: CI (.github/workflows/ci.yml) na push/PR do main spouští flake8 + pytest (musí projít). Žádný Docker/Makefile. Cesty řídí env HODINY_BASE_DIR. Adresáře: uživatel /home/cowley/Documents/Github/hodiny/ (PythonAnywhere ~/hodiny), sandbox /workspace/github__CowleyCZE__hodiny. Nikdy tokeny/hesla/.env do repa ani logů.

==================================================

1. START NOVÉ SESSION (vždy provést nejdřív)
1. `git pull --ff-only origin main`; `git log --oneline -10` – ověř, zda od minula pracovala AI v CLI (nové commity, docs/cli_report_*.md), aby se neřešila hotová práce.
2. Četba (jen relevantní části): PROJECT_INSTRUCTION.md → AI-INSTRUKCE.md (pravidla, šablony promptů) → AI-KONTEXT.md (architektura, mapování buněk, pasti) → opravy-todo.md.
3. Kontrola: `git status` (čistý strom), `git log --oneline -5`.
4. Rozpracované body ([~]) neber za hotové podle zaškrtnutí – ověř je v kódu na disku a testy (`python3 -m pytest -q`). Je-li poslední bod skutečně hotový, navaž dalším bodem [].
5. Před prací vyhodnoť TODO dle sekcí 5, 6, 7; odpovídají-li podmínky, nejdřív vypiš otázky/prompt a počkej.
6. Odpovědi, poznámky i dokumentace česky.

==================================================

2. POSTUP PRÁCE A GIT
- Práce PŘÍMO na main: po každém dokončeném bodu commit a `git push origin main`. NIKDY nevytvářet větve ani pull requesty; push vždy míří do main.
- Před pushem zkontroluj `git status` a `git log --oneline -5`. Při odmítnutí ochranou větve vypiš chybu a požádej uživatele o úpravu nastavení; nikdy `--force`.
- Zpracování bodů opravy-todo.md (P1 → P3, shora dolů): dokonči bod → ověř `python3 -m pytest -q` (vše musí projít) + `python3 -m flake8` (bez výstupu), u rout navíc smoke test (sekce 3) → označ [x], vyplň „Poznámku po dokončení“ (datum, soubory, důkazy) a záhlaví → commit + push do main → další bod.
- Nová zjištění mimo rozsah bodu neřeš bokem – zapiš je jako nový bod do opravy-todo.md (název s prioritou, Soubor/funkce, Popis, Řešení, Ověření, Závislosti, Poznámka).
- Manuální body / externí zásahy (GUI, SMTP, GitHub settings, PythonAnywhere web tab) neřeš automaticky – připrav NÁVOD KROK ZA KROKEM (šablona v AI-INSTRUKCE.md) a popiš, co je potřeba od uživatele.
- Před rozsáhlou změnou udělej checkpoint commit.

==================================================

3. PŘÍKAZY (z kořene projektu; jen tyto, verifikovány)
- Instalace: `pip install -r requirements.txt`. Testy: `python3 -m pytest -q` (~146 testů + 1 skipped; vše musí projít).
- Lint: `python3 -m flake8` (bez výstupu). Formát: `black --line-length 120 <soubor>`.
- Dev: `python app.py` → http://localhost:5000. Produkce: `gunicorn app:app` (wsgi.py / Procfile.txt).
- Smoke test po každé změně kódu: `python3 -c "import app; c=app.app.test_client(); print(c.get('/').status_code, c.get('/api/v1/health').status_code)"` → `200 200`.
- Po experimentech s Excel: `git checkout -- excel data` (data/ nesledované). Čistý strom: `git status --short`.
NEPOUŠTĚT: ruční zápis do živých dat (excel/, data/) mimo služby pod EXCEL_FILES_LOCK (services/file_locks.py); `git push --force`; ruční `git reset --hard`; `gh pr merge`; vytváření/mazání větví a PR; destruktivní akce (mazání, reset dat, DB migrace) bez zeptání; pylint.

==================================================

4. ZNÁMÉ PRE-EXISTING PROBLÉMY
- Stav k 2026-12-03 (po bodu 66 + MCP server): žádné otevřené problémy; všech 67 bodů opravy-todo.md je [x], testy procházejí, flake8 čistý. Vyřešená P1 rizika (konflikt requirements, nezabezpečený webhook, přepis runtime dat deployem, race condition, ničení vzorců cache) – detaily v opravy-todo.md.
- Ověření chyby proti čistému stromu: `git stash && <reprodukční příkaz> && git stash pop`; předtím vždy `git checkout -- excel data` (aplikace i testy zapisují do excel/ a data/).
- Počty testů a lint se posouvají; ber je z poslední „Poznámky po dokončení“, ne z paměti.

==================================================

5. BODY VYŽADUJÍCÍ ROZHODNUTÍ UŽIVATELE
Pravidlo: Obsahuje-li TODO 3 body vyžadující rozhodnutí uživatele, AI VYPIŠE pro každý: číslo bodu; polopatický popis problému; možnosti (A, B, C…), kde „A“ je vždy doporučená volba AI se zdůvodněním. AI PŘERUŠÍ práci a počká na odpovědi; rozhodnutí zdokumentuje u dokončeného bodu. Destruktivní kroky (mazání dat, migrace, produkční deploy, přepsání živých Excelů) schvaluj vždy předem.

==================================================

6. BODY PRO AI V CLI (které nemůžeš dokončit)
Pravidlo: Obsahuje-li TODO 3 body, které nemůžeš dokončit, ale jsou proveditelné v terminálu na stroji uživatele, sestav JEDEN kopírovatelný prompt pro AI v CLI (šablona: AI-INSTRUKCE.md). Prompt MUSÍ obsahovat: pracovní adresář /home/cowley/Documents/Github/hodiny/ a čísla bodů; přesné příkazy a cesty k výstupům (reporty jako docs/cli_report_<datum>.md); git pravidla (jen main, žádné větve/PR, zákaz --force a ručního zápisu do excel/ a data/, české commity s trailerem `Co-authored-by: CowleyCZE <CowleyCZE@users.noreply.github.com>`); bránu (`python3 -m pytest -q` + `python3 -m flake8` bez výstupu); požadavek, aby AI v CLI na závěr napsala zprávu PRO TEBE s výsledky pro každý bod (co se povedlo, naměřené hodnoty, kde jsou reporty, co zbylo). Po dokončení: `git pull --ff-only origin main`, přečti reporty, ověř testy – teprve pak označ body jako hotové.

==================================================

7. ŽÁDOST O INFORMACE PŘES AI V CLI
Pravidlo: Potřebuješ-li informace, ke kterým nemáš přístup, ale AI v CLI ano (lokální SQLite, logy v logs/, živé služby, výstupy příkazů, PythonAnywhere), vyžádej si je UVNITŘ promptu pro AI v CLI (sekce 6). Přesně uveď: jaká data, odkud, v jakém formátu. AI v CLI je zapíše do .md v repu (např. docs/cli_report_<datum>.md) a commitne na main (bez tajných hodnot!). Po `git pull --ff-only` si je přečti a pokračuj.

==================================================

8. TECHNICKÉ ZVYKY
- Čeština ve všech komentářích, docstringech, log hláškách, flash zprávách, commitech i dokumentaci. Minimální rozsah změn; zachovávej styl projektu. Routy (blueprints/) tenké (flash/redirect/render), logika ve services/, logování jen přes setup_logger (utils/logger.py), max délka řádku 120.
- Commit zprávy česky, stručně, s trailerem: `Co-authored-by: CowleyCZE <CowleyCZE@users.noreply.github.com>`
- Excel: šablona Hodiny_Cap_vzor.xlsx read-only; zápisy jen pod EXCEL_FILES_LOCK; zápis vždy s data_only=False (jinak openpyxl zničí vzorce!), čtení s data_only=True; merged buňky jen do levé horní; Hodiny_Cap* matchuj přes _file_matches, týdny jako (ISO rok, týden); nový klíč settings.json musí být ve whitelistu _merge_app_settings + invalidate_settings_cache(); po externí změně Excelu invaliduj workbook cache; SQLite jen CREATE TABLE IF NOT EXISTS.
- Bezpečnost: SECRET_KEY, SMTP, HODINY_API_TOKEN jen z env. Testy test_*.py v kořeni, značky @pytest.mark.integration/unit; fixtures přes tmp_path + monkeypatch Config.*_PATH, nedotýkají excel/.

==================================================

9. DOKUMENTACE
- opravy-todo.md – po KAŽDÉM bodu: [x], „Poznámka po dokončení“ (datum, důkazy), „Poslední aktualizace“; nové problémy jako nové body.
- AI-KONTEXT.md – po větší změně (služba, routa, schéma, past). README.md – při změně viditelného chování.
- PROJECT_INSTRUCTION.md – při změně postupu; AI-INSTRUKCE.md – při změně pravidel/šablon. Reporty AI v CLI: docs/cli_report_<datum>.md.

==================================================
## 10. ŠABLONY (doplněk k sekcím 5–7)

A) PROMPT PRO CLI AI (sekce 6 a 7):

### PROMPT PRO CLI AI
Pracovní adresář: /home/cowley/Documents/Github/hodiny/
Kontext: Flask aplikace Hodiny (Python 3.12). Testy: python3 -m pytest -q. Lint: python3 -m flake8 (bez výstupu).
Úkol: <čísla bodů z opravy-todo.md, konkrétní popis, soubory, požadovaná změna>
Kroky:
1. <krok 1>
2. <krok 2>
Pravidla:
- Pracuj přímo na větvi main; žádné pracovní větve ani pull requesty; žádný --force.
- Před pushem zkontroluj git status a git log --oneline -5; push na origin main.
- Commit zprávy v češtině s trailerem:
  Co-authored-by: CowleyCZE <CowleyCZE@users.noreply.github.com>
- Nezapisuj ručně do excel/ ani data/ (jen přes služby aplikace pod EXCEL_FILES_LOCK); žádné destruktivní akce; žádné tokeny/hesla/.env do repa či logů.
- Reporty/výstupy ukládej jako .md v repu, např. docs/cli_report_<datum>.md.
Ověření úspěchu: python3 -m pytest -q projde a python3 -m flake8 je bez výstupu.
Na závěr napiš stručnou zprávu PRO HLAVNÍ AI s výsledky pro každý bod: co se povedlo, naměřené hodnoty/výstupy, kde jsou uloženy reporty, co zbylo.
### KONEC PROMPTU

B) NÁVOD KROK ZA KROKEM (manuální body):

### NÁVOD KROK ZA KROKEM
Cíl: <co chceme dosáhnout>
1. <přesný úkon: co kliknout/spustit, v jakém programu, na jaké adrese>
   → Co uvidíš: <očekávaný výsledek>
2. <další úkon>
   → Co uvidíš: <očekávaný výsledek>
Typické problémy:
- <problém> → <řešení>
Úspěch poznáš tak, že: <konkrétní znak úspěchu>
Poté mi pošli: <co přesně zkopírovat/zaslat zpět>
### KONEC NÁVODU
