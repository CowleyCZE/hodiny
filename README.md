# Hodiny – evidence pracovné doby

Kompletní webová aplikace ve Flasku pro evidenci pracovní doby zaměstnanců do Excelu: **pracovní turnusy** (jeden Excel soubor na celý turnus), správu zaměstnanců, zálohy (výplaty), měsíční reporty a statistiky, kalendář, náhled a editaci Excel souborů v prohlížeči, textové „hlasové“ příkazy, SQLite mirror a auditní historii.

## Hlavní schopnosti

- **Turnusy** – založení turnusu vytvoří totožnou kopii šablony `excel/Hodiny_Cap_vzor.xlsx`; všechny údaje (pracovní doba, zálohy, projekt) se zapisují do tohoto jednoho souboru
- Záznam pracovní doby/volna pro vybrané zaměstnance po dnech (počítání čistých hodin − pauza) včetně **názvu projektu** (předvyplněný poslední použitý název; více projektů v týdnu se skládá do buňky I4 odděleně „, “)
- Zálohy se sumací po možnostech (jen 2, názvy nastavitelné v Nastavení) a měnách (EUR/CZK) s automatickými součty
- Automatické přejmenování turnusového souboru při zápisu do pozdějšího týdne (`Hodiny_Cap_2.xlsx` → `Hodiny_Cap_2-3.xlsx`, při přechodu roku `Hodiny_Cap_52-1_2027.xlsx`)
- Uzavření turnusu, archivace a možnost vybrat uzavřený turnus zpět k úpravě; bez aktivního turnusu jsou zápisy zamčené s výzvou „Založte nebo vyberte turnus k úpravě.“
- Měsíční report souhrnů hodin a počtu volných dní, CSV i PDF export, statistiky a centrum kontrol `/issues`
- Náhled obsahu Excel souboru (read-only) a **interaktivní editor buněk** přímo v prohlížeči
- Stažení a odeslání turnusového souboru e-mailem (SMTP)
- Textové „hlasové“ příkazy pro záznam času a rychlé statistiky
- Kalendář `/calendar` s hodinami, volnými dny a upozorněním na chybějící záznamy
- Automatická záloha před zápisem, ruční zálohy a obnova na `/backups`; auditní historie na `/audit`
- SQLite databáze: uživatelé a role (admin/manager/viewer), zrcadlení zápisů, synchronizace
- Pružné logování s rotací, responzivní design

## Architektura a soubory

- `app.py` – bootstrap Flask aplikace, registrace blueprintů, request lifecycle, GitHub webhook
- `config.py` – cesty, šablony, validace, výchozí hodnoty (`Config`); vytváří chybějící složky
- `blueprints/` – tenké routy podle domén: `main` (dashboard, záznam, quick entry), `employees`, `reports` (zálohy/reporty/backup/audit), `excel` (upload/viewer/editor), `settings`, `configuration` (mapování buněk), `turnus` (turnusy), `auth`
- `services/` – doménová logika: `main_service`, `turnus_service`, `turnus_file_service`, `excel_week_service`, `excel_config_service`, `settings_service`, `excel_report_service`, `excel_view_service`, `upload_service`, `voice_service`, `sync_service`, `auth_service`, `database`, `api_service`, `phase2_services`
- `excel_manager.py` – zápis/čtení turnusového workbooku (cache + atomic save)
- `zalohy_manager.py` – list „ZÁLOHY“ v turnusovém souboru
- `hodiny2025_manager.py` – měsíční evidence v `excel/Hodiny2026.xlsx` (listy MMhod26/MMcash26)
- `employee_management.py` – zaměstnanci, perzistence `data/employee_config.json`
- `api_endpoints.py` – REST `/api/v1/*`
- `security.py`, `performance_optimizations.py`, `utils/` (logger, voice processor)
- `templates/`, `static/` – Jinja2 šablony a UI (CSS/JS)
- `data/` – `settings.json`, `employee_config.json`, `turnusy.json`, `hodiny.sqlite3`
- `excel/` – šablona `Hodiny_Cap_vzor.xlsx` (read-only) + `Hodiny2026.xlsx` + turnusové soubory
- `logs/`, `backups/` – logy a zálohy (nesledované v gitu)
- `wsgi.py` – WSGI vstupní bod (Gunicorn / PythonAnywhere)

## Datový model (šablona Hodiny_Cap_vzor.xlsx)

Podrobnosti: [AUTORITATIVNI_SABLONA_HODINY_CAP.md](AUTORITATIVNI_SABLONA_HODINY_CAP.md), [Popis_Hodiny_Cap.md](Popis_Hodiny_Cap.md), [MAPOVANI_BUNEK_HODINY2025.md](MAPOVANI_BUNEK_HODINY2025.md); strojové mapování v `config.json`.

- **Šablona `excel/Hodiny_Cap_vzor.xlsx`** je výhradně read-only zdroj – nikdy se do ní nezapisuje; nové turnusy vznikají její totožnou kopií
- **Turnusové soubory:** `Hodiny_Cap_{týden založení}.xlsx`; při zápisu do pozdějšího týdne se přejmenují na `Hodiny_Cap_{start}-{max}.xlsx` (při přechodu roku navíc `_{rok}`)
- **List `Týden`** = šablona pro kopie; pracovní listy se jmenují `Týden {číslo týdne}` (vždy se kopírují, nikdy nepřejmenovávají)
  - B3 – číslo týdne, B4 – popisek „NÁZEV PROJEKTU :“, I4 – názvy projektů (merged I4:P4)
  - řádek 6 – data dnů B6–N6, řádek 7 – časy, řádek 8+ – zaměstnanci (sloupec A), P8 – součet hodin
- **List `ZÁLOHY`:**
  - B6/D6 – názvy možností 1/2 (nastavitelné v Nastavení; prázdné → fallback „Option 1/2“)
  - od řádku 8: A = zaměstnanec, B/D = částky EUR, C/E = částky Kč, F8 = `=B8+D8`, G8 = `=C8+E8`, Z8 = datum

## Webové rozhraní (hlavní routy)

- GET `/` – dashboard (rychlé zadání času, tlačítka Příchod/Odchod/Přestávka, statistiky dne/týdne/měsíce)
- GET+POST `/zaznam` – záznam pracovní doby/volna včetně názvu projektu a popisu práce
- GET `/turnusy` – založení a ukončení turnusů, výběr uzavřeného turnusu k úpravě
- GET+POST `/zalohy` – zálohy zaměstnanců (možnosti 1/2, EUR/CZK)
- GET `/calendar` – měsíční kalendář docházky; GET+POST `/monthly_report` – report + CSV/PDF export
- GET `/excel_viewer`, GET+POST `/excel_editor` – náhled a editace buněk v prohlížeči
- GET+POST `/settings` – pracovní doba, zaměstnanci, možnosti záloh (B6/D6), projektové údaje
- GET `/nastaveni` – technická konfigurace mapování buněk
- GET `/backups`, GET `/audit`, GET `/issues` – zálohy, auditní historie, centrum kontrol
- POST `/send_email`, POST `/voice-command`, POST `/voice-transcribe`, POST `/api/quick_time_entry`, POST `/upload`, POST `/upload/confirm`
- REST API: `/api/v1/health`, `/api/v1/employees`, `/api/v1/time-entry`, `/api/v1/turnus`, `/api/v1/statistics/monthly`, `/api/v1/issues`, `/api/v1/sync/status`, `/api/v1/excel/status`
- Přihlášení (volitelné): `/auth/setup`, `/auth/login`, `/auth/users`

## Hlasové/textové příkazy

Endpoint POST `/voice-command` očekává JSON:

```json
{ "command": "zapiš práci dnes od 7 do 16 oběd 0.5" }
```

Detekuje: action (record_time / get_stats / record_free_day), datum („dnes“, „včera“, „zítra“, formáty data), časy („od 7 do 17“, „7:00–17:00“, slovně), pauzu („oběd 0.5“, 0–4 h) a statistiky (week|month|year + jméno).

### Groq Whisper (skutečné audio)

Tlačítko „Hlasové ovládání“ nahrává zvuk v prohlížeči (MediaRecorder, max. 60 s) a posílá ho na
POST `/voice-transcribe` (multipart, pole `audio`). Server nahrávku nikam neukládá – přepíše ji přes
[Groq Whisper](https://console.groq.com/docs/speech-to-text) (výchozí model `whisper-large-v3-turbo`,
jazyk `cs`) a přepis zpracuje stejně jako textový příkaz, vždy jako náhled (dry-run) k potvrzení.
Bez nastaveného `GROQ_API_KEY`, při vyčerpání limitu (HTTP 429) nebo výpadku Groqu se frontend
automaticky vrátí k rozpoznávání v prohlížeči (Web Speech API).

Nastavení: vytvořte účet a API klíč na https://console.groq.com a vložte klíč jen do lokálního
`.env` / prostředí hostingu jako `GROQ_API_KEY` (nikdy do gitu). Volitelně
`GROQ_WHISPER_MODEL` (`whisper-large-v3-turbo` nebo `whisper-large-v3`), `GROQ_WHISPER_LANGUAGE`,
`GROQ_WHISPER_TIMEOUT`, `GROQ_WHISPER_MAX_BYTES` (výchozí 10 MB, strop 25 MB).

Limity ověřené v oficiální dokumentaci 26. 12. 2026
([rate limits](https://console.groq.com/docs/rate-limits)): free tarif Whisperu má
10 požadavků/min, 100 požadavků/den, 1 800 audio sekund/hod a 7 200 audio sekund/den
(2 hodiny denně) na organizaci a max. 25 MB na soubor; přesné limity organizace ukazuje
konzole Groqu (Settings → Limits). Pro hlasové příkazy evidence to bohatě stačí.
Nahrávka odchází ke Groqu k přepisu – neříkejte do ní citlivé údaje nad rámec příkazu.

## MCP server (AI integrace)

Aplikaci lze používat i přes Model Context Protocol – AI klienti (Claude Desktop, Cursor, Gemini CLI, ...)
získají nástroje pro čtení a zápis docházky. Server `mcp_server.py` je tenký HTTP wrapper nad
REST API `/api/v1/*` – veškerá logika, validace, zámky i audit zůstávají ve Flask aplikaci.

1. Instalace (jen pro MCP server, produkce aplikace to nepotřebuje):

   ```bash
   pip install -r requirements-mcp.txt
   ```

2. Proměnné prostředí (viz `.env.example`):
   - `HODINY_MCP_BASE_URL` – URL běžící aplikace (default `http://localhost:5000`; lokálně spusť `python app.py`)
   - `HODINY_MCP_TOKEN` – API token, pokud aplikace vyžaduje `HODINY_API_TOKEN`
   - `HODINY_API_TOKEN` (aplikace) – pokud nastaven, zapisové `/api/v1` endpointy vyžadují hlavičku `X-API-Token`
     (doporučeno při veřejné URL, např. PythonAnywhere)

3. Registrace v AI klientu (ukázka Claude Desktop / `claude mcp add`):

   ```json
   {
     "mcpServers": {
       "hodiny": {
         "command": "python",
         "args": ["/cesta/k/hodiny/mcp_server.py"],
         "env": { "HODINY_MCP_BASE_URL": "http://localhost:5000" }
       }
     }
   }
   ```

Dostupné nástroje (16): `zdravi`, `seznam_zamestnancu`, `vybrani_zamestnanci`, `nastav_vybrane_zamestnance`,
`zapis_dochazku`, `zaznamy_tydna`, `mesicni_statistika`, `kontrolni_vyzvy`, `stav_excelu`, `stav_turnusu`,
`zalozeni_turnusu`, `ukonceni_turnusu`, `nastaveni`, `uloz_nastaveni`, `stav_synchronizace`, `spustit_synchronizaci`.

## Požadavky a prostředí

- Python 3.12 (viz `runtime.txt`), závislosti v `requirements.txt`
- Linux/Windows; cesty a logování fungují lokálně i na PythonAnywhere

## Instalace a spuštění

1. Vytvoř a aktivuj virtuální prostředí (venv/conda)
2. Instalace závislostí:

   ```bash
   pip install -r requirements.txt
   ```

   Volitelné: `cp .env.example .env`

3. Lokální vývoj:

   ```bash
   python app.py
   ```

4. Produkce:

   ```bash
   gunicorn wsgi:application
   ```

Adresáře `data/`, `excel/` a `logs/` se vytvoří automaticky. Šablona `excel/Hodiny_Cap_vzor.xlsx` je součástí repozitáře; první turnusový soubor vznikne jejím zkopírováním při založení turnusu na `/turnusy`.

## Konfigurace (proměnné prostředí)

- `SECRET_KEY` – tajný klíč Flasku (v produkci vždy nastavit trvale, jinak session/CSRF po restartu neplatí)
- `GITHUB_WEBHOOK_SECRET` – podpis GitHub webhooku (`/webhook/github`)
- `HODINY_BASE_DIR` – kořen projektu (default: aktuální složka)
- `HODINY_DATA_PATH`, `HODINY_EXCEL_PATH`, `HODINY_SETTINGS_PATH`, `HODINY_DATABASE_PATH` – cesty k datům
- `HODINY_AUTH_REQUIRED=1` – vynutí přihlášení (bez ní zůstává aplikace kompatibilní s anonymním používáním)
- `SMTP_SERVER`, `SMTP_PORT`, `SMTP_USERNAME`, `SMTP_PASSWORD`, `RECIPIENT_EMAIL` – e-mail odesílání
- `GROQ_API_KEY` – klíč Groq Whisper pro přepis hlasových příkazů (volitelné, bez něj běží rozpoznávání v prohlížeči)
- `GROQ_WHISPER_MODEL`, `GROQ_WHISPER_LANGUAGE`, `GROQ_WHISPER_TIMEOUT`, `GROQ_WHISPER_MAX_BYTES` – nastavení přepisu (volitelné)
- `RATE_LIMIT_REQUESTS`, `RATE_LIMIT_WINDOW` – rate limit hlasového API

Tajné hodnoty nikdy neukládejte do repozitáře; nastavujte je přes prostředí (.env / CI / hosting).

## Rozdělení konfigurace

- `/settings` – běžné provozní nastavení aplikace (časy, zaměstnanci, možnosti záloh, projekt)
- `/nastaveni` – technická konfigurace mapování buněk do Excelu
- `data/settings.json` – runtime nastavení aplikace; `data/turnusy.json` – turnusy
- `config.json` – technické mapování buněk Excelu

## Práce s turnusy a soubory

- Pracovní doba, zálohy i projekt se zapisují výhradně do turnusového souboru aktivního (nebo vybraného k úpravě) turnusu
- Ukončení turnusu vytvoří archivní kopii do `backups/` a uvolní aplikaci pro nový turnus
- Do uzavřeného turnusu lze doplňovat data po jeho vybrání k úpravě (tlačítko „Vybrat k úpravě“ na `/turnusy`)
- Automatická záloha turnusového souboru probíhá před každým zápisem; ruční zálohy a obnova na `/backups`

## Logování

- `logs/app.log`, `excel_manager.log`, `employee_management.log` apod.
- Rotace po ~1 MB, až 5 záloh; v lokálním vývoji i výstup na konzoli

## Testy a vývoj

- Testy: `python -m pytest -q` (jednotkové i integrační, značky `unit`/`integration`)
- Lint: `python -m flake8` (max. délka řádku 120, `setup.cfg`)
- Formátování: `black --line-length 120 <soubor>`
- Součástí repozitáře je i `AI-INSTRUKCE.md` (pracovní postup AI agenta) a `AI-KONTEXT.md` (rychlý přehled projektu pro AI)

## Nasazení

- Gunicorn: `gunicorn wsgi:application`
- PythonAnywhere: `wsgi.py` nastaví cesty, vytvoří složky a inicializuje aplikaci; logy v `~/hodiny/logs`
- Push na `main` spustí webhook, který na produkci stáhne nejnovější verzi (`GITHUB_WEBHOOK_SECRET` chrání podpis)

## Známá omezení a tipy

- Při ručním zásahu do šablony zachovejte očekávané listy a buňky – kopie turnusů dědí její strukturu i vzorce
- Do šablony `Hodiny_Cap_vzor.xlsx` se nezapisuje (je zdrojem pro kopie); upravte ji jen záměrně a verzovaně
- Názvy možností záloh se čtou z buněk B6/D6 listu „ZÁLOHY“; staré „Option 3/4“ jsou zrušené a zápis je odmítne
- Vzorce v souborech (`P8`, `F8`, `G8`) – aplikace je zapisuje neporušené; neukládejte soubory nástroji, které vzorce nahradí hodnotami
- Hlasové příkazy: audio přepisuje Groq Whisper (s `GROQ_API_KEY`), jinak rozpoznávání v prohlížeči; zápis vždy až po potvrzení náhledu
- SMTP: Gmail vyžaduje heslo pro aplikace (App Passwords)

## Licence a autorství

Tento repozitář je určen pro interní použití. Ujistěte se, že neukládáte citlivé údaje (hesla/API klíče) do verzovacího systému.
