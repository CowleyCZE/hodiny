# Hodiny – evidence pracovní doby

Kompletní webová aplikace ve Flasku pro evidenci pracovní doby do Excelu, správu zaměstnanců, správu záloh (zálohy/výplaty), generování měsíčních přehledů, náhled Excel souborů a základní „hlasové“ ovládání přes textové příkazy. Aplikace pracuje s jedním „aktivním“ Excel souborem (kopie šablony), který se průběžně doplňuje a lze ho stáhnout nebo poslat e‑mailem.

## Hlavní schopnosti

- Aktivní Excel soubor `Hodiny_Cap.xlsx` vytvářený z autoritativní šablony `Hodiny_Cap:vzor.xlsx`
- Záznam pracovní doby/volna pro vybrané zaměstnance po dnech (počítání čistých hodin − pauza)
- Správa zaměstnanců (přidání, úprava, smazání, výběr pro záznam)
- Zálohy (příspěvky) se sumací po „možnostech“ a měnách (EUR/CZK)
- Měsíční report souhrnů hodin a počtu volných dní
- Náhled obsahu aktivního Excel souboru (read‑only, s omezením řádků)
- Stažení a odeslání aktivního souboru e‑mailem (SMTP)
- Přejmenování/smazání projektových souborů, archivace a založení nového aktivního souboru
- Textové „hlasové“ příkazy pro záznam času a rychlé statistiky
- Pružné logování do souborů s rotací
- **🆕 Editor Excel souborů – úprava buněk přímo v prohlížeči s bezpečným souběžným přístupem**
- **🆕 Automatická synchronizace dat mezi hlavními výkazy a ročními souhrny**
- **🆕 Responzivní design pro všechny velikosti obrazovek**

## Architektura a soubory

- app.py – bootstrap Flask aplikace, registrace blueprintů, inicializace managerů a lifecycle hooky
- blueprints/main.py – dashboard, ruční záznam pracovní doby, odeslání Excelu e-mailem a rychlé zadání z homepage
- blueprints/settings.py – běžné provozní nastavení aplikace
- blueprints/configuration.py – technická Excel konfigurace a související JSON API
- blueprints/excel.py – upload, download, prohlížení a editace Excel souborů
- blueprints/employees.py – správa zaměstnanců a výběru
- blueprints/reports.py – zálohy a měsíční reporty
- services/main_service.py – sdílená logika dashboardu, zápisu času a SMTP odeslání
- services/settings_service.py – perzistence runtime nastavení a technické konfigurace
- services/excel_config_service.py – sdílené čtení dynamické Excel konfigurace
- services/excel_metadata_service.py – perzistence metadat Excel souborů
- services/upload_service.py – validace a zpracování uploadů
- services/excel_view_service.py – příprava dat pro viewer/editor
- config.py – konfigurace cest, šablon, validací, SMTP a „Gemini“ voleb; vytváří chybějící šablonu a složky
- excel_manager.py – zápis/čtení do aktivního Excelu (listy „Týden N“, časy a hodiny, projektové info, měsíční report)
- employee_management.py – správa zaměstnanců + „vybraných“; trvalé uložení v data/employee_config.json
- zalohy_manager.py – práce s listem „Zálohy“ v Excelu (částky, měna, opce, datum)
- utils/logger.py – jednotné logování (RotatingFileHandler do logs/ + konzole lokálně)
- utils/voice_processor.py – zpracování textových příkazů (regex entity), skeleton pro volání Gemini API, rate‑limit a cache
- templates/* – Jinja2 šablony (index, záznam, zaměstnanci, zálohy, nastavení, náhled Excelu, měsíční report)
- static/* – CSS/JS pro UI a podporu akcí (hlasové ovládání, potvrzení, správa zaměstnanců)
- wsgi.py – WSGI vstupní bod (např. pro Gunicorn / PythonAnywhere)
- data/ – konfigurace a uživatelská nastavení (settings.json, employee_config.json)
- excel/ – šablona a generované/aktivní Excel soubory
- logs/ – aplikační logy (rotace)

## Datový model v Excelu (zjednodušeně)

- Autoritativní šablona: `excel/Hodiny_Cap:vzor.xlsx`
- Runtime aktivní soubor: `excel/Hodiny_Cap.xlsx`
- Týdenní listy: „Týden {cislo}“; pokud chybí, kopíruje se z listu „Týden“ nebo se vytvoří prázdný
- Jména zaměstnanců: od řádku 8 ve sloupci A
- Pro každý pracovní den se zapisují:
  - začátek/konec do oddělených buněk v řádku 7 (`B/C`, `D/E`, `F/G`, ...)
  - datum do řádku 80 (B80/D80/F80/H80/J80)
  - čisté hodiny (po odečtení pauzy) k řádku zaměstnance do prvního sloupce páru daného dne (`B/D/F/H/J/L/N`)
- Zálohy: list „Zálohy“, volby v buňkách B80/D80/F80/H80 (popisky možností), hodnoty po zaměstnancích ve sloupcích B..I, datum do sloupce Z

Podrobné mapování a pravidla zápisu jsou v [AUTORITATIVNI_SABLONA_HODINY_CAP.md](AUTORITATIVNI_SABLONA_HODINY_CAP.md).

## Webové rozhraní (routy)

- GET / – přehled týdne/dne, akce pro stažení a e‑mail (pokud existuje aktivní soubor), tlačítko „hlasové“ ovládání
- POST /send_email – odešle aktivní Excel e‑mailem (SMTP_SSL)
- GET+POST /zamestnanci – správa zaměstnanců a výběru
- GET+POST /zaznam – formulář pro záznam pracovní doby/volna pro vybrané zaměstnance, výběr aktivního souboru
- GET /excel_viewer – read‑only náhled aktivního souboru (výběr listu)
- **🆕 GET+POST /excel_editor – interaktivní editor Excel souborů s možností úprav buněk přímo v prohlížeči**
- GET+POST /settings – uložení časových defaultů a projektových informací, propsání do Excelu
- GET /nastaveni – technická konfigurace mapování buněk a správa Excel mappingu
- GET+POST /zalohy – přidání/aktualizace zálohy pro zaměstnance
- POST /voice-command – zpracování textového příkazu JSON; provede záznam času nebo vrátí statistiky
- GET+POST /monthly_report – souhrn hodin a volných dní za měsíc (volitelně filtrováno na vybrané zaměstnance)

Pozn.: Routy jsou nově rozdělené do blueprintů podle domén. `app.py` už řeší jen sestavení aplikace a request lifecycle.

## Hlasové/textové příkazy

Endpoint POST /voice-command očekává JSON:

```json
{ "command": "zapiš práci dnes od 7 do 16 oběd 0.5" }
```

Detekuje:

- action: record_time / get_stats (+ record_free_day přes příznak is_free_day)
- date: „dnes“, „včera“, „zítra“ nebo 2025‑08‑11 / 11.08.2025 / 11/08/2025
- start_time, end_time: „od 7 do 17“, „7‑17“, „7:00‑17:00“, slovně „od sedmi do šestnácti“
- lunch_duration: „oběd 0.5“ (0..4 h)
- get_stats: time_period „week|month|year“ a volitelně jméno zaměstnance

V této aplikaci se používá textový vstup (neposílá se audio). Soubor utils/voice_processor.py obsahuje i skeleton pro volání externího API (Gemini) – pro něj nastavte GEMINI_* proměnné prostředí, pokud chcete rozšířit na reálný STT/LLM.

## Excel Editor - Interaktivní úpravy

Nová funkce **Excel Editor** umožňuje editaci buněk přímo v prohlížeči bez nutnosti stahování souborů:

### Hlavní funkce:
- **Interaktivní tabulka**: Každá buňka je editovatelná textové pole
- **Automatické ukládání**: Změny se okamžitě ukládají do Excel souboru při opuštění buňky nebo stisknutí Enter
- **Vizuální feedback**: Indikátor ukládání zobrazuje stav operace (⏳ Ukládá se... → ✅ Uloženo)
- **Výběr souborů a listů**: Stejně jako u Excel Viewer lze vybrat konkrétní soubor a list
- **Responzivní design**: Plně optimalizováno pro mobilní zařízení a tablety

### Použití:
1. Klikněte na "Editor Tabulek" v navigaci
2. Vyberte soubor a list, který chcete editovat
3. Kliknutím na libovolnou buňku začněte editaci
4. Potvrzení změn: stiskněte Enter nebo klikněte mimo buňku
5. Změny se automaticky uloží a zobrazí se potvrzovací zpráva

### Technické detaily:
- **Thread-safe zápis**: Všechny operace zápisu (Editor i Záznam času) využívají centrální souborový zámek v `ExcelManageru`.
- Bezpečná validace vstupů na backend straně
- Ochrana proti souběžným úpravám a poškození XLSX souborů
- Podpora pro všechny typy dat (text, čísla, formule s automatickým escapováním)
- Kompatibilní se stávající Excel infrastrukturou aplikace

## Požadavky a prostředí

- Python: viz runtime.txt (doporučeno 3.12.7)
- Závislosti: requirements.txt
- OS: Linux/Windows; cesty a logování jsou ošetřené pro běh lokálně i na PythonAnywhere

## Instalace a spuštění

1. Vytvoření a aktivace prostředí

   Doporučujeme virtuální prostředí (venv/conda).

2. Instalace závislostí

    ```bash
    pip install -r requirements.txt
    ```

   Volitelné:

    ```bash
    cp .env.example .env
    ```

3. Lokální vývojový běh

    ```bash
    python app.py
    ```

4. Produkční běh (např. Gunicorn)

    ```bash
    gunicorn wsgi:application
    ```

Adresáře data/, excel/ a logs/ se vytvoří automaticky. Při prvním běhu se do `excel/Hodiny_Cap.xlsx` zkopíruje autoritativní šablona `excel/Hodiny_Cap:vzor.xlsx`, pokud aktivní soubor chybí.

## Konfigurace (proměnné prostředí)

- SECRET_KEY – tajný klíč Flasku (jinak se vygeneruje náhodně při startu)
- GITHUB_WEBHOOK_SECRET – tajný token pro podpis GitHub webhooku (`/webhook/github`; bez něj endpoint vrací 503)

Poznámka k produkci: na PythonAnywhere vždy nastavte trvalý `SECRET_KEY` (Web → Environment variables); bez něj se klíč generuje náhodně při startu a session/CSRF tokeny po restartu workerů neplatí (občasné chyby 400 „Neplatný CSRF token“, odhlášení uživatelů). Aplikace to v logu jasně signalizuje.
- HODINY_BASE_DIR – kořen projektu (default: aktuální složka)
- HODINY_DATA_PATH – cesta k data/ (default: BASE_DIR/data)
- HODINY_EXCEL_PATH – cesta k excel/ (default: BASE_DIR/excel)
- HODINY_SETTINGS_PATH – cesta k settings.json (default: data/settings.json)
- SMTP_SERVER, SMTP_PORT – SMTP konfigurace (default: smtp.gmail.com, 465)
- SMTP_USERNAME, SMTP_PASSWORD – přihlašovací údaje pro SMTP
- RECIPIENT_EMAIL – cílový e‑mail pro odeslání aktivního souboru
- GEMINI_API_KEY, GEMINI_API_URL – přístup k externímu API pro STT/NLP (volitelné)
- GEMINI_REQUEST_TIMEOUT, GEMINI_MAX_RETRIES, GEMINI_CACHE_TTL – síťové/caching parametry
- RATE_LIMIT_REQUESTS, RATE_LIMIT_WINDOW – omezení počtu požadavků pro hlasové API

Poznámka: Tajné hodnoty nesdílejte v repozitáři; nastavte je přes prostředí (např. .env / CI / hosting).

## Rozdělení konfigurace

- `/settings` slouží pro běžné provozní nastavení aplikace
- `/nastaveni` slouží pro technickou konfiguraci mapování dat do Excelu
- `data/settings.json` drží runtime nastavení aplikace
- `config.json` drží technickou konfiguraci Excel mappingu

## Stav refaktoru

- hlavní routy jsou rozdělené do blueprintů `main`, `settings`, `configuration`, `excel`, `employees`, `reports`
- service vrstva drží sdílenou logiku pro nastavení, uploady, dashboard a Excel viewer/editor
- REST API `/api/v1/*` nově používá sdílenou service vrstvu místo duplicitní business logiky v route handleru
- frontend hlasového ovládání je znovu sladěný s homepage quick-entry flow

## Práce s aktivním souborem a projekty

- Aktivní soubor je interně fixovaný na `Hodiny_Cap.xlsx`
- Při absenci se automaticky vytvoří ze šablony při startu aplikace
- Týdenní archivace probíhá automaticky při přechodu na nový týden a vytváří soubory typu `Hodiny_Cap_Tyden_X.xlsx`
- V `/settings` se ukládá název projektu a datumové údaje, které se používají jako runtime metadata pro zápis do Excelu

## Logování

- logs/app.log, excel_manager.log, employee_management.log, verify_excel_data.log apod.
- Rotace po ~1 MB, až 5 záloh
- V lokálním vývoji také výstup na konzoli

## Testy

- K dispozici jsou testovací soubory (pytest). Spusťte: `pytest`
- Doporučení: oddělit integrační testy Excelu (práce se soubory) a jednotkové testy

## Nasazení (příklad)

- Gunicorn: `gunicorn wsgi:application`
- PythonAnywhere: wsgi.py nastaví cesty, vytvoří složky a inicializuje aplikaci; logy v `~/hodiny/logs`

## Známá omezení a tipy

- Excel formáty: při ručním zásahu do šablony zachovejte očekávané listy a buňky
- Zálohy: názvy možností čerpá aplikace z buněk B80/D80/F80/H80 listu „Zálohy“
- Hlasové příkazy: v základu textové; pro audio a LLM transkripci doplňte reálné API a bezpečné zacházení s klíči
- SMTP: některé služby vyžadují specifická hesla pro aplikace (Gmail – App Passwords)

## Rychlá reference rout

- HTML/UI: /, /zaznam, /zamestnanci, /zalohy, /excel_viewer, **/excel_editor**, /settings, /nastaveni, /monthly_report
- Action endpoints: POST /send_email, POST /voice-command, POST /api/quick_time_entry, POST /upload, POST /upload/confirm
- REST API: /api/v1/health, /api/v1/employees, /api/v1/employees/selected, /api/v1/time-entry, /api/v1/time-entries, /api/v1/settings, /api/v1/excel/status

## Fáze 1 – uživatelská vylepšení

- Dashboard zobrazuje součet hodin za dnešek, aktuální týden a měsíc.
- Rychlá tlačítka **Příchod nyní**, **Odchod nyní**, **Začátek přestávky** a **Konec přestávky** doplňují časy do rychlého formuláře.
- Formulář průběžně počítá čistou pracovní dobu po odečtení přestávky.
- Formulář nabízí běžné časové předvolby a ukládá rozpracovaný koncept v prohlížeči.
- Backend ověřuje formát času, pořadí začátku a konce, délku přestávky a extrémně dlouhé směny.
- Nová stránka `/calendar` nabízí měsíční kalendář s hodinami, volnými dny a upozorněním na chybějící záznamy. Kliknutí na den otevře formulář pro jeho doplnění.
- Mobilní navigace využívá existující spodní dotykovou lištu a nové ovládací prvky mají větší dotykovou plochu.

## Fáze 2 – exporty, statistiky a pokročilá správa

- CSV export měsíčních reportů s UTF-8 BOM a českou kompatibilitou pro Excel.
- PDF export měsíčních reportů s českou diakritikou.
- Statistiky podle měsíce, zaměstnanců a jednotlivých dnů; dostupné také přes REST API.
- Centrum kontrol `/issues` pro chybějící záznamy a neobvykle dlouhé součty.
- Aktivní/neaktivní stav zaměstnanců bez odstranění historických jmen.
- Automatická záloha před zápisem docházky, ruční zálohy a bezpečná obnova na `/backups`.
- Auditní historie důležitých operací na `/audit` v JSONL formátu.
- Nové API endpointy `/api/v1/statistics/monthly` a `/api/v1/issues`.

## Fáze 3 – bezpečnost, SQLite a synchronizace

- SQLite databáze `data/hodiny.sqlite3` uchovává uživatele, role, audit, zrcadlené zápisy a stav synchronizace.
- První administrátor se vytvoří na `/auth/setup`; běžné přihlášení je na `/auth/login`.
- Role jsou `admin`, `manager` a `viewer`; administrátor spravuje uživatele na `/auth/users`.
- Pro vynucení přihlášení nastavte `HODINY_AUTH_REQUIRED=1`. Ve výchozím režimu zůstává aplikace kompatibilní s lokálním anonymním používáním.
- Excel zůstává kompatibilním výkazem; úspěšné zápisy se zrcadlí do SQLite a stav lze ověřit přes `/api/v1/sync/status` nebo spustit přes `/api/v1/sync/run`.
- Přidány jsou bezpečnostní hlavičky, `HttpOnly`/`SameSite=Lax` session cookies a ochrana citlivých synchronizačních endpointů podle role.

## Licence a autorství

Tento repozitář je určen pro interní použití. Ujistěte se, že neukládáte citlivé údaje (hesla/API klíče) do verzovacího systému.
# Webhook test
# Webhook test
# Test webhook - St 30. září 2026, 13:30:07 CEST
