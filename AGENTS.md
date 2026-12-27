# AGENTS.md – hodiny

Pokyny pro AI agenty (Muse/Gitta i ostatní). Detailní kontext:
`AI-INSTRUKCE.md`, `AI-KONTEXT.md`, `PROJECT_INSTRUCTION.md`, backlog
`opravy-todo.md`, layout šablony `AUTORITATIVNI_SABLONA_HODINY_CAP.md`.

## Co to je

Flask web pro evidenci pracovní doby zaměstnanců do Excelu: turnusy
(jeden XLSX na turnus), zálohy (výplaty), reporty, kalendář, hlasové
příkazy (Groq Whisper), MCP server, SQLite mirror a audit.

## Příkazy

```bash
pip install -r requirements.txt
python app.py                 # vývojový server (viz README pro produkci/wsgi.py)
python -m pytest              # všechny testy (pytest.ini, testpaths = .)
python -m pytest test_phase2.py   # jeden soubor
python tools/generate_test_template.py   # anonymizovaná testovací šablona
python tools/restore_drill.py            # cvičné obnovení zálohy (vzorová data)
```

## Data a šablony – tvrdá pravidla

- `excel/Hodiny_Cap_vzor.xlsx` je read-only autoritativní šablona; nikdy
  do ní nezapisuj. Nové turnusy vznikají její kopií.
- Skutečná data zaměstnanců (turnusové XLSX, `data/`, `backups/`) nikdy
  necommituj, nekopíruj do testů ani neposílej ven. Pro testy a cvičení
  používej výhradně anonymizovanou šablonu z
  `tools/generate_test_template.py` (smyšlení zaměstnanci).
  Vygenerovaná `excel/Hodiny_Cap_test_vzor.xlsx` je gitignorovaná a
  necommituje se; testy si šablonu generují samy do tmp adresáře.
- Layout buněk (list `Týden`, `ZÁLOHY`, datum v řádku 80, zaměstnanci od
  řádku 8) popisuje `AUTORITATIVNI_SABLONA_HODINY_CAP.md`; strojové
  mapování je v `config.json`. Layout neměň bez aktualizace obou.

## Zálohy a obnova

Zálohy aktivního souboru dělá `services/phase2_services.py`
(`create_backup`/`restore_backup`), UI je na `/backups`. Postup obnovy
a cvičné ověření: `docs/obnova-ze-zalohy.md`. Před zásahem do zálohovací
logiky pusť `python tools/restore_drill.py` a související testy
(`test_phase2.py`, `test_zalohy_manager.py`,
`test_anonymizovana_sablona_a_obnova.py`).

## Struktura

`app.py` bootstrap, `blueprints/` routy, `services/` doménová logika,
`excel_manager.py` zápis/čtení workbooku (cache + atomický save – po
obnově/uploadu cache zneplatni), `mcp_server.py`, testy `test_*.py`
v kořenu.
