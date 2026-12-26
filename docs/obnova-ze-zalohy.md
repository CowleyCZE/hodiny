# Obnova evidence ze zálohy – postup a cvičné ověření

## Jak zálohy fungují

- Zálohy jsou kopie aktivního turnusového XLSX v `backups/`
  (`services/phase2_services.py`: `create_backup`, `list_backups`,
  `restore_backup`). Vznikají automaticky před zápisem (`before_entry`,
  drží se posledních 50), ručně a před obnovou (`before_restore`).
- Obnova v UI: `/backups` → vybrat zálohu → obnovit. Aplikace nejdřív
  vytvoří `before_restore` kopii aktuálního souboru, pak zálohu atomicky
  nahradí aktivní soubor, zneplatní cache workbooku a zapíše audit
  `BACKUP_RESTORED` (`blueprints/reports.py`).

## Postup obnovy při havárii

1. Zastav zápisy (nikdo právě nezapisuje směny).
2. Na `/backups` ověř čas nejnovější zálohy; pokud UI neběží, zálohy jsou
   soubory `backups/*.xlsx` pojmenované podle času a důvodu.
3. Obnov přes UI. Ruční náhrada souboru jen výjimečně: nejdřív si aktivní
   soubor zkopíruj stranou, pak zálohu zkopíruj na jeho místo a aplikaci
   restartuj (kvůli cache workbooku).
4. Po obnově zkontroluj vzorek: poslední zapsaný týden, součty hodin
   a zálohy zaměstnanců proti očekávání; zkontroluj `/audit`.

## Cvičné ověření (bez produkčních dat)

```bash
python tools/restore_drill.py            # dočasný adresář
python -m pytest test_anonymizovana_sablona_a_obnova.py
```

Cvičení vytvoří anonymizovanou šablonu
(`tools/generate_test_template.py`, smyšlení zaměstnanci), zazálohuje ji
stejnou funkcí jako aplikace, aktivní soubor poškodí, obnoví ze zálohy
a porovná vzorek buněk směn a záloh. Doporučená frekvence: po každé změně
zálohovací logiky a aspoň jednou za turnus ručně nad kopií skutečné zálohy
v odděleném adresáři (nikdy nad produkčním souborem).

## Zjištěné mezery

- `restore_backup` nekontroluje, že záloha je čitelný XLSX, než nahradí
  aktivní soubor. Poškozená záloha by aktivní soubor přepsala neplatným
  obsahem; zachrání to `before_restore` kopie, ale lepší je před obnovou
  zálohu otevřít (openpyxl) a neplatnou odmítnout – cvičení tuhle kontrolu
  dělá, produkční cesta zatím ne. Návrh: přidat kontrolu do
  `restore_backup` a test.
- Zálohy kryjí jen aktivní turnusový soubor, ne `data/` (zaměstnanci,
  nastavení, SQLite). Obnova celého prostředí vyžaduje zálohu i těchto dat.
