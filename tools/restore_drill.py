#!/usr/bin/env python3
"""Cvičné obnovení zálohy na vzorových datech (audit HOD-04).

Ověří celý řetěz záloha → poškození aktivního souboru → obnova → porovnání
dat, aniž by sáhlo na produkční soubory: pracuje jen v zadaném pracovním
adresáři (výchozí dočasný) a nad anonymizovanou šablonou
(tools/generate_test_template.py). Používá stejné funkce jako aplikace
(services.phase2_services.create_backup / restore_backup).

Použití:
    python tools/restore_drill.py [--workdir DIR]

Návratový kód 0 = obnova proběhla a vzorková data sedí; 1 = nesedí/chyba.
Postup obnovy produkce je v docs/obnova-ze-zalohy.md.
"""
from __future__ import annotations

import argparse
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl import load_workbook  # noqa: E402

from services.phase2_services import create_backup, list_backups, restore_backup  # noqa: E402
from tools.generate_test_template import FICTIONAL_EMPLOYEES, build_test_workbook  # noqa: E402

# Buňky, které se po obnově porovnávají (vzorek směn a záloh).
SAMPLE_CELLS = [
    ("Týden", "A8"), ("Týden", "B8"), ("Týden", "D8"), ("Týden", "P8"),
    ("Týden", "A10"), ("Týden", "J10"), ("Týden", "B80"),
    ("ZÁLOHY", "A8"), ("ZÁLOHY", "B8"), ("ZÁLOHY", "C9"),
]


def read_sample(path: Path) -> dict[tuple[str, str], object]:
    wb = load_workbook(path, data_only=False)
    try:
        return {(sheet, cell): wb[sheet][cell].value for sheet, cell in SAMPLE_CELLS}
    finally:
        wb.close()


def run_drill(workdir: Path) -> dict:
    """Provede cvičné obnovení; vrací zprávu, při nesouladu vyhodí AssertionError."""
    workdir.mkdir(parents=True, exist_ok=True)
    active = workdir / "Hodiny_Cap_test.xlsx"
    backup_dir = workdir / "backups"

    build_test_workbook().save(active)
    expected = read_sample(active)
    assert expected[("Týden", "A8")] == FICTIONAL_EMPLOYEES[0]

    backup = create_backup(active, backup_dir, reason="drill")
    assert backup.exists() and len(list_backups(backup_dir)) == 1

    # Simulace havárie: aktivní soubor se přepíše neplatným obsahem.
    active.write_bytes(b"POSKOZENO - neni to xlsx")
    try:
        load_workbook(active)
        raise AssertionError("Poškozený soubor šel načíst – simulace havárie selhala.")
    except AssertionError:
        raise
    except Exception:
        pass  # očekávané: poškozený soubor nejde otevřít

    # Před obnovou ověř, že záloha je čitelný workbook (produkční obnova
    # v blueprints/reports.py tuhle kontrolu zatím nedělá – viz dokumentace).
    backup_sample = read_sample(backup)
    assert backup_sample == expected, "Záloha se liší od původních dat ještě před obnovou."

    restore_backup(backup_dir, backup.name, active)
    restored = read_sample(active)
    mismatches = {
        key: (expected[key], restored[key])
        for key in expected if restored[key] != expected[key]
    }
    assert not mismatches, f"Obnovená data nesedí: {mismatches}"
    return {
        "backup": backup.name,
        "compared_cells": len(SAMPLE_CELLS),
        "employees": FICTIONAL_EMPLOYEES,
        "ok": True,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Cvičné obnovení zálohy (vzorová data).")
    parser.add_argument("--workdir", default=None,
                        help="Pracovní adresář cvičení (výchozí: dočasný, po běhu zůstává pro kontrolu)")
    args = parser.parse_args(argv)
    workdir = Path(args.workdir) if args.workdir else Path(
        tempfile.mkdtemp(prefix="hodiny-restore-drill-"))
    try:
        report = run_drill(workdir)
    except (AssertionError, OSError, ValueError) as exc:
        print(f"CVIČNÉ OBNOVENÍ SELHALO: {exc}", file=sys.stderr)
        print(f"Pracovní adresář: {workdir}", file=sys.stderr)
        return 1
    print(f"Cvičné obnovení OK: záloha {report['backup']}, "
          f"porovnáno {report['compared_cells']} buněk, data sedí.")
    print(f"Pracovní adresář: {workdir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
