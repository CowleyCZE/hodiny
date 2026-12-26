#!/usr/bin/env python3
"""Generátor anonymizované testovací Excel šablony (audit HOD-03).

Vytvoří workbook se stejným layoutem, jaký aplikace očekává
(viz AUTORITATIVNI_SABLONA_HODINY_CAP.md a README), ale výhradně se
smyšlenými zaměstnanci a vzorovými směnami. Žádná skutečná osobní data:
jména jsou záměrně zjevně testovací („Testovací Zaměstnanec 1“ apod.).

Použití:
    python tools/generate_test_template.py [výstup.xlsx]

Výchozí výstup: excel/Hodiny_Cap_test_vzor.xlsx
Šablona slouží pro testy a cvičné obnovení zálohy (tools/restore_drill.py);
produkční šablona excel/Hodiny_Cap_vzor.xlsx se tím nemění.
"""
from __future__ import annotations

import sys
from datetime import date, time, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

FICTIONAL_EMPLOYEES = [
    "Testovací Zaměstnanec 1",
    "Testovací Zaměstnanec 2",
    "Testovací Zaměstnanec 3",
]
# (začátek, konec, čisté hodiny) pro Po–Pá vzorového týdne; víkend volno.
SAMPLE_SHIFTS = [
    (time(6, 0), time(14, 30), 8.0),
    (time(6, 0), time(14, 30), 8.0),
    (time(7, 0), time(15, 30), 8.0),
    (time(6, 0), time(12, 30), 6.0),
    (time(6, 0), time(14, 30), 8.0),
]
DAY_START_COLS = ["B", "D", "F", "H", "J", "L", "N"]  # Po–Ne, páry sloupců
WEEK_NUMBER = 1
WEEK_MONDAY = date(2026, 1, 5)  # pondělí vzorového týdne (smyšlené datum)


def build_test_workbook() -> Workbook:
    wb = Workbook()
    week = wb.active
    week.title = "Týden"

    week["B3"] = WEEK_NUMBER
    week["B4"] = "NÁZEV PROJEKTU : TESTOVACÍ PROJEKT (smyšlená data)"
    week.merge_cells("B4:P4")
    week["A6"] = "Datum"
    week["A7"] = "Čas"
    for day, col in enumerate(DAY_START_COLS):
        day_date = WEEK_MONDAY + timedelta(days=day)
        week[f"{col}80"] = day_date  # autoritativní zápis data (řádek 80)
        week[f"{col}6"] = f"={col}80"
        if day < len(SAMPLE_SHIFTS):
            start, end, _hours = SAMPLE_SHIFTS[day]
            week[f"{col}7"] = start
            end_col = chr(ord(col) + 1)
            week[f"{end_col}7"] = end

    for index, name in enumerate(FICTIONAL_EMPLOYEES):
        row = 8 + index
        week[f"A{row}"] = name
        total = 0.0
        for day, col in enumerate(DAY_START_COLS[: len(SAMPLE_SHIFTS)]):
            hours = SAMPLE_SHIFTS[day][2]
            week[f"{col}{row}"] = hours
            total += hours
        week[f"P{row}"] = total
    week["A1"] = "ANONYMIZOVANÁ TESTOVACÍ ŠABLONA – smyšlení zaměstnanci, žádná skutečná data"
    week["A1"].font = Font(bold=True)

    advances = wb.create_sheet("ZÁLOHY")
    advances["A1"] = "ANONYMIZOVANÁ TESTOVACÍ ŠABLONA – smyšlené částky"
    advances["A1"].font = Font(bold=True)
    advances["B6"] = "Možnost 1"
    advances["D6"] = "Možnost 2"
    for index, name in enumerate(FICTIONAL_EMPLOYEES):
        row = 8 + index
        advances[f"A{row}"] = name
        advances[f"B{row}"] = 100 * (index + 1)   # EUR možnost 1 (smyšlené)
        advances[f"C{row}"] = 2500 * (index + 1)  # Kč možnost 1 (smyšlené)
        advances[f"D{row}"] = 0
        advances[f"E{row}"] = 0
        advances[f"F{row}"] = f"=B{row}+D{row}"
        advances[f"G{row}"] = f"=C{row}+E{row}"
        advances[f"Z{row}"] = WEEK_MONDAY
    return wb


def main(argv: list[str] | None = None) -> int:
    args = sys.argv[1:] if argv is None else argv
    output = Path(args[0]) if args else Path("excel/Hodiny_Cap_test_vzor.xlsx")
    output.parent.mkdir(parents=True, exist_ok=True)
    build_test_workbook().save(output)
    print(f"Testovací šablona zapsána: {output} "
          f"({len(FICTIONAL_EMPLOYEES)} smyšlených zaměstnanců, žádná skutečná data)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
