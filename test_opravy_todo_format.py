"""HOD-01: strojová pojistka formátu aktivního backlogu ``opravy-todo.md``.

Hotové položky patří do ``opravy-archiv.md``; aktivní soubor má obsahovat
jen otevřenou práci. Test hlídá, aby se hotová ``[x]`` položka nevrátila
do aktivního backlogu, každá otevřená položka měla prioritu a unikátní
číslo a tabulka počtů podle priorit odpovídala skutečnosti.
"""

import re
from pathlib import Path

TODO_PATH = Path(__file__).with_name("opravy-todo.md")

ITEM_RE = re.compile(r"^(\d+)\.\s+\[( |~|x)\]\s+(.*)$")
PRIORITY_RE = re.compile(r"\((P[123])\b")
COUNT_ROW_RE = re.compile(r"^\|\s*(P[123])\s*\|\s*(\d+)\s*\|$")


def _content_outside_code_blocks() -> str:
    """Vrátí obsah bez fenced code-blocků (šablona nové položky)."""
    lines = []
    in_code_block = False
    for line in TODO_PATH.read_text(encoding="utf-8").splitlines():
        if line.strip().startswith("```"):
            in_code_block = not in_code_block
            continue
        if not in_code_block:
            lines.append(line)
    return "\n".join(lines)


def _open_items() -> list[tuple[int, str, str]]:
    """Otevřené položky jako (číslo, stav, zbytek řádku)."""
    items = []
    for line in _content_outside_code_blocks().splitlines():
        match = ITEM_RE.match(line.strip())
        if match:
            items.append((int(match.group(1)), match.group(2), match.group(3)))
    return items


def test_todo_odkazuje_na_archiv():
    assert "[opravy-archiv.md](opravy-archiv.md)" in _content_outside_code_blocks()


def test_zadna_hotova_polozka_v_aktivnim_backlogu():
    done = [number for number, state, _ in _open_items() if state == "x"]
    assert not done, f"Hotové položky patří do archivu, ne sem: {done}"


def test_otevrene_polozky_maji_prioritu_a_unikatni_cisla():
    items = _open_items()
    numbers = [number for number, _, _ in items]
    assert len(numbers) == len(set(numbers)), f"Duplicitní čísla položek: {numbers}"
    for number, state, rest in items:
        assert state in (" ", "~"), f"Položka {number} má neplatný stav [{state}]"
        assert PRIORITY_RE.search(rest), f"Položka {number} nemá prioritu (P1/P2/P3)"


def test_tabulka_poctu_odpovida_polozkam():
    actual = {"P1": 0, "P2": 0, "P3": 0}
    for _, _, rest in _open_items():
        actual[PRIORITY_RE.search(rest).group(1)] += 1

    declared = {}
    for line in _content_outside_code_blocks().splitlines():
        match = COUNT_ROW_RE.match(line.strip())
        if match:
            declared[match.group(1)] = int(match.group(2))

    assert declared == actual, (
        f"Tabulka počtů {declared} neodpovídá položkám {actual}; "
        "aktualizuj tabulku v opravy-todo.md."
    )
