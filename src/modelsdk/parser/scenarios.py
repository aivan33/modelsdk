"""Scenario selector detection from IF() formula patterns."""

from __future__ import annotations

import re
from collections import defaultdict
from collections.abc import Iterable, Iterator, Mapping
from pathlib import Path

from openpyxl import load_workbook  # type: ignore[import-untyped]
from openpyxl.cell.read_only import EmptyCell  # type: ignore[import-untyped]

# First argument of IF is an absolute ref: IF($D$2=..., IF( $D$2 , ...
SCENARIO_IF_ABS_REF = re.compile(r"IF\s*\(\s*(\$[A-Z]+\$[0-9]+)", re.IGNORECASE)


def row_uses_scenario_if(formula: str) -> bool:
    """True if ``formula`` matches the IF-first-absolute-ref heuristic."""
    if not formula:
        return False
    return SCENARIO_IF_ABS_REF.search(formula) is not None


def _iter_formula_cells(
    formula_sources: Mapping[tuple[str, int, int], str] | Iterable[tuple[str, int, str]],
) -> Iterable[tuple[str, int, str]]:
    if isinstance(formula_sources, Mapping):
        for (sheet, row, _col), formula in formula_sources.items():
            yield (sheet, row, formula)
    else:
        yield from formula_sources


def detect_scenario_selectors(
    formula_sources: Mapping[tuple[str, int, int], str] | Iterable[tuple[str, int, str]],
    *,
    row_threshold: int = 10,
) -> list[str]:
    """Find absolute cell refs used as the first token in IF( conditions across many rows.

    Accepts either ``(sheet, row, col) -> formula`` from :func:`extract_raw_formulas`
    or an iterable of ``(sheet_name, row_number, formula_string)``.

    Row identity is ``(sheet, row)``. Any absolute ref appearing in matching IF
    patterns on ``row_threshold`` or more distinct rows is returned, sorted.
    """
    ref_rows: dict[str, set[tuple[str, int]]] = defaultdict(set)
    for sheet, row, formula in _iter_formula_cells(formula_sources):
        if not formula or not isinstance(formula, str):
            continue
        for match in SCENARIO_IF_ABS_REF.finditer(formula):
            ref = match.group(1).upper()
            ref_rows[ref].add((sheet, row))
    return sorted(ref for ref, rows in ref_rows.items() if len(rows) >= row_threshold)


def iter_workbook_formulas(workbook_path: str | Path) -> Iterator[tuple[str, int, str]]:
    """Yield ``(sheet, row, formula)`` for every cell that contains a formula string."""
    path = Path(workbook_path)
    wb = load_workbook(path, data_only=False, read_only=True)
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell, EmptyCell):
                        continue
                    v = cell.value
                    if isinstance(v, str) and v.startswith("="):
                        yield (sheet_name, cell.row, v)
    finally:
        wb.close()
