"""Load xlsx and extract formulas, row labels, and period header row."""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook  # type: ignore[import-untyped]
from openpyxl.cell.read_only import EmptyCell  # type: ignore[import-untyped]

# Excel serial range roughly covering 1990–2040
_EXCEL_SERIAL_MIN = 30000
_EXCEL_SERIAL_MAX = 60000

_PERIOD_STRING = re.compile(
    r"^(?:(?:Q[1-4]|H[12])\s*['\u2019]?\s*\d{2,4}|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[-\s]\d{2,4})$",
    re.IGNORECASE,
)


@dataclass
class WorkbookExtraction:
    """Raw extraction from an xlsx (formulas + labels + period headers per sheet)."""

    formulas: dict[str, dict[tuple[int, int], str]]
    labels: dict[str, dict[int, str]]
    period_headers: dict[str, dict[int, str]]


def _is_formula_string(value: Any) -> bool:
    return isinstance(value, str) and len(value) > 0 and value[0] == "="


def _is_label_candidate(value: Any) -> bool:
    # Financial models have text labels in leftmost columns; numbers/bools here are
    # unlikely but accepted as fallback.
    if value is None:
        return False
    if _is_formula_string(value):
        return False
    if isinstance(value, (int, float, bool)):
        return True
    if isinstance(value, str) and value.strip() != "":
        return True
    if isinstance(value, (datetime, date)):
        return True
    return False


def _cell_display(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return str(value).strip()


def _is_date_like(value: Any) -> bool:
    if isinstance(value, (datetime, date)):
        return True
    if isinstance(value, (int, float)):
        # Serial 30000–60000 ≈ 1982–2064; risks false positive on regular numbers in
        # this range. Only used for period header detection.
        if _EXCEL_SERIAL_MIN <= float(value) <= _EXCEL_SERIAL_MAX:
            return True
    if isinstance(value, str) and value.strip():
        s = value.strip()
        if _PERIOD_STRING.match(s):
            return True
    return False


def _row_has_date(row_map: dict[int, Any]) -> bool:
    return any(_is_date_like(v) for v in row_map.values())


def extract_workbook(path: str | Path) -> WorkbookExtraction:
    """Read *path* with openpyxl (read_only=True, data_only=False).

    * **formulas**: ``{ sheet_name: { (1-based row, 1-based col): formula_string } }``
    * **labels**: leftmost column with a non-formula, non-empty value per row
    * **period_headers**: first row (top to bottom) where any cell is date-like;
      maps column index → header text for non-empty cells in that row.
    """
    path = Path(path)
    formulas: dict[str, dict[tuple[int, int], str]] = {}
    labels: dict[str, dict[int, str]] = {}
    period_headers: dict[str, dict[int, str]] = {}

    wb = load_workbook(path, read_only=True, data_only=False)
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            sheet_formulas: dict[tuple[int, int], str] = {}
            row_maps: dict[int, dict[int, Any]] = {}

            max_row = ws.max_row or 0
            max_col = ws.max_column or 0
            if max_row == 0 or max_col == 0:
                formulas[sheet_name] = {}
                labels[sheet_name] = {}
                period_headers[sheet_name] = {}
                continue

            for row in ws.iter_rows(
                min_row=1,
                max_row=max_row,
                min_col=1,
                max_col=max_col,
            ):
                for cell in row:
                    if isinstance(cell, EmptyCell):
                        continue
                    r, c = cell.row, cell.column
                    if r not in row_maps:
                        row_maps[r] = {}
                    row_maps[r][c] = cell.value
                    if _is_formula_string(cell.value):
                        sheet_formulas[(r, c)] = cell.value

            sheet_labels: dict[int, str] = {}
            for r in sorted(row_maps):
                cols = row_maps[r]
                for c in sorted(cols):
                    v = cols[c]
                    if _is_label_candidate(v):
                        sheet_labels[r] = _cell_display(v)
                        break

            header_row_idx: int | None = None
            for r in sorted(row_maps):
                if _row_has_date(row_maps[r]):
                    header_row_idx = r
                    break

            headers: dict[int, str] = {}
            if header_row_idx is not None:
                for c, v in sorted(row_maps[header_row_idx].items()):
                    if v is None or (isinstance(v, str) and v.strip() == ""):
                        continue
                    headers[c] = _cell_display(v)

            formulas[sheet_name] = sheet_formulas
            labels[sheet_name] = sheet_labels
            period_headers[sheet_name] = headers
    finally:
        wb.close()

    return WorkbookExtraction(
        formulas=formulas,
        labels=labels,
        period_headers=period_headers,
    )
