"""Load cached cell values from an xlsx (``data_only=True``)."""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook  # type: ignore[import-untyped]
from openpyxl.cell.read_only import EmptyCell  # type: ignore[import-untyped]

from modelsdk.models import SheetValues


def _format_header_fragment(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, str):
        s = value.strip()
        return s if s else None
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return str(value)
    return str(value).strip() or None


def _normalize_stored_value(value: Any) -> float | str | None:
    """Map openpyxl cell value to :class:`SheetValues` field types."""
    if value is None:
        return None
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, int):
        return float(value)
    if isinstance(value, float):
        return value
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, str):
        return value
    return str(value)


def _sheet_values_from_worksheet(ws: Any) -> SheetValues:
    """Build :class:`SheetValues` using the same label/header rules as :mod:`modelsdk.parser.extractor`."""
    grid: dict[int, dict[int, float | str | None]] = {}
    max_row = 0
    max_col = 0
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, EmptyCell):
                continue
            r, c = cell.row, cell.column
            max_row = max(max_row, r)
            max_col = max(max_col, c)
            grid.setdefault(r, {})[c] = _normalize_stored_value(cell.value)

    labels: dict[int, str] = {}
    for r in range(1, max_row + 1):
        v = grid.get(r, {}).get(1)
        if v is None:
            continue
        if isinstance(v, str) and v != "":
            labels[r] = v
        elif isinstance(v, str):
            continue
        else:
            labels[r] = str(v)

    period_headers: dict[int, str] = {}
    row1 = grid.get(1, {})
    for c in range(2, max_col + 1):
        v = row1.get(c)
        if v is None:
            continue
        text = _format_header_fragment(v)
        if text:
            period_headers[c] = text

    values: dict[int, dict[int, float | str | None]] = {r: dict(cols) for r, cols in grid.items()}

    return SheetValues(
        name=ws.title,
        labels=labels,
        values=values,
        period_headers=period_headers,
    )


def extract_sheet_values(workbook_path: str | Path, sheet_name: str) -> SheetValues:
    """Load one sheet with ``data_only=True``, ``read_only=True``.

    Labels match :func:`modelsdk.parser.extractor.extract_row_labels` (column A).
    Period headers match the prior parser value helper: row 1, columns B onward.

    Cells with no cached value (e.g. workbook never saved by Excel) yield ``None``
    and are stored without error.
    """
    path = Path(workbook_path)
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return _sheet_values_from_worksheet(wb[sheet_name])
    finally:
        wb.close()


def extract_all_sheet_values(workbook_path: str | Path) -> dict[str, SheetValues]:
    """Load every worksheet; same rules as :func:`extract_sheet_values`."""
    path = Path(workbook_path)
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return {ws.title: _sheet_values_from_worksheet(ws) for ws in wb.worksheets}
    finally:
        wb.close()
