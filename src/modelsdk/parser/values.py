"""Extract cached cell values from an xlsx workbook (data_only load)."""

from __future__ import annotations

from modelsdk.models import SheetValues
from modelsdk.values import extract_all_sheet_values


def extract_sheet_values(filepath: str) -> dict[str, SheetValues]:
    """
    Load workbook with ``data_only=True`` and build :class:`SheetValues` per sheet.
    """
    return extract_all_sheet_values(filepath)
