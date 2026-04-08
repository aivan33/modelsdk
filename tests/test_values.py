"""Tests for cached xlsx value extraction."""

from __future__ import annotations

from pathlib import Path

from modelsdk.values import extract_sheet_values

FIXTURE = Path(__file__).resolve().parent / "fixtures" / "sample_model.xlsx"


def test_extract_sheet_values_hr_labels_and_numbers() -> None:
    sv = extract_sheet_values(FIXTURE, "HR")
    assert sv.name == "HR"
    assert sv.labels.get(2) == "CoS"
    assert sv.values[2][8] == 1.0


def test_extract_sheet_values_is_monthly_period_header_row() -> None:
    sv = extract_sheet_values(FIXTURE, "IS_Monthly")
    assert sv.period_headers.get(2) == "Income Statement"
    assert sv.values[4][4] == 0.0


def test_extract_sheet_values_stores_none_without_error() -> None:
    """openpyxl may yield None for uncached formulas; loading must not raise."""
    sv = extract_sheet_values(FIXTURE, "IS_Monthly")
    assert isinstance(sv.values, dict)
    assert all(isinstance(row, dict) for row in sv.values.values())
