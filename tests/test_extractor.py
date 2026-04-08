"""Tests for xlsx formula / label / period extraction."""

from __future__ import annotations

from pathlib import Path

from modelsdk.parser import extract_workbook, formula_to_template

FIXTURE = Path(__file__).resolve().parent / "fixtures" / "sample_model.xlsx"


def test_extract_workbook_formulas() -> None:
    ex = extract_workbook(FIXTURE)
    data = ex.formulas["Data"]
    assert data[(14, 7)] == "=SUM(G10:G13)"
    assert data[(14, 8)] == "=SUM(H10:H13)"
    assert data[(15, 7)] == "=$J$15+G10"
    assert data[(16, 7)] == "=Other!A1+Data!B2"
    assert ex.formulas["Other"] == {}


def test_extract_workbook_labels() -> None:
    ex = extract_workbook(FIXTURE)
    lab = ex.labels["Data"]
    assert lab[1] == "Title"
    assert lab[2] == "Header"
    assert lab[3] == "Revenue"
    assert lab[10] == "R10"
    assert lab[15] == "Abs mix"


def test_extract_workbook_period_headers() -> None:
    ex = extract_workbook(FIXTURE)
    ph = ex.period_headers["Data"]
    assert ph[1] == "Title"
    assert "2024-01-01" in ph[2]
    assert "2024-02-01" in ph[3]
    assert ph[4] == "Jan-24"
    assert ex.period_headers["Other"] == {}


def test_fixture_templates_match_adjacent_columns() -> None:
    ex = extract_workbook(FIXTURE)
    f_g = ex.formulas["Data"][(14, 7)]
    f_h = ex.formulas["Data"][(14, 8)]
    t_g, _ = formula_to_template(f_g, 7)
    t_h, _ = formula_to_template(f_h, 8)
    assert t_g == t_h
