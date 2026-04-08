"""Tests for formula → template normalization."""

from __future__ import annotations

import pytest

from modelsdk.models import Reference
from modelsdk.parser.templates import (
    column_letters_to_index,
    formula_to_template,
    row_template_consistency,
)


def test_column_letters_to_index() -> None:
    assert column_letters_to_index("A") == 1
    assert column_letters_to_index("Z") == 26
    assert column_letters_to_index("AA") == 27
    assert column_letters_to_index("BA") == 53


def test_relative_range_same_column() -> None:
    tmpl, refs = formula_to_template("=SUM(G674:G677)", 7)
    assert tmpl == "=SUM({col}674:{col}677)"
    assert refs == [
        Reference(
            sheet="",
            row=674,
            col_pattern="relative",
            offset=0,
            is_range=True,
            range_end_row=677,
        )
    ]


def test_absolute_column_kept() -> None:
    tmpl, refs = formula_to_template("=Sheet!$J$159", 7)
    assert tmpl == "=Sheet!$J$159"
    assert refs == [
        Reference(
            sheet="Sheet",
            row=159,
            col_pattern="absolute",
            offset=None,
            is_range=False,
            range_end_row=None,
        )
    ]


def test_cross_sheet_relative_offsets() -> None:
    tmpl, refs = formula_to_template("=Other!A1+Data!B2", 7)
    assert tmpl == "=Other!{col-6}1+Data!{col-5}2"
    assert refs == [
        Reference("Other", 1, "relative", -6, False, None),
        Reference("Data", 2, "relative", -5, False, None),
    ]


def test_adjacent_columns_identical_template() -> None:
    g, _ = formula_to_template("=SUM(G10:G13)", 7)
    h, _ = formula_to_template("=SUM(H10:H13)", 8)
    assert g == h == "=SUM({col}10:{col}13)"


def test_range_different_columns_two_refs() -> None:
    tmpl, refs = formula_to_template("=SUM(G10:H13)", 7)
    assert tmpl == "=SUM({col}10:{col+1}13)"
    assert len(refs) == 2
    assert refs[0].is_range is False
    assert refs[1].is_range is False


@pytest.mark.parametrize(
    ("formula", "col", "expected"),
    [
        ("=G10", 7, "={col}10"),
        ("=G10", 8, "={col-1}10"),
        ("=G10", 6, "={col+1}10"),
    ],
)
def test_relative_single_cell_offsets(formula: str, col: int, expected: str) -> None:
    tmpl, _ = formula_to_template(formula, col)
    assert tmpl == expected


def test_row_template_consistency_majority_not_leftmost() -> None:
    """Canonical template follows the plurality across columns, not the leftmost."""
    # Left column uses absolute $G$10; the other four match each other as relative {col}10.
    formulas_by_col = {
        7: "=$G$10",
        8: "=H10",
        9: "=I10",
        10: "=J10",
        11: "=K10",
    }
    canonical, consistent, breaks, refs = row_template_consistency(formulas_by_col)
    assert canonical == "={col}10"
    assert consistent is False
    assert breaks == [7]
    _, expected_refs = formula_to_template("=H10", 8)
    assert refs == expected_refs
