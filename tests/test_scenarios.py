"""Tests for scenario selector detection from IF() patterns."""

from __future__ import annotations

from pathlib import Path

from modelsdk.parser.scenarios import detect_scenario_selectors, iter_workbook_formulas

FIXTURE = Path(__file__).resolve().parent / "fixtures" / "sample_model.xlsx"


def test_detect_scenario_selectors_programmatic_ten_rows() -> None:
    cells: list[tuple[str, int, str]] = [
        ("Model", r, f'=IF($D$2=1,{r},{r + 1})') for r in range(1, 11)
    ]
    assert detect_scenario_selectors(cells) == ["$D$2"]


def test_detect_scenario_selectors_below_threshold() -> None:
    cells: list[tuple[str, int, str]] = [
        ("Model", r, f'=IF($D$2=1,{r},{r + 1})') for r in range(1, 10)
    ]
    assert detect_scenario_selectors(cells) == []


def test_detect_scenario_selectors_normalizes_case() -> None:
    cells = [("S", 1, "=IF($d$2,1,0)"), ("S", 2, "=IF( $D$2 ,1,0)")]
    assert detect_scenario_selectors(cells, row_threshold=2) == ["$D$2"]


def test_sample_model_no_if_abs_first_arg() -> None:
    r"""Fixture formulas use IF(MONTH(...)) etc., not IF($...$... at condition start."""
    assert detect_scenario_selectors(iter_workbook_formulas(FIXTURE)) == []
