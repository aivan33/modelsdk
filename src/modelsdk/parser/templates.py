"""Formula strings → templates with {col±offset} placeholders and Reference list."""

from __future__ import annotations

import re
from collections import Counter

from modelsdk.models import Reference

# A1-style address after optional sheet prefix. Column letters 1–3 (XFD).
_REF_RE = re.compile(
    r"(?P<sheet>(?:'(?:[^']|'')+'|[A-Za-z0-9_]+)!)?"
    r"(?P<s1>\$?)(?P<sc>[A-Za-z]{1,3})(?P<s2>\$?)(?P<sr>\d+)"
    r"(?::(?P<e1>\$?)(?P<ec>[A-Za-z]{1,3})(?P<e2>\$?)(?P<er>\d+))?",
    re.IGNORECASE,
)


def column_letters_to_index(letters: str) -> int:
    """1-based column index (A=1, Z=26, AA=27, …)."""
    n = 0
    for ch in letters.upper():
        if not ("A" <= ch <= "Z"):
            break
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def _normalize_sheet_prefix(sheet_part: str | None) -> str:
    if not sheet_part:
        return ""
    s = sheet_part[:-1]
    if s.startswith("'") and s.endswith("'"):
        return s[1:-1].replace("''", "'")
    return s


def _placeholder_for_col(formula_col: int, col_letters: str) -> str:
    idx = column_letters_to_index(col_letters)
    offset = idx - formula_col
    if offset == 0:
        return "{col}"
    if offset > 0:
        return f"{{col+{offset}}}"
    return f"{{col{offset}}}"


def _append_refs(
    refs: list[Reference],
    sheet: str,
    s1: str,
    sc: str,
    s2: str,
    sr: str,
    *,
    formula_col: int,
    is_range: bool,
    range_end_row: str | None,
) -> None:
    row = int(sr)
    if s1 == "$":
        refs.append(
            Reference(
                sheet=sheet,
                row=row,
                col_pattern="absolute",
                offset=None,
                is_range=is_range,
                range_end_row=int(range_end_row) if range_end_row is not None else None,
            )
        )
        return
    idx = column_letters_to_index(sc)
    offset = idx - formula_col
    refs.append(
        Reference(
            sheet=sheet,
            row=row,
            col_pattern="relative",
            offset=offset,
            is_range=is_range,
            range_end_row=int(range_end_row) if range_end_row is not None else None,
        )
    )


def _cell_template(
    s1: str,
    sc: str,
    s2: str,
    sr: str,
    formula_col: int,
) -> str:
    if s1 == "$":
        return f"{s1}{sc}{s2}{sr}"
    ph = _placeholder_for_col(formula_col, sc)
    return f"{ph}{s2}{sr}"


def formula_to_template(formula: str, formula_col: int) -> tuple[str, list[Reference]]:
    """Replace relative A1 column parts with ``{col}`` / ``{col±n}``; keep absolute ``$`` columns.

    *formula_col* is **1-based** (openpyxl column index of the cell containing *formula*).
    Returns the template string and a ``Reference`` list (one per matched address; same-column
    ranges use a single ``Reference`` with ``is_range=True``; two-column ranges use two entries).
    """
    refs: list[Reference] = []
    matches = list(_REF_RE.finditer(formula))
    if not matches:
        return formula, refs

    out = []
    pos = 0
    for m in matches:
        start, end = m.span()
        out.append(formula[pos:start])
        pos = end

        sheet_raw = m.group("sheet")
        sheet = _normalize_sheet_prefix(sheet_raw)
        s1, sc, s2, sr = m.group("s1"), m.group("sc"), m.group("s2"), m.group("sr")
        e1 = m.group("e1")
        ec = m.group("ec")
        er = m.group("er")

        if ec is not None and er is not None:
            e2 = m.group("e2") or ""
            start_t = _cell_template(s1, sc, s2, sr, formula_col)
            end_t = _cell_template(e1, ec, e2, er, formula_col)

            out.append(f"{sheet_raw or ''}{start_t}:{end_t}")

            same_col_abs = s1 == "$" and e1 == "$" and sc.upper() == ec.upper()
            same_col_rel = s1 != "$" and e1 != "$" and sc.upper() == ec.upper()

            if same_col_abs or same_col_rel:
                _append_refs(
                    refs,
                    sheet,
                    s1,
                    sc,
                    s2,
                    sr,
                    formula_col=formula_col,
                    is_range=True,
                    range_end_row=er,
                )
            else:
                _append_refs(
                    refs,
                    sheet,
                    s1,
                    sc,
                    s2,
                    sr,
                    formula_col=formula_col,
                    is_range=False,
                    range_end_row=None,
                )
                _append_refs(
                    refs,
                    sheet,
                    e1,
                    ec,
                    e2,
                    er,
                    formula_col=formula_col,
                    is_range=False,
                    range_end_row=None,
                )
        else:
            cell_t = _cell_template(s1, sc, s2, sr, formula_col)
            out.append(f"{sheet_raw or ''}{cell_t}")
            _append_refs(
                refs,
                sheet,
                s1,
                sc,
                s2,
                sr,
                formula_col=formula_col,
                is_range=False,
                range_end_row=None,
            )

    out.append(formula[pos:])
    return "".join(out), refs


def row_template_consistency(
    formulas_by_col: dict[int, str],
) -> tuple[str, bool, list[int], list[Reference]]:
    """
    Canonical template is the plurality winner (most frequent across columns).
    Break columns are those whose template differs from that canonical.
    Reference list is taken from the leftmost column that matches the canonical template.
    """
    if not formulas_by_col:
        return "", True, [], []
    cols_sorted = sorted(formulas_by_col)
    col_to_template: dict[int, str] = {}
    col_to_refs: dict[int, list[Reference]] = {}
    for c in cols_sorted:
        t, refs = formula_to_template(formulas_by_col[c], c)
        col_to_template[c] = t
        col_to_refs[c] = refs

    counts = Counter(col_to_template[c] for c in cols_sorted)
    max_count = max(counts.values())
    winners = [tmpl for tmpl, n in counts.items() if n == max_count]

    def _leftmost_col_for(tmpl: str) -> int:
        return min(col for col in cols_sorted if col_to_template[col] == tmpl)

    canonical = min(winners, key=lambda tmpl: (_leftmost_col_for(tmpl), tmpl))
    ref_col = min(col for col in cols_sorted if col_to_template[col] == canonical)
    refs = col_to_refs[ref_col]

    breaks = [c for c in cols_sorted if col_to_template[c] != canonical]
    consistent = len(breaks) == 0
    return canonical, consistent, breaks, refs
