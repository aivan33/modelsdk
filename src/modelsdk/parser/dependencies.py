"""Build forward and reverse dependency indexes from extracted formula references."""

from __future__ import annotations

from modelsdk.models import Reference

CellKey = tuple[str, int]


def reference_targets(ref: Reference) -> list[CellKey]:
    """Resolve a reference to one or more (sheet, row) target cells."""
    if ref.is_range and ref.range_end_row is not None:
        return [(ref.sheet, r) for r in range(ref.row, ref.range_end_row + 1)]
    return [(ref.sheet, ref.row)]


def build_dependency_indexes(
    references_by_row: dict[CellKey, list[Reference]],
) -> tuple[dict[CellKey, list[Reference]], dict[CellKey, list[CellKey]]]:
    """
    Build forward and reverse dependency indexes.

    Forward: (sheet, row) -> references emitted by that row's formulas.
    Reverse: (target_sheet, target_row) -> (source_sheet, source_row) rows that
    reference that cell (after expanding range refs to per-row targets).
    """
    forward: dict[CellKey, list[Reference]] = {
        k: list(refs) for k, refs in references_by_row.items()
    }
    reverse: dict[CellKey, list[CellKey]] = {}

    for (src_sheet, src_row), refs in references_by_row.items():
        source: CellKey = (src_sheet, src_row)
        for ref in refs:
            for target in reference_targets(ref):
                if target not in reverse:
                    reverse[target] = []
                reverse[target].append(source)

    # Deduplicate sources per target while preserving order
    for target, sources in list(reverse.items()):
        seen: set[CellKey] = set()
        deduped: list[CellKey] = []
        for s in sources:
            if s not in seen:
                seen.add(s)
                deduped.append(s)
        reverse[target] = deduped

    return forward, reverse
