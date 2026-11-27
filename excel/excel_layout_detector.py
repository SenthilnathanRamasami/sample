"""Deterministically classify the visible layout of segregated Excel sections.

Confidence scores in this module are rule-evidence scores, not probabilities.
They are intended to explain how strongly the supplied structural cues satisfy
the selected layout's rules.
"""

from __future__ import annotations

import argparse
import json
import sys
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries

try:  # Supports both ``python excel_layout_detector.py`` and package imports.
    from .excel_data_helper import ExcelDataHelper
except ImportError:  # pragma: no cover - exercised by direct script execution.
    from excel_data_helper import ExcelDataHelper


PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_OUTPUT = PROJECT_ROOT / "output" / "output_excel_layout.json"
HIGH_CONFIDENCE = 75
MEDIUM_CONFIDENCE = 55


def _present(value: Any) -> bool:
    return value is not None and not (isinstance(value, str) and not value.strip())


def _cell_value(cell: dict[str, Any]) -> Any:
    value = cell.get("value")
    if _present(value):
        return value
    cached = cell.get("cached_value")
    if _present(cached):
        return cached
    # A formula without a cached result is still structural content.
    return cell.get("formula")


def _text_value(cell: dict[str, Any]) -> str | None:
    value = _cell_value(cell)
    if isinstance(value, str) and value.strip() and "formula" not in cell:
        return value.strip()
    return None


def _color_signature(color: Any) -> Any:
    if not isinstance(color, dict):
        return color
    return tuple(
        (key, color.get(key))
        for key in ("type", "rgb", "indexed", "theme", "tint", "auto")
        if color.get(key) is not None
    )


def _style_signature(cell: dict[str, Any]) -> tuple[Any, ...] | None:
    """Return a portable signature from style properties, excluding style_id."""
    style = cell.get("style")
    if not isinstance(style, dict):
        return None
    font = style.get("font") or {}
    fill = style.get("fill") or {}
    alignment = style.get("alignment") or {}
    border = style.get("border") or {}
    return (
        font.get("name"), font.get("size"), font.get("bold"),
        font.get("italic"), font.get("underline"),
        _color_signature(font.get("color")),
        fill.get("type"), _color_signature(fill.get("foreground")),
        alignment.get("horizontal"), alignment.get("vertical"),
        alignment.get("wrap_text"), style.get("number_format"),
        tuple(
            (edge, (border.get(edge) or {}).get("style"))
            for edge in ("left", "right", "top", "bottom")
        ),
    )


def _bbox(section: dict[str, Any]) -> dict[str, Any]:
    value = section.get("section", {}).get("bbox", section.get("bbox"))
    if isinstance(value, dict):
        return value
    if isinstance(value, str):
        min_col, min_row, max_col, max_row = range_boundaries(value)
        return {
            "ref": value,
            "start_row": min_row,
            "end_row": max_row,
            "start_column": min_col,
            "end_column": max_col,
        }
    raise ValueError("Section data is missing a supported bbox.")


def _confidence_level(score: int) -> str:
    if score >= HIGH_CONFIDENCE:
        return "high"
    if score >= MEDIUM_CONFIDENCE:
        return "medium"
    return "low"


class ExcelLayoutDetector:
    """Classify a section from cell layout, values, merges, and style cues."""

    def detect_section(self, section_data: dict[str, Any]) -> dict[str, Any]:
        section_meta = section_data.get("section", {})
        bbox = _bbox(section_data)
        sheet = section_data.get("sheet", {})
        rows = section_data.get("rows", [])
        cells_by_row: dict[int, list[dict[str, Any]]] = defaultdict(list)
        cells_by_ref: dict[str, dict[str, Any]] = {}
        for row in rows:
            for cell in row.get("cells", []):
                cells_by_ref[cell["ref"]] = cell
                if _present(_cell_value(cell)):
                    cells_by_row[int(row["index"])].append(cell)
        for row_cells in cells_by_row.values():
            row_cells.sort(key=lambda cell: coordinate_to_tuple(cell["ref"])[1])

        populated_rows = sorted(cells_by_row)
        occupied_count = sum(len(cells) for cells in cells_by_row.values())
        if section_meta.get("empty") is True or not occupied_count:
            return self._result(
                sheet, section_meta, bbox, "empty", 100,
                ["The section contains no populated cells."],
            )

        start_row = int(bbox["start_row"])
        end_row = int(bbox["end_row"])
        start_col = int(bbox["start_column"])
        end_col = int(bbox["end_column"])
        merged_ranges = section_data.get("merged_ranges", [])
        outline_rows = section_data.get("sheet_metadata", {}).get("row_outline", [])

        table_candidate = self._find_headered_table(
            cells_by_row, cells_by_ref, populated_rows,
            start_row, end_row, start_col, end_col, merged_ranges,
        )
        if table_candidate:
            alternatives: list[dict[str, Any]] = []
            matrix = self._find_matrix(
                table_candidate, cells_by_row, start_col
            )
            if matrix:
                kind = "matrix"
                score = matrix["score"]
                evidence = table_candidate["evidence"] + matrix["evidence"]
                features = {**table_candidate["features"], **matrix["features"]}
            else:
                alternate = self._classify_non_table(
                    cells_by_row, populated_rows, start_col, end_col
                )
                if (
                    table_candidate["score"] < HIGH_CONFIDENCE
                    and alternate[0] == "key_value_form"
                    and alternate[1] > table_candidate["score"]
                ):
                    kind, score, evidence, features, alternatives = alternate
                else:
                    features = dict(table_candidate["features"])
                    leaf_header_row = features["leaf_header_row"]
                    row_groups = self._find_row_groups(
                        cells_by_row, cells_by_ref, merged_ranges, outline_rows,
                        leaf_header_row, start_row, end_row, start_col, end_col,
                    )
                    grouped_rows = {
                        group["row"] for group in row_groups
                        if group.get("row") is not None
                    }
                    table_rows = set(table_candidate["features"]["header_rows"])
                    table_rows.update(table_candidate["features"]["aligned_rows"])
                    table_rows.update(grouped_rows)
                    context_rows: list[dict[str, Any]] = []
                    narrative_rows: list[int] = []
                    for row in populated_rows:
                        if row in table_rows or len(cells_by_row[row]) != 1:
                            continue
                        cell = cells_by_row[row][0]
                        text = _text_value(cell) or ""
                        if len(text) < 40:
                            continue
                        merged_span = next(
                            (
                                value for value in merged_ranges
                                if (lambda bounds: bounds[1] <= row <= bounds[3]
                                    and bounds[0] <= coordinate_to_tuple(cell["ref"])[1] <= bounds[2])(
                                        range_boundaries(value)
                                    )
                            ),
                            None,
                        )
                        style = cell.get("style") or {}
                        font = style.get("font") or {}
                        if row < leaf_header_row or merged_span or font.get("italic"):
                            context_rows.append({"row": row, "source_ref": cell["ref"], "text": text})
                        else:
                            narrative_rows.append(row)

                    features["row_groups"] = row_groups
                    features["context_rows"] = context_rows
                    if row_groups:
                        evidence = table_candidate["evidence"] + [{
                            "rule": "ranked_row_group_evidence",
                            "detail": f"Found {len(row_groups)} row group(s) from outline metadata or cell layout/style cues.",
                            "source_refs": [
                                group["source_ref"] for group in row_groups
                                if group.get("source_ref")
                            ],
                        }]
                    else:
                        evidence = list(table_candidate["evidence"])
                    if context_rows:
                        evidence.append({
                            "rule": "table_context_rows",
                            "detail": f"Found {len(context_rows)} introductory or explanatory row(s) associated with the table.",
                            "source_refs": [row["source_ref"] for row in context_rows],
                        })
                    if narrative_rows:
                        kind = "mixed"
                        score = table_candidate["score"]
                        evidence.append({
                            "rule": "table_with_separate_narrative_rows",
                            "detail": (
                                "The section contains a headered table and separate "
                                "narrative rows within the table body."
                            ),
                            "source_refs": [
                                cells_by_row[row][0]["ref"] for row in narrative_rows
                            ],
                        })
                        features["components"] = ["table", "narrative"]
                        features["narrative_rows"] = narrative_rows
                    else:
                        kind = "table"
                        score = table_candidate["score"]
                        features["components"] = ["table"]
                    alternatives = []
        else:
            kind, score, evidence, features, alternatives = self._classify_non_table(
                cells_by_row, populated_rows, start_col, end_col
            )

        result = self._result(
            sheet, section_meta, bbox, kind, score, evidence,
            features=features, alternatives=alternatives,
        )
        return result

    @staticmethod
    def _find_headered_table(
        cells_by_row: dict[int, list[dict[str, Any]]],
        cells_by_ref: dict[str, dict[str, Any]],
        populated_rows: list[int],
        start_row: int,
        end_row: int,
        start_col: int,
        end_col: int,
        merged_ranges: list[str],
    ) -> dict[str, Any] | None:
        candidates: list[dict[str, Any]] = []
        for header_row in populated_rows:
            labels = {
                coordinate_to_tuple(cell["ref"])[1]: cell
                for cell in cells_by_row[header_row]
                if _text_value(cell) is not None
            }
            if len(labels) < 2:
                continue

            label_columns = set(labels)
            body_rows = [
                row
                for row in populated_rows
                if row > header_row
                and sum(
                    coordinate_to_tuple(cell["ref"])[1] in label_columns
                    for cell in cells_by_row[row]
                ) >= 2
            ]
            if not body_rows:
                continue

            comparisons = 0
            different_styles = 0
            first_body_row = body_rows[0]
            first_body_by_col = {
                coordinate_to_tuple(cell["ref"])[1]: cell
                for cell in cells_by_row[first_body_row]
            }
            for column, header_cell in labels.items():
                body_cell = first_body_by_col.get(column)
                header_style = _style_signature(header_cell)
                body_style = _style_signature(body_cell) if body_cell else None
                if header_style is not None and body_style is not None:
                    comparisons += 1
                    different_styles += header_style != body_style
            style_contrast = different_styles / comparisons if comparisons else 0.0

            repeated_labels = 0
            for column, header_cell in labels.items():
                header_text = (_text_value(header_cell) or "").casefold()
                if not header_text:
                    continue
                appears_below = any(
                    coordinate_to_tuple(cell["ref"])[1] == column
                    and (_text_value(cell) or "").casefold() == header_text
                    for row in body_rows
                    for cell in cells_by_row[row]
                )
                repeated_labels += appears_below
            label_novelty = 1 - repeated_labels / max(1, len(labels))

            groups = ExcelLayoutDetector._header_groups(
                labels, cells_by_ref, header_row, start_row, start_col,
                end_col, merged_ranges,
            )
            group_columns = {
                column
                for group in groups
                for column in range(group["start_column"], group["end_column"] + 1)
            }
            has_grouped_headers = any(
                group["end_column"] > group["start_column"] for group in groups
            )

            score = 25  # At least two column labels.
            score += 20  # At least one aligned row of values.
            if len(body_rows) >= 2:
                score += 15
            if style_contrast >= 0.50:
                score += 20
            elif style_contrast >= 0.25:
                score += 10
            if has_grouped_headers:
                score += 10
            if label_novelty >= 0.80:
                score += 10
            elif label_novelty < 0.50:
                score -= 10
            score = min(score, 100)

            header_paths: dict[str, list[str | None]] = {}
            for column in sorted(label_columns):
                path: list[str | None] = []
                for group in sorted(groups, key=lambda item: item["start_row"]):
                    if group["start_column"] <= column <= group["end_column"]:
                        path.append(group["label"])
                path.append(_text_value(labels[column]))
                header_paths[get_column_letter(column)] = path

            refs = [labels[column]["ref"] for column in sorted(labels)]
            evidence = [
                {
                    "rule": "column_labels_in_row",
                    "detail": f"Found {len(labels)} text labels on row {header_row}.",
                    "source_refs": refs,
                },
                {
                    "rule": "aligned_values_below_header",
                    "detail": (
                        f"Found {len(body_rows)} row(s) with values in at least "
                        "two labeled columns."
                    ),
                    "source_refs": [
                        cell["ref"]
                        for row in body_rows[:5]
                        for cell in cells_by_row[row]
                        if coordinate_to_tuple(cell["ref"])[1] in label_columns
                    ],
                },
            ]
            if comparisons:
                evidence.append(
                    {
                        "rule": "header_body_style_contrast",
                        "detail": (
                            f"{different_styles}/{comparisons} comparable header/body "
                            "cells have different normalized style properties."
                        ),
                        "source_refs": refs + [
                            first_body_by_col[column]["ref"]
                            for column in labels
                            if column in first_body_by_col
                        ],
                    }
                )
            if groups:
                evidence.append(
                    {
                        "rule": "header_group_spans",
                        "detail": "Parent labels or merged header spans were found.",
                        "source_refs": [group["source_ref"] for group in groups],
                    }
                )

            header_rows = sorted({header_row, *(group["start_row"] for group in groups)})
            candidates.append(
                {
                    "score": score,
                    "row": header_row,
                    "label_count": len(labels),
                    "evidence": evidence,
                    "features": {
                        "header_rows": header_rows,
                        "leaf_header_row": header_row,
                        "header_columns": sorted(label_columns),
                        "aligned_rows": body_rows,
                        "aligned_row_count": len(body_rows),
                        "header_groups": groups,
                        "has_grouped_headers": has_grouped_headers,
                        "header_paths": header_paths,
                        "style_contrast_ratio": round(style_contrast, 3),
                        "header_label_novelty": round(label_novelty, 3),
                        "header_group_columns": sorted(group_columns),
                    },
                }
            )

        if not candidates:
            return None
        # Prefer stronger evidence, broader leaf headers, then the lowest
        # qualifying header row (usually the leaf row in a nested header).
        return max(
            candidates,
            key=lambda item: (item["score"], item["features"]["header_label_novelty"], item["label_count"], -item["row"]),
        )

    @staticmethod
    def _find_matrix(
        candidate: dict[str, Any],
        cells_by_row: dict[int, list[dict[str, Any]]],
        start_col: int,
    ) -> dict[str, Any] | None:
        """Recognize a cross-tab with a separate row-label axis."""
        features = candidate["features"]
        columns = features["header_columns"]
        if not columns or min(columns) <= start_col:
            return None

        header_row = features["leaf_header_row"]
        aligned_rows: list[int] = []
        numeric_values = 0
        interior_values = 0
        row_label_refs: list[str] = []
        for row in features["aligned_rows"]:
            by_column = {
                coordinate_to_tuple(cell["ref"])[1]: cell
                for cell in cells_by_row[row]
            }
            row_label = by_column.get(start_col)
            interior = [by_column[column] for column in columns if column in by_column]
            if _text_value(row_label or {}) and len(interior) >= 2:
                aligned_rows.append(row)
                row_label_refs.append(row_label["ref"])
                for cell in interior:
                    interior_values += 1
                    value = _cell_value(cell)
                    if isinstance(value, (int, float)) and not isinstance(value, bool):
                        numeric_values += 1

        if len(aligned_rows) < 2:
            return None
        numeric_ratio = numeric_values / max(1, interior_values)
        score = 70
        if len(aligned_rows) >= 3:
            score += 10
        if numeric_ratio >= 0.70:
            score += 20
        return {
            "score": min(score, 100),
            "evidence": [{
                "rule": "two_axis_header_and_value_grid",
                "detail": (
                    f"Found row labels and at least two column values in "
                    f"{len(aligned_rows)} rows; numeric interior ratio is "
                    f"{numeric_ratio:.0%}."
                ),
                "source_refs": row_label_refs,
            }],
            "features": {
                "row_header_column": get_column_letter(start_col),
                "matrix_rows": aligned_rows,
                "matrix_numeric_ratio": round(numeric_ratio, 3),
            },
        }

    @staticmethod
    def _find_row_groups(
        cells_by_row: dict[int, list[dict[str, Any]]],
        cells_by_ref: dict[str, dict[str, Any]],
        merged_ranges: list[str],
        outline_rows: list[dict[str, Any]],
        leaf_header_row: int,
        start_row: int,
        end_row: int,
        start_col: int,
        end_col: int,
    ) -> list[dict[str, Any]]:
        """Apply ranked cues: native outlines, merged headings, then styles."""
        groups: list[dict[str, Any]] = []

        # Native outline levels are explicit workbook grouping metadata.
        levels = {
            int(item["row"]): int(item.get("outline_level", 0))
            for item in outline_rows
            if int(item.get("outline_level", 0)) > 0
            and start_row <= int(item["row"]) <= end_row
        }
        max_level = max(levels.values(), default=0)
        for level in range(1, max_level + 1):
            active_rows = sorted(row for row, value in levels.items() if value >= level)
            bands: list[list[int]] = []
            for row in active_rows:
                if not bands or row != bands[-1][-1] + 1:
                    bands.append([row])
                else:
                    bands[-1].append(row)
            for band in bands:
                first, last = band[0], band[-1]
                groups.append({
                    "row": None,
                    "start_row": first,
                    "end_row": last,
                    "child_start_row": first,
                    "child_end_row": last,
                    "label": None,
                    "span": (
                        f"{get_column_letter(start_col)}{first}:"
                        f"{get_column_letter(end_col)}{last}"
                    ),
                    "source_ref": None,
                    "basis": "excel_outline",
                    "outline_level": level,
                    "confidence_score": 100,
                    "confidence_level": "high",
                    "evidence": ["row_outline_level"],
                })

        # Visual headings are considered only inside the table body. Their
        # merged extent is primary evidence; style properties corroborate it.
        candidates: list[dict[str, Any]] = []
        for row, row_cells in sorted(cells_by_row.items()):
            if row <= leaf_header_row or row > end_row or len(row_cells) != 1:
                continue
            cell = row_cells[0]
            label = _text_value(cell)
            if not label:
                continue
            column = coordinate_to_tuple(cell["ref"])[1]
            matched_merge = None
            merge_bounds = None
            for merged_range in merged_ranges:
                min_col, min_row, max_col, max_row = range_boundaries(merged_range)
                if min_row == row and min_col == column and max_col > min_col:
                    matched_merge = merged_range
                    merge_bounds = (min_col, min_row, max_col, max_row)
                    break
            style = cell.get("style") or {}
            font = style.get("font") or {}
            fill = style.get("fill") or {}
            border = style.get("border") or {}
            border_cue = any((border.get(edge) or {}).get("style") for edge in ("left", "right", "top", "bottom"))
            cues = {
                "bold": bool(font.get("bold")),
                "fill": bool(fill.get("type")),
                "border": border_cue,
            }
            basis = "merged_row_heading" if matched_merge else None
            span = matched_merge
            confidence = 80 if matched_merge else 0
            if matched_merge:
                if cues["bold"]:
                    confidence += 5
                if cues["fill"]:
                    confidence += 5
                if cues["border"]:
                    confidence += 5
            else:
                # Without a merge, require repeated row styling and multiple
                # style cues. No label text is used to decide the grouping.
                style_signature = _style_signature(cell)
                same_style_cells = [
                    cells_by_ref.get(f"{get_column_letter(col)}{row}")
                    for col in range(start_col, end_col + 1)
                ]
                styled_coverage = sum(
                    candidate is not None
                    and _style_signature(candidate) == style_signature
                    for candidate in same_style_cells
                ) / max(1, end_col - start_col + 1)
                cue_count = sum(cues.values())
                if styled_coverage < 0.75 or cue_count < 2:
                    continue
                basis = "inferred_style_row_heading"
                confidence = min(90, 60 + int(styled_coverage * 10) + cue_count * 5)
                span = (
                    f"{get_column_letter(start_col)}{row}:"
                    f"{get_column_letter(end_col)}{row}"
                )
            if matched_merge and merge_bounds:
                first_child = merge_bounds[3] + 1
            else:
                first_child = row + 1
            candidates.append({
                "row": row,
                "start_row": row,
                "label": label,
                "span": span,
                "source_ref": cell["ref"],
                "basis": basis,
                "first_child_row": first_child,
                "confidence_score": min(confidence, 100),
                "confidence_level": _confidence_level(min(confidence, 100)),
                "style_cues": cues,
            })

        candidates.sort(key=lambda item: item["row"])
        for index, candidate in enumerate(candidates):
            next_heading_row = (
                candidates[index + 1]["row"]
                if index + 1 < len(candidates)
                else end_row + 1
            )
            child_start = candidate["first_child_row"]
            child_end = next_heading_row - 1
            # Require following table-shaped rows; this filters merged titles
            # or notes that do not introduce a grouped block.
            has_child_records = any(
                row >= child_start
                and row <= child_end
                and len(cells_by_row.get(row, [])) >= 2
                for row in range(child_start, child_end + 1)
            )
            if not has_child_records:
                continue
            candidate["end_row"] = child_end
            candidate["child_start_row"] = child_start
            candidate["child_end_row"] = child_end
            candidate["evidence"] = [
                "merged_span" if candidate["basis"] == "merged_row_heading" else "repeated_style_row",
                "following_aligned_table_rows",
                *[name for name, present in candidate["style_cues"].items() if present],
            ]
            candidate.pop("first_child_row", None)
            groups.append(candidate)
        return sorted(groups, key=lambda group: (group["start_row"], group.get("outline_level", 0)))

    @staticmethod
    def _header_groups(
        labels: dict[int, dict[str, Any]],
        cells_by_ref: dict[str, dict[str, Any]],
        leaf_row: int,
        start_row: int,
        start_col: int,
        end_col: int,
        merged_ranges: list[str],
    ) -> list[dict[str, Any]]:
        groups: list[dict[str, Any]] = []
        parents_by_row: dict[int, dict[int, dict[str, Any]]] = defaultdict(dict)
        for cell in cells_by_ref.values():
            row, column = coordinate_to_tuple(cell["ref"])
            if start_row <= row < leaf_row and _text_value(cell) is not None:
                parents_by_row[row][column] = cell

        for row in range(leaf_row - 1, start_row - 1, -1):
            parents = parents_by_row.get(row)
            if not parents:
                break
            row_groups: list[dict[str, Any]] = []
            parent_columns = sorted(parents)
            for position, column in enumerate(parent_columns):
                cell = parents[column]
                next_column = (
                    parent_columns[position + 1]
                    if position + 1 < len(parent_columns)
                    else end_col + 1
                )
                merged = next(
                    (
                        value
                        for value in merged_ranges
                        if (lambda bounds: bounds[1] <= row <= bounds[3]
                            and bounds[0] <= column <= bounds[2])(
                                range_boundaries(value)
                            )
                    ),
                    None,
                )
                if merged:
                    min_col, min_row, max_col, max_row = range_boundaries(merged)
                    group_start, group_end = min_col, max_col
                    basis = "merged"
                else:
                    group_start = column
                    group_end = min(next_column - 1, end_col)
                    child_count = sum(
                        group_start <= child_column <= group_end
                        for child_column in labels
                    )
                    if child_count >= 2:
                        child_style_signatures = {
                            _style_signature(labels[child_column])
                            for child_column in labels
                            if group_start <= child_column <= group_end
                        }
                        if _style_signature(cell) not in child_style_signatures:
                            continue
                        basis = "inferred"
                    elif column in labels:
                        if len(_text_value(cell) or "") >= 40:
                            continue
                        group_end = column
                        basis = "single_column_header"
                    else:
                        continue

                child_count = sum(
                    group_start <= child_column <= group_end
                    for child_column in labels
                )
                # A merged title covering the entire section is not treated as
                # a column group unless it shares its row with sibling labels.
                if (
                    basis == "merged"
                    and group_start == start_col
                    and group_end == end_col
                    and len(parent_columns) == 1
                ):
                    continue
                if child_count == 0:
                    continue
                row_groups.append(
                    {
                        "label": _text_value(cell),
                        "span": (
                            f"{get_column_letter(group_start)}{row}:"
                            f"{get_column_letter(group_end)}{row}"
                        ),
                        "start_row": row,
                        "start_column": group_start,
                        "end_column": group_end,
                        "basis": basis,
                        "source_ref": cell["ref"],
                        "child_count": child_count,
                    }
                )
            if not row_groups:
                break
            groups.extend(row_groups)
        return sorted(groups, key=lambda group: (group["start_row"], group["start_column"]))

    @staticmethod
    def _classify_non_table(
        cells_by_row: dict[int, list[dict[str, Any]]],
        populated_rows: list[int],
        start_col: int,
        end_col: int,
    ) -> tuple[str, int, list[dict[str, Any]], dict[str, Any], list[dict[str, Any]]]:
        values = [cell for row in populated_rows for cell in cells_by_row[row]]
        column_counts = Counter(
            coordinate_to_tuple(cell["ref"])[1] for cell in values
        )
        width = max(1, end_col - start_col + 1)

        # A summary is a label/value block with explicit aggregate language or
        # formula evidence; retain the key/value layout as a feature.
        summary_terms = {
            "total", "subtotal", "average", "count", "balance", "amount due",
            "grand total", "overall", "remaining", "net",
        }
        text_values = [(_text_value(cell) or "").casefold() for cell in values]
        has_summary_term = any(
            term in text
            for text in text_values
            for term in summary_terms
            if text
        )
        has_formula = any(cell.get("formula") for cell in values)
        if has_summary_term and has_formula:
            score = 85
            evidence = [{
                "rule": "summary_label_and_formula",
                "detail": "Summary language and formula cells occur in the section.",
                "source_refs": [
                    cell["ref"] for cell in values
                    if cell.get("formula") or any(
                        term in (_text_value(cell) or "").casefold()
                        for term in summary_terms
                    )
                ],
            }]
            return "summary", score, evidence, {}, []

        pair_rows = []
        for row in populated_rows:
            row_cells = cells_by_row[row]
            if len(row_cells) == 2:
                first, second = row_cells
                first_col = coordinate_to_tuple(first["ref"])[1]
                second_col = coordinate_to_tuple(second["ref"])[1]
                label = _text_value(first)
                if (
                    first_col < second_col
                    and label is not None
                    and _cell_value(second) is not None
                    and (
                        label.endswith(":")
                        or _style_signature(first) != _style_signature(second)
                    )
                ):
                    pair_rows.append((first, second))
        if len(pair_rows) >= 2:
            colon_labels = sum((_text_value(pair[0]) or "").endswith(":") for pair in pair_rows)
            score = min(
                95,
                60 + 5 * min(len(pair_rows) - 1, 6)
                + (15 if colon_labels == len(pair_rows) else 0),
            )
            refs = [cell["ref"] for pair in pair_rows for cell in pair]
            return (
                "key_value_form", score,
                [{
                    "rule": "repeated_adjacent_label_value_pairs",
                    "detail": f"Found {len(pair_rows)} label/value row pairs.",
                    "source_refs": refs,
                }],
                {"pair_count": len(pair_rows)},
                [],
            )

        dominant_column, dominant_count = column_counts.most_common(1)[0]
        concentration = dominant_count / max(1, len(values))
        if len(populated_rows) >= 2 and concentration >= 0.80:
            score = min(85, 55 + (15 if concentration >= 0.90 else 10) + (10 if len(values) >= 5 else 0))
            refs = [
                cell["ref"] for cell in values
                if coordinate_to_tuple(cell["ref"])[1] == dominant_column
            ]
            return (
                "list", score,
                [{
                    "rule": "single_dominant_populated_column",
                    "detail": (
                        f"{concentration:.0%} of populated cells are in column "
                        f"{get_column_letter(dominant_column)}."
                    ),
                    "source_refs": refs,
                }],
                {"primary_column": get_column_letter(dominant_column), "item_count": dominant_count},
                [],
            )

        long_text = [cell for cell in values if len(_text_value(cell) or "") >= 40]
        sparse_text_rows = [
            row for row in populated_rows
            if len(cells_by_row[row]) == 1
            and len(_text_value(cells_by_row[row][0]) or "") >= 40
        ]
        if sparse_text_rows and len(sparse_text_rows) / max(1, len(populated_rows)) >= 0.5:
            score = min(85, 60 + 5 * min(len(sparse_text_rows), 5))
            refs = [cells_by_row[row][0]["ref"] for row in sparse_text_rows]
            return (
                "narrative", score,
                [{
                    "rule": "long_prose_in_sparse_rows",
                    "detail": f"Found {len(sparse_text_rows)} sparse rows with long text.",
                    "source_refs": refs,
                }],
                {"long_text_cell_count": len(long_text)},
                [],
            )

        return (
            "unclassified", 35,
            [{
                "rule": "no_layout_rule_satisfied",
                "detail": "The section did not satisfy a supported layout rule.",
                "source_refs": [cell["ref"] for cell in values[:20]],
            }],
            {"section_width": width},
            [],
        )

    @staticmethod
    def _result(
        sheet: dict[str, Any],
        section: dict[str, Any],
        bbox: dict[str, Any],
        kind: str,
        score: int,
        evidence: list[dict[str, Any]],
        *,
        features: dict[str, Any] | None = None,
        alternatives: list[dict[str, Any]] | None = None,
    ) -> dict[str, Any]:
        confidence_level = _confidence_level(score)
        if kind == "empty" or confidence_level == "high":
            status = "confirmed"
        elif confidence_level == "medium":
            status = "provisional"
        else:
            status = "ambiguous" if kind != "unclassified" else "unclassified"
        return {
            "sheet": sheet,
            "section_index": section.get("index"),
            "bbox": bbox,
            "structure": {
                "type": kind,
                "status": status,
                "confidence_score": score,
                "confidence_level": confidence_level,
                "confidence_method": "deterministic_rule_evidence_score",
            },
            "features": features or {},
            "evidence": evidence,
            "alternatives": alternatives or [],
        }

    def detect_workbook(self, helper: ExcelDataHelper) -> dict[str, Any]:
        findings: list[dict[str, Any]] = []
        for sheet_finding in helper.segregation.get("sheets", []):
            for section in sheet_finding.get("sections", []):
                if section.get("empty"):
                    continue
                section_data = helper.read_section(
                    int(section["index"]), sheet_index=int(sheet_finding["index"])
                )
                if helper.transformed is not None:
                    transformed_sheet = next(
                        (
                            candidate for candidate in helper.transformed.get("sheets", [])
                            if candidate.get("name") == sheet_finding.get("name")
                            and int(candidate.get("index", 0)) == int(sheet_finding["index"])
                        ),
                        None,
                    )
                    section_data["sheet_metadata"] = {
                        "row_outline": (
                            transformed_sheet.get("row_outline", [])
                            if transformed_sheet else []
                        ),
                    }
                findings.append(self.detect_section(section_data))
        return {
            "schema_version": "1.0",
            "source": helper.segregation.get("source", {}),
            "method": {
                "name": "deterministic-layout-rules",
                "version": "1",
                "confidence_score_note": (
                    "Scores summarize matched structural evidence and are not "
                    "calibrated probabilities of semantic correctness."
                ),
                "confidence_levels": {
                    "high": f"{HIGH_CONFIDENCE}-100",
                    "medium": f"{MEDIUM_CONFIDENCE}-{HIGH_CONFIDENCE - 1}",
                    "low": f"0-{MEDIUM_CONFIDENCE - 1}",
                },
                "table_score_rules": {
                    "two_or_more_column_labels": 25,
                    "at_least_one_aligned_data_row": 20,
                    "at_least_two_aligned_data_rows": 15,
                    "header_body_style_contrast_at_least_50_percent": 20,
                    "header_body_style_contrast_at_least_25_percent": 10,
                    "grouped_header_span": 10,
                    "header_labels_not_repeated_below": 10,
                    "repeated_header_labels_penalty_below_50_percent_novelty": -10,
                    "maximum": 100,
                },
            },
            "sections": findings,
        }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Classify layouts in non-empty workbook sections."
    )
    parser.add_argument("segregation_json", type=Path)
    parser.add_argument("--transformed", type=Path, help="Override transformed JSON path")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--skip-hash-check", action="store_true")
    args = parser.parse_args()
    try:
        helper = ExcelDataHelper(
            args.segregation_json,
            transformed_path=args.transformed,
            verify_hash=not args.skip_hash_check,
        )
        report = ExcelLayoutDetector().detect_workbook(helper)
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(
            json.dumps(report, indent=2, ensure_ascii=False, default=str) + "\n",
            encoding="utf-8",
        )
        print(f"Layout report: {args.output}")
    except (OSError, ValueError, KeyError, TypeError, json.JSONDecodeError) as error:
        print(f"Could not detect workbook layouts: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
