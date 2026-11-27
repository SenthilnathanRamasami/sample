"""Transform an Excel workbook and report row/column segregation findings.

The transformed workbook and the segregation report are written as separate
JSON files. The transformed workbook retains cell-level cues. The segregation
report stores only region bounds, empty-region markers, and split provenance.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import logging
import sys
from collections import defaultdict
from dataclasses import asdict, dataclass
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any, Iterable

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries
from openpyxl.worksheet.worksheet import Worksheet


PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_TRANSFORMED_OUTPUT = PROJECT_ROOT / "input" / "transformed_excel.json"
DEFAULT_SEGREGATION_OUTPUT = PROJECT_ROOT / "output" / "output_json_excel.json"
MIN_ADJACENT_COLUMNS_PER_CHILD = 2
LOGGER = logging.getLogger("excel_document_parser")


def json_value(value: Any) -> Any:
    """Convert Excel date/time values into stable JSON strings."""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return str(value)
    return value


def is_populated(value: Any) -> bool:
    """Values, including 0 and False, count; whitespace-only text is blank."""
    return value is not None and not (isinstance(value, str) and not value.strip())


def color_info(color: Any) -> dict[str, Any] | None:
    if color is None:
        return None
    result: dict[str, Any] = {"type": color.type, "tint": color.tint}
    for attribute in ("rgb", "indexed", "theme", "auto"):
        value = getattr(color, attribute, None)
        if value is not None:
            result[attribute] = value
    return result


def style_info(cell: Cell) -> dict[str, Any]:
    font = cell.font
    fill = cell.fill
    alignment = cell.alignment
    border = cell.border
    return {
        "style_id": cell.style_id,
        "font": {
            "name": font.name,
            "size": font.sz,
            "bold": font.bold,
            "italic": font.italic,
            "underline": font.underline,
            "color": color_info(font.color),
        },
        "fill": {
            "type": fill.fill_type,
            "foreground": color_info(fill.fgColor),
            "background": color_info(fill.bgColor),
        },
        "alignment": {
            "horizontal": alignment.horizontal,
            "vertical": alignment.vertical,
            "wrap_text": alignment.wrap_text,
            "text_rotation": alignment.text_rotation,
            "indent": alignment.indent,
        },
        "number_format": cell.number_format,
        "border": {
            edge: {
                "style": getattr(getattr(border, edge), "style", None),
                "color": color_info(getattr(getattr(border, edge), "color", None)),
            }
            for edge in ("left", "right", "top", "bottom")
        },
    }


@dataclass(frozen=True)
class CellRecord:
    ref: str
    value: Any
    data_type: str
    style: dict[str, Any]
    formula: str | None = None
    cached_value: Any = None
    hyperlink: dict[str, Any] | None = None
    comment: dict[str, Any] | None = None

    @classmethod
    def from_cell(cls, cell: Cell) -> "CellRecord":
        formula = cell.value if cell.data_type == "f" else None
        hyperlink = getattr(cell, "hyperlink", None)
        comment = getattr(cell, "comment", None)
        return cls(
            ref=cell.coordinate,
            value=None if formula is not None else json_value(cell.value),
            data_type="formula" if formula is not None else cell.data_type,
            style=style_info(cell),
            formula=formula,
            cached_value=None,
            hyperlink=(
                {"target": hyperlink.target, "display": hyperlink.display}
                if hyperlink
                else None
            ),
            comment=(
                {"text": comment.text, "author": comment.author}
                if comment
                else None
            ),
        )

    def to_json(self) -> dict[str, Any]:
        result = asdict(self)
        if self.formula is None:
            result.pop("formula")
            result.pop("cached_value")
        if self.hyperlink is None:
            result.pop("hyperlink")
        if self.comment is None:
            result.pop("comment")
        return result


@dataclass(frozen=True)
class BoundingBox:
    start_row: int
    end_row: int
    start_column: int
    end_column: int

    @classmethod
    def from_points(cls, points: set[tuple[int, int]]) -> "BoundingBox":
        rows = [row for row, _ in points]
        columns = [column for _, column in points]
        return cls(min(rows), max(rows), min(columns), max(columns))

    @classmethod
    def from_bounds(
        cls, start_row: int, end_row: int, start_column: int, end_column: int
    ) -> "BoundingBox":
        return cls(start_row, end_row, start_column, end_column)

    @property
    def ref(self) -> str:
        return (
            f"{get_column_letter(self.start_column)}{self.start_row}:"
            f"{get_column_letter(self.end_column)}{self.end_row}"
        )

    def to_json(self) -> dict[str, Any]:
        return {
            "ref": self.ref,
            "start_row": self.start_row,
            "end_row": self.end_row,
            "start_column": self.start_column,
            "end_column": self.end_column,
        }


@dataclass(frozen=True)
class RegionFinding:
    bbox: BoundingBox
    empty: bool
    role: str
    split_path: tuple[str, ...]
    separator_axis: str | None = None

    def to_json(self, index: int) -> dict[str, Any]:
        result: dict[str, Any] = {
            "index": index,
            "bbox": self.bbox.to_json(),
            "empty": self.empty,
            "role": self.role,
            "split_path": list(self.split_path),
        }
        if self.separator_axis is not None:
            result["separator_axis"] = self.separator_axis
        return result


def contiguous_bands(indices: Iterable[int]) -> list[list[int]]:
    ordered = sorted(set(indices))
    if not ordered:
        return []
    bands = [[ordered[0]]]
    for index in ordered[1:]:
        if index == bands[-1][-1] + 1:
            bands[-1].append(index)
        else:
            bands.append([index])
    return bands


class SectionSegmenter:
    """Find row bands, then validated empty-column splits within each scope."""

    def __init__(self) -> None:
        self.regions: list[RegionFinding] = []
        self.rejected_splits: list[dict[str, Any]] = []

    @staticmethod
    def _has_two_adjacent_columns(points: set[tuple[int, int]]) -> bool:
        columns_by_row: dict[int, set[int]] = defaultdict(set)
        for row, column in points:
            columns_by_row[row].add(column)
        return any(
            column + 1 in columns
            for columns in columns_by_row.values()
            for column in columns
        )

    def _add_separator(
        self,
        bbox: BoundingBox,
        axis: str,
        split_path: tuple[str, ...],
    ) -> None:
        self.regions.append(
            RegionFinding(
                bbox=bbox,
                empty=True,
                role="separator",
                split_path=split_path,
                separator_axis=axis,
            )
        )

    def _add_section(
        self,
        points: set[tuple[int, int]],
        split_path: tuple[str, ...],
    ) -> None:
        """Create a section whose bbox is the tight extent of its occupied cells.

        Separator regions describe empty gaps and have their own scope-sized
        bounds. Section bounds must always come from the cells assigned to
        that section, never from the wider parent scope.
        """
        if not points:
            return
        self.regions.append(
            RegionFinding(
                bbox=BoundingBox.from_points(points),
                empty=False,
                role="section",
                split_path=split_path,
            )
        )

    def _split(
        self,
        points: set[tuple[int, int]],
        split_path: tuple[str, ...],
    ) -> None:
        if not points:
            return

        row_bands = contiguous_bands(row for row, _ in points)
        if len(row_bands) > 1:
            scope = BoundingBox.from_points(points)
            for upper_band, lower_band in zip(row_bands, row_bands[1:]):
                self._add_separator(
                    BoundingBox.from_bounds(
                        upper_band[-1] + 1,
                        lower_band[0] - 1,
                        scope.start_column,
                        scope.end_column,
                    ),
                    axis="row",
                    split_path=split_path + ("row",),
                )
            for band in row_bands:
                band_rows = set(band)
                child = {(row, col) for row, col in points if row in band_rows}
                self._split(child, split_path + ("row",))
            return

        column_bands = contiguous_bands(column for _, column in points)
        if len(column_bands) > 1:
            children: list[set[tuple[int, int]]] = []
            for band in column_bands:
                band_columns = set(band)
                children.append(
                    {(row, col) for row, col in points if col in band_columns}
                )

            if all(self._has_two_adjacent_columns(child) for child in children):
                scope = BoundingBox.from_points(points)
                for left_band, right_band in zip(column_bands, column_bands[1:]):
                    self._add_separator(
                        BoundingBox.from_bounds(
                            scope.start_row,
                            scope.end_row,
                            left_band[-1] + 1,
                            right_band[0] - 1,
                        ),
                        axis="column",
                        split_path=split_path + ("column",),
                    )
                for child in children:
                    self._split(child, split_path + ("column",))
                return

            candidate_gaps = [
                BoundingBox.from_bounds(
                    min(row for row, _ in points),
                    max(row for row, _ in points),
                    left_band[-1] + 1,
                    right_band[0] - 1,
                )
                for left_band, right_band in zip(column_bands, column_bands[1:])
            ]
            self.rejected_splits.extend(
                {
                    "axis": "column",
                    "bbox": bbox.to_json(),
                    "split_path": list(split_path + ("column",)),
                    "reason": "at_least_one_child_has_no_row_with_two_adjacent_occupied_columns",
                    "minimum_adjacent_columns_per_child": MIN_ADJACENT_COLUMNS_PER_CHILD,
                }
                for bbox in candidate_gaps
            )

        self._add_section(points, split_path)

    def segment(self, points: set[tuple[int, int]]) -> tuple[list[RegionFinding], list[dict[str, Any]]]:
        self.regions = []
        self.rejected_splits = []
        self._split(points, ())
        self.regions.sort(
            key=lambda region: (
                region.bbox.start_row,
                region.bbox.start_column,
                region.empty,
            )
        )
        return self.regions, self.rejected_splits


def hash_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as file:
        for chunk in iter(lambda: file.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def cell_is_serializable(cell: Cell) -> bool:
    return (
        cell.value is not None
        or cell.has_style
        or bool(getattr(cell, "hyperlink", None))
        or bool(getattr(cell, "comment", None))
    )


class WorkbookProcessor:
    """Process worksheets sequentially in openpyxl standard mode."""

    def __init__(self, workbook_path: Path) -> None:
        self.workbook_path = workbook_path

    @staticmethod
    def _sheet_metadata(worksheet: Worksheet) -> dict[str, Any]:
        tables = [
            {
                "name": table.displayName,
                "ref": table.ref,
                "header_row_count": getattr(table, "headerRowCount", None),
            }
            for table in worksheet.tables.values()
        ]
        data_validations = [
            {
                "range": str(validation.sqref),
                "type": validation.type,
                "formula1": validation.formula1,
                "formula2": validation.formula2,
                "operator": validation.operator,
                "prompt": validation.prompt,
                "error": validation.error,
            }
            for validation in worksheet.data_validations.dataValidation
        ]
        return {
            "state": worksheet.sheet_state,
            "dimensions": {
                "max_row": worksheet.max_row,
                "max_column": worksheet.max_column,
            },
            "freeze_panes": (
                str(worksheet.freeze_panes) if worksheet.freeze_panes else None
            ),
            "show_gridlines": worksheet.sheet_view.showGridLines,
            "auto_filter": worksheet.auto_filter.ref,
            "hidden_rows": [
                int(index)
                for index, dimension in worksheet.row_dimensions.items()
                if dimension.hidden
            ],
            "row_outline": [
                {
                    "row": int(index),
                    "outline_level": int(dimension.outlineLevel),
                    "hidden": bool(dimension.hidden),
                    "collapsed": bool(dimension.collapsed),
                }
                for index, dimension in worksheet.row_dimensions.items()
                if dimension.outlineLevel > 0 or dimension.collapsed
            ],
            "hidden_columns": [
                {
                    "range": key,
                    "min": dimension.min,
                    "max": dimension.max,
                }
                for key, dimension in worksheet.column_dimensions.items()
                if dimension.hidden
            ],
            "merged_ranges": [
                str(merged_range) for merged_range in worksheet.merged_cells.ranges
            ],
            "tables": tables,
            "data_validations": data_validations,
        }

    @staticmethod
    def _occupied_points(
        sheet_record: dict[str, Any],
    ) -> tuple[set[tuple[int, int]], list[str]]:
        """Build occupied coordinates from transformed records and merge cues.

        Cached formula results determine occupancy when present. A missing
        cached result is ambiguous, so its formula is conservatively treated as
        occupied and returned for inclusion in the findings report. Drawings,
        charts, images, and other embedded objects are deliberately excluded;
        a row or column containing only such an object remains empty.
        """
        points: set[tuple[int, int]] = set()
        boundary_ambiguous_formulas: list[str] = []
        cells_by_ref = {cell["ref"]: cell for cell in sheet_record["cells"]}

        def record_is_populated(record: dict[str, Any] | None) -> bool:
            if record is None:
                return False
            if "formula" in record:
                cached_value = record.get("cached_value")
                if cached_value is None:
                    boundary_ambiguous_formulas.append(record["ref"])
                    return True
                return is_populated(cached_value)
            return is_populated(record.get("value"))

        for record in sheet_record["cells"]:
            if record_is_populated(record):
                points.add(coordinate_to_tuple(record["ref"]))

        # A populated merged anchor occupies its full merged range for
        # boundaries, while its value remains at the single anchor cell.
        for merged_range in sheet_record.get("merged_ranges", []):
            min_column, min_row, max_column, max_row = range_boundaries(merged_range)
            anchor_ref = f"{get_column_letter(min_column)}{min_row}"
            if record_is_populated(cells_by_ref.get(anchor_ref)):
                for row in range(min_row, max_row + 1):
                    for column in range(min_column, max_column + 1):
                        points.add((row, column))
        return points, sorted(set(boundary_ambiguous_formulas))

    def _log_sheet_statistics(
        self,
        sheet: dict[str, Any],
        points: set[tuple[int, int]],
        regions: list[RegionFinding],
        rejected_splits: list[dict[str, Any]],
        ambiguous_formulas: list[str],
    ) -> None:
        populated_cells = sum(
            1
            for record in sheet["cells"]
            if "formula" in record or is_populated(record.get("value"))
        )
        formula_count = sum("formula" in record for record in sheet["cells"])
        bounds = BoundingBox.from_points(points).ref if points else "none"
        LOGGER.info(
            "Sheet %d/%d '%s': bounds=%s, rows=%d, columns=%d, "
            "source_cells_with_value_or_formula=%d, occupied_coordinates=%d, "
            "formulas=%d, ambiguous_formula_caches=%d, "
            "sections=%d, empty_regions=%d, rejected_column_splits=%d",
            sheet["index"],
            sheet["sheet_count"],
            sheet["name"],
            bounds,
            sheet["row_count"],
            sheet["column_count"],
            populated_cells,
            len(points),
            formula_count,
            len(ambiguous_formulas),
            sum(not region.empty for region in regions),
            sum(region.empty for region in regions),
            len(rejected_splits),
        )

    def process(self) -> tuple[dict[str, Any], dict[str, Any]]:
        transformed_sheets: list[dict[str, Any]] = []
        formula_workbook = load_workbook(
            self.workbook_path, read_only=False, data_only=False
        )
        try:
            sheet_count = len(formula_workbook.worksheets)
            for sheet_index, worksheet in enumerate(
                formula_workbook.worksheets, start=1
            ):
                cell_records: list[dict[str, Any]] = []
                for row in worksheet.iter_rows():
                    for cell in row:
                        if cell_is_serializable(cell):
                            cell_records.append(CellRecord.from_cell(cell).to_json())
                transformed_sheets.append(
                    {
                        "name": worksheet.title,
                        "index": sheet_index,
                        "sheet_count": sheet_count,
                        **self._sheet_metadata(worksheet),
                        "cells": cell_records,
                    }
                )
        finally:
            formula_workbook.close()

        # Read formula caches in a second standard-mode pass after the first
        # workbook is closed. Only one workbook object graph is held at a time.
        has_formulas = any(
            "formula" in record
            for sheet in transformed_sheets
            for record in sheet["cells"]
        )
        if has_formulas:
            cached_workbook = load_workbook(
                self.workbook_path, read_only=False, data_only=True
            )
            try:
                for sheet_index, worksheet in enumerate(cached_workbook.worksheets):
                    for record in transformed_sheets[sheet_index]["cells"]:
                        if "formula" not in record:
                            continue
                        cached_value = json_value(worksheet[record["ref"]].value)
                        record["cached_value"] = cached_value
                        record["value"] = cached_value
            finally:
                cached_workbook.close()

        finding_sheets: list[dict[str, Any]] = []
        for sheet_index, sheet in enumerate(transformed_sheets):
            points, ambiguous_formulas = self._occupied_points(sheet)
            if points:
                bounds = BoundingBox.from_points(points)
                sheet["populated_bounds"] = bounds.to_json()
                sheet["row_count"] = bounds.end_row - bounds.start_row + 1
                sheet["column_count"] = bounds.end_column - bounds.start_column + 1
            else:
                sheet["populated_bounds"] = None
                sheet["row_count"] = 0
                sheet["column_count"] = 0

            segmenter = SectionSegmenter()
            regions, rejected_splits = segmenter.segment(points)
            serialized_regions = [
                region.to_json(index)
                for index, region in enumerate(regions, start=1)
            ]
            finding_sheets.append(
                {
                    "name": sheet["name"],
                    "index": sheet["index"],
                    "transformed_sheet_pointer": f"/sheets/{sheet_index}",
                    "section_count": sum(not region.empty for region in regions),
                    "empty_region_count": sum(region.empty for region in regions),
                    "sections": serialized_regions,
                    "rejected_splits": rejected_splits,
                    "boundary_ambiguous_formula_cells": ambiguous_formulas,
                }
            )
            self._log_sheet_statistics(
                sheet, points, regions, rejected_splits, ambiguous_formulas
            )

        for sheet in transformed_sheets:
            sheet.pop("sheet_count", None)

        transformed = {
            "schema_version": "1.0",
            "source_file": {
                "name": self.workbook_path.name,
                "sha256": hash_file(self.workbook_path),
            },
            "sheets": transformed_sheets,
        }
        findings = {
            "schema_version": "1.0",
            "source": {
                "file": str(DEFAULT_TRANSFORMED_OUTPUT.name),
                "sha256": None,
                "source_workbook": self.workbook_path.name,
            },
            "method": {
                "name": "empty-row-then-validated-empty-column",
                "version": "1",
                "empty_definition": (
                    "Literal cells use their value. Formula cells use a cached "
                    "result when present; a missing cache is conservatively "
                    "treated as occupied and listed as boundary-ambiguous. "
                    "Populated merged ranges occupy their full range."
                ),
                "column_split_rule": (
                    "Every non-empty child created by a column split must contain "
                    "at least one row with two horizontally adjacent occupied "
                    "columns, including columns covered by a populated merged range."
                ),
                "minimum_adjacent_columns_per_child": MIN_ADJACENT_COLUMNS_PER_CHILD,
            },
            "sheets": finding_sheets,
        }
        return transformed, findings


def write_json(data: dict[str, Any], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(data, indent=2, ensure_ascii=False, default=str) + "\n",
        encoding="utf-8",
    )


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Create a cue-preserving workbook JSON and a separate "
            "row/column segregation findings JSON."
        )
    )
    parser.add_argument("workbook", type=Path, help="Path to an .xlsx or .xlsm workbook")
    parser.add_argument(
        "--transformed-output",
        type=Path,
        default=DEFAULT_TRANSFORMED_OUTPUT,
        help="Transformed workbook JSON path",
    )
    parser.add_argument(
        "--segregation-output",
        type=Path,
        default=DEFAULT_SEGREGATION_OUTPUT,
        help="Segregation findings JSON path",
    )
    parser.add_argument(
        "--log-level",
        choices=("DEBUG", "INFO", "WARNING", "ERROR"),
        default="INFO",
        help="Per-sheet statistics log level (default: INFO)",
    )
    args = parser.parse_args()
    logging.basicConfig(
        level=getattr(logging, args.log_level),
        format="%(levelname)s: %(message)s",
        stream=sys.stderr,
    )
    workbook_path = args.workbook.expanduser().resolve()
    if not workbook_path.is_file():
        parser.error(f"workbook does not exist or is not a file: {workbook_path}")

    try:
        processor = WorkbookProcessor(workbook_path)
        transformed, findings = processor.process()
        write_json(transformed, args.transformed_output)
        findings["source"]["file"] = str(args.transformed_output)
        findings["source"]["sha256"] = hash_file(args.transformed_output)
        write_json(findings, args.segregation_output)
    except (ValueError, OSError, ImportError, KeyError, TypeError) as error:
        print(f"Could not process workbook: {error}", file=sys.stderr)
        return 1

    print(f"Transformed workbook JSON: {args.transformed_output}")
    print(f"Segregation findings JSON: {args.segregation_output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
