"""Retrieve one section from a segregation report and transformed workbook."""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries


PROJECT_ROOT = Path(__file__).resolve().parent.parent


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as file:
        for chunk in iter(lambda: file.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _resolve_path(raw_path: str | Path, relative_to: Path) -> Path:
    candidate = Path(raw_path).expanduser()
    if candidate.is_absolute():
        return candidate.resolve()
    options = [
        relative_to / candidate,
        relative_to.parent / candidate,
        PROJECT_ROOT / candidate,
        Path.cwd() / candidate,
    ]
    for option in options:
        resolved = option.resolve()
        if resolved.is_file():
            return resolved
    return options[0].resolve()


def _bbox_bounds(section: dict[str, Any]) -> tuple[int, int, int, int]:
    bbox = section.get("bbox")
    if isinstance(bbox, dict):
        return (
            int(bbox["start_row"]),
            int(bbox["end_row"]),
            int(bbox["start_column"]),
            int(bbox["end_column"]),
        )
    if isinstance(bbox, str):
        min_column, min_row, max_column, max_row = range_boundaries(bbox)
        return min_row, max_row, min_column, max_column
    raise ValueError("Section is missing a supported bbox.")


def _bbox_json(section: dict[str, Any]) -> dict[str, Any]:
    bbox = section.get("bbox")
    if isinstance(bbox, dict):
        return bbox
    start_row, end_row, start_column, end_column = _bbox_bounds(section)
    ref = str(bbox)
    return {
        "ref": ref,
        "start_row": start_row,
        "end_row": end_row,
        "start_column": start_column,
        "end_column": end_column,
    }


def _ranges_intersect(
    merged_range: str,
    start_row: int,
    end_row: int,
    start_column: int,
    end_column: int,
) -> bool:
    min_column, min_row, max_column, max_row = range_boundaries(merged_range)
    return not (
        max_row < start_row
        or min_row > end_row
        or max_column < start_column
        or min_column > end_column
    )


class ExcelDataHelper:
    """Load report metadata once and retrieve bounded section data on demand."""

    def __init__(
        self,
        segregation_path: Path,
        transformed_path: Path | None = None,
        verify_hash: bool = True,
    ) -> None:
        self.segregation_path = segregation_path.expanduser().resolve()
        self.segregation = json.loads(
            self.segregation_path.read_text(encoding="utf-8")
        )
        self.verify_hash = verify_hash
        self.transformed_path = self._find_transformed_path(transformed_path)
        self.transformed: dict[str, Any] | None = None
        self._row_index_by_sheet: dict[int, dict[int, list[tuple[int, dict[str, Any]]]]] = {}

        if self.transformed_path is not None:
            self._load_transformed()

    def _find_transformed_path(self, override: Path | None) -> Path | None:
        if override is not None:
            path = _resolve_path(override, self.segregation_path.parent)
            if not path.is_file():
                raise FileNotFoundError(f"Transformed JSON not found: {path}")
            return path

        source = self.segregation.get("source", {})
        raw_path = source.get("file")
        if not raw_path:
            return None
        path = _resolve_path(raw_path, self.segregation_path.parent)
        if path.suffix.lower() != ".json" or not path.is_file():
            return None
        return path

    def _load_transformed(self) -> None:
        assert self.transformed_path is not None
        expected_hash = self.segregation.get("source", {}).get("sha256")
        if self.verify_hash and expected_hash:
            actual_hash = sha256_file(self.transformed_path)
            if actual_hash.lower() != str(expected_hash).lower():
                raise ValueError(
                    "The transformed JSON hash does not match the segregation "
                    "report's source hash. Pass the matching file or disable "
                    "verification explicitly."
                )
        self.transformed = json.loads(
            self.transformed_path.read_text(encoding="utf-8")
        )

    def _find_sheet(
        self,
        sheet_name: str | None,
        sheet_index: int | None,
    ) -> dict[str, Any]:
        sheets = self.segregation.get("sheets", [])
        if sheet_name is not None:
            match = next((sheet for sheet in sheets if sheet.get("name") == sheet_name), None)
        elif sheet_index is not None:
            match = next(
                (sheet for sheet in sheets if int(sheet.get("index", -1)) == sheet_index),
                None,
            )
        else:
            raise ValueError("Specify either a sheet name or a 1-based sheet index.")
        if match is None:
            raise KeyError(f"Sheet not found in segregation report: {sheet_name or sheet_index}")
        return match

    def _find_section(
        self, sheet: dict[str, Any], section_index: int
    ) -> dict[str, Any]:
        sections = sheet.get("sections")
        if sections is None:
            sections = sheet.get("row_sections", [])
        match = next(
            (section for section in sections if int(section.get("index", -1)) == section_index),
            None,
        )
        if match is None:
            raise KeyError(
                f"Section {section_index} not found in sheet {sheet.get('name')!r}."
            )
        return match

    def _find_transformed_sheet(self, sheet_finding: dict[str, Any]) -> dict[str, Any]:
        if self.transformed is None:
            raise ValueError(
                "This segregation file does not contain section cells or a usable "
                "transformed JSON reference. Provide --transformed."
            )
        sheets = self.transformed.get("sheets", [])
        sheet_index = int(sheet_finding.get("index", 0))
        for candidate in sheets:
            if (
                candidate.get("name") == sheet_finding.get("name")
                and int(candidate.get("index", 0)) == sheet_index
            ):
                return candidate
        raise KeyError(
            f"Matching transformed sheet not found: {sheet_finding.get('name')}"
        )

    def _row_index(self, sheet: dict[str, Any]) -> dict[int, list[tuple[int, dict[str, Any]]]]:
        sheet_index = int(sheet.get("index", 0))
        if sheet_index not in self._row_index_by_sheet:
            index: dict[int, list[tuple[int, dict[str, Any]]]] = defaultdict(list)
            for cell in sheet.get("cells", []):
                ref = cell.get("ref")
                if not ref:
                    continue
                row, column = coordinate_to_tuple(ref)
                index[row].append((column, cell))
            for entries in index.values():
                entries.sort(key=lambda entry: entry[0])
            self._row_index_by_sheet[sheet_index] = dict(index)
        return self._row_index_by_sheet[sheet_index]

    def _cells_from_transformed(
        self,
        sheet_finding: dict[str, Any],
        section: dict[str, Any],
    ) -> tuple[list[dict[str, Any]], list[str]]:
        transformed_sheet = self._find_transformed_sheet(sheet_finding)
        start_row, end_row, start_column, end_column = _bbox_bounds(section)
        row_index = self._row_index(transformed_sheet)
        cells: list[dict[str, Any]] = []
        for row in range(start_row, end_row + 1):
            for column, cell in row_index.get(row, []):
                if start_column <= column <= end_column:
                    cells.append(cell)

        merged_ranges = [
            merged_range
            for merged_range in transformed_sheet.get("merged_ranges", [])
            if _ranges_intersect(
                merged_range,
                start_row,
                end_row,
                start_column,
                end_column,
            )
        ]
        return cells, merged_ranges

    @staticmethod
    def _rows_for_section(
        section: dict[str, Any], cells: list[dict[str, Any]]
    ) -> list[dict[str, Any]]:
        start_row, end_row, _, _ = _bbox_bounds(section)
        cells_by_row: dict[int, list[dict[str, Any]]] = defaultdict(list)
        for cell in cells:
            row, _ = coordinate_to_tuple(cell["ref"])
            cells_by_row[row].append(cell)
        return [
            {
                "index": row,
                "cells": sorted(
                    cells_by_row.get(row, []),
                    key=lambda cell: coordinate_to_tuple(cell["ref"])[1],
                ),
            }
            for row in range(start_row, end_row + 1)
        ]

    def read_section(
        self,
        section_index: int,
        *,
        sheet_name: str | None = None,
        sheet_index: int | None = None,
    ) -> dict[str, Any]:
        sheet_finding = self._find_sheet(sheet_name, sheet_index)
        section = self._find_section(sheet_finding, section_index)

        if "cells" in section:
            # Older findings files embed the section cells directly.
            cells = section["cells"]
            merged_ranges = section.get("merged_ranges", [])
        else:
            cells, merged_ranges = self._cells_from_transformed(
                sheet_finding, section
            )

        start_row, end_row, start_column, end_column = _bbox_bounds(section)
        rows = self._rows_for_section(section, cells)
        section_metadata = {
            key: value
            for key, value in section.items()
            if key not in {"cells", "merged_ranges"}
        }
        section_metadata["bbox"] = _bbox_json(section)

        source = self.segregation.get("source", {})
        source_info = {
            "segregation_report": str(self.segregation_path),
            "transformed_json": (
                str(self.transformed_path) if self.transformed_path else None
            ),
            "transformed_sha256": source.get("sha256"),
        }
        return {
            "source": source_info,
            "sheet": {
                "name": sheet_finding.get("name"),
                "index": sheet_finding.get("index"),
            },
            "section": section_metadata,
            "merged_ranges": merged_ranges,
            "rows": rows,
            "cell_count": len(cells),
        }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Retrieve one section using a segregation report."
    )
    parser.add_argument("segregation_json", type=Path, help="Segregation findings JSON")
    selector = parser.add_mutually_exclusive_group(required=True)
    selector.add_argument("--sheet", help="Worksheet name")
    selector.add_argument("--sheet-index", type=int, help="1-based worksheet index")
    parser.add_argument("--section", type=int, required=True, help="1-based section index")
    parser.add_argument(
        "--transformed",
        type=Path,
        help="Override the transformed JSON path recorded in the report",
    )
    parser.add_argument(
        "--output",
        type=Path,
        help="Write the selected section to this JSON file; default is stdout",
    )
    parser.add_argument(
        "--skip-hash-check",
        action="store_true",
        help="Skip transformed JSON hash validation",
    )
    args = parser.parse_args()

    if not args.segregation_json.is_file():
        parser.error(f"segregation report not found: {args.segregation_json}")
    try:
        helper = ExcelDataHelper(
            args.segregation_json,
            transformed_path=args.transformed,
            verify_hash=not args.skip_hash_check,
        )
        result = helper.read_section(
            args.section,
            sheet_name=args.sheet,
            sheet_index=args.sheet_index,
        )
        output = json.dumps(result, indent=2, ensure_ascii=False, default=str) + "\n"
        if args.output:
            args.output.parent.mkdir(parents=True, exist_ok=True)
            args.output.write_text(output, encoding="utf-8")
        else:
            sys.stdout.write(output)
    except (ValueError, OSError, KeyError, TypeError, json.JSONDecodeError) as error:
        print(f"Could not retrieve section: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
