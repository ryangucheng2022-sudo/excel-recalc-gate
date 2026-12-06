#!/usr/bin/env python3
"""Structural & content quality audit for Excel workbooks (`excel-qc`).

Checks:
  - Forbidden `_xlnm.Print_Area` / `_xlnm.Print_Titles` defined names or worksheet print areas
  - Placeholder/draft text (`TODO`, `TBD`, `Lorem`, `Sample`, `Text here`, etc.)
  - Banned dynamic-array functions (`XLOOKUP`, `XMATCH`, `SORT`, `SORTBY`, `FILTER`, `UNIQUE`, `SEQUENCE`)
  - Cached Excel error literals (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`)
  - Numeric strings disguised as text (warning if > 10 cells; skips 4-digit years & date/period strings)
  - Missing `freeze_panes` on multi-row sheets (> 3 rows)
  - Optional `--require-notes`: verifies a Notes / Basis / README sheet exists

Usage: excel-qc <file.xlsx> [--require-notes] [--fail-on-warnings]
Output: JSON {path, status, failures, warnings, sheets}. Exit 0 on PASS, 1 on FAIL.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

PLACEHOLDER_PATTERNS = [
    "TODO",
    "TBD",
    "Lorem",
    "Sample",
    "Text here",
    "待补充",
    "待确认",
    "示例数据",
    "占位",
]
NUMERIC_STRING_RE = re.compile(r"^[+-]?\d{1,3}(,\d{3})*(\.\d+)?%?$|^[+-]?\d+(\.\d+)?%?$")
YEAR_TEXT_RE = re.compile(r"^(19|20)\d{2}$")
DISALLOWED_FORMULA_RE = re.compile(
    r"\b(XLOOKUP|XMATCH|SORT|SORTBY|FILTER|UNIQUE|SEQUENCE)\s*\(",
    re.IGNORECASE,
)
EXCEL_ERROR_LITERALS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!"}
NOTES_KEYWORDS = ("notes", "basis", "readme", "口径", "说明")


def check_workbook(path: str | Path, require_notes: bool = False) -> dict[str, Any]:
    """Audit an Excel workbook for structural, formula, and content defects."""
    p = Path(path)
    wb = load_workbook(p, data_only=False)
    try:
        warnings: list[str] = []
        failures: list[str] = []
        sheet_results: list[dict[str, Any]] = []

        has_notes = any(
            any(k in ws.title.lower() for k in NOTES_KEYWORDS)
            for ws in wb.worksheets
        )
        if require_notes and not has_notes:
            failures.append("Missing a Notes / Basis / README sheet (--require-notes)")

        bad_defined_names = [
            name
            for name in wb.defined_names.keys()
            if name.startswith("_xlnm.Print_Area") or name.startswith("_xlnm.Print_Titles")
        ]
        for ws in wb.worksheets:
            if getattr(ws, "print_area", None):
                bad_defined_names.append(f"{ws.title}:_xlnm.Print_Area")
            if getattr(ws, "print_title_rows", None) or getattr(ws, "print_title_cols", None):
                bad_defined_names.append(f"{ws.title}:_xlnm.Print_Titles")
        if bad_defined_names:
            failures.append(
                f"Prohibited print-area defined names (may trigger Excel repair prompt): {bad_defined_names}"
            )

        for ws in wb.worksheets:
            numeric_string_cells: list[str] = []
            placeholder_hits: list[str] = []
            disallowed_formula_hits: list[str] = []
            error_literal_hits: list[str] = []

            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell, MergedCell) or cell.value is None:
                        continue
                    value = str(cell.value)
                    stripped = value.strip()
                    if stripped in EXCEL_ERROR_LITERALS:
                        error_literal_hits.append(f"{cell.coordinate}:{stripped}")
                    if isinstance(cell.value, str) and stripped.startswith("="):
                        if DISALLOWED_FORMULA_RE.search(stripped):
                            disallowed_formula_hits.append(cell.coordinate)
                    if any(pat in value for pat in PLACEHOLDER_PATTERNS):
                        placeholder_hits.append(cell.coordinate)
                    if (
                        isinstance(cell.value, str)
                        and not stripped.startswith("=")
                        and NUMERIC_STRING_RE.match(stripped)
                    ):
                        if not YEAR_TEXT_RE.fullmatch(stripped) and not any(
                            ch in value for ch in ("年", "月", "-", "~")
                        ):
                            numeric_string_cells.append(cell.coordinate)

            if ws.freeze_panes is None and ws.max_row > 3:
                warnings.append(f"{ws.title}: missing freeze_panes on multi-row sheet")
            if placeholder_hits:
                failures.append(f"{ws.title}: placeholder/draft text found at {placeholder_hits[:10]}")
            if disallowed_formula_hits:
                failures.append(
                    f"{ws.title}: banned dynamic-array formula (XLOOKUP/FILTER/SORT/UNIQUE/...) at {disallowed_formula_hits[:10]}"
                )
            if error_literal_hits:
                failures.append(f"{ws.title}: Excel error value(s) at {error_literal_hits[:10]}")
            if len(numeric_string_cells) > 10:
                warnings.append(
                    f"{ws.title}: {len(numeric_string_cells)} numeric-looking strings stored as text, e.g. {numeric_string_cells[:10]}"
                )

            sheet_results.append({
                "sheet": ws.title,
                "rows": ws.max_row,
                "columns": ws.max_column,
                "merged_ranges": len(ws.merged_cells.ranges),
                "freeze_panes": ws.freeze_panes,
                "numeric_string_suspects": len(numeric_string_cells),
                "placeholder_hits": len(placeholder_hits),
            })

        return {
            "path": str(p),
            "status": "PASS" if not failures else "FAIL",
            "failures": failures,
            "warnings": warnings,
            "sheets": sheet_results,
        }
    finally:
        wb.close()


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description="Structural & content quality audit for Excel workbooks.")
    parser.add_argument("path", help="Path to .xlsx / .xlsm workbook")
    parser.add_argument("--require-notes", action="store_true", help="Require a Notes / Basis / README sheet")
    parser.add_argument("--fail-on-warnings", action="store_true", help="Treat warnings as failures")
    args = parser.parse_args(argv)

    result = check_workbook(args.path, require_notes=args.require_notes)
    if args.fail_on_warnings and result["warnings"]:
        result["status"] = "FAIL"
        result["failures"].append("warnings present and --fail-on-warnings was set")
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result["status"] == "PASS" else 1


if __name__ == "__main__":
    sys.exit(main())
