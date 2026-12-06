#!/usr/bin/env python3
"""Cell-by-cell formula + cached-value blast-radius diff for Excel workbooks (`excel-diff`).

Opens both workbooks twice (read-only): `data_only=False` for formulas/raw values
and `data_only=True` for cached values, reporting every changed cell and checking
optional `--allow-sheets` and `--max-changed-cells` blast-radius guardrails.

Usage: excel-diff <before.xlsx> <after.xlsx> [--allow-sheets S1,S2] [--max-changed-cells N]
Output: JSON report. Exit 0 on PASS, 1 on policy violation.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


def _read_workbook_maps(path: Path) -> tuple[list[str], dict[str, dict[str, Any]], dict[str, dict[str, Any]]]:
    wb_f = load_workbook(path, data_only=False, read_only=True)
    wb_v = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet_names = list(wb_f.sheetnames)
        formulas: dict[str, dict[str, Any]] = {}
        values: dict[str, dict[str, Any]] = {}
        for name in sheet_names:
            f_map: dict[str, Any] = {}
            for r_idx, row in enumerate(wb_f[name].iter_rows(values_only=True), 1):
                for c_idx, val in enumerate(row, 1):
                    if val is not None:
                        f_map[f"{_col_letter(c_idx)}{r_idx}"] = val
            formulas[name] = f_map

            v_map: dict[str, Any] = {}
            if name in wb_v.sheetnames:
                for r_idx, row in enumerate(wb_v[name].iter_rows(values_only=True), 1):
                    for c_idx, val in enumerate(row, 1):
                        if val is not None:
                            v_map[f"{_col_letter(c_idx)}{r_idx}"] = val
            values[name] = v_map
        return sheet_names, formulas, values
    finally:
        wb_f.close()
        wb_v.close()


def _col_letter(idx: int) -> str:
    chars: list[str] = []
    n = idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars))


def _norm(val: Any) -> Any:
    if isinstance(val, (int, float, str, bool)) or val is None:
        return val
    return str(val)


def diff_workbooks(
    before_path: str | Path,
    after_path: str | Path,
    allow_sheets: set[str] | None = None,
    max_changed_cells: int | None = None,
    max_details: int = 200,
) -> dict[str, Any]:
    """Compare formulas and cached values between two Excel workbooks."""
    b_path = Path(before_path)
    a_path = Path(after_path)

    b_sheets, b_formulas, b_values = _read_workbook_maps(b_path)
    a_sheets, a_formulas, a_values = _read_workbook_maps(a_path)

    b_set, a_set = set(b_sheets), set(a_sheets)
    added_sheets = [s for s in a_sheets if s not in b_set]
    removed_sheets = [s for s in b_sheets if s not in a_set]
    common_sheets = [s for s in a_sheets if s in b_set]

    changes: list[dict[str, Any]] = []
    changed_sheets_set: set[str] = set(added_sheets) | set(removed_sheets)

    for sname in common_sheets:
        all_coords = sorted(
            set(b_formulas[sname]) | set(a_formulas[sname]) | set(b_values[sname]) | set(a_values[sname])
        )
        for coord in all_coords:
            bf = _norm(b_formulas[sname].get(coord))
            af = _norm(a_formulas[sname].get(coord))
            bv = _norm(b_values[sname].get(coord))
            av = _norm(a_values[sname].get(coord))
            if bf != af or bv != av:
                changed_sheets_set.add(sname)
                changes.append({
                    "sheet": sname,
                    "cell": coord,
                    "before_formula": bf,
                    "after_formula": af,
                    "before_value": bv,
                    "after_value": av,
                })

    changed_sheets = sorted(changed_sheets_set)
    violations: list[str] = []
    if allow_sheets is not None:
        unexpected = [s for s in changed_sheets if s not in allow_sheets]
        if unexpected:
            violations.append(f"Unexpected sheet(s) modified outside --allow-sheets: {unexpected}")
    if max_changed_cells is not None and len(changes) > max_changed_cells:
        violations.append(
            f"Changed cell count {len(changes)} exceeds --max-changed-cells {max_changed_cells}"
        )

    truncated = len(changes) > max_details
    return {
        "before": str(b_path),
        "after": str(a_path),
        "status": "PASS" if not violations else "FAIL",
        "added_sheets": added_sheets,
        "removed_sheets": removed_sheets,
        "changed_sheets": changed_sheets,
        "changed_cell_count": len(changes),
        "truncated": truncated,
        "violations": violations,
        "changes": changes[:max_details],
    }


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description="Cell-by-cell formula & value blast-radius diff for Excel.")
    parser.add_argument("before", help="Path to original .xlsx / .xlsm")
    parser.add_argument("after", help="Path to modified .xlsx / .xlsm")
    parser.add_argument("--allow-sheets", default=None, help="Comma-separated sheet names allowed to change")
    parser.add_argument("--max-changed-cells", type=int, default=None, help="Fail if changed cells exceed N")
    parser.add_argument("--max-details", type=int, default=200, help="Max cell diff entries in JSON output")
    args = parser.parse_args(argv)

    allow = {s.strip() for s in args.allow_sheets.split(",") if s.strip()} if args.allow_sheets else None
    result = diff_workbooks(
        args.before,
        args.after,
        allow_sheets=allow,
        max_changed_cells=args.max_changed_cells,
        max_details=args.max_details,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result["status"] == "PASS" else 1


if __name__ == "__main__":
    sys.exit(main())
