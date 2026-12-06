"""Offline unit tests for excel_qc and excel_diff."""

from __future__ import annotations

import os
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

BIN_DIR = str(Path(__file__).resolve().parent.parent / "bin")
if BIN_DIR not in sys.path:
    sys.path.insert(0, BIN_DIR)

import excel_diff  # noqa: E402
import excel_qc  # noqa: E402


class TestExcelQc(unittest.TestCase):
    def _save_wb(self, tmp: str, name: str, builder) -> Path:
        wb = Workbook()
        builder(wb)
        p = Path(tmp) / name
        wb.save(p)
        return p

    def test_clean_workbook_passes(self):
        with tempfile.TemporaryDirectory() as tmp:
            def build(wb):
                ws = wb.active
                ws.title = "Summary"
                ws.freeze_panes = "A2"
                ws.append(["Year", "Revenue"])
                ws.append(["2026", 1000])
                ws2 = wb.create_sheet("Notes")
                ws2.append(["Basis", "Formal filings"])

            p = self._save_wb(tmp, "clean.xlsx", build)
            res = excel_qc.check_workbook(p, require_notes=True)
            self.assertEqual(res["status"], "PASS")
            self.assertEqual(res["failures"], [])
            self.assertEqual(res["warnings"], [])

    def test_print_area_placeholder_xlookup_and_errors_fail(self):
        with tempfile.TemporaryDirectory() as tmp:
            def build(wb):
                ws = wb.active
                ws.title = "Data"
                ws.print_area = "A1:B3"
                ws["A1"] = "TODO"
                ws["A2"] = "=XLOOKUP(B1, C:C, D:D)"
                ws["A3"] = "#DIV/0!"

            p = self._save_wb(tmp, "bad.xlsx", build)
            res = excel_qc.check_workbook(p, require_notes=True)
            self.assertEqual(res["status"], "FAIL")
            joined = "\n".join(res["failures"])
            self.assertIn("Notes", joined)
            self.assertIn("Print_Area", joined)
            self.assertIn("placeholder", joined)
            self.assertIn("XLOOKUP", joined)
            self.assertIn("#DIV/0!", joined)

    def test_numeric_strings_warning_and_fail_on_warnings(self):
        with tempfile.TemporaryDirectory() as tmp:
            def build(wb):
                ws = wb.active
                ws.title = "Nums"
                ws.append(["Item", "Val"])
                for i in range(12):
                    ws.append([f"Row{i}", f"{100 + i}"])

            p = self._save_wb(tmp, "nums.xlsx", build)
            res = excel_qc.check_workbook(p)
            self.assertEqual(res["status"], "PASS")
            self.assertGreaterEqual(len(res["warnings"]), 2)
            self.assertEqual(excel_qc.main([str(p), "--fail-on-warnings"]), 1)


class TestExcelDiff(unittest.TestCase):
    def test_identical_workbooks_have_zero_changes(self):
        with tempfile.TemporaryDirectory() as tmp:
            wb = Workbook()
            ws = wb.active
            ws.title = "Sheet1"
            ws["A1"] = "Hello"
            ws["B1"] = "=1+1"
            p1 = Path(tmp) / "a.xlsx"
            p2 = Path(tmp) / "b.xlsx"
            wb.save(p1)
            wb.save(p2)
            res = excel_diff.diff_workbooks(p1, p2)
            self.assertEqual(res["status"], "PASS")
            self.assertEqual(res["changed_cell_count"], 0)

    def test_detects_cell_changes_sheet_changes_and_blast_radius_violations(self):
        with tempfile.TemporaryDirectory() as tmp:
            wb1 = Workbook()
            ws1 = wb1.active
            ws1.title = "Summary"
            ws1["A1"] = 100
            ws1["B1"] = "=A1*2"
            p1 = Path(tmp) / "before.xlsx"
            wb1.save(p1)

            wb2 = Workbook()
            ws2 = wb2.active
            ws2.title = "Summary"
            ws2["A1"] = 150
            ws2["B1"] = "=A1*3"
            ws_extra = wb2.create_sheet("Extra")
            ws_extra["A1"] = 1
            p2 = Path(tmp) / "after.xlsx"
            wb2.save(p2)

            res = excel_diff.diff_workbooks(p1, p2)
            self.assertEqual(res["status"], "PASS")
            self.assertEqual(res["added_sheets"], ["Extra"])
            self.assertEqual(res["changed_cell_count"], 2)

            res_viol = excel_diff.diff_workbooks(
                p1, p2, allow_sheets={"Summary"}, max_changed_cells=1
            )
            self.assertEqual(res_viol["status"], "FAIL")
            self.assertEqual(len(res_viol["violations"]), 2)
            self.assertEqual(
                excel_diff.main([str(p1), str(p2), "--max-changed-cells", "1"]),
                1,
            )


if __name__ == "__main__":
    unittest.main()
