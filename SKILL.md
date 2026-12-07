---
name: excel-recalc-gate
description: "Pre-delivery QA suite for generated or edited Excel workbooks (`recalc-check`, `excel-qc`, `excel-diff`). Use before delivering, attaching, or publishing any `.xlsx`/`.xlsm` workbook to verify formula recalculation via headless LibreOffice, structural QC, and cell-by-cell blast-radius diffs."
---

# Skill: excel-recalc-gate

Pre-delivery QA suite for generated or edited Excel workbooks (`recalc-check`, `excel-qc`, `excel-diff`).

## Prerequisites

1. **Verify CLI**: run `recalc-check --help`. If missing, install via `pip install git+https://github.com/ryangucheng2022-sudo/excel-recalc-gate.git` (or `pip install .` inside this skill package directory):
   ```bash
   pip install git+https://github.com/ryangucheng2022-sudo/excel-recalc-gate.git
   ```
   (Installs `recalc-check`, `excel-qc`, and `excel-diff`.)
2. **LibreOffice (`soffice`)**: `recalc-check` uses headless LibreOffice to recalculate formulas on a temp copy; `excel-qc` and `excel-diff` work even without LibreOffice.

## When to use

Before delivering, attaching, or publishing any `.xlsx` / `.xlsm` workbook generated or edited programmatically (`openpyxl`, `xlsxwriter`, `pandas`, or an AI agent).

## Procedure

1. **Formula recalculation gate**: run `recalc-check <file.xlsx>`:
   - `success` → formula cache is valid and error-free.
   - `errors_found` → fix the named cells (`error_summary`) and re-run.
   - `lint_failed` → replace banned functions (`INDEX`/`MATCH` instead of `XLOOKUP`), add `_xlfn.` prefixes, or remove `Print_Area`/`Print_Titles` defined names.
   - `refused_external_links` → freeze linked values first, or pass `--force` only when dropping links is acceptable.
   - `recalc_failed` → resolve missing file / LibreOffice (`soffice`) before delivering.
2. **Structural & content QC**: run `excel-qc <file.xlsx>` (add `--require-notes` if a Notes/Basis sheet is mandatory) to catch placeholders, error literals, missing `freeze_panes`, and text-formatted numbers.
3. **Blast-radius diff (when editing existing workbooks)**: run `excel-diff <before.xlsx> <after.xlsx> [--allow-sheets S1,S2] [--max-changed-cells N]` to verify that only intended cells/sheets changed.
4. **Never save a workbook opened with `data_only=True`** — it permanently strips all formulas.

## Notes

- All three tools are strictly read-only on source files (`recalc-check` recalculates on a temp copy).
- Full modeling & editing standards: `docs/delivery-standards.md`.
