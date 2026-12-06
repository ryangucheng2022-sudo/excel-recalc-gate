# Skill: excel-recalc-gate

Pre-delivery QA suite for generated or edited Excel workbooks (`recalc-check`, `excel-qc`, `excel-diff`).

## When to use

Before delivering, attaching, or publishing any `.xlsx` / `.xlsm` workbook generated or edited programmatically (`openpyxl`, `xlsxwriter`, `pandas`, or an AI agent).

## Procedure

1. **Formula recalculation gate**: run `python3 bin/recalc_check.py <file.xlsx>` (`recalc-check`):
   - `success` → formula cache is valid and error-free.
   - `errors_found` → fix the named cells (`error_summary`) and re-run.
   - `lint_failed` → replace banned functions (`INDEX`/`MATCH` instead of `XLOOKUP`), add `_xlfn.` prefixes, or remove `Print_Area`/`Print_Titles` defined names.
   - `refused_external_links` → freeze linked values first, or pass `--force` only when dropping links is acceptable.
   - `recalc_failed` → resolve missing file / LibreOffice (`soffice`) before delivering.
2. **Structural & content QC**: run `python3 bin/excel_qc.py <file.xlsx>` (`excel-qc`, add `--require-notes` if a Notes/Basis sheet is mandatory) to catch placeholders, error literals, missing `freeze_panes`, and text-formatted numbers.
3. **Blast-radius diff (when editing existing workbooks)**: run `python3 bin/excel_diff.py <before.xlsx> <after.xlsx> [--allow-sheets S1,S2] [--max-changed-cells N]` (`excel-diff`) to verify that only intended cells/sheets changed.
4. **Never save a workbook opened with `data_only=True`** — it permanently strips all formulas.

## Notes

- All three tools are strictly read-only on source files (`recalc-check` recalculates on a temp copy).
- Full modeling & editing standards: `docs/delivery-standards.md`.
