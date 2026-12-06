# Changelog

## v2.0.0 (2026-12-06)

- **Structural & content QC (`excel-qc` / `bin/excel_qc.py`)**: checks `Print_Area`/`Print_Titles`, placeholder text (`TODO`/`TBD`/etc.), banned dynamic-array formulas, Excel error literals, missing `freeze_panes`, numeric strings stored as text, and optional `--require-notes`.
- **Cell-by-cell blast-radius diff (`excel-diff` / `bin/excel_diff.py`)**: compares both formulas (`data_only=False`) and cached values (`data_only=True`) between two workbooks, with `--allow-sheets` and `--max-changed-cells` guardrails.
- **Upgraded delivery standards**: added write-then-readback anchor verification, business-key row lookup, and blast-radius diff discipline to `docs/delivery-standards.md` and `SKILL.md`.
- **Tests**: expanded to 15 offline + real-recalc tests.


## v1.0.1 (2026-11-05)

- **Fix**: when LibreOffice (`soffice`) is missing from PATH, the tool now
  honors its documented contract — a `recalc_failed` JSON verdict with exit
  code 2 — instead of crashing with a `FileNotFoundError` traceback and no
  JSON output. A recalculation timeout is reported the same way. Found by
  CI: in the lint-and-unit job (no LibreOffice installed), a lint-clean
  workbook reached the recalculation step and the missing executable took
  down the test reading the verdict.
- Regression test covers the missing-`soffice` path in both CI jobs.

## v1.0.0 (2026-11-04)

Initial open-source release.

- **Formula lint**: banned dynamic-array functions (XLOOKUP/XMATCH/SORT/
  FILTER/UNIQUE/SEQUENCE), missing `_xlfn.` prefixes on post-2007
  functions, and `Print_Area`/`Print_Titles` defined names that trigger
  Excel repair prompts in generated files.
- **External-link guard**: refuses to recalculate workbooks with
  external-link formulas unless `--force` is passed, because re-saving
  would strip the links and their cached values.
- **Real recalculation**: headless LibreOffice recompute on a temp copy;
  every formula cell is read back and error values are reported by sheet
  and coordinate. The source file is never modified.
- **JSON verdict** with five statuses (`success`, `errors_found`,
  `lint_failed`, `refused_external_links`, `recalc_failed`) and CI-friendly
  exit codes.
- Companion delivery-standards checklist in `docs/`.
- 9 tests (lint/verdict cases offline; recalculation cases use a real
  LibreOffice when available).
