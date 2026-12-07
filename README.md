# excel-recalc-gate

[![CI](https://github.com/ryangucheng2022-sudo/excel-recalc-gate/actions/workflows/ci.yml/badge.svg)](https://github.com/ryangucheng2022-sudo/excel-recalc-gate/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/ryangucheng2022-sudo/excel-recalc-gate)](https://github.com/ryangucheng2022-sudo/excel-recalc-gate/releases)
[![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

English | [简体中文](README.zh-CN.md)

**A pre-delivery QA suite for Excel workbooks** (`recalc-check` + `excel-qc` + `excel-diff`).
Before you ship a generated or edited `.xlsx`/`.xlsm`, lint formulas and workbook structure, measure cell-by-cell blast radius, and recalculate every formula on a throwaway copy with headless LibreOffice — outputting one deterministic JSON verdict. **Ship only on `success`.**

---

## What It Solves (3-Tool QA Pipeline)

| Tool / Asset | Role | What It Catches |
| :--- | :--- | :--- |
| **`recalc-check`** | Formula Recalculation Gate | Missing `_xlfn.` prefixes, banned dynamic arrays (`XLOOKUP`/`SORT`/`FILTER`), `Print_Area`/`Print_Titles` repair triggers, external links, and any Excel formula errors (`#VALUE!`, `#REF!`, `#DIV/0!`, …) after headless LibreOffice recalculation. |
| **`excel-qc`** | Structural & Content Audit | `TODO`/`TBD` placeholders, banned dynamic-array formulas, error literals, `Print_Area`, missing `freeze_panes`, missing Notes/Basis sheets (`--require-notes`), and numbers stored as text. |
| **`excel-diff`** | Blast-Radius Diff | Unintended changes across sheets/cells by comparing both formulas (`data_only=False`) and cached values (`data_only=True`) between `before.xlsx` and `after.xlsx`. |
| [`docs/delivery-standards.md`](docs/delivery-standards.md) | Modeling & Delivery Checklist | Function compatibility rules, assumption separation, why you must never save a workbook opened with `data_only=True`, and print-area rules. |
| [`SKILL.md`](SKILL.md) | AI Agent Skill | Ready-to-use pre-delivery gate playbook for Claude Code, Codex, Antigravity, and Cursor. |

```text
  Build / Edit .xlsx ──► excel-qc (structure/placeholders)
                              │
                              ▼
                         excel-diff (formula & value blast radius)
                              │
                              ▼
                         recalc-check (headless LibreOffice on temp copy)
                              │
                              ▼
                         Ship ONLY on {"status": "success"}
```

---

## Why This Exists

Libraries like `openpyxl` write formulas **without cached values**. Until a real spreadsheet engine opens and recalculates the file, every formula cell appears blank in `pandas`, preview panes, PDF converters, and mobile viewers. Worse, some failures are *silent*:

- Dynamic-array functions (`XLOOKUP`, `SORT`, `FILTER`, …) cannot be evaluated by LibreOffice; a recalc may report zero errors while filling only the anchor cell.
- Post-2007 functions (`TEXTJOIN`, `IFS`, `MAXIFS`, …) break unless written with the `_xlfn.` prefix.
- Formulas with external links (`'[1]Other'!$B$2`) lose their links *and* cached values the moment the file is re-saved.
- A `Print_Area` defined name emitted by `openpyxl` can trigger Excel's "content needs repair" prompt.

---

## Who Is It For

| Role | Typical scenarios | What you get |
| :--- | :--- | :--- |
| **Finance & FP&A** | Models, budgets, forecasts, and board packs built or assembled by scripts | No workbook leaves your desk with uncomputed or error-valued formulas; JSON verdict attaches cleanly to your QA trail |
| **Data Analysts & Engineers** | Scheduled pipelines that emit `.xlsx` reports for business users | CI-friendly exit codes and machine-readable reports naming exact failing cells (`Sheet!A3`, `#DIV/0!`) |
| **AI Agent Builders** | Agents generating or editing workbooks with `openpyxl`/`xlsxwriter` | Deterministic self-repair loop (`excel-qc` → `excel-diff` → `recalc-check`) encoding real compatibility traps |
| **Anyone Shipping Excel** | Exports opened in Excel, WPS, or mobile previews | Recipients see computed numbers instead of blanks — verified by a real spreadsheet engine |

---

## Install

### Option 1: Let Your AI Agent Install It (Easiest)

Copy and paste this prompt into **Claude Code, Cursor, Codex, or Antigravity**:

```text
Please install and configure excel-recalc-gate from https://github.com/ryangucheng2022-sudo/excel-recalc-gate:
1. Run `pip install git+https://github.com/ryangucheng2022-sudo/excel-recalc-gate.git` and verify with `recalc-check --help`.
2. Check if LibreOffice (`soffice`) is installed on my machine; if missing, guide me to install it for my OS so full formula recalculation works.
3. Register `SKILL.md` and `docs/delivery-standards.md` so every `.xlsx` workbook you create or edit passes `excel-qc`, `excel-diff`, and `recalc-check` before delivery.
```

### Option 2: One-Line Manual Install

```bash
pip install git+https://github.com/ryangucheng2022-sudo/excel-recalc-gate.git
# Installs three commands: recalc-check, excel-qc, excel-diff
```

Verify installation:

```bash
recalc-check --help
```

### Option 3: Download Full Repository (includes modeling checklist & `SKILL.md`)

```bash
git clone https://github.com/ryangucheng2022-sudo/excel-recalc-gate.git
cd excel-recalc-gate
pip install .
```

**Requirements (in plain words)**:
- **Python 3.9 or newer** (`openpyxl` is installed automatically) — enough for `excel-qc`, `excel-diff`, and formula rule linting.
- **LibreOffice** (free, open-source): install it if you want `recalc-check` to recalculate every formula and catch `#VALUE!`/`#DIV/0!` errors on a real spreadsheet engine. Without LibreOffice, structure and formula rule checks still work.

---

## Quick Start

### 1. Formula Recalculation Gate (`recalc-check`)

```bash
recalc-check report.xlsx
recalc-check report.xlsx --force        # recalc despite external links (accepts losing them)
recalc-check report.xlsx --timeout 120
```

Example JSON output:

```json
{"status": "success", "total_formulas": 128, "formulas_checked": 128, "total_errors": 0}
```

| `status` | Meaning | Exit Code |
| :--- | :--- | :--- |
| `success` | Lint clean and zero error values after recalculation | `0` |
| `errors_found` | Recalculation produced error values; `error_summary` names the cells | `0` |
| `lint_failed` | Banned function, missing `_xlfn.` prefix, or `Print_Area`/`Print_Titles` defined name | `0` |
| `refused_external_links` | External-link formulas present and `--force` not given | `2` |
| `recalc_failed` | Check could not run (missing file or LibreOffice failure) | `2` |

> The source workbook is **never modified** — recalculation runs on a temporary copy.

### 2. Structural & Content QC (`excel-qc`)

```bash
excel-qc report.xlsx --require-notes --fail-on-warnings
```

Checks placeholders (`TODO`/`TBD`), banned dynamic arrays, error literals, `Print_Area`, missing `freeze_panes`, missing Notes/Basis sheet (`--require-notes`), and numeric strings stored as text.

### 3. Cell-by-Cell Blast-Radius Diff (`excel-diff`)

```bash
excel-diff before.xlsx after.xlsx --allow-sheets Summary --max-changed-cells 25 --max-details 50
```

Compares both formulas (`data_only=False`) and cached values (`data_only=True`) cell by cell so unintended edits cannot slip into production workbooks.

---

## AI Agent Integration & Standards

- Copy [`SKILL.md`](SKILL.md) and [`docs/delivery-standards.md`](docs/delivery-standards.md) into your AI coding agent (Claude Code, Codex, Antigravity, Cursor) so every generated `.xlsx` passes `excel-qc`, `excel-diff` (when editing an existing file), and `recalc-check` before delivery.

---

## CI & Tests

GitHub Actions ([`.github/workflows/ci.yml`](.github/workflows/ci.yml)) is active on this repository with two jobs: unit tests and a real LibreOffice recalculation check across sample workbooks (clean, error formula, print area, banned dynamic-array function). A reusable template is also kept in [`ci/`](ci/).

```bash
python3 -m unittest discover -s tests -v
# 15 cases: 13 offline lint/QC/diff cases + 2 real-recalc cases (skipped if soffice is absent)
```

---

## More AI Agent Skills by `ryan.song`

Looking for complementary engineering skills for finance, BI, and enterprise automation? The following commercial skills are available via **Alipay Skill Pay**:

| Skill | What It Solves |
| :--- | :--- |
| **`finreport-cli`** | One-command China A-share & US SEC EDGAR XBRL formal financial statements + peer comparison (Excel & JSON). |
| **`powerbi-agent-kit`** | Full-lifecycle Power BI CLI & skill: `.pbix` reverse-engineering, PBIP (`TMDL`+`PBIR`) line indexing, 14+ quality gates, and automated DAX/screenshot verification. |
| **`outlook-cn-agent`** | Local, zero-dependency Microsoft 365 China (21Vianet / `partner.outlook.cn`) Outlook mail & calendar CLI with device-code auth and `--dry-run` safety. |
| **`win-remote-bridge`** | Safe SSH + Session 1 GUI bridge for macOS/Linux AI agents controlling Windows hosts (UTF-8 PowerShell, `tar`-over-SSH sync, command guardrails). |

---

## Version & License

- Version: **v2.0.0** — see [CHANGELOG.md](CHANGELOG.md)
- License: [MIT](LICENSE)
