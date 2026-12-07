# excel-recalc-gate

[![CI](https://github.com/ryangucheng2022-sudo/excel-recalc-gate/actions/workflows/ci.yml/badge.svg)](https://github.com/ryangucheng2022-sudo/excel-recalc-gate/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/ryangucheng2022-sudo/excel-recalc-gate)](https://github.com/ryangucheng2022-sudo/excel-recalc-gate/releases)
[![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

[English](README.md) | 简体中文

**面向 Excel 工作簿的交付前质检套件**（`recalc-check` + `excel-qc` + `excel-diff`）。
在发出任何脚本或 AI 生成/修改的 `.xlsx`/`.xlsm` 之前，先做结构与内容审计、逐格影响面对比，再用无头 LibreOffice 在临时副本上真实重算全部公式——最终输出确定性 JSON 裁决。**只有 `success` 才许交付。**

---

## 核心能力（三件套质检流水线）

| 工具 / 文档 | 定位 | 拦截什么问题 |
| :--- | :--- | :--- |
| **`recalc-check`** | 公式重算闸门 | 缺少 `_xlfn.` 前缀、禁用动态数组函数（`XLOOKUP`/`SORT`/`FILTER`）、触发 Excel 修复弹窗的 `Print_Area`/`Print_Titles`、外部链接，以及经 LibreOffice 无头重算后的公式错误（`#VALUE!`、`#REF!`、`#DIV/0!` 等）。 |
| **`excel-qc`** | 结构与内容质量审计 | 占位文本（`TODO`/`TBD`/待补充）、禁用动态数组函数、公式错误字面值、`Print_Area`、缺失冻结窗格（`freeze_panes`）、缺失说明页（`--require-notes`）及数值被写成文本的问题。 |
| **`excel-diff`** | 逐格影响面对比 | 同时比对公式（`data_only=False`）与缓存值（`data_only=True`），防止改数误伤允许范围以外的 Sheet 或单元格。 |
| [`docs/delivery-standards.md`](docs/delivery-standards.md) | 建模与交付规范 | 函数兼容性清单、假设参数分层、为什么绝不能保存 `data_only=True` 打开的工作簿，以及打印区域规范。 |
| [`SKILL.md`](SKILL.md) | AI Agent 技能剧本 | 可直接接入 Claude Code、Codex、Antigravity、Cursor 的交付前门禁流程。 |

```text
  生成 / 修改 .xlsx ──► excel-qc（结构与占位符体检）
                              │
                              ▼
                         excel-diff（公式与缓存值影响面对比）
                              │
                              ▼
                         recalc-check（临时副本无头 LibreOffice 重算）
                              │
                              ▼
                         仅当 {"status": "success"} 时放行交付
```

---

## 它解决什么痛点

`openpyxl` 这类库写出的公式**没有缓存值**。在真正的表格引擎打开重算之前，公式格在 `pandas`、预览窗、PDF 转换和手机预览里全是空值。更危险的是部分问题会**静默失效**：

- 动态数组函数（`XLOOKUP`、`SORT`、`FILTER` 等）LibreOffice 无法求值，重算可能报 0 错误、却只填充左上角一格；
- 2007 年后的新函数（`TEXTJOIN`、`IFS`、`MAXIFS` 等）不写 `_xlfn.` 前缀就会失效；
- 外部链接公式（`'[1]Other'!$B$2`）一旦被重存，链接和缓存值会一并丢失；
- `openpyxl` 写出的 `Print_Area` 定义名会让 Excel 弹出「内容有问题、是否修复」提示。

---

## 谁在用、用它做什么

| 角色 | 典型场景 | 价值点 |
| :--- | :--- | :--- |
| **财务与经营分析人员** | 用脚本拼装的测算模型、预算、汇报数据包 | 出门的工作簿不再有未计算或错误值的公式；JSON 裁决可直接进 QA 留痕 |
| **数据分析与工程师** | 定时管道产出的 `.xlsx` 报表 | 对 CI 友好的退出码与机器可读报告：出错单元格被点名（`Sheet!A3`、`#DIV/0!`） |
| **AI Agent 开发者** | Agent 用 `openpyxl`/`xlsxwriter` 生成或修改表格 | 确定性自检闭环（`excel-qc` → `excel-diff` → `recalc-check`），精准拦截兼容性陷阱 |
| **任何要发 Excel 的人** | 发给用 Excel/WPS/手机预览打开的导出文件 | 读者打开看到的是计算好的数字而不是空白 |

---

## 安装

### 方式一：复制给 AI 助手自动安装（最省事）

直接把下面这段话发给 **Claude Code / Cursor / Codex / Antigravity**：

```text
请帮我安装并配置 excel-recalc-gate（仓库：https://github.com/ryangucheng2022-sudo/excel-recalc-gate）：
1. 运行 `pip install git+https://github.com/ryangucheng2022-sudo/excel-recalc-gate.git` 并用 `recalc-check --help` 验证安装成功。
2. 检查我电脑是否已安装 LibreOffice（`soffice`）；若未安装，按我的操作系统指导我安装，以便支持公式真实重算。
3. 读取该仓库的 `SKILL.md` 与 `docs/delivery-standards.md`，以后每次生成或修改 `.xlsx` 交付前都先跑 `excel-qc`、`excel-diff` 和 `recalc-check`。
```

### 方式二：一行命令手动安装

```bash
pip install git+https://github.com/ryangucheng2022-sudo/excel-recalc-gate.git
# 安装后直接提供三个命令：recalc-check、excel-qc、excel-diff
```

确认安装成功：

```bash
recalc-check --help
```

### 方式三：下载完整仓库（含建模规范清单与 `SKILL.md`）

```bash
git clone https://github.com/ryangucheng2022-sudo/excel-recalc-gate.git
cd excel-recalc-gate
pip install .
```

**环境要求（大白话）**：
- 电脑装有 **Python 3.9 或更高版本**（会自动装好 `openpyxl`）——即可运行 `excel-qc` 结构检查、`excel-diff` 对比和公式规则预检。
- **LibreOffice**（免费开源办公软件）：如果你想让 `recalc-check` 真正重算所有公式并抓出 `#VALUE!`/`#DIV/0!` 等计算错误，电脑上需要安装 LibreOffice；没装时静态检查依然可用。

---

## 快速开始

### 1. 公式重算闸门（`recalc-check`）

```bash
recalc-check report.xlsx
recalc-check report.xlsx --force        # 明知有外部链接仍重算（接受丢链）
recalc-check report.xlsx --timeout 120
```

示例 JSON 输出：

```json
{"status": "success", "total_formulas": 128, "formulas_checked": 128, "total_errors": 0}
```

| 状态 | 含义 | 退出码 |
| :--- | :--- | :--- |
| `success` | lint 干净且重算后错误值为 0 | `0` |
| `errors_found` | 重算出现错误值，`error_summary` 点名单元格 | `0` |
| `lint_failed` | 禁用函数、缺 `_xlfn.` 前缀，或存在 `Print_Area`/`Print_Titles` 定义名 | `0` |
| `refused_external_links` | 有外部链接公式且未给 `--force` | `2` |
| `recalc_failed` | 检查本身跑不起来（文件缺失或 LibreOffice 失败） | `2` |

> 源文件**永不修改**——重算全部在临时副本上执行。

### 2. 结构与内容质量审计（`excel-qc`）

```bash
excel-qc report.xlsx --require-notes --fail-on-warnings
```

拦截占位文本（`TODO`/`TBD`/待补充）、禁用动态数组函数、公式错误字面值、`Print_Area`、缺冻结窗格、缺说明页（`--require-notes`）及数值被写成文本的问题。

### 3. 逐格影响面对比（`excel-diff`）

```bash
excel-diff before.xlsx after.xlsx --allow-sheets Summary --max-changed-cells 25 --max-details 50
```

同时比对公式（`data_only=False`）与缓存值（`data_only=True`），防止改数误伤其他工作表或单元格。

---

## AI Agent 集成与配套规范

- 将 [`SKILL.md`](SKILL.md) 与 [`docs/delivery-standards.md`](docs/delivery-standards.md) 接入你的 AI 编程 Agent（Claude Code、Codex、Antigravity、Cursor），即可让 Agent 在交付每份 `.xlsx` 前自动执行 `excel-qc`、`excel-diff` 与 `recalc-check`。

---

## 持续集成与测试

本仓库已启用 GitHub Actions（[`.github/workflows/ci.yml`](.github/workflows/ci.yml)），包含单元测试与安装 LibreOffice 的真实重算验证；同时在 [`ci/`](ci/) 提供可直接复用的模板。

```bash
python3 -m unittest discover -s tests -v
# 15 个用例：13 个离线 lint/QC/diff 用例 + 2 个真实重算用例（无 soffice 时自动跳过）
```

---

## 作者更多工程技能（by `ryan.song`）

如果你需要配套的财务、BI 与企业办公自动化技能，欢迎在 **支付宝 Skill Pay** 获取以下买断制工具：

| 技能 | 解决什么问题 |
| :--- | :--- |
| **`finreport-cli`** | A 股与美股 SEC EDGAR 正式财报一键提取、单季拆分与多公司同行对标（Excel + JSON）。 |
| **`powerbi-agent-kit`** | Power BI 全生命周期工程套件：`.pbix` 逆向拆解、PBIP（`TMDL`+`PBIR`）行号索引、14+ 质量门禁与自动化 DAX/截图验收。 |
| **`outlook-cn-agent`** | 国内世纪互联版 Microsoft 365 / Outlook（`partner.outlook.cn`）本地零依赖邮箱与日程助手，免 IT 审批、`--dry-run` 写前保护。 |
| **`win-remote-bridge`** | Mac/Linux 安全遥控 Windows 桌面桥接器（UTF-8 PowerShell、`tar`-over-SSH 同步、Session 1 GUI 穿透与高危命令拦截）。 |

---

## 版本与开源协议

- 当前版本：**v2.0.0** —— 见 [CHANGELOG.md](CHANGELOG.md)
- 开源协议：[MIT](LICENSE)
