# HR Automation Dashboard

A fully automated, live-linked HR dashboard built as a single self-contained Microsoft Excel workbook.

`build_workbook.py` reads `HR_Dashboard_Data.xlsx` (the source) and produces `HR_Automation_Dashboard.xlsx` (the deliverable). All logic in the output workbook lives in Excel formulas, conditional formatting, data validation, and Excel Tables — no Python, macros, or external dependencies are needed to use it.

## What the dashboard shows

- Headcount tiles (Total Active, India, US, Confirmed, On Probation, Interns)
- Intern Last-Working-Day alerts (window driven by `Config!InternAlertDays`)
- Probation confirmation alerts (window driven by `Config!ProbationAlertDays`)
- Quarterly attrition rate table + YTD attrition
- Risk snapshot by level and status
- Department distribution with productivity and payroll
- Productivity & allocation KPIs
- Reporting hierarchy as an indented, collapsible tree

All metrics are formulas referencing Excel Tables in the source tabs, so headcounts, alerts and aggregates auto-update when HR edits the source data.

## Project layout

```
hr_automation/
├── HR_Dashboard_Data.xlsx       input data (7 source tabs)
├── build_workbook.py            build script — generates the output xlsx
├── requirements.txt             Python dependencies
├── README.md
├── .gitignore
└── scripts/
    └── recalc.py                optional verification (Windows + Excel only)
```

The build also produces `HR_Automation_Dashboard.xlsx` in the same folder — this is the deliverable HR opens in Excel. It is `.gitignore`d because it is regenerated.

## Prerequisites

- Python 3.10 or newer
- Microsoft Excel — only needed to *use* the output workbook, and to run `scripts/recalc.py`. Not needed to build the file.

## Setup

```powershell
pip install -r requirements.txt
```

This installs `openpyxl`, `pandas`, and `pywin32` (Windows-only — pip silently skips it on Mac/Linux via an environment marker in `requirements.txt`).

## Build

From the project folder:

```powershell
python build_workbook.py
```

Output: `HR_Automation_Dashboard.xlsx` in the same folder. Open it in Excel — the Dashboard tab is the active sheet.

## Verify (optional, Windows + Excel only)

```powershell
python scripts/recalc.py HR_Automation_Dashboard.xlsx
```

Opens the workbook through Excel COM, forces a full recalculation, then scans every cell for `#REF!`, `#NAME?`, `#VALUE!`, `#N/A`, `#DIV/0!`, `#NUM!`, `#NULL!`. Prints a JSON report. A clean run returns `"total_errors": 0`.

## Configuration

The hidden `Config` sheet inside the workbook exposes five tunable parameters via workbook-scoped defined names — HR can change these without touching any formula:

| Defined name             | Default | Meaning                                          |
| ------------------------ | ------- | ------------------------------------------------ |
| `IndiaProbationMonths`   | 6       | India probation period                           |
| `USProbationMonths`      | 3       | US probation period                              |
| `InternAlertDays`        | 45      | Highlight interns whose LWD is within this window |
| `ProbationAlertDays`     | 30      | Highlight probation confirmations within this window |
| `ProductivityThreshold`  | 8       | Avg hours/day below which an employee is flagged |

## Source sheets and the table names they expose

| Sheet                      | Excel Table   |
| -------------------------- | ------------- |
| India Employee Database    | `IndiaDB`     |
| US Employee Database       | `USDB`        |
| RM Data                    | `RMTbl`       |
| Finance                    | `FinanceTbl`  |
| Productivity               | `ProdTbl`     |
| Risk Report                | `RiskTbl`     |
| Offboarded Resources       | `OffboardTbl` |

Dashboard formulas reference these by name (e.g. `COUNTIF(IndiaDB[Employment Status],"Confirmed")`), so structured references extend automatically when HR appends rows.

## How auto-update works

- HR adds / edits rows in the source tabs.
- Excel Tables extend their range automatically — every Dashboard formula picks up the new rows.
- Tiles, alerts, attrition, department distribution, and KPIs all refresh on save / recalc.
- The org chart depth and order are precomputed at build time; rerun `build_workbook.py` if the reporting structure changes substantially.

## Cross-platform notes

- `build_workbook.py` and the output workbook are cross-platform.
- `scripts/recalc.py` is Windows + Excel only (uses COM). On Mac/Linux, install LibreOffice and use `soffice --headless --calc --convert-to xlsx <file>` to force a recalc.