"""Build HR_Automation_Dashboard.xlsx end-to-end.

All metrics on the Dashboard are formulas referencing Excel Tables (ListObjects)
in the source tabs so the workbook auto-updates when HR edits the source data.
"""
from __future__ import annotations

import datetime as dt
import io
import os
import sys
from copy import copy
from pathlib import Path

# Force UTF-8 stdout (the source file has the Unicode replacement char etc.)
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import (CellIsRule, ColorScaleRule, DataBarRule,
                                      FormulaRule)
from openpyxl.styles import (Alignment, Border, Font, PatternFill, Side)
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.protection import SheetProtection

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "HR_Dashboard_Data.xlsx"
DST = ROOT / "HR_Automation_Dashboard.xlsx"

# ---------------------------------------------------------------------------
# Styling helpers
# ---------------------------------------------------------------------------
NAVY = "1F3864"
LIGHT_BLUE = "D9E1F2"
AMBER = "ED7D31"
GREEN = "548235"
RED_FILL = "F8CBAD"
AMBER_FILL = "FFE699"
GREEN_FILL = "C6EFCE"
YELLOW_FILL = "FFEB9C"
LIGHT_RED = "F4B084"
GREY = "7F7F7F"
LIGHT_GREY = "F2F2F2"

ARIAL = "Arial"

HEADER_FONT = Font(name=ARIAL, size=11, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
DEFAULT_FONT = Font(name=ARIAL, size=10)
BOLD_FONT = Font(name=ARIAL, size=10, bold=True)
THIN = Side(border_style="thin", color="BFBFBF")
THIN_NAVY = Side(border_style="thin", color=NAVY)
BORDER_THIN = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_NAVY = Border(left=THIN_NAVY, right=THIN_NAVY, top=THIN_NAVY, bottom=THIN_NAVY)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def style_header(ws, row: int, col_count: int, start_col: int = 1):
    for c in range(start_col, start_col + col_count):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER_NAVY


def apply_default_font(ws):
    """Set Arial 10 as default for all populated cells."""
    for row in ws.iter_rows():
        for cell in row:
            if cell.font is None or cell.font.name != ARIAL:
                cell.font = Font(name=ARIAL, size=10,
                                 bold=cell.font.bold if cell.font else False,
                                 color=cell.font.color if cell.font else None)


# ---------------------------------------------------------------------------
# Phase 0 — Read source and create new workbook with copies
# ---------------------------------------------------------------------------

SHEET_TABLE_MAP = {
    "India Employee Database": "IndiaDB",
    "US Employee Database": "USDB",
    "RM Data": "RMTbl",
    "Finance": "FinanceTbl",
    "Productivity": "ProdTbl",
    "Risk Report": "RiskTbl",
    "Offboarded Resources": "OffboardTbl",
}

# Pre-flattened headers for RM Data (will replace the two-row composite header).
RM_FLAT_HEADERS = [
    "Employee ID", "Employee Name", "Department", "Region",
]
for m in ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]:
    RM_FLAT_HEADERS.append(f"{m}-2025 Project")
    RM_FLAT_HEADERS.append(f"{m}-2025 Allocation")


def copy_source_sheets(src_wb, dst_wb):
    """Copy each source sheet into dst_wb verbatim with one exception:
    RM Data's two-row composite header is flattened into one row."""
    for name in SHEET_TABLE_MAP:
        src_ws = src_wb[name]
        ws = dst_wb.create_sheet(title=name)

        if name == "RM Data":
            # Write flat headers
            for c, h in enumerate(RM_FLAT_HEADERS, start=1):
                ws.cell(row=1, column=c, value=h)
            # Copy data starting from source row 3 (R1/R2 were composite headers)
            for r in range(3, src_ws.max_row + 1):
                target_row = r - 1  # so source row 3 lands on dst row 2
                for c in range(1, src_ws.max_column + 1):
                    ws.cell(row=target_row, column=c,
                            value=src_ws.cell(row=r, column=c).value)
        else:
            for r in range(1, src_ws.max_row + 1):
                for c in range(1, src_ws.max_column + 1):
                    v = src_ws.cell(row=r, column=c).value
                    ws.cell(row=r, column=c, value=v)

        # Style header row
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = CENTER
            cell.border = BORDER_NAVY

        # Default body font + freeze
        ws.freeze_panes = "A2"
        # Set column widths
        for c in range(1, ws.max_column + 1):
            col_letter = get_column_letter(c)
            ws.column_dimensions[col_letter].width = 18

        # Date columns formatting & generic styling
        for r in range(2, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(row=r, column=c)
                cell.font = DEFAULT_FONT
                cell.alignment = Alignment(vertical="center", wrap_text=False)
                if isinstance(cell.value, dt.datetime):
                    cell.number_format = "dd-mmm-yyyy"
                elif isinstance(cell.value, (int, float)) and any(k in str(ws.cell(row=1, column=c).value)
                                                                   for k in ("CTC", "Salary")):
                    cell.number_format = "#,##0.00"


def attach_table(ws, table_name: str):
    """Convert ws's used range to an Excel Table named table_name."""
    last_col = get_column_letter(ws.max_column)
    last_row = ws.max_row
    ref = f"A1:{last_col}{last_row}"

    # Verify no duplicate headers
    headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    if len(set(headers)) != len(headers):
        seen = {}
        for i, h in enumerate(headers, start=1):
            if h in seen:
                # Rename duplicate
                new_h = f"{h}_{i}"
                ws.cell(row=1, column=i, value=new_h)
                headers[i - 1] = new_h
            seen[h] = True

    tbl = Table(displayName=table_name, ref=ref)
    tbl.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False,
    )
    ws.add_table(tbl)


# ---------------------------------------------------------------------------
# Phase 2 — Config sheet
# ---------------------------------------------------------------------------

CONFIG_ENTRIES = [
    ("A2", "India Probation (months)", 6,   "IndiaProbationMonths",
     "Probation period for India hires; used to compute confirmation due dates."),
    ("A3", "US Probation (months)",    3,   "USProbationMonths",
     "Probation period for US hires."),
    ("A4", "Intern alert window (days)", 45, "InternAlertDays",
     "Highlight interns whose last working day is within this many days."),
    ("A5", "Probation alert window (days)", 30, "ProbationAlertDays",
     "Highlight probation employees whose confirmation date is within this window."),
    ("A6", "Productivity threshold (hrs/day)", 8, "ProductivityThreshold",
     "Average hours/day considered minimally productive."),
    ("A7", "Report Date", "=TODAY()",        "ReportDate",
     "Today's date — recalculates whenever the workbook is opened."),
]


def build_config(wb):
    ws = wb.create_sheet("Config")
    ws["A1"] = "Parameter"
    ws["B1"] = "Value"
    ws["C1"] = "Description"
    style_header(ws, 1, 3)

    for a_ref, label, value, defined_name, desc in CONFIG_ENTRIES:
        row = int(a_ref[1:])
        ws[f"A{row}"] = label
        ws[f"B{row}"] = value
        ws[f"C{row}"] = desc
        for col in ("A", "B", "C"):
            cell = ws[f"{col}{row}"]
            cell.font = DEFAULT_FONT
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = BORDER_THIN
        ws[f"B{row}"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"B{row}"].font = BOLD_FONT

        # Workbook-scoped defined name pointing at this cell
        dn = DefinedName(name=defined_name, attr_text=f"Config!$B${row}")
        wb.defined_names[defined_name] = dn

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 60
    ws["B7"].number_format = "dd-mmm-yyyy"

    # Lightweight protection signal: don't password it (assignment-grade)
    # Mark B2:B6 unlocked, B7 locked (TODAY formula shouldn't be overwritten).
    for r in (2, 3, 4, 5, 6):
        ws[f"B{r}"].protection = openpyxl.styles.Protection(locked=False)
    ws.protection = SheetProtection(sheet=False)  # not enabled by default

    ws.sheet_properties.tabColor = GREY
    ws.sheet_state = "hidden"


# ---------------------------------------------------------------------------
# Phase 3 — Hierarchy helper sheet
# ---------------------------------------------------------------------------

def build_hierarchy(wb, india_rows, us_rows):
    """Build the Hierarchy sheet. We use a Python-pre-computed snapshot
    (sorted topologically) so each row's level is accurate and outline grouping
    works deterministically.  A note explains the rebuild requirement."""
    ws = wb.create_sheet("Hierarchy")
    headers = ["Employee ID", "Employee Name", "Department", "Region",
               "Reporting Manager", "Designation", "Org Level", "Indented Name"]
    for c, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    # Collect rows
    employees = []  # dict per employee
    for r in india_rows:
        employees.append({
            "id": r["Employee ID"], "name": r["Employee Name"],
            "dept": r["Department"], "region": "India",
            "mgr": r["Reporting Manager"], "desig": r["Designation"],
        })
    for r in us_rows:
        employees.append({
            "id": r["Employee ID"], "name": r["Employee Name"],
            "dept": r["Department"], "region": "US",
            "mgr": r["Reporting Manager"], "desig": r["Designation"],
        })

    name_to_emp = {e["name"]: e for e in employees}

    # Iterative level resolution
    def level(emp, depth=0, seen=None):
        seen = seen or set()
        if emp["name"] in seen or depth > 12:
            return 1
        seen.add(emp["name"])
        mgr = emp["mgr"]
        if not mgr or mgr not in name_to_emp:
            return 1
        return 1 + level(name_to_emp[mgr], depth + 1, seen)

    for e in employees:
        e["level"] = level(e)
    # Sort: by manager name (top-level first), then by name
    employees.sort(key=lambda e: ((e["mgr"] or "").lower(), e["name"].lower()))

    for idx, e in enumerate(employees, start=2):
        ws.cell(row=idx, column=1, value=e["id"])
        ws.cell(row=idx, column=2, value=e["name"])
        ws.cell(row=idx, column=3, value=e["dept"])
        ws.cell(row=idx, column=4, value=e["region"])
        ws.cell(row=idx, column=5, value=e["mgr"])
        ws.cell(row=idx, column=6, value=e["desig"])
        ws.cell(row=idx, column=7, value=e["level"])
        # Indented name via formula so it refreshes if F column is edited
        ws.cell(row=idx, column=8,
                value=f'=REPT("    ",G{idx}-1)&B{idx}&" — "&F{idx}')
        # Outline level for rows that report to someone (level >= 2)
        if e["level"] >= 2:
            ws.row_dimensions[idx].outline_level = min(e["level"] - 1, 7)
            ws.row_dimensions[idx].hidden = False

    # Cell formatting
    for r in range(2, len(employees) + 2):
        for c in range(1, 9):
            cell = ws.cell(row=r, column=c)
            cell.font = DEFAULT_FONT
            cell.alignment = Alignment(vertical="center", wrap_text=False)
            cell.border = BORDER_THIN

    for c, w in enumerate([12, 22, 16, 10, 22, 26, 10, 50], start=1):
        ws.column_dimensions[get_column_letter(c)].width = w

    ws["A1"].comment = Comment(
        "Snapshot built from India + US Employee Databases. "
        "Level is computed at build time. Re-run build_workbook.py "
        "if hierarchy changes substantially. "
        "Tile counts, alerts, attrition and other dashboard metrics auto-update "
        "from the source tables independent of this sheet.", "build")

    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.sheet_view.showOutlineSymbols = True
    ws.sheet_state = "hidden"
    return employees


# ---------------------------------------------------------------------------
# Phase 4 — Dashboard
# ---------------------------------------------------------------------------

def build_dashboard(wb, hierarchy_count, dept_list):
    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY

    # Column widths
    widths = {"A": 14, "B": 22, "C": 8, "D": 18, "E": 14, "F": 16, "G": 14,
              "H": 4,  "I": 14, "J": 22, "K": 8, "L": 18, "M": 14, "N": 16}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    # ---------------- Section 1: header banner ----------------
    ws.merge_cells("A1:N1")
    c = ws["A1"]
    c.value = "HR Automation Dashboard"
    c.font = Font(name=ARIAL, size=18, bold=True, color="FFFFFF")
    c.fill = HEADER_FILL
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    ws.merge_cells("A2:N2")
    c = ws["A2"]
    c.value = '="Report Date: " & TEXT(ReportDate, "dd-mmm-yyyy")'
    c.font = Font(name=ARIAL, size=10, color="FFFFFF")
    c.fill = HEADER_FILL
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 8

    # ---------------- Section 2: headcount tile strip ----------------
    tiles = [
        ("Total Active", "=ROWS(IndiaDB[Employee ID])+ROWS(USDB[Employee ID])"),
        ("India Headcount", "=ROWS(IndiaDB[Employee ID])"),
        ("US Headcount", "=ROWS(USDB[Employee ID])"),
        ("Confirmed",
         '=COUNTIF(IndiaDB[Employment Status],"Confirmed")+COUNTIF(USDB[Employment Status],"Confirmed")'),
        ("On Probation",
         '=COUNTIF(IndiaDB[Employment Status],"Under Probation")+COUNTIF(USDB[Employment Status],"Under Probation")'),
        ("Interns",
         '=COUNTIF(IndiaDB[Employment Status],"Intern")+COUNTIF(USDB[Employment Status],"Intern")'),
    ]
    tile_fill = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")
    tile_border = Border(left=THIN_NAVY, right=THIN_NAVY, top=THIN_NAVY, bottom=THIN_NAVY)
    tile_label_font = Font(name=ARIAL, size=9, color="1F3864")
    tile_value_font = Font(name=ARIAL, size=20, bold=True, color=NAVY)

    # Tiles occupy rows 4-7 (4 rows): row 4 small spacer, 5 value, 6 label, 7 spacer
    ws.row_dimensions[4].height = 4
    ws.row_dimensions[5].height = 34
    ws.row_dimensions[6].height = 16
    ws.row_dimensions[7].height = 6
    for idx, (label, formula) in enumerate(tiles):
        # Each tile spans 2 columns; columns A:B, C:D ... but we have N=14, 6 tiles fit in 12 cols (skipping H boundary).
        # Place tiles at columns 1-2, 3-4, 5-6, 8-9, 10-11, 12-13 (skip col 7,14 for spacing)
        positions = [(1, 2), (3, 4), (5, 6), (8, 9), (10, 11), (12, 13)]
        cs, ce = positions[idx]
        ws.merge_cells(start_row=5, start_column=cs, end_row=5, end_column=ce)
        ws.merge_cells(start_row=6, start_column=cs, end_row=6, end_column=ce)
        vcell = ws.cell(row=5, column=cs, value=formula)
        vcell.font = tile_value_font
        vcell.alignment = Alignment(horizontal="center", vertical="center")
        vcell.fill = tile_fill
        vcell.border = tile_border
        lcell = ws.cell(row=6, column=cs, value=label)
        lcell.font = tile_label_font
        lcell.alignment = Alignment(horizontal="center", vertical="center")
        lcell.fill = tile_fill
        lcell.border = tile_border
        # also add fill to merged trailing cells (openpyxl quirk)
        for c in range(cs, ce + 1):
            ws.cell(row=5, column=c).fill = tile_fill
            ws.cell(row=5, column=c).border = tile_border
            ws.cell(row=6, column=c).fill = tile_fill
            ws.cell(row=6, column=c).border = tile_border

    # ---------------- Section 3: Alerts ----------------
    # Use FILTER/VSTACK approach (Excel 365). The helper sheet `_Helper` will
    # materialize the unified employee list for use here.
    # Left: Intern alerts (rows 9-22, columns A:G)
    ws.merge_cells("A9:G9")
    a9 = ws["A9"]
    a9.value = ('="Interns — Last Working Day within next "&InternAlertDays&" days"')
    a9.font = Font(name=ARIAL, size=11, bold=True, color="FFFFFF")
    a9.fill = PatternFill(start_color=AMBER, end_color=AMBER, fill_type="solid")
    a9.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[9].height = 22

    intern_headers = ["Employee ID", "Employee Name", "Region", "Department",
                      "LWD", "Days Remaining", "Status"]
    for c, h in enumerate(intern_headers, start=1):
        cell = ws.cell(row=10, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER_NAVY

    # Per-row INDEX/MATCH lookups against the _Helper rank columns.
    # No dynamic-array formulas — keeps the file compatible across Excel versions.
    for offset, r in enumerate(range(11, 23), start=1):
        match_expr = f'MATCH({offset},_Helper!$L$2:$L$201,0)'
        ws.cell(row=r, column=1,
                value=f'=IFERROR(INDEX(_Helper!$A$2:$A$201,{match_expr}),"")')
        ws.cell(row=r, column=2,
                value=f'=IFERROR(INDEX(_Helper!$B$2:$B$201,{match_expr}),"")')
        ws.cell(row=r, column=3,
                value=f'=IFERROR(INDEX(_Helper!$C$2:$C$201,{match_expr}),"")')
        ws.cell(row=r, column=4,
                value=f'=IFERROR(INDEX(_Helper!$D$2:$D$201,{match_expr}),"")')
        ws.cell(row=r, column=5,
                value=f'=IFERROR(INDEX(_Helper!$F$2:$F$201,{match_expr}),"")')
        ws.cell(row=r, column=6,
                value=f'=IFERROR(INDEX(_Helper!$I$2:$I$201,{match_expr}),"")')
        ws.cell(row=r, column=7,
                value=(f'=IFERROR(IF(INDEX(_Helper!$I$2:$I$201,{match_expr})<=7,'
                       f'"Critical",IF(INDEX(_Helper!$I$2:$I$201,{match_expr})<=14,'
                       f'"Action Needed","Monitor")),"")'))
    # Pre-format the alert area
    for r in range(11, 23):
        for c in range(1, 8):
            cell = ws.cell(row=r, column=c)
            cell.font = DEFAULT_FONT
            cell.alignment = Alignment(vertical="center")
            cell.border = BORDER_THIN
            if c == 5:
                cell.number_format = "dd-mmm-yyyy"

    # Right: Probation alerts (rows 9-22, columns I:O)
    ws.merge_cells("I9:O9")
    i9 = ws["I9"]
    i9.value = ('="Probation — Confirmation Due within next "&ProbationAlertDays&" days"')
    i9.font = Font(name=ARIAL, size=11, bold=True, color="FFFFFF")
    i9.fill = PatternFill(start_color=GREEN, end_color=GREEN, fill_type="solid")
    i9.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    prob_headers = ["Employee ID", "Employee Name", "Region", "Department",
                    "DOJ", "Confirmation Date", "Days Remaining"]
    for c, h in enumerate(prob_headers, start=9):
        cell = ws.cell(row=10, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER_NAVY

    # Per-row probation alert lookups against _Helper!$M (probation rank)
    for offset, r in enumerate(range(11, 23), start=1):
        match_expr = f'MATCH({offset},_Helper!$M$2:$M$201,0)'
        ws.cell(row=r, column=9,
                value=f'=IFERROR(INDEX(_Helper!$A$2:$A$201,{match_expr}),"")')
        ws.cell(row=r, column=10,
                value=f'=IFERROR(INDEX(_Helper!$B$2:$B$201,{match_expr}),"")')
        ws.cell(row=r, column=11,
                value=f'=IFERROR(INDEX(_Helper!$C$2:$C$201,{match_expr}),"")')
        ws.cell(row=r, column=12,
                value=f'=IFERROR(INDEX(_Helper!$D$2:$D$201,{match_expr}),"")')
        ws.cell(row=r, column=13,
                value=f'=IFERROR(INDEX(_Helper!$G$2:$G$201,{match_expr}),"")')
        ws.cell(row=r, column=14,
                value=f'=IFERROR(INDEX(_Helper!$K$2:$K$201,{match_expr}),"")')
        ws.cell(row=r, column=15,
                value=f'=IFERROR(INDEX(_Helper!$J$2:$J$201,{match_expr}),"")')

    for r in range(11, 23):
        for c in range(9, 16):
            cell = ws.cell(row=r, column=c)
            cell.font = DEFAULT_FONT
            cell.alignment = Alignment(vertical="center")
            cell.border = BORDER_THIN
            if c == 13:  # DOJ
                cell.number_format = "dd-mmm-yyyy"
            if c == 14:  # Confirmation Date
                cell.number_format = "dd-mmm-yyyy"

    # ---------------- Section 4: Quarterly Attrition (rows 24-34) ----------------
    ws.merge_cells("A24:D24")
    c = ws["A24"]
    c.value = "Quarterly Attrition Rate"
    c.font = Font(name=ARIAL, size=11, bold=True, color="FFFFFF")
    c.fill = HEADER_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[24].height = 22

    for c, h in enumerate(["Quarter", "Exits", "Avg Headcount", "Attrition %"], start=1):
        cell = ws.cell(row=25, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER_NAVY

    quarters = ["Q1-2025", "Q2-2025", "Q3-2025", "Q4-2025",
                "Q1-2026", "Q2-2026", "Q3-2026", "Q4-2026"]
    for i, q in enumerate(quarters):
        r = 26 + i
        ws.cell(row=r, column=1, value=q)
        ws.cell(row=r, column=2, value=f'=COUNTIF(OffboardTbl[Exit Quarter],A{r})')
        ws.cell(row=r, column=3, value=f'=ROWS(IndiaDB[Employee ID])+ROWS(USDB[Employee ID])+B{r}')
        ws.cell(row=r, column=4, value=f'=IFERROR(B{r}/C{r},0)')
        ws.cell(row=r, column=4).number_format = "0.0%"
        for c in range(1, 5):
            cell = ws.cell(row=r, column=c)
            cell.font = DEFAULT_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = BORDER_THIN

    ws["D25"].comment = Comment(
        "Avg Headcount approximates start-of-quarter active headcount as today's "
        "active count plus exits in that quarter. A stricter calculation requires "
        "a quarterly headcount snapshot tab, which is out of scope here.", "build")

    # Data bar on attrition %
    ws.conditional_formatting.add(
        f"D26:D{26 + len(quarters) - 1}",
        DataBarRule(start_type="min", end_type="max", color="C00000")
    )

    # YTD attrition row
    ws.cell(row=34, column=1, value="YTD Attrition Rate")
    ws.cell(row=34, column=1).font = BOLD_FONT
    ws.cell(row=34, column=4,
            value=f'=IFERROR(SUM(B26:B{26 + len(quarters) - 1})/AVERAGE(C26:C{26 + len(quarters) - 1}),0)')
    ws.cell(row=34, column=4).number_format = "0.0%"
    ws.cell(row=34, column=4).font = BOLD_FONT
    ws.cell(row=34, column=4).alignment = Alignment(horizontal="center")
    ws.cell(row=34, column=4).border = BORDER_NAVY

    # ---------------- Section 5: Risk Snapshot (F24:N34) ----------------
    ws.merge_cells("F24:H24")
    c = ws["F24"]
    c.value = "Risk — by Level"
    c.font = Font(name=ARIAL, size=11, bold=True, color="FFFFFF")
    c.fill = HEADER_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for c, h in enumerate(["Level", "Count", "% of Total"], start=6):
        cell = ws.cell(row=25, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER_NAVY

    risk_levels = [("High", "FFC7CE"), ("Medium", "FFEB9C"), ("Low", "FFF2CC")]
    for i, (lvl, fill) in enumerate(risk_levels):
        r = 26 + i
        ws.cell(row=r, column=6, value=lvl)
        ws.cell(row=r, column=7, value=f'=COUNTIF(RiskTbl[Risk Level],"{lvl}")')
        ws.cell(row=r, column=8, value=f'=IFERROR(G{r}/SUM($G$26:$G$28),0)')
        ws.cell(row=r, column=8).number_format = "0.0%"
        for c_idx in range(6, 9):
            cell = ws.cell(row=r, column=c_idx)
            cell.font = DEFAULT_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = BORDER_THIN
            cell.fill = PatternFill(start_color=fill, end_color=fill, fill_type="solid")

    ws.merge_cells("J24:L24")
    c = ws["J24"]
    c.value = "Risk — by Status"
    c.font = Font(name=ARIAL, size=11, bold=True, color="FFFFFF")
    c.fill = HEADER_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c, h in enumerate(["Status", "Count", "% of Total"], start=10):
        cell = ws.cell(row=25, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER_NAVY

    for i, status in enumerate(["Open", "In Progress", "Resolved"]):
        r = 26 + i
        ws.cell(row=r, column=10, value=status)
        ws.cell(row=r, column=11, value=f'=COUNTIF(RiskTbl[Status],"{status}")')
        ws.cell(row=r, column=12, value=f'=IFERROR(K{r}/SUM($K$26:$K$28),0)')
        ws.cell(row=r, column=12).number_format = "0.0%"
        for c_idx in range(10, 13):
            cell = ws.cell(row=r, column=c_idx)
            cell.font = DEFAULT_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = BORDER_THIN

    # Hyperlink to Risk Report
    ws.merge_cells("F31:L31")
    cell = ws["F31"]
    cell.value = '=HYPERLINK("#\'Risk Report\'!A1","→ Open full Risk Report")'
    cell.font = Font(name=ARIAL, size=10, color="0563C1", underline="single", bold=True)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # ---------------- Section 6: Department Distribution (rows 36-48) ----------------
    ws.merge_cells("A36:F36")
    c = ws["A36"]
    c.value = "Department Distribution"
    c.font = Font(name=ARIAL, size=11, bold=True, color="FFFFFF")
    c.fill = HEADER_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    dept_headers = ["Department", "India Count", "US Count", "Total",
                    "Avg Productivity (hrs/day)", "Total Monthly CTC (USD)"]
    for c, h in enumerate(dept_headers, start=1):
        cell = ws.cell(row=37, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER_NAVY

    # Department list is computed at build-time from the source data and
    # written as literal values. Per-row formulas pull live counts/sums from
    # the tables, so additions to source DBs auto-update the metrics for
    # existing departments. New department names would need a script rerun.
    for i, dept in enumerate(dept_list[:10]):
        ws.cell(row=38 + i, column=1, value=dept)
    # Per-row formulas covering 10 possible departments
    for r in range(38, 48):
        ws.cell(row=r, column=2,
                value=f'=IF(A{r}="","",COUNTIF(IndiaDB[Department],A{r}))')
        ws.cell(row=r, column=3,
                value=f'=IF(A{r}="","",COUNTIF(USDB[Department],A{r}))')
        ws.cell(row=r, column=4,
                value=f'=IF(A{r}="","",B{r}+C{r})')
        ws.cell(row=r, column=5,
                value=f'=IF(A{r}="","",IFERROR(AVERAGEIF(ProdTbl[Department],A{r},ProdTbl[Overall Avg Hrs/Day]),0))')
        ws.cell(row=r, column=5).number_format = "0.00"
        ws.cell(row=r, column=6,
                value=f'=IF(A{r}="","",SUMIF(FinanceTbl[Department],A{r},FinanceTbl[Monthly CTC (USD)]))')
        ws.cell(row=r, column=6).number_format = "$#,##0"
        for c_idx in range(1, 7):
            cell = ws.cell(row=r, column=c_idx)
            cell.font = DEFAULT_FONT
            cell.alignment = Alignment(horizontal="center" if c_idx > 1 else "left",
                                       vertical="center", indent=1 if c_idx == 1 else 0)
            cell.border = BORDER_THIN

    ws.conditional_formatting.add("F38:F47",
        DataBarRule(start_type="min", end_type="max", color="4472C4"))

    # ---------------- Section 7: Productivity & Allocation Snapshot ----------------
    ws.merge_cells("A50:N50")
    c = ws["A50"]
    c.value = "Productivity & Allocation Snapshot"
    c.font = Font(name=ARIAL, size=11, bold=True, color="FFFFFF")
    c.fill = HEADER_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[50].height = 22

    kpis = [
        ("Org Avg Productivity (Hrs/Day)", "=AVERAGE(ProdTbl[Overall Avg Hrs/Day])", "0.00"),
        ("Below-Threshold Count",
         '=COUNTIF(ProdTbl[Overall Avg Hrs/Day],"<"&ProductivityThreshold)', "0"),
        ("Avg US Allocation %",
         "=AVERAGE(USDB[Current Allocation (%)])", "0.0"),
        ("Total Annual Payroll (USD)",
         "=SUM(FinanceTbl[Annual CTC (USD)])", "$#,##0"),
    ]
    positions = [(1, 3), (4, 6), (8, 10), (11, 13)]
    ws.row_dimensions[51].height = 16
    ws.row_dimensions[52].height = 34

    for idx, (label, formula, fmt) in enumerate(kpis):
        cs, ce = positions[idx]
        # Label
        ws.merge_cells(start_row=51, start_column=cs, end_row=51, end_column=ce)
        lcell = ws.cell(row=51, column=cs, value=label)
        lcell.font = Font(name=ARIAL, size=9, color=NAVY)
        lcell.fill = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")
        lcell.alignment = Alignment(horizontal="center", vertical="center")
        # Value
        ws.merge_cells(start_row=52, start_column=cs, end_row=52, end_column=ce)
        vcell = ws.cell(row=52, column=cs, value=formula)
        vcell.font = Font(name=ARIAL, size=18, bold=True, color=NAVY)
        vcell.fill = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")
        vcell.alignment = Alignment(horizontal="center", vertical="center")
        vcell.number_format = fmt
        for c in range(cs, ce + 1):
            for rr in (51, 52):
                ws.cell(row=rr, column=c).border = BORDER_NAVY
                if ws.cell(row=rr, column=c).fill.start_color.rgb is None:
                    ws.cell(row=rr, column=c).fill = PatternFill(
                        start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")

    # ---------------- Section 8: Org Chart preview ----------------
    ws.merge_cells("A54:N54")
    c = ws["A54"]
    c.value = "Reporting Hierarchy (Live)"
    c.font = Font(name=ARIAL, size=11, bold=True, color="FFFFFF")
    c.fill = HEADER_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[54].height = 22
    c.comment = Comment(
        "Indented tree of all active employees, grouped by manager. "
        "Counts and alerts elsewhere on the dashboard auto-update from "
        "the India/US Employee Database tables. To refresh the tree's "
        "depth/order after major hierarchy changes, re-run build_workbook.py.",
        "build")

    headers = ["Employee", "Designation", "Region", "Department", "Reporting Manager"]
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=55, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER_NAVY
    # Rows 56+ — reference Hierarchy sheet row-by-row
    for i in range(hierarchy_count):
        r = 56 + i
        hr = 2 + i  # corresponding Hierarchy row
        ws.cell(row=r, column=1, value=f"=Hierarchy!H{hr}")
        ws.cell(row=r, column=2, value=f"=Hierarchy!F{hr}")
        ws.cell(row=r, column=3, value=f"=Hierarchy!D{hr}")
        ws.cell(row=r, column=4, value=f"=Hierarchy!C{hr}")
        ws.cell(row=r, column=5, value=f"=Hierarchy!E{hr}")
        for c in range(1, 6):
            cell = ws.cell(row=r, column=c)
            cell.font = DEFAULT_FONT
            cell.alignment = Alignment(vertical="center")
            cell.border = BORDER_THIN

    # Print layout
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    last_org_row = 56 + max(hierarchy_count - 1, 0)
    ws.print_area = f"A1:N{max(last_org_row, 58)}"

    return ws


# ---------------------------------------------------------------------------
# Helper sheet that unifies India + US for use by Dashboard alerts
# ---------------------------------------------------------------------------

def build_helper(wb, india_count, us_count):
    """Build the _Helper sheet — unified India + US employees with per-row
    derived fields and alert rank columns. All formulas are plain (non-spilling)
    so Excel can parse the workbook cleanly."""
    ws = wb.create_sheet("_Helper")
    headers = ["Employee ID", "Employee Name", "Region", "Department",
               "Employment Status", "LWD", "DOJ",
               "Probation Months", "Days to LWD", "Days to Confirmation",
               "Confirmation Date", "Intern Rank", "Probation Rank"]
    for c, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, len(headers))

    total = india_count + us_count
    # Per-row references — India rows first, then US rows
    for i in range(india_count):
        r = 2 + i
        src_r = 2 + i  # row in IndiaDB
        ws.cell(row=r, column=1, value=f"='India Employee Database'!A{src_r}")
        ws.cell(row=r, column=2, value=f"='India Employee Database'!B{src_r}")
        ws.cell(row=r, column=3, value="India")
        ws.cell(row=r, column=4, value=f"='India Employee Database'!C{src_r}")
        ws.cell(row=r, column=5, value=f"='India Employee Database'!H{src_r}")
        ws.cell(row=r, column=6, value=f"='India Employee Database'!I{src_r}")
        ws.cell(row=r, column=7, value=f"='India Employee Database'!G{src_r}")
        ws.cell(row=r, column=8, value="=IndiaProbationMonths")
    for i in range(us_count):
        r = 2 + india_count + i
        src_r = 2 + i  # row in USDB
        ws.cell(row=r, column=1, value=f"='US Employee Database'!A{src_r}")
        ws.cell(row=r, column=2, value=f"='US Employee Database'!B{src_r}")
        ws.cell(row=r, column=3, value="US")
        ws.cell(row=r, column=4, value=f"='US Employee Database'!C{src_r}")
        ws.cell(row=r, column=5, value=f"='US Employee Database'!J{src_r}")
        ws.cell(row=r, column=6, value=f"='US Employee Database'!K{src_r}")
        ws.cell(row=r, column=7, value=f"='US Employee Database'!I{src_r}")
        ws.cell(row=r, column=8, value="=USProbationMonths")

    # Derived columns 9-11, then rank columns 12-13.
    # Buffer rows up to row 201 so HR adding rows is supported.
    for r in range(2, 202):
        ws.cell(row=r, column=9,
                value=f'=IF(ISNUMBER(F{r}),F{r}-TODAY(),"")')
        ws.cell(row=r, column=10,
                value=f'=IF(AND(ISNUMBER(G{r}),ISNUMBER(H{r})),EDATE(G{r},H{r})-TODAY(),"")')
        ws.cell(row=r, column=11,
                value=f'=IF(AND(ISNUMBER(G{r}),ISNUMBER(H{r})),EDATE(G{r},H{r}),"")')
        # Intern alert rank: increments only for rows that match the criteria
        ws.cell(row=r, column=12,
                value=(f'=IF(AND(E{r}="Intern",ISNUMBER(I{r}),I{r}>=0,'
                       f'I{r}<=InternAlertDays),MAX($L$1:L{r-1})+1,"")'))
        # Probation alert rank
        ws.cell(row=r, column=13,
                value=(f'=IF(AND(E{r}="Under Probation",ISNUMBER(J{r}),J{r}>=0,'
                       f'J{r}<=ProbationAlertDays),MAX($M$1:M{r-1})+1,"")'))

    # Number formats
    for r in range(2, 202):
        ws.cell(row=r, column=6).number_format = "dd-mmm-yyyy"
        ws.cell(row=r, column=7).number_format = "dd-mmm-yyyy"
        ws.cell(row=r, column=11).number_format = "dd-mmm-yyyy"

    # Seed L1 and M1 with 0 so the MAX-based ranking has a starting value
    ws["L1"].value = "Intern Rank"
    ws["M1"].value = "Probation Rank"
    # Need a 0-valued cell above the rank chain (use a blank-safe approach)
    # MAX of a header text + blank is 0 in Excel, so this works without seeding.

    for c in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 16
    ws.sheet_state = "hidden"


# ---------------------------------------------------------------------------
# Phases 5 & 6 — Conditional Formatting and Data Validation
# ---------------------------------------------------------------------------

def apply_cf_and_validation(wb):
    """Conditional formatting + data validation on source tabs."""

    def fill_rule(color, op=None, formula1=None, formula=None):
        return FormulaRule(formula=formula, fill=PatternFill(start_color=color, end_color=color, fill_type="solid"))

    # India DB
    ws = wb["India Employee Database"]
    last_row = ws.max_row
    # Employment Status is column H (8)
    rng = f"H2:H{last_row}"
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=[f'$H2="Confirmed"'],
                    fill=PatternFill(start_color=GREEN_FILL, end_color=GREEN_FILL, fill_type="solid")))
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=[f'$H2="Under Probation"'],
                    fill=PatternFill(start_color=AMBER_FILL, end_color=AMBER_FILL, fill_type="solid")))
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=[f'$H2="Intern"'],
                    fill=PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")))
    # LWD col I (9)
    rng2 = f"I2:I{last_row}"
    ws.conditional_formatting.add(rng2,
        FormulaRule(formula=[f'AND(ISNUMBER($I2),$I2-TODAY()<=14)'],
                    fill=PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid")))
    ws.conditional_formatting.add(rng2,
        FormulaRule(formula=[f'AND(ISNUMBER($I2),$I2-TODAY()<=30,$I2-TODAY()>14)'],
                    fill=PatternFill(start_color=AMBER_FILL, end_color=AMBER_FILL, fill_type="solid")))
    ws.conditional_formatting.add(rng2,
        FormulaRule(formula=[f'AND(ISNUMBER($I2),$I2-TODAY()>30)'],
                    fill=PatternFill(start_color=GREEN_FILL, end_color=GREEN_FILL, fill_type="solid")))

    dv_status = DataValidation(type="list", formula1='"Confirmed,Under Probation,Intern"',
                                allow_blank=True)
    dv_status.error = "Pick from the list."
    dv_status.errorTitle = "Invalid Status"
    ws.add_data_validation(dv_status)
    dv_status.add(f"H2:H{last_row + 50}")

    # US DB
    ws = wb["US Employee Database"]
    last_row = ws.max_row
    rng = f"J2:J{last_row}"  # Employment Status col J (10)
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=[f'$J2="Confirmed"'],
                    fill=PatternFill(start_color=GREEN_FILL, end_color=GREEN_FILL, fill_type="solid")))
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=[f'$J2="Under Probation"'],
                    fill=PatternFill(start_color=AMBER_FILL, end_color=AMBER_FILL, fill_type="solid")))
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=[f'$J2="Intern"'],
                    fill=PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")))
    rng2 = f"K2:K{last_row}"  # LWD col K (11)
    ws.conditional_formatting.add(rng2,
        FormulaRule(formula=[f'AND(ISNUMBER($K2),$K2-TODAY()<=14)'],
                    fill=PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid")))
    ws.conditional_formatting.add(rng2,
        FormulaRule(formula=[f'AND(ISNUMBER($K2),$K2-TODAY()<=30,$K2-TODAY()>14)'],
                    fill=PatternFill(start_color=AMBER_FILL, end_color=AMBER_FILL, fill_type="solid")))
    ws.conditional_formatting.add(rng2,
        FormulaRule(formula=[f'AND(ISNUMBER($K2),$K2-TODAY()>30)'],
                    fill=PatternFill(start_color=GREEN_FILL, end_color=GREEN_FILL, fill_type="solid")))
    dv_status2 = DataValidation(type="list", formula1='"Confirmed,Under Probation,Intern"', allow_blank=True)
    ws.add_data_validation(dv_status2)
    dv_status2.add(f"J2:J{last_row + 50}")

    # Productivity — 3-color scale on Overall Avg (col Q index 17)
    ws = wb["Productivity"]
    last_row = ws.max_row
    rng = f"Q2:Q{last_row}"
    ws.conditional_formatting.add(rng,
        ColorScaleRule(start_type="min", start_color="F8696B",
                       mid_type="percentile", mid_value=50, mid_color="FFEB84",
                       end_type="max", end_color="63BE7B"))

    # Risk Report — Risk Level col F (6) / Status col I (9)
    ws = wb["Risk Report"]
    last_row = ws.max_row
    rng = f"F2:F{last_row}"
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=[f'$F2="High"'],
                    fill=PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid"),
                    font=Font(name=ARIAL, size=10, bold=True, color="9C0006")))
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=[f'$F2="Medium"'],
                    fill=PatternFill(start_color=AMBER_FILL, end_color=AMBER_FILL, fill_type="solid")))
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=[f'$F2="Low"'],
                    fill=PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")))
    dv_risk = DataValidation(type="list", formula1='"High,Medium,Low"', allow_blank=True)
    ws.add_data_validation(dv_risk)
    dv_risk.add(f"F2:F{last_row + 50}")
    dv_status_risk = DataValidation(type="list", formula1='"Open,In Progress,Resolved"', allow_blank=True)
    ws.add_data_validation(dv_status_risk)
    dv_status_risk.add(f"I2:I{last_row + 50}")

    # Offboarded Resources — banding rows whose quarter rank is odd.
    # (CF rules can't use inline array constants with quoted strings reliably,
    # so we band by quarter via COUNTA grouping.)
    ws = wb["Offboarded Resources"]
    last_row = ws.max_row
    rng = f"A2:K{last_row}"
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=['ISODD(SUMPRODUCT(($I$2:$I2<>$I$1:$I1)*1))'],
                    fill=PatternFill(start_color=LIGHT_GREY, end_color=LIGHT_GREY, fill_type="solid")))
    dv_q = DataValidation(type="list",
        formula1='"Q1-2025,Q2-2025,Q3-2025,Q4-2025,Q1-2026,Q2-2026,Q3-2026,Q4-2026"', allow_blank=True)
    ws.add_data_validation(dv_q)
    dv_q.add(f"I2:I{last_row + 50}")

    # Region validation on the tabs that have a Region column (D)
    for sheet_name in ("RM Data", "Finance", "Productivity", "Risk Report", "Offboarded Resources"):
        ws = wb[sheet_name]
        dv_region = DataValidation(type="list", formula1='"India,US"', allow_blank=True)
        ws.add_data_validation(dv_region)
        dv_region.add(f"D2:D{ws.max_row + 50}")


# ---------------------------------------------------------------------------
# Main orchestrator
# ---------------------------------------------------------------------------

def main():
    print("=" * 78)
    print(f"Building {DST.name}")
    print("=" * 78)

    src_wb = load_workbook(SRC)

    # Pre-extract India and US rows (we need them for the Hierarchy build)
    def rows_from(ws, header_row=1):
        headers = [ws.cell(row=header_row, column=c).value
                   for c in range(1, ws.max_column + 1)]
        out = []
        for r in range(header_row + 1, ws.max_row + 1):
            d = {h: ws.cell(row=r, column=c).value
                 for c, h in enumerate(headers, start=1)}
            out.append(d)
        return out

    india_rows = rows_from(src_wb["India Employee Database"])
    us_rows = rows_from(src_wb["US Employee Database"])
    print(f"India: {len(india_rows)} rows; US: {len(us_rows)} rows")

    # Create destination workbook (drop default sheet)
    dst_wb = Workbook()
    default = dst_wb.active
    dst_wb.remove(default)

    # Phase 1: copy source sheets + convert each to a Table
    copy_source_sheets(src_wb, dst_wb)
    for sheet_name, table_name in SHEET_TABLE_MAP.items():
        attach_table(dst_wb[sheet_name], table_name)
    print("Phase 1: source sheets copied and tables attached.")

    # Phase 2: Config sheet (with defined names)
    build_config(dst_wb)
    print("Phase 2: Config sheet built.")

    # Phase 3: Hierarchy
    employees = build_hierarchy(dst_wb, india_rows, us_rows)
    print(f"Phase 3: Hierarchy built ({len(employees)} employees).")

    # Helper sheet (used by Dashboard alerts)
    build_helper(dst_wb, len(india_rows), len(us_rows))
    print("Helper sheet built.")

    # Compute department list for Phase 4
    dept_set = {r.get("Department") for r in india_rows if r.get("Department")}
    dept_set.update(r.get("Department") for r in us_rows if r.get("Department"))
    dept_list = sorted(d for d in dept_set if d)

    # Phase 4: Dashboard
    ws = build_dashboard(dst_wb, len(employees), dept_list)
    print("Phase 4: Dashboard built.")

    # Phases 5 & 6
    apply_cf_and_validation(dst_wb)
    print("Phases 5 & 6: Conditional formatting + data validation applied.")

    # Phase 7: tab colour + ordering already set inside build_dashboard
    dst_wb.active = dst_wb.sheetnames.index("Dashboard")

    # Save
    dst_wb.save(DST)
    print(f"Saved {DST}")


if __name__ == "__main__":
    main()
