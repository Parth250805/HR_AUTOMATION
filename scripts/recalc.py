"""Force a full recalculation of a workbook using Excel COM, then scan for
formula errors. Emits a JSON status report.

Usage: python scripts/recalc.py <path_to_xlsx>
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#N/A", "#NAME?", "#NUM!", "#NULL!")


def recalc(path: str) -> dict:
    path = str(Path(path).resolve())
    if not os.path.exists(path):
        return {"status": "error", "message": f"File not found: {path}"}

    import win32com.client as win32  # type: ignore
    import pythoncom  # type: ignore

    pythoncom.CoInitialize()
    excel = win32.gencache.EnsureDispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False

    report = {"status": "success", "file": path, "total_errors": 0,
              "errors_by_sheet": {}, "examples": []}
    try:
        wb = excel.Workbooks.Open(path)
        excel.CalculateFullRebuild()
        # second pass to settle any volatile chain
        excel.CalculateFull()

        for ws in wb.Worksheets:
            used = ws.UsedRange
            if used is None or used.Cells.Count == 0:
                continue
            sheet_errors = 0
            # Pull all values as a 2D tuple; for single cell, value is scalar
            data = used.Value
            if data is None:
                continue
            if not isinstance(data, tuple):
                # single cell
                cells = [(used.Row, used.Column, data)]
            else:
                cells = []
                base_row = used.Row
                base_col = used.Column
                if isinstance(data[0], tuple):
                    for ri, row in enumerate(data):
                        for ci, val in enumerate(row):
                            cells.append((base_row + ri, base_col + ci, val))
                else:
                    for ci, val in enumerate(data):
                        cells.append((base_row, base_col + ci, val))

            for r, c, v in cells:
                if isinstance(v, str) and any(t in v for t in ERR_TOKENS):
                    sheet_errors += 1
                    if len(report["examples"]) < 25:
                        report["examples"].append({
                            "sheet": ws.Name, "row": r, "col": c, "value": v
                        })
                elif isinstance(v, int) and v < 0 and v in (-2146826281, -2146826246, -2146826245, -2146826259, -2146826288, -2146826252, -2146826273):
                    # CVErr codes from COM; map to error names
                    sheet_errors += 1
                    if len(report["examples"]) < 25:
                        report["examples"].append({
                            "sheet": ws.Name, "row": r, "col": c, "value": str(v)
                        })
            if sheet_errors:
                report["errors_by_sheet"][ws.Name] = sheet_errors
                report["total_errors"] += sheet_errors

        wb.Save()
        wb.Close(SaveChanges=False)
    except Exception as e:
        report["status"] = "error"
        report["message"] = f"{type(e).__name__}: {e}"
    finally:
        try:
            excel.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()

    return report


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(json.dumps({"status": "error", "message": "usage: recalc.py <xlsx>"}))
        sys.exit(2)
    out = recalc(sys.argv[1])
    print(json.dumps(out, indent=2, default=str))
    sys.exit(0 if out.get("status") == "success" and out.get("total_errors", 0) == 0 else 1)
