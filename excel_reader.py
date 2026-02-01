"""
Layer 1: Excel Reader
Reads .xlsb/.xlsx files into a neutral grid representation for AI analysis.
No interpretation - just raw data + positions.
"""

import hashlib
import json
from pathlib import Path
from datetime import datetime, timedelta

from utils import clean_value, is_numeric


def _is_ole2(filepath: str) -> bool:
    """Check if file starts with OLE2 magic bytes (D0CF11E0)."""
    with open(filepath, "rb") as f:
        magic = f.read(4)
    return magic == b'\xd0\xcf\x11\xe0'


def _read_xlsb(filepath: str) -> list[dict]:
    """Read .xlsb file and return list of sheet dicts."""
    if _is_ole2(filepath):
        return _read_via_com(filepath)

    from pyxlsb import open_workbook

    sheets = []
    with open_workbook(filepath) as wb:
        for sheet_name in wb.sheets:
            with wb.get_sheet(sheet_name) as sheet:
                rows_data = []
                row_count = 0
                col_count = 0
                for row in sheet.rows():
                    cleaned = [clean_value(c.v) for c in row]
                    rows_data.append(cleaned)
                    row_count += 1
                    col_count = max(col_count, len(cleaned))

                sheets.append({
                    "name": sheet_name,
                    "row_count": row_count,
                    "col_count": col_count,
                    "rows": rows_data,
                })
    return sheets


def _read_via_com(filepath: str) -> list[dict]:
    """Read Excel file via COM automation (handles OLE2/xls/xlsb/xlsm)."""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    abs_path = str(Path(filepath).resolve())
    # Try opening with common passwords for protected workbooks
    passwords = ["", "1", "ProjectJoey25", "password", "1234"]
    wb = None
    for pwd in passwords:
        try:
            wb = excel.Workbooks.Open(abs_path, ReadOnly=True, Password=pwd)
            break
        except Exception:
            continue
    if wb is None:
        # Last attempt without password kwarg
        wb = excel.Workbooks.Open(abs_path, ReadOnly=True)

    sheets = []
    for ws in wb.Worksheets:
        used = ws.UsedRange
        if used is None or used.Rows.Count == 0:
            sheets.append({
                "name": ws.Name,
                "row_count": 0,
                "col_count": 0,
                "rows": [],
            })
            continue

        data = used.Value
        if data is None:
            sheets.append({
                "name": ws.Name,
                "row_count": 0,
                "col_count": 0,
                "rows": [],
            })
            continue

        # data is a tuple of tuples (rows x cols)
        if not isinstance(data, tuple):
            data = ((data,),)

        rows_data = []
        col_count = 0
        for row_tuple in data:
            if not isinstance(row_tuple, tuple):
                row_tuple = (row_tuple,)
            cleaned = [clean_value(v) for v in row_tuple]
            rows_data.append(cleaned)
            col_count = max(col_count, len(cleaned))

        sheets.append({
            "name": ws.Name,
            "row_count": len(rows_data),
            "col_count": col_count,
            "rows": rows_data,
        })

    wb.Close(False)
    excel.Quit()
    pythoncom.CoUninitialize()
    return sheets


def _read_xlsx(filepath: str) -> list[dict]:
    """Read .xlsx file and return list of sheet dicts."""
    import openpyxl

    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    sheets = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows_data = []
        row_count = 0
        col_count = 0
        for row in ws.iter_rows():
            cleaned = [clean_value(cell.value) for cell in row]
            rows_data.append(cleaned)
            row_count += 1
            col_count = max(col_count, len(cleaned))

        sheets.append({
            "name": sheet_name,
            "row_count": row_count,
            "col_count": col_count,
            "rows": rows_data,
        })
    wb.close()
    return sheets


def read_excel_raw(filepath: str) -> dict:
    """Read an Excel file and return all sheets with full row data.

    Returns:
        {
            "filename": "model.xlsb",
            "sheets": [
                {
                    "name": "Inputs",
                    "row_count": 200,
                    "col_count": 430,
                    "rows": [[cell_values...], ...]
                }
            ]
        }
    """
    filepath = str(filepath)
    ext = Path(filepath).suffix.lower()

    if ext == '.xlsb':
        sheets = _read_xlsb(filepath)
    elif ext in ('.xlsx', '.xls', '.xlsm'):
        if _is_ole2(filepath):
            sheets = _read_via_com(filepath)
        else:
            sheets = _read_xlsx(filepath)
    else:
        raise ValueError(f"Unsupported file format: {ext}")

    return {
        "filename": Path(filepath).name,
        "sheets": sheets,
    }


def read_excel_to_grid(filepath: str, max_sample_rows: int = 80, max_ts_preview: int = 10) -> dict:
    """Read an Excel file into a grid sample suitable for sending to Claude.

    Sends representative rows per sheet - not the entire file.
    Truncates wide timeseries columns to first few values.

    Args:
        filepath: Path to Excel file
        max_sample_rows: Max rows to include per sheet in sample
        max_ts_preview: Max timeseries columns to preview

    Returns:
        Grid dict with sampled rows per sheet.
    """
    raw = read_excel_raw(filepath)

    sampled_sheets = []
    for sheet in raw["sheets"]:
        sample_rows = []
        rows = sheet["rows"]

        # Determine which rows to include:
        # 1. First max_sample_rows rows (structure/headers)
        # 2. Any additional rows that have data in early columns (labels)
        included = set()

        # Always include first N rows
        for i in range(min(max_sample_rows, len(rows))):
            included.add(i)

        # Also sample rows deeper in the sheet that have labels
        for i in range(max_sample_rows, len(rows)):
            row = rows[i]
            # Include if row has content in label columns (cols 0-5)
            has_label = False
            for c in range(min(6, len(row))):
                if row[c] is not None and row[c] != '' and row[c] != 0:
                    has_label = True
                    break
            if has_label:
                included.add(i)

        for i in sorted(included):
            row = rows[i]
            # Build compact cell representation - only non-empty cells
            cells = []
            for col_idx, val in enumerate(row):
                if val is not None and val != '' and val != 0:
                    # Truncate timeseries: only show first N values after col 9
                    if col_idx > 9 + max_ts_preview:
                        # Add a marker showing there's more data
                        if col_idx == 9 + max_ts_preview + 1:
                            cells.append({"col": col_idx, "val": f"...({sheet['col_count'] - 9} more cols)"})
                        continue
                    cells.append({"col": col_idx, "val": val})

            if cells:  # Only include rows with data
                sample_rows.append({"row": i, "cells": cells})

        sampled_sheets.append({
            "name": sheet["name"],
            "row_count": sheet["row_count"],
            "col_count": sheet["col_count"],
            "sample_rows": sample_rows,
        })

    return {
        "filename": raw["filename"],
        "sheets": sampled_sheets,
    }


def compute_fingerprint(grid: dict) -> str:
    """Compute a structural fingerprint of the Excel file.

    Captures structure (sheet names, dimensions, labels) but not data values.
    Same structure = same fingerprint, regardless of data changes.
    """
    fp_parts = []
    for sheet in grid["sheets"]:
        fp_parts.append(f"sheet:{sheet['name']}:{sheet['row_count']}:{sheet['col_count']}")

        # Include labels from first 50 rows
        for sr in sheet.get("sample_rows", []):
            if sr["row"] >= 50:
                break
            for cell in sr["cells"]:
                # Only include string values in early columns (labels, not data)
                if cell["col"] <= 5 and isinstance(cell["val"], str):
                    fp_parts.append(f"r{sr['row']}c{cell['col']}:{cell['val']}")

    fp_string = "|".join(fp_parts)
    return hashlib.sha256(fp_string.encode()).hexdigest()[:16]
