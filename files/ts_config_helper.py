"""
Config helper for "Table" files
===============================

Some downloads stack many series in one table, e.g. the ICE BofA DailyDownload:

    A: Index (H0A0, E0AC, ...)  B: Date (20261210)  C: Description  D...: Accrued, Yld to Mat, OAS, ...

That is (number of indices) x (number of metrics) series, so writing the config rows by hand is slow.
This script reads the file and writes one ready-made Config row per index x metric to an Excel file.
Copy the rows you want into the Config tab of config.xlsx, then adjust Object / Item names.

Example (ICE BofA DailyDownload):
    python ts_config_helper.py C:/Data/import/DailyDownload.xlsx --source BOFA_DAILY --sheet DailyDownload ^
        --header-row 3 --start-row 4 --key A --dates B --desc C --category Credit

Each row gets:
  Orientation = Table, Filter column = A, Filter value = H0A0
  Check = A3 = "Index"; <metric column>3 = "<metric header>"   -> an ERROR if a column moves
  On overlap = Overwrite (daily file with the last few days, corrected values replace stored ones)
"""

import argparse
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

import ts_framework as tf


def suggest_rows(path, source_id, sheet=None, header_row=3, start_row=4, key="A", dates="B", desc=None,
                 category="", frequency="D", min_numeric=0.8):
    ftype = tf._file_type(path, None)
    grid = tf.read_source(path, ftype, sheet)
    hdr = grid.iloc[header_row - 1]
    data = grid.iloc[start_row - 1:]
    k, d = tf._col(key), tf._col(dates)
    skip = {k, d} | ({tf._col(desc)} if desc else set())

    keys = data.iloc[:, k].dropna().map(lambda x: str(x).strip())
    keys = [x for x in dict.fromkeys(keys) if x]                      # unique, in file order
    descriptions = {}
    if desc:
        for kv, dv in zip(data.iloc[:, k], data.iloc[:, tf._col(desc)]):
            if kv is not None and dv is not None:
                descriptions.setdefault(str(kv).strip(), str(dv).strip())

    metrics = []
    for j in range(grid.shape[1]):
        if j in skip or hdr.iloc[j] is None or str(hdr.iloc[j]).strip() == "":
            continue
        col = data.iloc[:, j].dropna()
        if len(col) and col.map(tf._to_number).notna().mean() >= min_numeric:
            metrics.append((get_column_letter(j + 1), str(hdr.iloc[j]).strip()))

    key_header = str(hdr.iloc[k]).strip()
    rows = []
    for kv in keys:
        for letter, name in metrics:
            rows.append({
                "SourceID": source_id, "Category": category, "Object": kv, "Item": name,
                "Sheet name": sheet if ftype == "EXCEL" else None, "Start row": start_row,
                "Value column": letter, "Dates": dates.upper(), "Frequency": frequency,
                "Orientation": "Table",
                "Check": f'{key.upper()}{header_row} = "{key_header}"; {letter}{header_row} = "{name}"',
                "On overlap": "Overwrite", "Max move": None,
                "Filter column": key.upper(), "Filter value": kv, "Active": "Y",
                "Description (info only)": descriptions.get(kv, ""),
            })
    return pd.DataFrame(rows), keys, metrics


def write(df, out):
    out = Path(out)
    df.to_excel(out, sheet_name="Config rows", index=False)
    wb = load_workbook(out)
    ws = wb.active
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name="Arial", size=10)
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="5B6B8C" if c.value == "Description (info only)" else "1F3864")
    for j, col in enumerate(ws.iter_cols(), 1):
        ws.column_dimensions[get_column_letter(j)].width = min(max(len(str(c.value or "")) for c in col) + 2, 50)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(out)
    return out


if __name__ == "__main__":
    p = argparse.ArgumentParser(description="Write Config rows for a file that stacks many series in one table")
    p.add_argument("file")
    p.add_argument("--source", required=True, help="SourceID to use (add the file under this name in the Sources tab)")
    p.add_argument("--sheet", help="sheet name (Excel only)")
    p.add_argument("--header-row", type=int, default=3)
    p.add_argument("--start-row", type=int, default=4)
    p.add_argument("--key", default="A", help="column holding the series key, e.g. A (Index)")
    p.add_argument("--dates", default="B", help="column holding the dates")
    p.add_argument("--desc", help="optional description column, copied for information")
    p.add_argument("--category", default="")
    p.add_argument("--frequency", default="D")
    p.add_argument("--out", help="output Excel (default config_rows_<file name>.xlsx)")
    a = p.parse_args()

    df, keys, metrics = suggest_rows(a.file, a.source, a.sheet, a.header_row, a.start_row, a.key, a.dates,
                                     a.desc, a.category, a.frequency)
    out = write(df, a.out or f"config_rows_{Path(a.file).stem}.xlsx")
    print(f"{len(keys)} series key(s): {', '.join(keys)}")
    print(f"{len(metrics)} metric column(s): " + ", ".join(f"{l} {n}" for l, n in metrics))
    print(f"{len(df)} config rows written to {out}")
