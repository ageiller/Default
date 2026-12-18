"""
Time-series import framework  (Parquet storage + run report)
============================================================

config.xlsx  ->  data/timeseries.parquet  (one file, all series, long format)
            ->  reports/run_report_<time>.xlsx and .pdf  (problems on top + last value of every series)
            ->  reports/run_log.csv            (history of every load)

config.xlsx
-----------
Sources tab : SourceID | File path | File type (Excel / CSV; blank = from extension) | Description
Config tab  : one row per (series, source). Columns in this order:
     1 SourceID      must exist in the Sources tab
     2 Category      e.g. Credit, Rates
     3 Object        e.g. US HY, US IG
     4 Item          e.g. OAS spread, Yield, Duration
     5 Sheet name    tab in the source file (blank for CSV)
     6 Start row     Vertical: first data row (2)          | Horizontal: first data column (B)
     7 Value column  Vertical: column letter (C)           | Horizontal: row number (3)
     8 Dates         Vertical: column letter (A)           | Horizontal: row number (1)
     9 Frequency     D, W, M, Q or Y
    10 Orientation   Vertical or Horizontal
    11 Check         optional, e.g.  A2 = "Data US"   (several: separate with ;)
    12 On overlap    optional, Keep (default) or Overwrite: what to do when a date is already
                     stored with a different value (Overwrite for daily files with corrected closes)
    13 Max move      optional, largest normal move between two points (e.g. 25 for a spread in bp).
                     Blank = automatic (6x the usual move size)
    14 Filter column optional, Table layout only: column holding the series key (e.g. A)
    15 Filter value  optional, Table layout only: the key of this series (e.g. H0A0)
    16 Header row    optional, row of the column headers (default: Start row - 1). Used when Item = *
    17 Active        optional, Y/N (blank = Y)

ONE ROW FOR A WHOLE TABLE (e.g. ICE BofA DailyDownload: many indices x many metrics)
     Object = *   -> one series per key found in the Filter column (H0A0, E0AC, ...)
                     or a list:  H0A0; E0AC
     Item   = *   -> one series per numeric column, named by its header (OAS, Yld to Mat, ...)
                     or a list:  OAS; Yld to Mat; Eff Dur
     Value column is not needed: columns are found by their header name, so moved columns still work.
     Optional "Names" tab (SourceID | Key | Object) renames keys, e.g. H0A0 -> US HY.

A series = Category + Object + Item. The same series can have several rows (e.g. a history file
loaded once, then a small daily file with the last few days). Rows are processed top to bottom.

Statuses in the report
----------------------
ERROR    nothing loaded from that row (file missing, check failed, no data, bad config ...)
WARNING  data loaded but something looks wrong (unreadable dates, stale, big jump, revisions kept)
OK       loaded, nothing to flag

Command line
------------
    python ts_framework.py
    python ts_framework.py --config C:/x/config.xlsx --store C:/x/data/timeseries.parquet --reports C:/x/reports
    python ts_framework.py --only US_HY_OAS_spread
    python ts_framework.py --report pdf             # pdf | xlsx | both (default) | none

Python
------
    from ts_framework import update_all, load_series, load_all, load_long, list_series
    update_all("config.xlsx")
    s  = load_series("US HY", "OAS spread")
    df = load_all(category="Credit", item="OAS spread")      # wide: one column per series
    lg = load_long(category="Credit", start="2020-01-01")     # long: as in Power BI

Needs: pandas, openpyxl, pyarrow  (+ reportlab for the PDF report)
"""

import argparse
import csv
import os
import re
import shutil
import sys
import tempfile
from datetime import datetime, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string

DEFAULT_STORE = "data/timeseries.parquet"
DEFAULT_REPORTS = "reports"
BACKUPS_TO_KEEP = 10

CONFIG_COLS = ["SourceID", "Category", "Object", "Item", "Sheet name", "Start row", "Value column",
               "Dates", "Frequency", "Orientation", "Check", "On overlap", "Max move",
               "Filter column", "Filter value", "Header row", "Active"]
OPTIONAL = {"Sheet name", "Check", "On overlap", "Max move", "Filter column", "Filter value", "Header row", "Active"}
FREQS = {"D", "W", "M", "Q", "Y"}
STALE_DAYS = {"D": 5, "W": 12, "M": 45, "Q": 120, "Y": 400}   # calendar days before "stale"
STORE_COLS = ["date", "category", "object", "item", "frequency", "series_id", "value", "source_id"]
RANK = {"OK": 0, "WARNING": 1, "ERROR": 2}


# =====================================================================
# Small helpers
# =====================================================================
def series_id(obj, item):
    """'US HY', 'OAS spread' -> 'US_HY_OAS_spread'"""
    return re.sub(r"[^A-Za-z0-9]+", "_", f"{obj} {item}").strip("_")


def _clean(x):
    return None if x is None or pd.isna(x) or str(x).strip() == "" else str(x).strip()


def _col(letter):
    return column_index_from_string(str(letter).strip().upper()) - 1


def _row(n):
    return int(float(n)) - 1


def _file_type(path, declared):
    t = (_clean(declared) or "").upper()
    if t in ("CSV", "EXCEL"):
        return t
    if t:
        raise ValueError(f"File type must be Excel or CSV, got '{declared}'")
    return "CSV" if str(path).lower().endswith((".csv", ".txt")) else "EXCEL"


def _to_number(x):
    """1.25 | 1,25 | 1'234.5 | 1,234.5 | 1.234,5 -> float ; text -> NaN"""
    if isinstance(x, (int, float, np.number)) and not isinstance(x, bool):
        return float(x)
    if x is None:
        return np.nan
    t = str(x).strip().replace("'", "").replace(" ", "").replace("\u00a0", "")
    if "," in t and "." in t:
        t = t.replace(",", "") if t.rfind(".") > t.rfind(",") else t.replace(".", "").replace(",", ".")
    elif "," in t:
        t = t.replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return np.nan


def _to_date(x):
    """datetime | Excel serial | 20261204 (yyyymmdd) | 2026-12-04 (ISO) | 04/12/2026, 04.12.2026 (day first)"""
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return pd.NaT
    if isinstance(x, (datetime, pd.Timestamp)):
        return pd.Timestamp(x).normalize()
    if isinstance(x, (int, float, np.number)):
        if 19000101 <= x <= 21001231 and float(x).is_integer():  # 20261210 = yyyymmdd
            return pd.to_datetime(str(int(x)), format="%Y%m%d", errors="coerce")
        return pd.Timestamp(datetime(1899, 12, 30) + timedelta(days=float(x))) if 20000 <= x <= 80000 else pd.NaT
    t = str(x).strip()
    if re.fullmatch(r"(19|20|21)\d{6}(\.0+)?", t):
        return _to_date(float(t))
    if re.fullmatch(r"\d{5}(\.0+)?", t):
        return _to_date(float(t))
    if re.match(r"\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", t):
        return pd.to_datetime(t[:10].replace("/", "-").replace(".", "-"), errors="coerce")
    return pd.to_datetime(t, errors="coerce", dayfirst=True)


# =====================================================================
# 1) CONFIG
# =====================================================================
def read_config(config_path):
    src = pd.read_excel(config_path, sheet_name="Sources", dtype=str)
    src.columns = [c.strip() for c in src.columns]
    src = src.dropna(subset=["SourceID"])
    sources = {}
    for _, r in src.iterrows():
        sid = r["SourceID"].strip()
        path = _clean(r.get("File path"))
        try:
            ftype = _file_type(path, r.get("File type"))
        except ValueError as e:
            ftype = f"INVALID: {e}"
        sources[sid] = {"path": path, "type": ftype}

    cfg = pd.read_excel(config_path, sheet_name="Config", dtype=str)
    cfg.columns = [c.strip() for c in cfg.columns]
    missing = [c for c in CONFIG_COLS if c not in cfg.columns and c not in OPTIONAL]
    if missing:
        raise ValueError(f"Config tab is missing columns: {missing}")
    for c in CONFIG_COLS:
        if c not in cfg.columns:
            cfg[c] = None

    cfg = cfg[CONFIG_COLS].astype(object).apply(lambda col: col.map(_clean))
    cfg = cfg.astype(object).where(cfg.notna(), None)  # blanks -> None (not NaN)
    cfg = cfg.dropna(subset=["Object", "Item"], how="all")
    cfg["excel_row"] = cfg.index + 2
    cfg["Active"] = cfg["Active"].fillna("Y").str.upper()
    cfg = cfg[cfg["Active"].isin(["Y", "YES", "1", "TRUE"])].copy()
    cfg["series_id"] = [series_id(o, i) for o, i in zip(cfg["Object"], cfg["Item"])]
    cfg["file_path"] = cfg["SourceID"].map(lambda s: sources.get(s, {}).get("path"))
    cfg["file_type"] = cfg["SourceID"].map(lambda s: sources.get(s, {}).get("type"))
    return cfg.reset_index(drop=True)


def validate_row(row):
    """Config problems that stop a row before any file is opened."""
    if not row["SourceID"]:
        return "SourceID is empty"
    if row["file_path"] is None:
        return f"SourceID '{row['SourceID']}' not found in Sources tab (or no File path)"
    if str(row["file_type"]).startswith("INVALID"):
        return row["file_type"].replace("INVALID: ", "")
    if not row["Category"]:
        return "Category is empty"
    if (row["Frequency"] or "").upper() not in FREQS:
        return f"Frequency must be one of D, W, M, Q, Y (got '{row['Frequency']}')"
    if not (row["Orientation"] or "").lower().startswith(("v", "h", "t")):
        return f"Orientation must be Vertical, Horizontal or Table (got '{row['Orientation']}')"
    if (row["Orientation"] or "").lower().startswith("t") and bool(row["Filter column"]) != bool(row["Filter value"]):
        return "Table layout: fill both Filter column and Filter value (or neither)"
    if (row["On overlap"] or "Keep").lower() not in ("keep", "overwrite"):
        return f"On overlap must be Keep or Overwrite (got '{row['On overlap']}')"
    if row["file_type"] == "EXCEL" and not row["Sheet name"]:
        return "Sheet name is empty (needed for Excel files)"
    if row["Max move"] and np.isnan(_to_number(row["Max move"])):
        return f"Max move must be a number (got '{row['Max move']}')"
    return None


def series_conflicts(cfg):
    """Rows of the same series must agree on Category and Frequency."""
    bad = {}
    for sid, g in cfg.groupby("series_id"):
        for col in ("Category", "Frequency"):
            vals = g[col].dropna().str.upper().unique()
            if len(vals) > 1:
                bad[sid] = f"rows {list(g['excel_row'])} of this series have different {col}: {list(vals)}"
    return bad


# =====================================================================
# 2) READ SOURCE FILES (exact grid: df.iat[r, c] == Excel cell row r+1, col c+1)
# =====================================================================
def read_excel_sheet(path, sheet):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet not in wb.sheetnames:
            raise ValueError(f"sheet '{sheet}' not found (sheets: {wb.sheetnames})")
        rows = list(wb[sheet].iter_rows(min_row=1, min_col=1, values_only=True))
    finally:
        wb.close()
    return pd.DataFrame(rows)


def _detect_delimiter(lines):
    best, score = ",", -1
    for d in [";", ",", "\t", "|"]:
        hits = sum(1 for ln in lines if ln.strip() and d in ln)
        if hits > score:
            best, score = d, hits
    return best


def read_csv_grid(path):
    for enc in ("utf-8-sig", "latin-1"):
        try:
            with open(path, encoding=enc) as f:
                lines = f.read().splitlines()
            break
        except UnicodeDecodeError:
            continue
    rows = list(csv.reader(lines, delimiter=_detect_delimiter(lines[:200])))
    width = max((len(r) for r in rows), default=0)
    return pd.DataFrame([[(c.strip() or None) for c in r] + [None] * (width - len(r)) for r in rows])


def read_source(path, file_type, sheet):
    if not Path(path).exists():
        raise FileNotFoundError(f"file not found: {path}")
    return read_csv_grid(path) if file_type == "CSV" else read_excel_sheet(path, sheet)


def _cell(grid, ref):
    col, row = coordinate_from_string(ref.strip().upper())
    r, c = row - 1, column_index_from_string(col) - 1
    return grid.iat[r, c] if r < grid.shape[0] and c < grid.shape[1] else None


def run_checks(grid, check_text):
    if not check_text:
        return
    for part in check_text.split(";"):
        if not part.strip():
            continue
        ref, _, expected = part.partition("=")
        expected = expected.strip().strip('"').strip("'").strip()
        try:
            actual = _cell(grid, ref)
        except Exception:
            raise ValueError(f"check '{part.strip()}' is not valid (write e.g. A2 = \"Data US\")")
        actual_s = "" if actual is None else str(actual).strip()
        if actual_s.lower() != expected.lower():
            raise ValueError(f"check failed: {ref.strip()} is '{actual_s}', expected '{expected}'")


def extract_series(row, grid):
    """Returns (pd.Series of values indexed by date, list of warning messages)."""
    orient = row["Orientation"].lower()
    if orient.startswith(("v", "t")):
        start = _row(row["Start row"])
        d, v = grid.iloc[start:, _col(row["Dates"])], grid.iloc[start:, _col(row["Value column"])]
        rows_idx = list(range(start, start + len(d)))
        if orient.startswith("t") and row["Filter column"]:
            # Table: several series stacked in one table -> keep the rows of this one
            key = grid.iloc[start:, _col(row["Filter column"])].map(lambda x: "" if x is None else str(x).strip().lower())
            keep = (key == str(row["Filter value"]).strip().lower()).values
            if not keep.any():
                raise ValueError(f"no row with column {row['Filter column']} = '{row['Filter value']}'")
            d, v = d[keep], v[keep]
            rows_idx = [r for r, k in zip(rows_idx, keep) if k]
        pos = [f"row {i + 1}" for i in rows_idx]
    else:
        start = _col(row["Start row"])
        d, v = grid.iloc[_row(row["Dates"]), start:], grid.iloc[_row(row["Value column"]), start:]
        pos = [f"column {get_column_letter(i + 1)}" for i in range(start, start + len(d))]

    raw_d, raw_v = d.reset_index(drop=True), v.reset_index(drop=True)
    dates, values = raw_d.map(_to_date), raw_v.map(_to_number)
    warnings = []

    bad_dates = [(pos[i], raw_d[i]) for i in range(len(raw_d))
                 if raw_d[i] is not None and pd.isna(dates[i]) and not pd.isna(values[i])]
    if bad_dates:
        ex = ", ".join(f"{p}: '{x}'" for p, x in bad_dates[:3])
        warnings.append(f"{len(bad_dates)} value(s) skipped because the date can't be read ({ex})")

    future = [x for x in dates.dropna() if x > pd.Timestamp.today().normalize() + pd.Timedelta(days=1)]
    if future:
        warnings.append(f"{len(future)} date(s) in the future, e.g. {future[0].date()} - check the date format")

    df = pd.DataFrame({"date": pd.to_datetime(dates, errors="coerce"), "value": values}).dropna()
    dupes = df["date"].duplicated(keep="last").sum()
    if dupes:
        warnings.append(f"{dupes} duplicate date(s) in source, last one kept")
    df = df.drop_duplicates("date", keep="last").sort_values("date")
    return pd.Series(df["value"].values, index=pd.DatetimeIndex(df["date"]), name=row["series_id"]), warnings


# =====================================================================
# 3) PARQUET STORE
# =====================================================================
def read_store(store_path):
    if Path(store_path).exists():
        df = pd.read_parquet(store_path)
        for c in ("category", "object", "item", "frequency", "series_id", "source_id"):
            df[c] = df[c].astype(str)
        return df
    return pd.DataFrame(columns=STORE_COLS)


def write_store(series_data, series_meta, store_path):
    """series_data: {sid: DataFrame(index=date, columns=[value, source_id])}"""
    parts = []
    for sid, d in series_data.items():
        if d.empty:
            continue
        m = series_meta[sid]
        parts.append(pd.DataFrame({
            "date": d.index, "category": m["category"], "object": m["object"], "item": m["item"],
            "frequency": m["frequency"], "series_id": sid,
            "value": d["value"].astype(float).values, "source_id": d["source_id"].values}))
    out = pd.concat(parts, ignore_index=True) if parts else pd.DataFrame(columns=STORE_COLS)
    out = out.sort_values(["category", "object", "item", "date"]).reset_index(drop=True)
    for c in ("category", "object", "item", "frequency", "series_id", "source_id"):
        out[c] = out[c].astype("category")  # small file, fast Power BI

    store_path = Path(store_path)
    store_path.parent.mkdir(parents=True, exist_ok=True)
    if store_path.exists():  # dated backup, keep the last N
        bdir = store_path.parent / "backup"
        bdir.mkdir(exist_ok=True)
        shutil.copy2(store_path, bdir / f"{store_path.stem}_{datetime.now():%Y%m%d_%H%M%S}{store_path.suffix}")
        for old in sorted(bdir.glob(f"{store_path.stem}_*{store_path.suffix}"))[:-BACKUPS_TO_KEEP]:
            old.unlink()
    fd, tmp = tempfile.mkstemp(dir=store_path.parent, suffix=".tmp")
    os.close(fd)
    out.to_parquet(tmp, index=False)
    for attempt in range(6):  # never leaves a half-written file; retries if Power BI/Excel holds it
        try:
            os.replace(tmp, store_path)
            break
        except PermissionError:
            if attempt == 5:
                os.remove(tmp)
                raise PermissionError(f"{store_path} is locked by another program (Power BI refresh?)")
            import time
            time.sleep(2)


# =====================================================================
# 4) SERIES-LEVEL CHECKS (after all rows are merged)
# =====================================================================
def check_stale(sid, data, freq):
    if data.empty:
        return None
    last = data.index.max()
    days = (pd.Timestamp.today().normalize() - last).days
    limit = STALE_DAYS.get(freq, 5)
    if days > limit:
        return f"stale: last date {last.date()} is {days} days old (limit {limit} for frequency {freq})"
    return None


def check_jumps(sid, data, new_dates, max_move):
    """Flag new points whose move vs the previous point is unusually large."""
    if not new_dates or len(data) < 2:
        return []
    s = data["value"].sort_index()
    diffs = s.diff()
    msgs = []
    for d in sorted(new_dates):
        if d not in diffs.index or pd.isna(diffs.loc[d]):
            continue
        move = diffs.loc[d]
        if max_move is not None:
            limit = max_move
        else:
            hist = diffs[diffs.index < d].dropna().tail(260)
            if len(hist) < 30 or hist.std() == 0:
                continue
            limit = 6 * hist.std()
        if abs(move) > limit:
            prev = s[s.index < d].iloc[-1]
            msgs.append(f"big move on {d.date()}: {prev:g} -> {s.loc[d]:g} "
                        f"(change {move:+g}, limit {limit:.3g})")
    return msgs


# =====================================================================
# 4b) ONE CONFIG ROW FOR A WHOLE TABLE  (Object = * and/or Item = *)
# =====================================================================
def read_names(config_path):
    """Optional 'Names' tab: SourceID | Key | Object  ->  {(SourceID, key lower): Object}"""
    try:
        nm = pd.read_excel(config_path, sheet_name="Names", dtype=str)
    except ValueError:  # no Names tab
        return {}
    nm.columns = [c.strip() for c in nm.columns]
    out = {}
    for _, r in nm.dropna(subset=["Key", "Object"]).iterrows():
        src = _clean(r.get("SourceID")) or "*"
        out[(src, r["Key"].strip().lower())] = r["Object"].strip()
    return out


def _multi(v):
    return v is not None and ("*" in str(v) or ";" in str(v))


def _list(v):
    return [x.strip() for x in re.split(r"[;,]", str(v)) if x.strip()]


def _grid(row, grids):
    sheet = None if row["file_type"] == "CSV" else row["Sheet name"]
    key = (row["file_path"], sheet)
    if key not in grids:
        try:
            if row["file_path"] is None:
                raise ValueError(f"SourceID '{row['SourceID']}' not found in Sources tab (or no File path)")
            grids[key] = read_source(row["file_path"], row["file_type"], sheet)
        except Exception as e:
            grids[key] = e
    if isinstance(grids[key], Exception):
        raise grids[key]
    return grids[key]


def expand_rows(cfg, grids, names):
    """Turn each row with Object = * / Item = * (or lists) into one row per series."""
    out = []
    for _, row in cfg.iterrows():
        obj_m, item_m = _multi(row["Object"]), _multi(row["Item"])
        if not (obj_m or item_m):
            out.append(row)
            continue

        def error_row(msg, obj=None, item=None):
            r = row.copy()
            r["Object"], r["Item"] = obj or row["Object"], item or row["Item"]
            r["series_id"] = series_id(r["Object"], r["Item"]) if obj and item else f"{row['SourceID']}_row{row['excel_row']}"
            r["expand_error"] = msg
            out.append(r)

        try:
            if not (row["Orientation"] or "").lower().startswith(("v", "t")):
                raise ValueError("Object/Item = * works with Vertical or Table layout only")
            grid = _grid(row, grids)
            run_checks(grid, row["Check"])
            start = _row(row["Start row"])
            h = _row(row["Header row"]) if row["Header row"] else start - 1
            hdr = grid.iloc[h] if h < len(grid) else pd.Series(dtype=object)
            data = grid.iloc[start:]
            fcol = _col(row["Filter column"]) if row["Filter column"] else None
            skip = {_col(row["Dates"])} | ({fcol} if fcol is not None else set())

            # --- which keys (objects)
            if obj_m:
                if fcol is None:
                    raise ValueError("Object = * needs a Filter column (the column holding the keys, e.g. A)")
                found = list(dict.fromkeys(str(x).strip() for x in data.iloc[:, fcol] if x is not None and str(x).strip()))
                if str(row["Object"]).strip() == "*":
                    keys = found
                else:
                    keys = []
                    low = {k.lower(): k for k in found}
                    for k in _list(row["Object"]):
                        if k.lower() in low:
                            keys.append(low[k.lower()])
                        else:
                            error_row(f"no row with column {row['Filter column']} = '{k}'", obj=k, item="(all)")
                objects = [(k, names.get((row["SourceID"], k.lower())) or names.get(("*", k.lower())) or k) for k in keys]
            else:
                objects = [(row["Filter value"], row["Object"])]

            # --- which columns (items), found by header name
            numeric = []
            for j in range(grid.shape[1]):
                if j in skip or j >= len(hdr) or hdr.iloc[j] is None or str(hdr.iloc[j]).strip() == "":
                    continue
                col = data.iloc[:, j].dropna()
                if len(col) and col.map(_to_number).notna().mean() >= 0.8:
                    numeric.append((get_column_letter(j + 1), str(hdr.iloc[j]).strip()))
            if item_m:
                if str(row["Item"]).strip() == "*":
                    items = numeric
                else:
                    by_name = {str(hdr.iloc[j]).strip().lower(): (get_column_letter(j + 1), str(hdr.iloc[j]).strip())
                               for j in range(min(grid.shape[1], len(hdr))) if hdr.iloc[j] is not None}
                    items = []
                    for it in _list(row["Item"]):
                        if it.lower() in by_name:
                            items.append(by_name[it.lower()])
                        else:
                            for _, oname in objects:
                                error_row(f"no column with header '{it}' in row {h + 1}", obj=oname, item=it)
            else:
                items = [(row["Value column"], row["Item"])]
            if not objects or not items:
                raise ValueError("nothing found to import (no keys or no numeric columns)")
        except Exception as e:
            error_row(str(e))
            continue

        for key, oname in objects:
            for letter, iname in items:
                r = row.copy()
                r["Object"], r["Item"], r["Value column"] = oname, iname, letter
                if key is not None:
                    r["Filter value"] = key
                r["series_id"] = series_id(oname, iname)
                r["expand_error"] = None
                out.append(r)
    if not out:
        return cfg.iloc[0:0]
    res = pd.DataFrame(out).reset_index(drop=True).astype(object)
    return res.where(res.notna(), None)  # keep blanks as None (not NaN)


# =====================================================================
# 5) MAIN UPDATE
# =====================================================================
def update_all(config_path="config.xlsx", store_path=DEFAULT_STORE, reports_dir=DEFAULT_REPORTS,
               only=None, report="both", source_ids=None, path_overrides=None, quiet=False):
    """report: 'both' (default), 'pdf', 'xlsx' or None
    source_ids:     only process config rows of these SourceIDs (used by the watcher)
    path_overrides: {SourceID: path} read the file from this path instead of the Sources tab"""
    run_time = datetime.now()
    cfg = read_config(config_path)
    if source_ids is not None:
        cfg = cfg[cfg["SourceID"].isin(source_ids)].reset_index(drop=True)
    for sid_, path_ in (path_overrides or {}).items():
        cfg.loc[cfg["SourceID"] == sid_, "file_path"] = str(path_)
    grids = {}
    cfg = expand_rows(cfg, grids, read_names(config_path))  # Object = * / Item = * -> one row per series
    if only:
        cfg = cfg[cfg["series_id"].isin(only)].reset_index(drop=True)
    if "expand_error" not in cfg.columns:
        cfg["expand_error"] = None
    conflicts = series_conflicts(cfg)

    store = read_store(store_path)
    series_data, series_meta = {}, {}
    for sid, g in store.groupby("series_id", observed=True):
        series_data[sid] = g.set_index("date")[["value", "source_id"]].sort_index()
        first = g.iloc[0]
        series_meta[sid] = {k: first[k] for k in ("category", "object", "item", "frequency")}

    results = []
    new_dates = {}  # sid -> set of dates added / overwritten this run

    for _, row in cfg.iterrows():
        sid = row["series_id"]
        res = {"series_id": sid, "category": row["Category"], "object": row["Object"], "item": row["Item"],
               "source_id": row["SourceID"], "config_row": row["excel_row"],
               "status": "OK", "messages": [], "added": 0, "revised": 0, "overwritten": 0}
        try:
            err = _clean(row.get("expand_error")) or validate_row(row) or conflicts.get(sid)
            if err:
                raise ValueError(err)
            grid = _grid(row, grids)
            run_checks(grid, row["Check"])
            new, warns = extract_series(row, grid)
            res["messages"] += warns
            if new.empty:
                raise ValueError("no valid (date, value) found - check Start row / Value column / Dates")

            # ---- merge
            cur = series_data.get(sid, pd.DataFrame(columns=["value", "source_id"],
                                                    index=pd.DatetimeIndex([], name="date")))
            overwrite = (row["On overlap"] or "Keep").lower() == "overwrite"
            common = new.index.intersection(cur.index)
            diff = common[~np.isclose(cur.loc[common, "value"].astype(float).values, new.loc[common].values,
                                      rtol=0, atol=1e-9)]
            added = new.index.difference(cur.index)

            upd = pd.DataFrame({"value": new.loc[added], "source_id": row["SourceID"]})
            old_ex = float(cur.loc[diff[0], "value"]) if len(diff) else None
            if overwrite and len(diff):
                cur = cur.copy()
                cur.loc[diff, "value"] = new.loc[diff].values
                cur.loc[diff, "source_id"] = row["SourceID"]
            series_data[sid] = pd.concat([cur, upd]).sort_index() if len(upd) else cur
            series_meta[sid] = {"category": row["Category"], "object": row["Object"],
                                "item": row["Item"], "frequency": row["Frequency"].upper()}

            res["added"], res["revised"] = len(added), len(diff)
            res["overwritten"] = len(diff) if overwrite else 0
            new_dates.setdefault(sid, set()).update(added)
            if overwrite:
                new_dates[sid].update(diff)
            if len(diff):
                ex = diff[0]
                txt = f"{len(diff)} stored value(s) differ in source, e.g. {ex.date()}: stored {old_ex:g} vs source {new.loc[ex]:g}"
                if overwrite:
                    res["messages"].append(f"{len(diff)} revised value(s) overwritten, e.g. {ex.date()}: "
                                           f"{old_ex:g} -> {new.loc[ex]:g} (On overlap = Overwrite)")
                else:
                    res["messages"].append(txt + " -> kept stored (set On overlap = Overwrite to replace)")
            if res["messages"]:
                res["status"] = "WARNING"
        except Exception as e:
            res["status"] = "ERROR"
            res["messages"].append(str(e))
        results.append(res)

    # ---- series-level checks
    series_checks = {}
    for sid in cfg["series_id"].unique():
        if sid not in series_data:
            continue
        rows = cfg[cfg["series_id"] == sid]
        mm = rows["Max move"].dropna()
        max_move = _to_number(mm.iloc[-1]) if len(mm) else None
        msgs = []
        stale = check_stale(sid, series_data[sid], series_meta[sid]["frequency"])
        if stale:
            msgs.append(stale)
        msgs += check_jumps(sid, series_data[sid], new_dates.get(sid, set()), max_move)
        series_checks[sid] = msgs

    if any(r["added"] or r["overwritten"] for r in results):
        write_store(series_data, series_meta, store_path)

    summary = build_summary(series_data, series_meta, results, series_checks, cfg)
    issues = build_issues(results, series_checks, series_meta)
    log_run(results, series_checks, run_time, reports_dir)

    n_err = sum(issues["Status"] == "ERROR") if len(issues) else 0
    n_warn = sum(issues["Status"] == "WARNING") if len(issues) else 0
    if not quiet:
        print(f"\nRun {run_time:%Y-%m-%d %H:%M}  |  {len(summary)} series  |  "
              f"{n_err} error(s), {n_warn} warning(s)")
    if len(issues) and not quiet:
        with pd.option_context("display.max_colwidth", 120, "display.width", 250):
            print(issues[["Status", "Object", "Item", "SourceID", "Message"]].to_string(index=False))

    paths = []
    if report in ("both", "xlsx", True):
        paths.append(write_report(summary, issues, run_time, reports_dir, store_path, config_path))
    if report in ("both", "pdf", True):
        paths.append(write_pdf_report(summary, issues, run_time, reports_dir, store_path, config_path))
    paths = [p for p in paths if p]
    if not quiet:
        for p_ in paths:
            print(f"Report: {p_}")
    return {"summary": summary, "issues": issues, "reports": paths, "errors": n_err, "warnings": n_warn,
            "results": results}


# =====================================================================
# 6) REPORT
# =====================================================================
def build_issues(results, series_checks, series_meta):
    rows = []
    for r in results:
        if r["status"] != "OK":
            for m in r["messages"]:
                rows.append({"Status": r["status"], "Category": r["category"], "Object": r["object"],
                             "Item": r["item"], "SourceID": r["source_id"],
                             "Config row": r["config_row"], "Message": m})
    for sid, msgs in series_checks.items():
        m = series_meta.get(sid, {})
        for msg in msgs:
            rows.append({"Status": "WARNING", "Category": m.get("category"), "Object": m.get("object"),
                         "Item": m.get("item"), "SourceID": "(series check)", "Config row": None,
                         "Message": msg})
    df = pd.DataFrame(rows, columns=["Status", "Category", "Object", "Item", "SourceID", "Config row", "Message"])
    if len(df):
        df["_r"] = df["Status"].map(RANK)
        df = df.sort_values(["_r", "Category", "Object", "Item"], ascending=[False, True, True, True]).drop(columns="_r")
    return df.reset_index(drop=True)


def build_summary(series_data, series_meta, results, series_checks, cfg):
    res = pd.DataFrame(results)
    in_run = set(cfg["series_id"])
    rows = []
    all_sids = set(series_data) | in_run
    for sid in all_sids:
        m = series_meta.get(sid)
        r = res[res["series_id"] == sid] if len(res) else res
        if m is None:  # in config but never loaded
            first = cfg[cfg["series_id"] == sid].iloc[0]
            m = {"category": first["Category"], "object": first["Object"], "item": first["Item"],
                 "frequency": (first["Frequency"] or "").upper()}
        d = series_data.get(sid, pd.DataFrame(columns=["value"]))
        s = d["value"].astype(float).sort_index() if len(d) else pd.Series(dtype=float)

        if sid not in in_run:
            status = "NOT IN RUN"
        else:
            worst = max([RANK[x] for x in r["status"]] + ([1] if series_checks.get(sid) else [0]))
            status = {0: "OK", 1: "WARNING", 2: "ERROR"}[worst]
        rows.append({
            "Status": status, "Category": m["category"], "Object": m["object"], "Item": m["item"],
            "Freq": m["frequency"],
            "Last date": s.index[-1].date() if len(s) else None,
            "Last value": s.iloc[-1] if len(s) else None,
            "Previous date": s.index[-2].date() if len(s) > 1 else None,
            "Previous value": s.iloc[-2] if len(s) > 1 else None,
            "Change": (s.iloc[-1] - s.iloc[-2]) if len(s) > 1 else None,
            "First date": s.index[0].date() if len(s) else None,
            "Points": len(s),
            "Added this run": int(r["added"].sum()) if len(r) else 0,
            "Sources this run": ", ".join(r["source_id"].astype(str)) if len(r) else "",
            "Series ID": sid,
        })
    df = pd.DataFrame(rows)
    return df.sort_values(["Category", "Object", "Item"]).reset_index(drop=True) if len(df) else df


FILL = {"ERROR": "F8CBAD", "WARNING": "FFE699", "OK": "C6EFCE", "NOT IN RUN": "E7E6E6"}


def write_report(summary, issues, run_time, reports_dir, store_path, config_path):
    Path(reports_dir).mkdir(parents=True, exist_ok=True)
    F = "Arial"
    wb = Workbook()
    ws = wb.active
    ws.title = "Report"

    n_err = int((issues["Status"] == "ERROR").sum()) if len(issues) else 0
    n_warn = int((issues["Status"] == "WARNING").sum()) if len(issues) else 0
    ws["A1"] = "Time-series import report"
    ws["A1"].font = Font(name=F, bold=True, size=14)
    ws["A2"] = (f"Run {run_time:%Y-%m-%d %H:%M}   |   {len(summary)} series   |   "
                f"{n_err} error(s)   |   {n_warn} warning(s)")
    ws["A2"].font = Font(name=F, size=10, bold=True,
                         color="C00000" if n_err else ("9C5700" if n_warn else "006100"))
    ws["A3"] = f"Config: {config_path}   |   Store: {store_path}"
    ws["A3"].font = Font(name=F, size=9, color="808080")

    def table(start_row, title, df, status_col="Status", merge_last_to=None):
        ws.cell(start_row, 1, title).font = Font(name=F, bold=True, size=12)
        r0 = start_row + 1
        if df.empty:
            ws.cell(r0, 1, "None").font = Font(name=F, italic=True, color="006100")
            return r0 + 2
        last = len(df.columns)
        span = range(1, (merge_last_to or last) + 1)
        for j in span:
            cell = ws.cell(r0, j, df.columns[j - 1] if j <= last else None)
            cell.font = Font(name=F, bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F3864")
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        if merge_last_to:
            ws.merge_cells(start_row=r0, start_column=last, end_row=r0, end_column=merge_last_to)
        for i, rec in enumerate(df.itertuples(index=False), r0 + 1):
            for j, v in enumerate(rec, 1):
                v = None if (v is not None and not isinstance(v, str) and pd.isna(v)) else v
                cell = ws.cell(i, j, v)
                cell.font = Font(name=F, size=10)
                col = df.columns[j - 1]
                if col in ("Last value", "Previous value"):
                    cell.number_format = "#,##0.00##"
                elif col == "Change":
                    cell.number_format = "+#,##0.00##;-#,##0.00##;0"
                elif col in ("Last date", "Previous date", "First date"):
                    cell.number_format = "yyyy-mm-dd"
                if col in ("Config row", "Points", "Added this run", "Freq", "Last date",
                           "Previous date", "First date"):
                    cell.alignment = Alignment(horizontal="center")
            if merge_last_to:  # long message spread over the wide right-hand columns
                ws.merge_cells(start_row=i, start_column=last, end_row=i, end_column=merge_last_to)
                ws.cell(i, last).alignment = Alignment(wrap_text=True, vertical="top")
                ws.row_dimensions[i].height = 13 * (1 + len(str(ws.cell(i, last).value or "")) // 110)
            st = ws.cell(i, list(df.columns).index(status_col) + 1)
            st.fill = PatternFill("solid", fgColor=FILL.get(st.value, "FFFFFF"))
            st.font = Font(name=F, size=10, bold=True)
        return i + 3

    n_sum_cols = len(summary.columns) if len(summary) else 15
    nxt = table(5, "1. Problems (errors first)", issues, merge_last_to=n_sum_cols)
    hdr_row = nxt + 1
    table(nxt, "2. All series - latest values", summary)
    for j, w in enumerate([12, 10, 11, 17, 15, 11, 11, 13, 13, 10, 11, 8, 10, 26, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.auto_filter.ref = (f"A{hdr_row}:{get_column_letter(len(summary.columns))}{hdr_row + len(summary)}"
                          if len(summary) else None)

    path = Path(reports_dir) / f"run_report_{run_time:%Y-%m-%d_%H%M%S}.xlsx"
    wb.save(path)
    try:
        shutil.copy2(path, Path(reports_dir) / "latest_report.xlsx")
    except PermissionError:
        print("note: latest_report.xlsx is open in Excel, not refreshed (dated report was saved)")
    return path


# ---------------------------------------------------------------------
# PDF version of the report (needs reportlab: pip install reportlab)
# ---------------------------------------------------------------------
PDF_FILL = {"ERROR": "#F8CBAD", "WARNING": "#FFE699", "OK": "#C6EFCE", "NOT IN RUN": "#E7E6E6"}


def _fmt(v, signed=False):
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return ""
    v = float(v)
    txt = f"{v:,.2f}" if abs(v) >= 1 else f"{v:.4f}".rstrip("0").rstrip(".") if v else "0"
    return ("+" if signed and v > 0 else "") + txt


def _d(v):
    return "" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v)


def write_pdf_report(summary, issues, run_time, reports_dir, store_path, config_path):
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    except ImportError:
        print("note: PDF report skipped - install reportlab (pip install reportlab)")
        return None

    Path(reports_dir).mkdir(parents=True, exist_ok=True)
    path = Path(reports_dir) / f"run_report_{run_time:%Y-%m-%d_%H%M%S}.pdf"
    navy = colors.HexColor("#1F3864")
    small = ParagraphStyle("s", fontName="Helvetica", fontSize=7.5, leading=9)
    title = ParagraphStyle("t", fontName="Helvetica-Bold", fontSize=15, leading=18)
    h2 = ParagraphStyle("h", fontName="Helvetica-Bold", fontSize=11, leading=14, spaceBefore=8, spaceAfter=4)
    n_err = int((issues["Status"] == "ERROR").sum()) if len(issues) else 0
    n_warn = int((issues["Status"] == "WARNING").sum()) if len(issues) else 0
    tone = "#C00000" if n_err else ("#9C5700" if n_warn else "#006100")
    sub = ParagraphStyle("u", fontName="Helvetica-Bold", fontSize=10, leading=13, textColor=colors.HexColor(tone))
    grey = ParagraphStyle("g", fontName="Helvetica", fontSize=7.5, leading=9, textColor=colors.HexColor("#808080"))

    def base_style(n_rows):
        st = [("FONT", (0, 0), (-1, 0), "Helvetica-Bold", 8), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
              ("BACKGROUND", (0, 0), (-1, 0), navy), ("FONT", (0, 1), (-1, -1), "Helvetica", 7.5),
              ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("TOPPADDING", (0, 0), (-1, -1), 2.5),
              ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
              ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#D9D9D9"))]
        return st

    story = [Paragraph("Time-series import report", title), Spacer(1, 3),
             Paragraph(f"Run {run_time:%Y-%m-%d %H:%M} &nbsp;|&nbsp; {len(summary)} series &nbsp;|&nbsp; "
                       f"{n_err} error(s) &nbsp;|&nbsp; {n_warn} warning(s)", sub),
             Paragraph(f"Config: {config_path} &nbsp;|&nbsp; Store: {store_path}", grey),
             Paragraph("1. Problems (errors first)", h2)]

    # ---- problems
    if issues.empty:
        story.append(Paragraph("None - everything loaded without warnings.", small))
    else:
        data = [["Status", "Category", "Object", "Item", "SourceID", "Row", "Message"]]
        for r in issues.to_dict("records"):
            cr = r["Config row"]
            data.append([r["Status"], _d(r["Category"]), _d(r["Object"]), _d(r["Item"]), _d(r["SourceID"]),
                         "" if cr is None or pd.isna(cr) else str(int(cr)), Paragraph(_d(r["Message"]), small)])
        t = Table(data, colWidths=[52, 52, 58, 82, 78, 28, 420], repeatRows=1)
        st = base_style(len(data)) + [("ALIGN", (5, 0), (5, -1), "CENTER")]
        for i, stt in enumerate(issues["Status"], 1):
            st += [("BACKGROUND", (0, i), (0, i), colors.HexColor(PDF_FILL.get(stt, "#FFFFFF"))),
                   ("FONT", (0, i), (0, i), "Helvetica-Bold", 7.5)]
        t.setStyle(TableStyle(st))
        story.append(t)

    # ---- all series, grouped by category
    story.append(Paragraph("2. All series - latest values", h2))
    cols = ["Status", "Object", "Item", "Freq", "Last date", "Last value", "Prev. date", "Prev. value",
            "Change", "Points", "Added", "Source(s) this run"]
    data, st_extra, row_i = [cols], [], 1
    for cat, g in summary.groupby("Category", sort=True):
        data.append([cat] + [""] * (len(cols) - 1))
        st_extra += [("SPAN", (0, row_i), (-1, row_i)), ("BACKGROUND", (0, row_i), (-1, row_i), colors.HexColor("#D9E1F2")),
                     ("FONT", (0, row_i), (-1, row_i), "Helvetica-Bold", 8)]
        row_i += 1
        for rd in g.to_dict("records"):
            data.append([rd["Status"], _d(rd["Object"]), _d(rd["Item"]), _d(rd["Freq"]), _d(rd["Last date"]),
                         _fmt(rd["Last value"]), _d(rd["Previous date"]), _fmt(rd["Previous value"]),
                         _fmt(rd["Change"], signed=True), str(rd["Points"]), str(rd["Added this run"]),
                         _d(rd["Sources this run"])])
            st_extra += [("BACKGROUND", (0, row_i), (0, row_i), colors.HexColor(PDF_FILL.get(rd["Status"], "#FFFFFF"))),
                         ("FONT", (0, row_i), (0, row_i), "Helvetica-Bold", 7.5)]
            row_i += 1
    t = Table(data, colWidths=[56, 62, 98, 30, 58, 62, 58, 62, 56, 42, 38, 128], repeatRows=1)
    t.setStyle(TableStyle(base_style(len(data)) + st_extra + [
        ("ALIGN", (3, 0), (4, -1), "CENTER"), ("ALIGN", (6, 0), (6, -1), "CENTER"),
        ("ALIGN", (5, 1), (5, -1), "RIGHT"), ("ALIGN", (7, 1), (8, -1), "RIGHT"),
        ("ALIGN", (9, 0), (10, -1), "CENTER")]))
    story.append(t)

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(colors.HexColor("#808080"))
        canvas.drawString(12 * mm, 8 * mm, f"Time-series import report - {run_time:%Y-%m-%d %H:%M}")
        canvas.drawRightString(landscape(A4)[0] - 12 * mm, 8 * mm, f"Page {doc.page}")
        canvas.restoreState()

    SimpleDocTemplate(str(path), pagesize=landscape(A4), leftMargin=12 * mm, rightMargin=12 * mm,
                      topMargin=12 * mm, bottomMargin=14 * mm,
                      title="Time-series import report").build(story, onFirstPage=footer, onLaterPages=footer)
    try:
        shutil.copy2(path, Path(reports_dir) / "latest_report.pdf")
    except PermissionError:
        print("note: latest_report.pdf is open, not refreshed (dated report was saved)")
    return path


def log_run(results, series_checks, run_time, reports_dir):
    Path(reports_dir).mkdir(parents=True, exist_ok=True)
    path = Path(reports_dir) / "run_log.csv"
    new = not path.exists()
    with open(path, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["run_time", "series_id", "source_id", "status", "added", "revised",
                        "overwritten", "message"])
        for r in results:
            w.writerow([f"{run_time:%Y-%m-%d %H:%M:%S}", r["series_id"], r["source_id"], r["status"],
                        r["added"], r["revised"], r["overwritten"], " | ".join(r["messages"])])
        for sid, msgs in series_checks.items():
            for m in msgs:
                w.writerow([f"{run_time:%Y-%m-%d %H:%M:%S}", sid, "(series check)", "WARNING", "", "", "", m])


# =====================================================================
# 7) READ THE DATA BACK
# =====================================================================
def load_long(store_path=DEFAULT_STORE, category=None, obj=None, item=None, start=None, end=None):
    """Long table (date, category, object, item, frequency, series_id, value, source_id)."""
    df = read_store(store_path)
    for col, val in (("category", category), ("object", obj), ("item", item)):
        if val is not None:
            vals = [val] if isinstance(val, str) else list(val)
            df = df[df[col].str.lower().isin([v.lower() for v in vals])]
    if start:
        df = df[df["date"] >= pd.Timestamp(start)]
    if end:
        df = df[df["date"] <= pd.Timestamp(end)]
    return df.reset_index(drop=True)


def load_all(store_path=DEFAULT_STORE, category=None, obj=None, item=None, start=None, end=None):
    """Wide table: one column per series, dates as index. Filters accept a name or a list."""
    lg = load_long(store_path, category, obj, item, start, end)
    if lg.empty:
        return pd.DataFrame()
    return lg.pivot(index="date", columns="series_id", values="value").sort_index()


def load_series(obj, item, store_path=DEFAULT_STORE):
    lg = load_long(store_path, obj=obj, item=item)
    return pd.Series(lg["value"].values, index=pd.DatetimeIndex(lg["date"]), name=series_id(obj, item))


def list_series(store_path=DEFAULT_STORE):
    df = read_store(store_path)
    if df.empty:
        return pd.DataFrame()
    g = df.groupby(["category", "object", "item", "frequency", "series_id"], observed=True)["date"]
    return g.agg(points="count", first="min", last="max").reset_index()


if __name__ == "__main__":
    p = argparse.ArgumentParser(description="Import time series from Excel/CSV into one Parquet file")
    p.add_argument("--config", default="config.xlsx")
    p.add_argument("--store", default=DEFAULT_STORE)
    p.add_argument("--reports", default=DEFAULT_REPORTS)
    p.add_argument("--only", nargs="+", help="series ids to update, e.g. US_HY_OAS_spread")
    p.add_argument("--report", default="both", choices=["both", "pdf", "xlsx", "none"],
                   help="report format(s) to produce (default: both)")
    a = p.parse_args()
    out = update_all(a.config, a.store, a.reports, a.only, None if a.report == "none" else a.report)
    sys.exit(1 if out["errors"] else 0)  # lets Task Scheduler see a failed run
