"""
Data-quality check of the Parquet store
=======================================

Reads data/timeseries.parquet, checks every series and writes an Excel file:

  Summary        one row per series: status, coverage, number of findings of each kind
  Missing dates  gaps, grouped into ranges (from - to), with how many other daily series have data
  Spikes         unusually large moves, and whether the move reverts the next day (typical data error)
  Flat runs      the same value repeated many times in a row (stuck feed)
  Other          weekend dates, wrong frequency, stale series, zeros, sign flips, several points per period
  Settings       the thresholds used and how each check works

Run:
    python ts_quality.py
    python ts_quality.py --category Credit --start 2015-01-01
    python ts_quality.py --store C:/Data/data/timeseries.parquet --out C:/Data/reports/quality.xlsx

From Python:
    from ts_quality import quality_check
    res = quality_check(category="Credit")       # dict of DataFrames: summary, missing, spikes, flat, other

Status per series
    ISSUE  likely data problem: spike that reverts, real gap (other series have data), long flat run,
           wrong frequency, stale
    CHECK  worth a look: big move that does not revert, short flat run, weekend dates, zeros, sign flips
    OK     nothing found
Dates missing for (almost) all daily series at once are treated as market holidays: they are listed
but do not change the status.
"""

import argparse
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import ts_framework as tf

# ---------------------------------------------------------------- settings
SETTINGS = {
    "spike_z": 6.0,            # move > 6x the usual move size (rolling, robust) = spike
    "revert_share": 0.5,       # next move undoes at least 50% of it = "spike & revert"
    "flat_min": {"D": 5, "W": 4, "M": 3, "Q": 3, "Y": 3},   # identical values in a row to report
    "peer_share": 0.5,         # a daily date is a real gap if >= 50% of other daily series have it
    "window": {"D": 260, "W": 104, "M": 60, "Q": 20, "Y": 10},     # look-back for "usual move size"
    "min_obs": {"D": 60, "W": 26, "M": 24, "Q": 8, "Y": 5},       # fewer points -> no spike check
    "spacing_days": {"D": (1, 4), "W": (5, 9), "M": (25, 35), "Q": (80, 100), "Y": (350, 380)},
}
PERIOD = {"W": "W", "M": "M", "Q": "Q", "Y": "Y"}
FILL = {"ISSUE": "F8CBAD", "CHECK": "FFE699", "OK": "C6EFCE"}


# ---------------------------------------------------------------- checks
def expected_dates(s, freq):
    """Calendar the series should cover between its first and last date."""
    first, last = s.index.min(), s.index.max()
    if freq == "D":
        return pd.bdate_range(first, last)
    return pd.period_range(first, last, freq=PERIOD[freq])


def missing_ranges(s, freq, peer_counts=None, n_peers=0):
    """Missing periods grouped into ranges. Daily: split real gaps from market holidays."""
    exp = expected_dates(s, freq)
    if freq == "D":
        have = s.index.normalize()
        miss = exp[~exp.isin(have)]
    else:
        have = s.index.to_period(PERIOD[freq]).unique()
        miss = exp[~exp.isin(have)]
    rows = []
    if len(miss) == 0:
        return rows, len(exp)
    pos = pd.Series(np.arange(len(exp)), index=exp)[miss]          # position in the expected calendar
    grp = (pos.diff() != 1).cumsum()
    for _, g in pos.groupby(grp):
        dates = g.index
        start = dates[0] if freq == "D" else dates[0].start_time
        end = dates[-1] if freq == "D" else dates[-1].end_time.normalize()
        peers = None
        kind = "gap"
        if freq == "D" and n_peers > 0:
            share = (peer_counts.reindex(dates).fillna(0) / n_peers).mean()
            peers = round(float(share) * 100)
            kind = "gap" if share >= SETTINGS["peer_share"] else "market holiday?"
        rows.append({"from": start.date(), "to": end.date(), "periods missing": len(dates),
                     "other daily series with data (%)": peers, "kind": kind})
    return rows, len(exp)


def spikes(s, freq):
    w, mn = SETTINGS["window"][freq], SETTINGS["min_obs"][freq]
    if len(s) < mn + 2:
        return []
    d = s.diff()
    med = d.rolling(w, min_periods=mn).median().shift(1)
    mad = (d - med).abs().rolling(w, min_periods=mn).median().shift(1) * 1.4826
    z = (d - med) / mad.replace(0, np.nan)
    rows = []
    nxt = d.shift(-1)
    skip = set()
    for dt in z.index[z.abs() > SETTINGS["spike_z"]]:
        if dt in skip:  # the move back after a spike, already reported
            continue
        move, after = d.loc[dt], nxt.loc[dt]
        reverts = pd.notna(after) and np.sign(after) == -np.sign(move) and abs(after) >= SETTINGS["revert_share"] * abs(move)
        i = s.index.get_loc(dt)
        if reverts and i + 1 < len(s):
            skip.add(s.index[i + 1])
        rows.append({"date": dt.date(), "previous": s.iloc[i - 1], "value": s.iloc[i],
                     "next": s.iloc[i + 1] if i + 1 < len(s) else None, "move": move,
                     "usual move": mad.loc[dt], "size (x usual)": round(abs(z.loc[dt]), 1),
                     "type": "spike & revert" if reverts else "jump"})
    return rows


def flat_runs(s, freq):
    same = s.diff().eq(0)
    grp = (~same).cumsum()
    rows = []
    for _, g in s.groupby(grp):
        if len(g) >= SETTINGS["flat_min"][freq]:
            rows.append({"from": g.index[0].date(), "to": g.index[-1].date(), "points": len(g), "value": g.iloc[0]})
    return rows


def other_checks(s, freq, today):
    rows = []
    wk = s.index[s.index.dayofweek >= 5]
    if freq == "D" and len(wk):
        rows.append(("CHECK", "weekend dates", f"{len(wk)} point(s) on Sat/Sun, e.g. {wk[0].date()}"))
    if len(s) > 3:
        spacing = float(np.median(np.diff(s.index.values).astype("timedelta64[D]").astype(int)))
        lo, hi = SETTINGS["spacing_days"][freq]
        if not lo <= spacing <= hi:
            rows.append(("ISSUE", "wrong frequency",
                         f"labelled {freq} but the usual gap between points is {spacing:g} days"))
    if freq != "D":
        per = s.index.to_period(PERIOD[freq])
        dup = per[per.duplicated()]
        if len(dup):
            rows.append(("CHECK", "several points per period",
                         f"{len(dup)} {freq} period(s) with more than one point, e.g. {dup[0]}"))
    age = (today - s.index.max()).days
    lim = tf.STALE_DAYS.get(freq, 5)
    if age > lim:
        rows.append(("ISSUE", "stale", f"last date {s.index.max().date()} is {age} days old (limit {lim})"))
    zeros = s[s == 0]
    if len(zeros) and (s != 0).mean() > 0.95:
        rows.append(("CHECK", "zeros", f"{len(zeros)} zero value(s), e.g. {zeros.index[0].date()}"))
    n_neg, n_pos = int((s <= 0).sum()), int((s > 0).sum())
    few = max(2, int(0.02 * len(s)))
    if 0 < n_neg <= few and n_pos > few:
        neg = s[s <= 0]
        rows.append(("CHECK", "sign flip", f"{len(neg)} value(s) <= 0 in a series that is otherwise positive, "
                                           f"e.g. {neg.index[0].date()}: {neg.iloc[0]:g}"))
    elif 0 < n_pos <= few and n_neg > few:
        pos = s[s > 0]
        rows.append(("CHECK", "sign flip", f"{len(pos)} value(s) > 0 in a series that is otherwise negative, "
                                           f"e.g. {pos.index[0].date()}: {pos.iloc[0]:g}"))
    return rows


# ---------------------------------------------------------------- main
def quality_check(store_path=tf.DEFAULT_STORE, category=None, obj=None, item=None, start=None, end=None):
    lg = tf.load_long(store_path, category, obj, item, start, end)
    if lg.empty:
        raise ValueError("no data matches these filters")
    today = pd.Timestamp.today().normalize()

    # how many daily series have a value on each date (for holiday detection)
    daily = lg[lg["frequency"] == "D"]
    peer_counts = daily.groupby("date")["series_id"].nunique()
    n_daily = daily["series_id"].nunique()

    summary, missing, spk, flat, other = [], [], [], [], []
    for sid, g in lg.groupby("series_id", observed=True):
        m = g.iloc[0]
        freq = str(m["frequency"]).upper()
        s = g.set_index("date")["value"].astype(float).sort_index()
        key = {"Category": m["category"], "Object": m["object"], "Item": m["item"], "Freq": freq}

        # for a daily series, its peers are the OTHER daily series
        pc = (peer_counts - peer_counts.index.isin(s.index)) if freq == "D" else None
        ot = other_checks(s, freq, today)
        if any(k == "wrong frequency" for _, k, _ in ot):  # other checks would be meaningless
            ot = [o for o in ot if o[1] == "wrong frequency"]
            ot[0] = (ot[0][0], ot[0][1], ot[0][2] + " - fix Frequency in the config; other checks skipped")
            miss, n_exp, sp, fl = [], len(s), [], []
        else:
            miss, n_exp = missing_ranges(s, freq, pc, max(n_daily - 1, 0))
            sp = spikes(s, freq)
            fl = flat_runs(s, freq)

        for r in miss:
            missing.append({**key, **r})
        for r in sp:
            spk.append({**key, **r})
        for r in fl:
            flat.append({**key, **r, "length vs threshold": f"{r['points']} (min {SETTINGS['flat_min'][freq]})"})
        for lvl, kind, msg in ot:
            other.append({"Level": lvl, **key, "Check": kind, "Detail": msg})

        gaps = [r for r in miss if r["kind"] == "gap"]
        hol = [r for r in miss if r["kind"] != "gap"]
        n_gap = sum(r["periods missing"] for r in gaps)
        n_hol = sum(r["periods missing"] for r in hol)
        longest = max(gaps, key=lambda r: r["periods missing"], default=None)
        n_rev = sum(r["type"] == "spike & revert" for r in sp)
        long_flat = [r for r in fl if r["points"] >= 2 * SETTINGS["flat_min"][freq]]

        issue = n_rev or n_gap or long_flat or any(l == "ISSUE" for l, _, _ in ot)
        check = sp or fl or ot
        status = "ISSUE" if issue else ("CHECK" if check else "OK")
        coverage = (len(s) / (n_exp - n_hol)) if (n_exp - n_hol) > 0 else 1

        summary.append({
            "Status": status, **key,
            "First date": s.index.min().date(), "Last date": s.index.max().date(), "Points": len(s),
            "Coverage (%)": round(min(coverage, 1) * 100, 1),
            "Missing (gaps)": n_gap, "Missing (holidays?)": n_hol,
            "Longest gap": f"{longest['from']} to {longest['to']} ({longest['periods missing']})" if longest else "",
            "Spikes & revert": n_rev, "Jumps": len(sp) - n_rev, "Flat runs": len(fl),
            "Other findings": "; ".join(k for _, k, _ in ot), "Series ID": sid,
        })

    order = {"ISSUE": 0, "CHECK": 1, "OK": 2}
    S = pd.DataFrame(summary)
    S = S.sort_values(["Status", "Category", "Object", "Item"], key=lambda c: c.map(order) if c.name == "Status" else c)
    cols_m = ["Category", "Object", "Item", "Freq", "from", "to", "periods missing", "other daily series with data (%)", "kind"]
    cols_s = ["Category", "Object", "Item", "Freq", "date", "previous", "value", "next", "move", "usual move",
              "size (x usual)", "type"]
    cols_f = ["Category", "Object", "Item", "Freq", "from", "to", "points", "value", "length vs threshold"]
    cols_o = ["Level", "Category", "Object", "Item", "Freq", "Check", "Detail"]
    M = pd.DataFrame(missing, columns=cols_m)
    if len(M):
        M = M.sort_values(["kind", "Category", "Object", "Item", "from"])
    return {"summary": S.reset_index(drop=True),
            "missing": M.reset_index(drop=True),
            "spikes": pd.DataFrame(spk, columns=cols_s),
            "flat": pd.DataFrame(flat, columns=cols_f),
            "other": pd.DataFrame(other, columns=cols_o),
            "n_daily": n_daily}


# ---------------------------------------------------------------- Excel
def settings_table(filters):
    rows = [
        ("Run", f"{datetime.now():%Y-%m-%d %H:%M}"),
        ("Filters", filters or "none (all series)"),
        ("", ""),
        ("Missing dates", "Daily: every business day (Mon-Fri) between the series' first and last date. "
                          "W/M/Q/Y: one point per week / month / quarter / year."),
        ("Real gap vs holiday", f"A daily date is a real gap if at least {SETTINGS['peer_share']:.0%} of the other "
                                "daily series have a value that day; otherwise it is listed as 'market holiday?' "
                                "and does not change the status."),
        ("Spikes", f"A move larger than {SETTINGS['spike_z']:g}x the usual move size (median absolute move over "
                   f"the last {SETTINGS['window']['D']} points for daily data) is reported. If the next move "
                   f"undoes at least {SETTINGS['revert_share']:.0%} of it, it is a 'spike & revert' (typical data "
                   "error, ISSUE); otherwise a 'jump' (CHECK: may be a real market move)."),
        ("Flat runs", "Same value repeated in a row: reported from "
                      + ", ".join(f"{k} {v}" for k, v in SETTINGS["flat_min"].items())
                      + " points; twice that length = ISSUE."),
        ("Wrong frequency", "Usual gap between points outside "
                            + ", ".join(f"{k} {a}-{b} days" for k, (a, b) in SETTINGS["spacing_days"].items())),
        ("Stale", "Last date older than " + ", ".join(f"{k} {v}" for k, v in tf.STALE_DAYS.items()) + " days"),
        ("Coverage (%)", "Points stored / periods expected, market holidays excluded"),
        ("Thresholds", "Change them in SETTINGS at the top of ts_quality.py"),
    ]
    return pd.DataFrame(rows, columns=["Item", "Rule"])


def write_excel(res, path, filters):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    sheets = {"Summary": res["summary"], "Missing dates": res["missing"], "Spikes": res["spikes"],
              "Flat runs": res["flat"], "Other": res["other"], "Settings": settings_table(filters)}
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for name, df in sheets.items():
            (df if len(df) else pd.DataFrame({"Result": ["Nothing found"]})).to_excel(
                xw, sheet_name=name, index=False, startrow=2 if name == "Summary" else 0)

    wb = load_workbook(path)
    F = "Arial"
    for ws in wb.worksheets:
        hdr = 3 if ws.title == "Summary" else 1
        for row in ws.iter_rows():
            for c in row:
                c.font = Font(name=F, size=10)
        for c in ws[hdr]:
            c.font = Font(name=F, bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F3864")
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for j, col in enumerate(ws.iter_cols(min_row=hdr), 1):
            width = max(len(str(c.value)) if c.value is not None else 0 for c in col[:300])
            ws.column_dimensions[get_column_letter(j)].width = min(max(width + 2, 9), 60)
        if ws.max_row > hdr:
            ws.auto_filter.ref = f"A{hdr}:{get_column_letter(ws.max_column)}{ws.max_row}"
        ws.freeze_panes = f"A{hdr + 1}"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        # colour status / level / kind / type cells
        heads = [c.value for c in ws[hdr]]
        for name in ("Status", "Level"):
            if name in heads:
                j = heads.index(name) + 1
                for i in range(hdr + 1, ws.max_row + 1):
                    c = ws.cell(i, j)
                    c.fill = PatternFill("solid", fgColor=FILL.get(c.value, "FFFFFF"))
                    c.font = Font(name=F, size=10, bold=True)
        for name, bad in (("kind", "gap"), ("type", "spike & revert")):
            if name in heads:
                j = heads.index(name) + 1
                for i in range(hdr + 1, ws.max_row + 1):
                    c = ws.cell(i, j)
                    c.fill = PatternFill("solid", fgColor=FILL["ISSUE"] if c.value == bad else FILL["CHECK"])
        for j, h in enumerate(heads, 1):  # number formats
            fmt = "#,##0.00##" if h in ("previous", "value", "next", "move", "usual move") else None
            if fmt:
                for i in range(hdr + 1, ws.max_row + 1):
                    ws.cell(i, j).number_format = fmt

    ws = wb["Summary"]
    S = res["summary"]
    counts = S["Status"].value_counts() if len(S) else {}
    ws["A1"] = "Data-quality check of the time-series store"
    ws["A1"].font = Font(name=F, bold=True, size=14)
    ws["A2"] = (f"{datetime.now():%Y-%m-%d %H:%M}   |   {len(S)} series   |   {counts.get('ISSUE', 0)} ISSUE   |   "
                f"{counts.get('CHECK', 0)} CHECK   |   {counts.get('OK', 0)} OK   |   details in the other tabs")
    ws["A2"].font = Font(name=F, bold=True, size=10,
                         color="C00000" if counts.get("ISSUE", 0) else ("9C5700" if counts.get("CHECK", 0) else "006100"))
    st = wb["Settings"]
    st.column_dimensions["A"].width = 20
    st.column_dimensions["B"].width = 120
    for i in range(2, st.max_row + 1):
        st.cell(i, 2).alignment = Alignment(wrap_text=True, vertical="top")
        st.cell(i, 1).font = Font(name=F, size=10, bold=True)
    wb.save(path)
    return path


if __name__ == "__main__":
    p = argparse.ArgumentParser(description="Check the quality of the time series in the Parquet store")
    p.add_argument("--store", default=tf.DEFAULT_STORE)
    p.add_argument("--out", default=None, help="Excel file (default reports/quality_<date_time>.xlsx)")
    p.add_argument("--category")
    p.add_argument("--object", dest="obj")
    p.add_argument("--item")
    p.add_argument("--start", help="only check data from this date, e.g. 2015-01-01")
    p.add_argument("--end")
    a = p.parse_args()

    res = quality_check(a.store, a.category, a.obj, a.item, a.start, a.end)
    filters = ", ".join(f"{k}={v}" for k, v in
                        (("category", a.category), ("object", a.obj), ("item", a.item),
                         ("start", a.start), ("end", a.end)) if v)
    out = a.out or Path(tf.DEFAULT_REPORTS) / f"quality_{datetime.now():%Y-%m-%d_%H%M%S}.xlsx"
    path = write_excel(res, out, filters)

    S = res["summary"]
    print(f"\n{len(S)} series checked: " + ", ".join(f"{(S['Status'] == k).sum()} {k}" for k in ("ISSUE", "CHECK", "OK")))
    bad = S[S["Status"] != "OK"]
    if len(bad):
        with pd.option_context("display.width", 220, "display.max_colwidth", 60):
            print(bad[["Status", "Object", "Item", "Freq", "Missing (gaps)", "Spikes & revert", "Jumps",
                       "Flat runs", "Other findings"]].to_string(index=False))
    print(f"\nExcel: {path}")
