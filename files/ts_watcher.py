"""
Import-folder watcher
=====================

Runs all day in a terminal window. Every few seconds it looks in the import folder:

  file name matches a File path in the Sources tab
      -> loads every active Config row of that SourceID (same rules as ts_framework.py)
      -> updates data/timeseries.parquet and the run report
      -> moves the file to  archive/<YYYY-MM-DD>/<name>_<HHMMSS>.<ext>
         or, if any row of that file had an ERROR, to  import/failed/<name>_<HHMMSS>.<ext>
  file name not in the Sources tab
      -> left where it is, one WARNING printed

Matching is on the file NAME only (e.g. credit_daily.csv); the folder in the Sources tab is
ignored here, so the same config works for ts_framework.py and for the watcher.
config.xlsx is re-read automatically when you save it - no restart needed.

Start:
    python ts_watcher.py
    python ts_watcher.py --import-dir C:/Data/import --archive-dir C:/Data/archive --config C:/Data/config.xlsx
    python ts_watcher.py --once          # process what is there now, then exit (testing / Task Scheduler)
    python ts_watcher.py --outlook       # also save matching email attachments into the import folder
    python ts_watcher.py --outlook --mailbox shared.box@ubs.com --folder "Inbox/BofA"
      (rules: columns Email attachment / Email subject / Email sender in the Sources tab; see ts_outlook.py)
Stop:
    Ctrl+C
"""

import argparse
import shutil
import time
from datetime import datetime
from pathlib import Path

import pandas as pd

import ts_framework as tf


def log(msg, level="INFO"):
    print(f"{datetime.now():%Y-%m-%d %H:%M:%S}  {level:<7}  {msg}", flush=True)


def load_sources(config_path):
    """{file name (lower case): [SourceID, ...]} from the Sources tab."""
    src = pd.read_excel(config_path, sheet_name="Sources", dtype=str)
    src.columns = [c.strip() for c in src.columns]
    src = src.dropna(subset=["SourceID"])
    names = {}
    for sid, path in zip(src["SourceID"], src["File path"]):
        if isinstance(path, str) and path.strip():
            names.setdefault(Path(path.strip()).name.lower(), []).append(sid.strip())
    return names


def stamped(dest_dir, f):
    """archive/<day>/credit_daily_153012.csv  (never overwrites an earlier file)"""
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / f"{f.stem}_{datetime.now():%H%M%S}{f.suffix}"
    n = 1
    while dest.exists():
        dest = dest_dir / f"{f.stem}_{datetime.now():%H%M%S}_{n}{f.suffix}"
        n += 1
    return dest


class Watcher:
    def __init__(self, a):
        self.a = a
        self.imp = Path(a.import_dir)
        self.archive = Path(a.archive_dir)
        self.failed = self.imp / "failed"
        for d in (self.imp, self.archive, self.failed):
            d.mkdir(parents=True, exist_ok=True)
        self.sources, self.cfg_mtime = {}, None
        self.seen = {}            # file -> (size, mtime) at last look
        self.to_move = {}         # file -> destination, when a move failed (file open elsewhere)
        self.warned = set()
        self.last_beat = time.time()
        self.had_error = False    # for the exit code in --once mode

    # ---------------------------------------------------------------
    def reload_config(self):
        try:
            m = Path(self.a.config).stat().st_mtime
        except FileNotFoundError:
            if "nocfg" not in self.warned:
                log(f"config not found: {self.a.config}", "ERROR")
                self.warned.add("nocfg")
            return False
        if m != self.cfg_mtime:
            try:
                self.sources = load_sources(self.a.config)
                self.cfg_mtime = m
                self.warned = {w for w in self.warned if not w.startswith("unknown:")}
                log(f"config loaded: {len(self.sources)} source file name(s) watched")
            except Exception as e:  # e.g. being saved right now
                log(f"config can't be read yet ({e}) - retrying", "WARNING")
                return False
        return True

    def move(self, f, dest):
        try:
            shutil.move(str(f), str(dest))
            self.to_move.pop(f, None)
            return True
        except (PermissionError, OSError) as e:
            if f not in self.to_move:
                log(f"{f.name}: can't be moved yet ({e.__class__.__name__}, open in another program?) - will retry",
                    "WARNING")
            self.to_move[f] = dest
            return False

    # ---------------------------------------------------------------
    def process(self, f, sids):
        log(f"{f.name}: detected -> SourceID {', '.join(sids)}")
        try:
            out = tf.update_all(self.a.config, self.a.store, self.a.reports, report=self.a.report,
                                source_ids=sids, path_overrides={s: f for s in sids}, quiet=True)
        except PermissionError as e:
            log(f"{f.name}: {e} - will retry", "ERROR")
            self.had_error = True
            return
        except Exception as e:
            log(f"{f.name}: {e}", "ERROR")
            self.had_error = True
            dest = stamped(self.failed, f)
            if self.move(f, dest):
                log(f"{f.name}: moved to {dest}", "ERROR")
            return

        res = out["results"]
        if not res:
            log(f"{f.name}: no active row in the Config tab for {', '.join(sids)}", "WARNING")
            dest = stamped(self.failed, f)
            if self.move(f, dest):
                log(f"{f.name}: moved to {dest}", "WARNING")
            return

        for r in res:
            extra = f", {r['overwritten']} overwritten" if r["overwritten"] else ""
            log(f"   {r['object']} / {r['item']}: +{r['added']} new{extra}", r["status"])
            for m in r["messages"]:
                log(f"      {m}", r["status"])
        iss = out["issues"]
        for rec in iss[iss["SourceID"] == "(series check)"].to_dict("records") if len(iss) else []:
            log(f"   {rec['Object']} / {rec['Item']}: {rec['Message']}", "WARNING")

        has_err = any(r["status"] == "ERROR" for r in res)
        self.had_error |= has_err
        dest = stamped(self.failed if has_err else self.archive / f"{datetime.now():%Y-%m-%d}", f)
        if self.move(f, dest):
            n_ok = sum(r["status"] == "OK" for r in res)
            n_w = sum(r["status"] == "WARNING" for r in res)
            n_e = sum(r["status"] == "ERROR" for r in res)
            log(f"{f.name}: done ({n_ok} OK, {n_w} warning, {n_e} error) -> {dest}",
                "ERROR" if n_e else ("WARNING" if n_w else "OK"))

    # ---------------------------------------------------------------
    def tick(self):
        for f, dest in list(self.to_move.items()):  # retry moves that failed
            if not f.exists():
                self.to_move.pop(f, None)
            elif self.move(f, dest):
                log(f"{f.name}: moved to {dest}")

        if not self.reload_config():
            return
        now = time.time()
        for f in sorted(p for p in self.imp.iterdir() if p.is_file()):
            if f.name.startswith(("~$", ".")) or f.suffix.lower() in (".tmp", ".part", ".crdownload"):
                continue  # Office lock files, downloads in progress
            if f in self.to_move:
                continue
            st = f.stat()
            sig = (st.st_size, st.st_mtime)
            if not self.a.once and (self.seen.get(f) != sig or now - st.st_mtime < self.a.settle):
                self.seen[f] = sig  # still being written: wait until it stops changing
                continue
            sids = self.sources.get(f.name.lower())
            if not sids:
                key = f"unknown:{f.name}"
                if key not in self.warned:
                    log(f"{f.name}: not in the Sources tab - left in the import folder", "WARNING")
                    self.warned.add(key)
                continue
            self.process(f, sids)
            self.seen.pop(f, None)

        if now - self.last_beat >= self.a.heartbeat * 60:
            waiting = sum(1 for p in self.imp.iterdir() if p.is_file())
            log(f"watching {self.imp.resolve()} - {waiting} file(s) waiting")
            self.last_beat = now

    def run(self):
        log(f"watching {self.imp.resolve()} every {self.a.interval}s  (Ctrl+C to stop)")
        log(f"archive: {self.archive.resolve()}   failed: {self.failed.resolve()}")
        mail = None
        if self.a.outlook:
            try:
                from ts_outlook import OutlookSaver
                mail = OutlookSaver(self.a.config, self.imp, self.a.mailbox, self.a.folder, self.a.reports)
                mail.connect()
                mail.catch_up(self.a.lookback)  # emails received while the script was not running
            except Exception as e:
                log(f"outlook: not connected ({e}) - watching the folder only", "ERROR")
                mail = None
        try:
            while True:
                try:
                    self.tick()
                except Exception as e:  # never let one bad cycle stop the watcher
                    log(f"unexpected problem: {e}", "ERROR")
                if self.a.once:
                    break
                if mail:
                    mail.pump(self.a.interval)  # receives Outlook's "new email" events while waiting
                else:
                    time.sleep(self.a.interval)
        except KeyboardInterrupt:
            pass
        log("watcher stopped")


if __name__ == "__main__":
    p = argparse.ArgumentParser(description="Watch an import folder and load files listed in config.xlsx")
    p.add_argument("--config", default="config.xlsx")
    p.add_argument("--import-dir", default="import")
    p.add_argument("--archive-dir", default="archive")
    p.add_argument("--store", default=tf.DEFAULT_STORE)
    p.add_argument("--reports", default=tf.DEFAULT_REPORTS)
    p.add_argument("--report", default="both", choices=["both", "pdf", "xlsx", "none"])
    p.add_argument("--interval", type=float, default=10, help="seconds between two looks (default 10)")
    p.add_argument("--settle", type=float, default=5,
                   help="seconds a file must stay unchanged before it is read (default 5)")
    p.add_argument("--heartbeat", type=float, default=30, help="minutes between 'still watching' lines")
    p.add_argument("--once", action="store_true", help="process the files there now, then exit")
    p.add_argument("--outlook", action="store_true", help="also save matching email attachments (ts_outlook.py)")
    p.add_argument("--mailbox", help="shared mailbox address for --outlook; blank = your own Inbox")
    p.add_argument("--folder", help='Inbox sub-folder for --outlook, e.g. "Inbox/BofA"')
    p.add_argument("--lookback", type=float, default=24, help="hours of past emails checked at start (--outlook)")
    a = p.parse_args()
    if a.report == "none":
        a.report = None
    w = Watcher(a)
    w.run()
    if a.once:
        raise SystemExit(1 if w.had_error else 0)  # lets the .bat / Task Scheduler see a failed catch-up
