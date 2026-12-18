"""
Outlook attachment saver
========================

Watches an Outlook inbox (yours or a shared mailbox) and saves matching attachments into the
import folder, under the file name the Sources tab expects. ts_watcher.py then loads them.

Which emails, which attachments: three optional columns in the Sources tab of config.xlsx
    Email attachment   file-name pattern of the attachment, e.g.  DailyDownload*.xlsx   (required to use email)
    Email subject      text the subject must contain, e.g.  DailyDownload               (optional)
    Email sender       text the sender name or address must contain, e.g.  ice.com    (optional)
The attachment is saved as the file name of that source's File path (e.g. DailyDownload.xlsx),
so the watcher recognises it.

Run it on its own:
    python ts_outlook.py --mailbox shared.box@ubs.com --import-dir C:/Data/import
or together with the watcher, in one window (recommended):
    python ts_watcher.py --outlook --mailbox shared.box@ubs.com --import-dir C:/Data/import

--mailbox  blank = your own Inbox; an address = that shared mailbox's Inbox (you need access to it)
--folder   a sub-folder of the Inbox, e.g. "Inbox/BofA" if a rule files the emails there
On start it also looks back --lookback hours (default 24) for matching emails it has not saved yet,
so nothing is missed while the script was not running. Saved emails are remembered in
reports/outlook_saved.csv, so an email is never saved twice.

Needs Windows, Outlook desktop running, and pywin32 (pip install pywin32).
"""

import argparse
import csv
import fnmatch
import os
import time
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd

import ts_framework as tf

OL_MAIL = 43  # Outlook class id of a MailItem


def log(msg, level="INFO"):
    print(f"{datetime.now():%Y-%m-%d %H:%M:%S}  {level:<7}  {msg}", flush=True)


def _txt(v):
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip()


def load_rules(config_path):
    """Sources tab rows that have an 'Email attachment' pattern."""
    src = pd.read_excel(config_path, sheet_name="Sources", dtype=str)
    src.columns = [c.strip() for c in src.columns]
    rules = []
    if "Email attachment" not in src.columns:
        return rules
    for _, r in src.dropna(subset=["SourceID"]).iterrows():
        pat = _txt(r.get("Email attachment"))
        target = Path(_txt(r.get("File path"))).name
        if pat and target:
            rules.append({"source": r["SourceID"].strip(), "pattern": pat.lower(), "save_as": target,
                          "subject": _txt(r.get("Email subject")).lower(),
                          "sender": _txt(r.get("Email sender")).lower()})
    return rules


class OutlookSaver:
    def __init__(self, config, import_dir, mailbox=None, folder=None, log_dir=tf.DEFAULT_REPORTS):
        self.config, self.import_dir = config, Path(import_dir)
        self.mailbox, self.folder = mailbox, folder
        self.import_dir.mkdir(parents=True, exist_ok=True)
        self.saved_log = Path(log_dir) / "outlook_saved.csv"
        self.saved_log.parent.mkdir(parents=True, exist_ok=True)
        self.done = set()
        if self.saved_log.exists():
            with open(self.saved_log, encoding="utf-8") as f:
                self.done = {row["entry_id"] for row in csv.DictReader(f)}
        self.rules, self.cfg_mtime = [], None
        self.reload_rules()
        self.items = None
        self._events = None

    # ------------------------------------------------------------ config
    def reload_rules(self):
        try:
            m = Path(self.config).stat().st_mtime
            if m != self.cfg_mtime:
                self.rules = load_rules(self.config)
                self.cfg_mtime = m
                log(f"outlook: {len(self.rules)} email rule(s): "
                    + (", ".join(f"{r['source']} <- {r['pattern']}" for r in self.rules) or "none - fill 'Email attachment' in the Sources tab"))
        except Exception as e:
            log(f"outlook: config can't be read yet ({e})", "WARNING")

    # ------------------------------------------------------------ matching + saving (testable without Outlook)
    def matching(self, subject, sender, attachment_names):
        """[(attachment index, rule)] for the attachments of one email that match a rule."""
        subject, sender = (subject or "").lower(), (sender or "").lower()
        hits = []
        for i, name in enumerate(attachment_names, 1):  # Outlook attachments are 1-based
            for r in self.rules:
                if fnmatch.fnmatch(name.lower(), r["pattern"]) \
                        and (not r["subject"] or r["subject"] in subject) \
                        and (not r["sender"] or r["sender"] in sender):
                    hits.append((i, r))
                    break
        return hits

    def handle(self, item):
        """Called for each new email (event) and for each recent email at start (catch-up)."""
        try:
            if getattr(item, "Class", None) != OL_MAIL:
                return
            entry = item.EntryID
            if entry in self.done:
                return
            self.reload_rules()
            names = [item.Attachments.Item(i).FileName for i in range(1, item.Attachments.Count + 1)]
            sender = f"{_txt(getattr(item, 'SenderName', ''))} {_txt(getattr(item, 'SenderEmailAddress', ''))}"
            hits = self.matching(item.Subject, sender, names)
            if not hits:
                return
            for i, r in hits:
                target = self.import_dir / r["save_as"]
                tmp = self.import_dir / f".{r['save_as']}.part"  # the watcher ignores .part files
                item.Attachments.Item(i).SaveAsFile(str(tmp.resolve()))
                os.replace(tmp, target)  # appears in import/ complete, never half-written
                log(f"outlook: saved '{names[i - 1]}' from \"{item.Subject}\" -> {target}  ({r['source']})", "OK")
            self.remember(entry, item, hits)
        except Exception as e:
            log(f"outlook: could not process an email ({e})", "ERROR")

    def remember(self, entry, item, hits):
        self.done.add(entry)
        new = not self.saved_log.exists()
        with open(self.saved_log, "a", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            if new:
                w.writerow(["saved_at", "received", "subject", "sources", "entry_id"])
            w.writerow([f"{datetime.now():%Y-%m-%d %H:%M:%S}", str(getattr(item, "ReceivedTime", "")),
                        item.Subject, ";".join(r["source"] for _, r in hits), entry])

    # ------------------------------------------------------------ Outlook
    def connect(self):
        import win32com.client as win32  # Windows only

        session = win32.Dispatch("Outlook.Application").Session
        if self.mailbox:
            user = session.CreateRecipient(self.mailbox)
            user.Resolve()
            if not user.Resolved:
                raise ValueError(f"mailbox '{self.mailbox}' not found in Outlook")
            inbox = session.GetSharedDefaultFolder(user, 6)  # 6 = Inbox
        else:
            inbox = session.GetDefaultFolder(6)
        folder = inbox
        if self.folder:  # "Inbox/BofA" or "BofA"
            for part in [p for p in self.folder.replace("\\", "/").split("/") if p and p.lower() != "inbox"]:
                folder = folder.Folders[part]
        self.items = folder.Items
        saver = self

        class Handler:  # same idea as your Handler_Class
            def OnItemAdd(self, item):
                saver.handle(item)

        self._events = win32.DispatchWithEvents(self.items, Handler)
        log(f"outlook: monitoring {self.mailbox or 'your mailbox'} / {folder.Name}")

    def catch_up(self, hours=24):
        """Save matching emails received in the last N hours that were not saved yet."""
        cutoff = datetime.now() - timedelta(hours=hours)
        self.items.Sort("[ReceivedTime]", True)  # newest first
        n = 0
        for item in self.items:
            try:
                received = datetime(*tuple(item.ReceivedTime.timetuple())[:6])
            except Exception:
                continue
            if received < cutoff:
                break
            before = len(self.done)
            self.handle(item)
            n += len(self.done) - before
        log(f"outlook: catch-up of the last {hours:g}h done, {n} email(s) saved")

    def pump(self, seconds):
        """Let Outlook deliver its events for `seconds` (call this in a loop)."""
        import pythoncom

        end = time.time() + seconds
        while time.time() < end:
            pythoncom.PumpWaitingMessages()
            time.sleep(0.2)


if __name__ == "__main__":
    p = argparse.ArgumentParser(description="Save matching Outlook attachments into the import folder")
    p.add_argument("--config", default="config.xlsx")
    p.add_argument("--import-dir", default="import")
    p.add_argument("--mailbox", help="shared mailbox address; blank = your own Inbox")
    p.add_argument("--folder", help='sub-folder, e.g. "Inbox/BofA"')
    p.add_argument("--lookback", type=float, default=24, help="hours of past emails to check at start")
    a = p.parse_args()

    s = OutlookSaver(a.config, a.import_dir, a.mailbox, a.folder)
    s.connect()
    s.catch_up(a.lookback)
    log("outlook: waiting for new emails (Ctrl+C to stop)")
    try:
        while True:
            s.pump(5)
            s.reload_rules()
    except KeyboardInterrupt:
        log("outlook: stopped")
