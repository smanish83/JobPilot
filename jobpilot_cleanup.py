#!/usr/bin/env python3
"""jobpilot cleanup: a deep tidy-up of your job hunt, in one command.

  1. Backs up the tracker.
  2. Reads your email again over a long period (confirmations, rejections, interview invites) and updates the
     tracker; resumes that were prepared but never sent move to the tracker's "Not Applied" tab and their folders
     to not_applied\\.
  3. Moves application folders the tracker does not know about to not_applied\\_untracked\\.
  4. Archives the job-search list (history and Job_Search_Results.xlsx) and starts a fresh one.
  5. Marks this moment: the next  jobpilot search  only looks for jobs posted from now on.
  6. Moves stray backup files into Backup\\ and refreshes the follow-up emails.

Nothing is deleted: everything is moved or archived, so it can be put back.  --dry-run  shows the plan only.
"""
from __future__ import annotations

import shutil
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

import jobpilot as jp

UNTRACKED = "_untracked"
DEFAULTS = jp.DEFAULT_SETTINGS.get("cleanup", {})


def settings() -> dict:
    return jp._merge(DEFAULTS, jp.SETTINGS.get("cleanup") or {})


def base_dir() -> Path:
    """The folder that holds the tracker, applications\\ and not_applied\\."""
    return jp.OUTPUT_DIR.resolve().parent


def tracked_folders(tracker: Path) -> set[str] | None:
    """Folder names on the tracker's Applications and Not Applied tabs; None when the tracker cannot be read."""
    if not tracker.exists():
        return None
    try:
        from openpyxl import load_workbook
        book = load_workbook(tracker, read_only=True)
        names = set()
        for sheet in ("Applications", "Not Applied"):
            if sheet not in book.sheetnames:
                continue
            rows = book[sheet].iter_rows(values_only=True)
            header = [str(c or "") for c in next(rows, [])]
            if "Folder" not in header:
                continue
            at = header.index("Folder")
            names |= {str(r[at]).strip() for r in rows if len(r) > at and r[at]}
        book.close()
        return names
    except Exception as err:
        print(f"  Could not read the tracker ({err}); folders are left where they are.")
        return None


def backup_tracker(tracker: Path, stamp: datetime, dry_run: bool) -> str:
    if not tracker.exists():
        return "no tracker yet"
    target = base_dir() / "Backup" / f"{tracker.stem}_{stamp:%Y-%m-%d_%H%M}{tracker.suffix}"
    if dry_run:
        return f"would copy to Backup\\{target.name}"
    try:
        target.parent.mkdir(exist_ok=True)
        shutil.copy2(tracker, target)
        return f"copied to Backup\\{target.name}"
    except OSError as err:
        return f"NOT backed up ({err.strerror or err})"


def update_from_mail(cfg: dict, dry_run: bool, use_mail: bool) -> str:
    """Runs the status updater over a long period. Without Gmail it still sorts out the Not Applied tab."""
    grace = ["--grace-days", str(int(cfg.get("not_applied_after_days", 7)))]
    dry = ["--dry-run"] if dry_run else []
    if use_mail and jp.gmail_ready():
        since = date.today() - timedelta(days=int(cfg.get("mail_since_days", 120)))
        ok = jp.run_status_update(["--since", since.isoformat()] + grace + dry, timeout=1800)
        return f"email read since {since}" + ("" if ok else ": DID NOT FINISH (see above)")
    ok = jp.run_status_update(["--reconcile"] + grace + dry)
    why = "skipped on request" if not use_mail else "Gmail is not set up"
    return f"email not read ({why}); Not Applied tab " + ("updated" if ok else "NOT updated (see above)")


def move_untracked(tracker: Path, dry_run: bool) -> list[tuple[str, str]]:
    """Application folders with no row in the tracker go to not_applied\\_untracked\\."""
    known = tracked_folders(tracker)
    apps = jp.OUTPUT_DIR.resolve()
    if known is None or not apps.is_dir():
        return []
    moved = []
    for folder in sorted(p for p in apps.iterdir() if p.is_dir() and not p.name.startswith(("_", "."))):
        if folder.name in known:
            continue
        target = base_dir() / "not_applied" / UNTRACKED / folder.name
        if dry_run:
            moved.append((folder.name, "would move"))
            continue
        try:
            target.parent.mkdir(parents=True, exist_ok=True)
            if target.exists():
                target = target.with_name(f"{target.name}_{datetime.now():%H%M%S}")
            shutil.move(str(folder), str(target))
            moved.append((folder.name, "moved"))
        except OSError as err:
            moved.append((folder.name, f"NOT moved ({err.strerror or err}; open in Word?)"))
    return moved


def archive_search(stamp: datetime, dry_run: bool) -> list[str]:
    """The search list starts again: the history and the workbook are kept in applications\\_search\\archive\\."""
    import jobpilot_search as js
    notes = []
    folder = js.search_dir()
    archive = folder / "archive"
    tag = f"{stamp:%Y-%m-%d_%H%M}"
    history = js.state_path()
    entries = js.load_state()
    waiting = sum(1 for v in entries.values() if isinstance(v, dict) and v.get("action") == "New")
    if entries:
        notes.append(f"search history: {len(entries)} jobs ({waiting} still listed as New) "
                     + ("would be archived" if dry_run else f"archived as archive\\search_history_{tag}.json"))
        if not dry_run:
            archive.mkdir(parents=True, exist_ok=True)
            shutil.copy2(history, archive / f"search_history_{tag}.json")
            js.save_state({})
    else:
        notes.append("search history: already empty")
    book = base_dir() / js.RESULTS_NAME
    if book.exists():
        if dry_run:
            notes.append(f"{book.name}: would be archived and started again")
        else:
            try:
                archive.mkdir(parents=True, exist_ok=True)
                shutil.copy2(book, archive / f"{book.stem}_{tag}{book.suffix}")
                js.write_workbook({})
                notes.append(f"{book.name}: archived as archive\\{book.stem}_{tag}{book.suffix} and started again")
            except OSError as err:
                notes.append(f"{book.name}: NOT started again ({err.strerror or err}); close it in Excel, "
                             "it is rewritten by the next search")
    if not dry_run:
        (folder / "linkedin_last_search.txt").unlink(missing_ok=True)
    return notes


def tidy_backups(dry_run: bool) -> list[str]:
    """Stray *.bak files next to the programs go into Backup\\."""
    moved = []
    for f in sorted(base_dir().glob("*.bak")):
        if not dry_run:
            try:
                (base_dir() / "Backup").mkdir(exist_ok=True)
                shutil.move(str(f), str(base_dir() / "Backup" / f.name))
            except OSError:
                continue
        moved.append(f.name)
    return moved


def refresh_followups(tracker: Path) -> str:
    try:
        import jobpilot_followups as fu
        entries = fu.build(tracker, tracker.parent / fu.FILE_NAME)
        return f"{sum(1 for e in entries if fu.action_rank(e) == 0)} ready to send, {len(entries)} listed"
    except Exception as err:
        return f"not refreshed ({err})"


def run_cleanup(dry_run: bool = False, use_mail: bool = True, now: datetime | None = None) -> dict:
    import jobpilot_search as js
    cfg = settings()
    stamp = now or datetime.now()
    tracker = base_dir() / jp.TRACKER_NAME
    doing = "Would" if dry_run else "Did"
    print(f"JobPilot cleanup{' (dry run: nothing is changed)' if dry_run else ''}\n")
    rows = [("Tracker backup", backup_tracker(tracker, stamp, dry_run))]

    print("Reading your email and updating the tracker..." if use_mail and jp.gmail_ready()
          else "Sorting out the Not Applied tab...")
    rows.append(("Email and tracker", update_from_mail(cfg, dry_run, use_mail)))

    untracked = move_untracked(tracker, dry_run) if cfg.get("move_untracked_folders", True) else []
    if untracked:
        jp.print_table(["Folder not in the tracker", ""], [list(r) for r in untracked],
                       title=f"{doing} move to not_applied\\{UNTRACKED}")
    rows.append(("Folders not in the tracker", f"{len(untracked)} " + ("to move" if dry_run else "handled")))

    if cfg.get("archive_search", True):
        for note in archive_search(stamp, dry_run):
            rows.append(("Job search", note))
    if not dry_run:
        js.search_dir().mkdir(parents=True, exist_ok=True)
        js.search_from_path().write_text(stamp.isoformat(timespec="seconds"), encoding="utf-8")
    rows.append(("Next search starts from", f"{stamp:%Y-%m-%d %H:%M}" + (" (not set: dry run)" if dry_run else "")))

    baks = tidy_backups(dry_run) if cfg.get("tidy_backups", True) else []
    if baks:
        rows.append(("Backup files", f"{len(baks)} {'to move' if dry_run else 'moved'} into Backup\\: " + ", ".join(baks)))
    if not dry_run and tracker.exists():
        rows.append(("Follow-up emails", refresh_followups(tracker)))

    print()
    jp.print_table(["Step", "Result"], [list(r) for r in rows], title="Cleanup " + ("plan" if dry_run else "done"))
    print("\nNothing was deleted. Archived search lists are in applications\\_search\\archive\\, unused resumes in "
          "not_applied\\." if not dry_run else "\nRun  jobpilot cleanup  without --dry-run to do it.")
    return {"stamp": stamp, "untracked": untracked, "rows": rows}


def cmd_cleanup(args):
    run_cleanup(dry_run=bool(getattr(args, "dry_run", False)), use_mail=not getattr(args, "no_mail", False))
