"""jobpilot cleanup: the deep tidy-up."""
import json
from datetime import date, datetime, timedelta
from pathlib import Path

import pytest
from openpyxl import Workbook

import jobpilot_cleanup as jc
import jobpilot_search as js

NOW = datetime(2026, 12, 8, 14, 30)


def make_world(jp):
    """A tracker with two tabs, three application folders (one unknown to the tracker), a search list."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Applications"
    ws.append(["Company", "Job Title", "Status", "Folder"])
    ws.append(["Acme", "SDET", "Applied", "2026-11-01_Acme_SDET"])
    na = wb.create_sheet("Not Applied")
    na.append(["Company", "Job Title", "Status", "Folder"])
    na.append(["Globex", "QA", "Prepared", "2026-11-02_Globex_QA"])
    wb.save(jp.TRACKER_NAME)
    for name in ("2026-11-01_Acme_SDET", "2026-11-18_Stray_Folder", "_pasted"):
        (jp.OUTPUT_DIR / name).mkdir(parents=True)
        (jp.OUTPUT_DIR / name / "Resume.docx").write_text("x")
    js.search_dir().mkdir(parents=True, exist_ok=True)
    js.save_state({"a": {"action": "New", "title": "SDET", "company": "X", "found": "2026-12-01 10:00"},
                   "b": {"action": "Created", "title": "QA", "company": "Y", "found": "2026-12-01 10:00"}})
    Path(js.RESULTS_NAME).write_text("old workbook")
    (js.search_dir() / "linkedin_last_search.txt").write_text("2026-12-07T09:00:00")
    Path("jobpilot.py.bak").write_text("old")


@pytest.fixture
def world(jp, monkeypatch):
    make_world(jp)
    calls = []
    monkeypatch.setattr(jp, "run_status_update", lambda extra=None, **kw: calls.append(extra) or True)
    monkeypatch.setattr(jc, "refresh_followups", lambda tracker: "0 ready to send, 0 listed")
    return calls


def test_dry_run_changes_nothing(jp, world, capsys):
    jc.run_cleanup(dry_run=True, now=NOW)
    out = capsys.readouterr().out
    assert "dry run" in out and "2026-11-18_Stray_Folder" in out and "would be archived" in out
    assert (jp.OUTPUT_DIR / "2026-11-18_Stray_Folder").exists() and len(js.load_state()) == 2
    assert not js.search_from_path().exists() and not Path("Backup").exists() and Path("jobpilot.py.bak").exists()
    assert "--dry-run" in world[0]


def test_cleanup_does_everything_and_deletes_nothing(jp, world, monkeypatch, capsys):
    monkeypatch.setenv("JOBSTATUS_GMAIL_ADDRESS", "me@example.com")
    monkeypatch.setenv("JOBSTATUS_GMAIL_APP_PASSWORD", "abcd efgh ijkl mnop")
    jc.run_cleanup(now=NOW)
    # 1. the tracker is backed up first
    assert Path("Backup/Job_Application_Tracker_2026-12-08_1430.xlsx").exists()
    # 2. email is read again over a long period, with the not-applied rule
    since = (date.today() - timedelta(days=120)).isoformat()
    assert world[0][:4] == ["--since", since, "--grace-days", "7"]
    # 3. a folder the tracker does not list is set aside; tracked and helper folders stay
    assert Path("not_applied/_untracked/2026-11-18_Stray_Folder/Resume.docx").exists()
    assert (jp.OUTPUT_DIR / "2026-11-01_Acme_SDET").exists() and (jp.OUTPUT_DIR / "_pasted").exists()
    # 4. the search list starts again, the old one is archived
    archive = js.search_dir() / "archive"
    assert json.loads((archive / "search_history_2026-12-08_1430.json").read_text())["a"]["action"] == "New"
    assert (archive / "Job_Search_Results_2026-12-08_1430.xlsx").read_text() == "old workbook"
    assert js.load_state() == {} and not (js.search_dir() / "linkedin_last_search.txt").exists()
    # 5. the next search starts from now
    assert js.search_from() == NOW
    # 6. stray backups are put away
    assert Path("Backup/jobpilot.py.bak").exists() and not Path("jobpilot.py.bak").exists()
    assert "Nothing was deleted" in capsys.readouterr().out


def test_without_gmail_the_not_applied_tab_is_still_sorted(jp, world, monkeypatch):
    monkeypatch.delenv("JOBSTATUS_GMAIL_ADDRESS", raising=False)
    jc.run_cleanup(now=NOW)
    assert world[0][0] == "--reconcile"
    world.clear()
    jc.run_cleanup(use_mail=False, now=NOW)
    assert world[0][0] == "--reconcile"


def test_search_only_takes_jobs_posted_since_the_cleanup(jp):
    cfg = js.settings()
    job = {"url": "https://example.com/1", "title": "Senior SDET", "company": "X", "location": "Remote", "kind": "remote",
           "source": "Remotive", "posted": date.today() - timedelta(days=2)}
    assert js.keep(job, cfg, date.today()) is None
    js.search_dir().mkdir(parents=True, exist_ok=True)
    js.search_from_path().write_text((datetime.now() - timedelta(days=1)).isoformat())
    assert js.keep(job, cfg, date.today()) == "posted before your last cleanup"
    assert js.keep({**job, "posted": date.today()}, cfg, date.today()) is None
    # LinkedIn is asked only as far back as the cleanup (plus a margin), not the whole week
    assert js.linkedin_window({"max_age_days": 7}) < 2 * 86400


def test_command_and_window_button(jp, run, world, capsys):
    import jobpilot_ui as ui
    run("cleanup", "--dry-run")
    assert "Cleanup plan" in capsys.readouterr().out
    assert ui.build_command({"command": "cleanup", "dry_run": True}) == ["cleanup", "--dry-run"]
    assert ui.build_command({"command": "cleanup"}) == ["cleanup"]
