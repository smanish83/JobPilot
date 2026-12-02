"""The status updater (job_status_updater.py, `jobpilot status`) and its place before every search."""
import sys
from datetime import datetime, timezone
from pathlib import Path

import pytest
from openpyxl import load_workbook

import job_status_updater as su
import jobpilot_search as js
from test_config import configure


@pytest.mark.parametrize("subject, body, category", [
    ("Your application to Example Corp", "Unfortunately, we have decided not to move forward with your application.", "REJECTION"),
    ("Interview invitation", "We would like to schedule a video interview with you next week.", "INTERVIEW"),
    ("Thank you for applying", "We have received your application for Senior QA Automation Engineer.", "ACK"),
    ("Next step: assessment", "Please complete the HackerRank coding challenge.", "ASSESSMENT"),
])
def test_emails_are_classified(subject, body, category):
    assert su.classify(subject, body)[0] == category


def test_a_rejection_email_updates_the_tracker(jp, fake_model, job_file, run):
    run("tailor", job_file)
    wb = load_workbook("Job_Application_Tracker.xlsx")
    mail = su.Mail(msg_id="<1@example>", when=datetime(2026, 11, 20, 15, 0, tzinfo=timezone.utc),
                   sender="Example Corp Careers <careers@examplecorp.com>",
                   subject="Your application for Senior QA Automation Engineer at Example Corp",
                   body="Thank you for your interest in the Senior QA Automation Engineer role at Example Corp. "
                        "Unfortunately, we have decided not to move forward as other candidates more closely match.")
    stats = su.process_mails(wb, [mail], log=lambda *a: None)
    ws = wb["Applications"]
    assert stats["applied"] == 1 and ws.cell(row=2, column=su.C_STATUS).value == "Rejected"
    assert "Email Log" in wb.sheetnames
    wb.save("Job_Application_Tracker.xlsx")
    run("track")                                   # JobPilot keeps the status and the extra columns
    ws = load_workbook("Job_Application_Tracker.xlsx")["Applications"]
    assert ws.cell(row=2, column=su.C_STATUS).value == "Rejected" and ws.cell(row=1, column=31).value == "Rejection Date"


def test_without_gmail_set_up_it_explains_and_carries_on(jp, fake_model, job_file, run, capsys, monkeypatch):
    monkeypatch.delenv("JOBSTATUS_GMAIL_ADDRESS", raising=False)
    monkeypatch.delenv("JOBSTATUS_GMAIL_APP_PASSWORD", raising=False)
    run("tailor", job_file)
    assert jp.run_status_update() is False
    assert "Gmail is not set up" in capsys.readouterr().out


@pytest.fixture
def updater_calls(jp, monkeypatch):
    calls = []

    class Done:
        returncode, stdout, stderr = 0, "Reading Gmail since 2026-11-01 ...\nSaved tracker", ""

    import subprocess
    monkeypatch.setattr(subprocess, "run", lambda cmd, **kw: calls.append(cmd) or Done())
    monkeypatch.setenv("JOBSTATUS_GMAIL_ADDRESS", "someone@example.com")
    monkeypatch.setenv("JOBSTATUS_GMAIL_APP_PASSWORD", "app-password")
    Path("Job_Application_Tracker.xlsx").write_bytes(b"placeholder")
    return calls


def test_status_command_runs_the_updater_on_your_tracker(jp, updater_calls, run, capsys):
    run("status", "--dry-run", "--since", "2026-11-01")
    [cmd] = updater_calls
    assert cmd[0] == sys.executable and cmd[1].endswith("job_status_updater.py")
    assert cmd[cmd.index("--tracker") + 1].endswith("Job_Application_Tracker.xlsx")
    assert cmd[-3:] == ["--dry-run", "--since", "2026-11-01"]
    assert "Saved tracker" in capsys.readouterr().out


def test_search_updates_statuses_first(jp, updater_calls, monkeypatch):
    order = []
    monkeypatch.setattr(jp, "run_status_update", lambda **kw: order.append("status update") or True)
    monkeypatch.setattr(js, "collect", lambda cfg: order.append("search") or ([], {}))
    js.run_search(list_only=True)
    assert order == ["status update", "search"]
    order.clear()
    js.run_search(list_only=True, update_statuses=False)        # jobpilot search --no-status-update
    assert order == ["search"]
    configure(jp, job_search={"update_statuses_first": False})
    js.run_search(list_only=True)
    assert order == ["search", "search"]


def test_a_failed_update_does_not_stop_the_search(jp, updater_calls, monkeypatch, capsys):
    import subprocess

    class Failed:
        returncode, stdout, stderr = 1, "", "Could not save Job_Application_Tracker.xlsx: it is open in Excel."

    monkeypatch.setattr(subprocess, "run", lambda cmd, **kw: Failed())
    monkeypatch.setattr(js, "collect", lambda cfg: ([], {}))
    js.run_search(list_only=True)
    out = capsys.readouterr().out
    assert "it is open in Excel" in out and "JobPilot search" in out


def test_rejected_gmail_sign_in_says_how_to_fix_it(jp, updater_calls, monkeypatch, capsys):
    import subprocess

    class Failed:
        returncode, stdout = 1, "Reading Gmail (someone@example.com) since 2026-11-16 ..."
        stderr = ("Traceback (most recent call last):\n"
                  "imaplib.IMAP4.error: [ALERT] Application-specific password required: "
                  "https://support.google.com/accounts/answer/185833 (Failure)")

    monkeypatch.setattr(subprocess, "run", lambda cmd, **kw: Failed())
    assert jp.run_status_update() is False
    out = capsys.readouterr().out
    assert "did not finish" in out and "myaccount.google.com/apppasswords" in out and "setx JOBSTATUS_GMAIL_APP_PASSWORD" in out
