"""jobpilot followups: follow-up emails for applications waiting on a recruiter."""
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

import jobpilot_followups as fu

TODAY = date(2026, 11, 30)


def make_tracker(apps, mails):
    wb = Workbook()
    ws = wb.active
    ws.title = "Applications"
    ws.append(["Company", "Job Title", "Status", "Date Applied", "First Response Date", "Contact"])
    for a in apps:
        ws.append(a)
    log = wb.create_sheet("Email Log")
    log.append(["Received (Chicago time)", "Company / sender", "Subject", "Category", "Tracker row(s)", "Sender email"])
    for m in mails:
        log.append(m)
    wb.save("Job_Application_Tracker.xlsx")
    return Path("Job_Application_Tracker.xlsx")


def tracker(jp):
    return make_tracker(
        [["Ziosk", "SDET (on-site)", "Final Interview", datetime(2026, 10, 14), datetime(2026, 11, 3), None],        # 2
         ["Tabletop Media LLC d/b/a Ziosk", "SDET (on-site)", "Final Interview", datetime(2026, 10, 14), None, None],  # 3
         ["McKesson", "Software QA Analyst", "Recruiter Screen", datetime(2026, 10, 12), None, None],                 # 4
         ["Acme", "QA Engineer", "Applied", datetime(2026, 11, 1), None, None],                                       # 5
         ["BusRight", "Senior QA Engineer", "Applied", datetime(2026, 11, 2), None, None],                            # 6
         ["Globex", "SDET", "Rejected", datetime(2026, 11, 2), None, None],                                           # 7
         ["Initech", "QA Lead", "Recruiter Screen", datetime(2026, 11, 20), None, "Pat Lee <pat.lee@initech.com>"],    # 8
         ["Fresh Co", "SDET", "Recruiter Screen", datetime(2026, 11, 29), None, None]],                               # 9
        [[datetime(2026, 11, 4, 12), "Bianca Convento", "Interview Confirmation (REQ-12345)", "INTERVIEW", "2, 3", "bianca.convento@ziosk.com"],
         [datetime(2026, 11, 5, 9), "Gia@paradox.mckesson.com", "Your virtual interview", "INTERVIEW", "4", None],
         [datetime(2026, 11, 1, 9), "Acme Careers", "Thank you for applying", "ACK", "5", "no-reply@acme.com"],
         [datetime(2026, 11, 2, 9), "kendall.clark@busright.com", "Thanks for applying", "ACK", "6", None],
         [datetime(2026, 11, 3, 9), "Alex Morgan", "Re: my application", "OTHER", "6", "alex.morgan@example.com"]])


def test_who_gets_a_follow_up(jp):
    entries = fu.build(tracker(jp), Path("Job_Followup_Emails.xlsx"), today=TODAY)
    by = {e["Company"]: e for e in entries}
    assert set(by) == {"Ziosk", "McKesson", "BusRight", "Initech"}
    # interview stages always; the same job entered twice only once; a rejected job never;
    # a plain application only when a person can be written to (Acme only has a no-reply address);
    # your own messages are not a contact; an interview contacted yesterday is not due yet (Fresh Co)
    assert by["Ziosk"]["Recruiter Email"] == "bianca.convento@ziosk.com" and by["Ziosk"]["Recruiter Name"] == "Bianca Convento"
    assert by["Ziosk"]["Days Waiting"] == 26 and "REQ-12345" in by["Ziosk"]["Reference"]
    assert by["McKesson"]["Recruiter Email"] == "" and "add it" in by["McKesson"]["Notes"]      # only a robot wrote
    assert by["BusRight"]["Recruiter Email"] == "kendall.clark@busright.com"
    assert by["Initech"]["Recruiter Email"] == "pat.lee@initech.com"                            # your Contact column


def test_email_text_fits_the_stage(jp):
    by = {e["Company"]: e for e in fu.build(tracker(jp), Path("out.xlsx"), today=TODAY)}
    ziosk = by["Ziosk"]
    assert ziosk["Subject"] == "Following up on my interview for the SDET position"            # "(on-site)" dropped
    assert ziosk["Mail Content"].startswith("Hi Bianca,") and "on November 4" in ziosk["Mail Content"]
    assert ziosk["Mail Content"].rstrip().endswith("Best regards,\nAlex Morgan")               # name from the resume
    assert by["McKesson"]["Mail Content"].startswith("Hello,")
    assert by["BusRight"]["Subject"].startswith("Checking in on my application")


def test_file_columns_and_what_you_typed_is_kept(jp):
    path, out = tracker(jp), Path("Job_Followup_Emails.xlsx")
    fu.build(path, out, today=TODAY)
    wb = load_workbook(out)
    ws = wb["Follow-ups"]
    header = [c.value for c in ws[1]]
    assert header[:7] == ["Company", "Action", "Reference", "Recruiter Email", "Recruiter Name", "Subject", "Mail Content"]
    for row in ws.iter_rows(min_row=2):
        cells = dict(zip(header, row))
        if cells["Company"].value == "McKesson":
            cells["Recruiter Email"].value = "jordan@mckesson.com"
            cells["Recruiter Name"].value = "Jordan Kim"
        if cells["Company"].value == "Ziosk":
            cells["Sent On"].value = datetime(2026, 11, 30)
            cells["Mail Content"].value = "My own words."
    wb.save(out)
    by = {e["Company"]: e for e in fu.build(path, out, today=TODAY)}
    assert by["McKesson"]["Recruiter Email"] == "jordan@mckesson.com"
    assert by["McKesson"]["Mail Content"].startswith("Hi Jordan,")
    assert by["Ziosk"]["Mail Content"] == "My own words." and by["Ziosk"]["Sent On"]             # sent: kept as sent
    assert list(by)[-1] == "Ziosk"                                                              # and moved to the end


def test_command_writes_the_file_next_to_the_tracker(jp, run, capsys, monkeypatch):
    tracker(jp)
    monkeypatch.setattr(jp, "run_status_update", lambda **kw: False)
    run("followups")
    out = capsys.readouterr().out
    assert Path("Job_Followup_Emails.xlsx").exists() and "follow-up email(s) ready to send" in out
    assert "does not send" in out


def test_person_names(jp):
    assert fu.person_name("Bianca Convento") == "Bianca Convento"
    assert fu.person_name("susanna.penrod@transcore.com") == "Susanna Penrod"
    assert fu.person_name("Michaels Stores") == "" and fu.person_name("no-reply@acme.com") == ""


def test_action_column_is_yours(jp):
    path, out = tracker(jp), Path("Job_Followup_Emails.xlsx")
    assert {e["Action"] for e in fu.build(path, out, today=TODAY)} == {"Send follow-up email"}
    wb = load_workbook(out)
    ws = wb["Follow-ups"]
    header = [c.value for c in ws[1]]
    assert "Got rejection" in ws.data_validations.dataValidation[0].formula1          # a list to pick from
    picks = {"Ziosk": "Got rejection", "BusRight": "Not going ahead", "Initech": "Wait", "McKesson": "Call Jordan first"}
    for row in ws.iter_rows(min_row=2):
        cells = dict(zip(header, row))
        cells["Action"].value = picks[cells["Company"].value]
    wb.save(out)
    entries = fu.build(path, out, today=TODAY)
    assert {e["Company"]: e["Action"] for e in entries} == picks                     # kept, your own words too
    assert [e["Company"] for e in entries][:2] == ["McKesson", "Initech"]            # open ones first, closed last
    assert {e["Company"] for e in entries[2:]} == {"Ziosk", "BusRight"}


def test_sent_on_marks_the_action_as_sent(jp):
    path, out = tracker(jp), Path("Job_Followup_Emails.xlsx")
    fu.build(path, out, today=TODAY)
    wb = load_workbook(out)
    ws = wb["Follow-ups"]
    header = [c.value for c in ws[1]]
    ws.cell(row=2, column=header.index("Sent On") + 1, value=datetime(2026, 11, 30))
    company = ws.cell(row=2, column=1).value
    wb.save(out)
    by = {e["Company"]: e for e in fu.build(path, out, today=TODAY)}
    assert by[company]["Action"] == "Follow-up sent"


def test_your_own_action_choices(jp):
    jp.SETTINGS["followups"] = {"actions": ["Call recruiter", "wait"]}
    assert fu.actions()[-1] == "Call recruiter" and fu.actions().count("Wait") == 1
