"""Citizenship, green card and security clearance: skipped when required (if configured), always flagged."""
import json
from pathlib import Path

import pytest
from docx import Document
from openpyxl import load_workbook

from test_config import configure

ALL = ["citizenship", "green_card", "security_clearance"]


def app_folders():
    return sorted(p for p in Path("applications").glob("*") if p.is_dir())


# --- reading the posting text ---------------------------------------------------------------------
@pytest.mark.parametrize("text, kind", [
    ("Candidates must be a U.S. citizen.", "citizenship"),
    ("US citizenship is required for this position.", "citizenship"),
    ("This role requires United States citizenship.", "citizenship"),
    ("Only US citizens will be considered.", "citizenship"),
    ("US Citizens or Green Card holders only.", "green_card"),
    ("Only U.S. citizens or permanent residents may apply.", "green_card"),
    ("GC holders only", "green_card"),
    ("Must be a lawful permanent resident.", "green_card"),
    ("Active Secret clearance required.", "security_clearance"),
    ("Must hold an active TS/SCI with polygraph.", "security_clearance"),
    ("Must be able to obtain and maintain a Public Trust clearance.", "security_clearance"),
    ("Ability to obtain a security clearance.", "security_clearance"),
    ("Security clearance required.", "security_clearance"),
])
def test_clear_requirements_are_found(jp, text, kind):
    assert kind in jp.required_restrictions_in_text(text)


@pytest.mark.parametrize("text", [
    "U.S. Citizens, Green Card holders, EAD holders and H-1B transfers may apply.",
    "We are unable to sponsor visas. Candidates must be authorized to work in the U.S.",
    "Security clearance is a plus.",
    "Experience testing government systems; we value diversity, including citizens of all countries.",
    "Must be a U.S. citizen or green card holder or have a valid EAD.",
    "Our clients include the Department of Defense.",
])
def test_ordinary_wording_is_not_a_requirement(jp, text):
    found = jp.required_restrictions_in_text(text)
    assert not found, found


# --- skipping -----------------------------------------------------------------------------------
def write_job(text):
    path = Path("job_restricted.txt")
    path.write_text("Senior QA Automation Engineer - Example Corp\n" + text, encoding="utf-8")
    return path


def test_required_citizenship_is_skipped_before_any_model_call(jp, fake_model, run, capsys):
    configure(jp, conditions={"skip_if_requires": ALL})
    job = write_job("Playwright, REST API, SQL. Must be a U.S. citizen.")
    run("tailor", job)
    out = capsys.readouterr().out
    assert fake_model.calls == []
    assert "requires U.S. citizenship" in out and "No model call was made" in out
    assert app_folders() == []


def test_requirement_found_by_the_analysis_is_skipped(jp, fake_model, run, capsys):
    configure(jp, conditions={"skip_if_requires": ALL})
    fake_model.analysis["restrictions"] = {"citizenship": "Not mentioned", "green_card": "Not mentioned",
                                           "security_clearance": "Required", "clearance_level": "Secret",
                                           "evidence": ["Candidates will undergo a federal background investigation."]}
    job = write_job("Playwright and SQL for a federal program. Candidates will undergo a federal background investigation.")
    run("tailor", job)
    out = capsys.readouterr().out
    assert fake_model.calls == ["ANALYZE_PROMPT"]          # stopped before the resume and cover letter
    assert "requires security clearance" in out
    log = Path("applications/skipped_not_a_fit.csv").read_text(encoding="utf-8-sig")
    assert "requires security clearance" in log


def test_each_kind_can_be_switched_on_separately(jp, fake_model, run):
    configure(jp, conditions={"skip_if_requires": ["security_clearance"]})
    run("tailor", write_job("Must be a U.S. citizen."))   # citizenship is not in the list
    assert len(app_folders()) == 1


def test_preferred_is_flagged_but_not_skipped(jp, fake_model, job_file, run, capsys):
    configure(jp, conditions={"skip_if_requires": ALL})
    fake_model.analysis["restrictions"] = {"security_clearance": "Preferred", "clearance_level": "Secret"}
    run("tailor", job_file)
    out = capsys.readouterr().out
    assert len(app_folders()) == 1
    assert "Flags: Security clearance (Secret) preferred" in out


def test_ignore_fit_overrides_the_restriction_skip(jp, fake_model, run):
    configure(jp, conditions={"skip_if_requires": ALL})
    run("tailor", write_job("Must be a U.S. citizen."), "--ignore-fit")
    assert len(app_folders()) == 1


# --- flags ---------------------------------------------------------------------------------------
def test_flags_appear_everywhere_when_not_skipping(jp, fake_model, run, capsys):
    configure(jp, conditions={"skip_if_requires": []})     # flag only
    run("tailor", write_job("Playwright, REST API, SQL. US citizenship is required."))
    out = capsys.readouterr().out
    assert "Flags: U.S. citizenship required" in out
    assert "FLAGS: citizenship / green card / clearance" in out          # the details table
    [folder] = app_folders()
    content = json.loads((folder / "content.json").read_text(encoding="utf-8"))
    assert content["restriction_flags"] == "U.S. citizenship required"
    requirements = Document(next(folder.glob("JobRequirements_*.docx")))
    cells = [c.text for row in requirements.tables[0].rows for c in row.cells]
    assert "U.S. citizenship required" in cells
    ws = load_workbook("Job_Application_Tracker.xlsx")["Applications"]
    header = [c.value for c in ws[1]]
    sponsorship = ws.cell(row=2, column=header.index("Sponsorship (Posting)") + 1).value
    assert "[FLAG: U.S. citizenship required]" in sponsorship


def test_no_flags_when_nothing_is_mentioned(jp, fake_model, job_file, run):
    run("tailor", job_file)
    [folder] = app_folders()
    assert json.loads((folder / "content.json").read_text(encoding="utf-8"))["restriction_flags"] == ""


def test_flags_in_the_summary_table(jp, fake_model, job_file, run, capsys):
    run("tailor", job_file)
    fake_model.analysis["company"] = "Other Corp"
    fake_model.analysis["restrictions"] = {"green_card": "Required"}
    capsys.readouterr()
    Path("job_other.txt").write_text("Another posting", encoding="utf-8")
    run("tailor", "job_other.txt", job_file)
    summary = capsys.readouterr().out.split("Summary:")[1]
    assert "FLAG: Green card (permanent residency) required" in summary


def test_bad_setting_is_reported(jp):
    configure(jp, conditions={"skip_if_requires": ["citizenship", "visa"]})
    assert any("visa" in p for p in jp.settings_problems())
