"""File names of the resume and cover letter (documents.resume_file_name / cover_letter_file_name)."""
import json
from pathlib import Path

from openpyxl import load_workbook

from test_config import configure

NAMES = {"resume_file_name": "{name}_Resume", "cover_letter_file_name": "{name}_Cover_Letter"}


def folder():
    [f] = [p for p in Path("applications").glob("*") if p.is_dir()]
    return f


def names():
    return sorted(p.name for p in folder().iterdir() if p.suffix in (".docx", ".pdf"))


def test_standard_names_by_default(jp, fake_model, job_file, run):
    run("tailor", job_file)
    assert "Resume_Example_Corp_Senior_QA_Automation_Engineer.docx" in names()


def test_names_from_your_name(jp, fake_model, job_file, run):
    configure(jp, documents=NAMES)
    run("tailor", job_file)
    assert names() == ["Alex_Morgan_Cover_Letter.docx", "Alex_Morgan_Resume.docx",
                       "JobRequirements_Example_Corp_Senior_QA_Automation_Engineer.docx"]
    ws = load_workbook("Job_Application_Tracker.xlsx")["Applications"]
    header = [c.value for c in ws[1]]
    resume = ws.cell(row=2, column=header.index("Resume") + 1)
    assert resume.hyperlink.target.endswith("Alex_Morgan_Resume.docx")       # the tracker link still works


def test_short_names_and_other_placeholders(jp, fake_model, job_file, run):
    configure(jp, documents={"resume_file_name": "{first}_{last}_R", "cover_letter_file_name": "{last}_CL_{company}"})
    run("tailor", job_file)
    assert {"Alex_Morgan_R.docx", "Morgan_CL_Example_Corp.docx"} <= set(names())


def test_the_name_itself_can_be_set(jp, fake_model, job_file, run):
    configure(jp, documents={**NAMES, "name_in_file_names": "A. Morgan"})
    run("tailor", job_file)
    assert {"A_Morgan_Resume.docx", "A_Morgan_Cover_Letter.docx"} <= set(names())


def test_pdf_copies_use_the_same_name(jp, fake_model, job_file, run):
    configure(jp, documents={**NAMES, "resume_format": "both", "cover_letter_format": "pdf"})
    run("tailor", job_file)
    assert {"Alex_Morgan_Resume.docx", "Alex_Morgan_Resume.pdf", "Alex_Morgan_Cover_Letter.pdf"} <= set(names())
    assert "Alex_Morgan_Cover_Letter.docx" not in names()


def test_mistakes_fall_back_safely(jp):
    data = {"name": "Alex Morgan", "company": "Example Corp", "job_title": "QA"}
    configure(jp, documents={"resume_file_name": "{nmae}_Resume", "cover_letter_file_name": "CV: {name}?.docx"})
    stems = jp.doc_stems(data)
    assert stems["resume"] == "Resume_Example_Corp_QA" and stems["cover_letter"] == "CV_ Alex_Morgan"
    configure(jp, documents={"resume_file_name": "{name}", "cover_letter_file_name": "{name}"})
    stems = jp.doc_stems(data)
    assert stems["resume"] != stems["cover_letter"]      # the two files never overwrite each other


def test_render_renames_an_older_application(jp, fake_model, job_file, run):
    run("tailor", job_file)
    configure(jp, documents=NAMES)
    run("render", folder() / "content.json")
    assert "Alex_Morgan_Resume.docx" in names()
    assert not any(n.startswith(("Resume_", "CoverLetter_")) for n in names())
    assert json.loads((folder() / "content.json").read_text(encoding="utf-8"))["files"]["resume"] == "Alex_Morgan_Resume"
