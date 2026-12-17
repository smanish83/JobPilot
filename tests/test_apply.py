"""jobpilot apply: filling in application forms. Real browser, stand-in job sites served from this computer."""
import json
import sys
import threading
import types
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

pytest.importorskip("playwright.sync_api")
import jobpilot_apply as ja

PAGES = Path(__file__).parent / "fixtures" / "apply"


@pytest.fixture(scope="module")
def site():
    """A stand-in application site: /form (no account) and /wd/portal (needs an account)."""
    state = {"records": [], "accounts": {}}

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *a):
            pass

        def do_GET(self):
            name = ("portal.html" if "/wd/" in self.path else "easy.html" if "/li/easy" in self.path
                    else "outside.html" if "/li/outside" in self.path else "form.html")
            body = (PAGES / name).read_bytes()
            self.send_response(200); self.send_header("Content-Type", "text/html"); self.end_headers(); self.wfile.write(body)

        def do_POST(self):
            data = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0))) or b"{}")
            reply = {"ok": True}
            if self.path == "/record":
                state["records"].append(data)
            elif self.path == "/create":
                state["accounts"][data["u"]] = data["p"]
            elif self.path == "/login":
                reply = {"ok": state["accounts"].get(data["u"]) == data["p"]}
            self.send_response(200); self.send_header("Content-Type", "application/json"); self.end_headers()
            self.wfile.write(json.dumps(reply).encode())

    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    state["url"] = f"http://127.0.0.1:{server.server_port}"
    yield state
    server.shutdown()


@pytest.fixture
def world(jp, site, monkeypatch):
    """One prepared application, a tracker row for it, and settings pointing at the stand-in site."""
    site["records"].clear(); site["accounts"].clear()
    monkeypatch.setattr(ja, "site_name", lambda url: "workday" if "/wd/" in url else "greenhouse" if "127.0.0.1" in url else "")
    monkeypatch.setattr(ja, "saved_login", lambda cfg, s: None)
    jp.SETTINGS["apply"] = {"browser_args": ["--no-sandbox"], "parallel": 2,
                            "profile": {"phone": "555-0100", "location": "Lewisville, TX"},
                            "answers": {"willing to work on-site": "Yes"}}
    jp.SETTINGS["work_authorization"] = "U.S. Work Authorized | No Visa Sponsorship Needed"

    def make(name, path):
        folder = jp.OUTPUT_DIR / name
        folder.mkdir(parents=True)
        (folder / "Alex_Morgan_Resume.pdf").write_bytes(b"%PDF-1.4 resume")
        (folder / "Alex_Morgan_Cover_Letter.pdf").write_bytes(b"%PDF-1.4 letter")
        (folder / "content.json").write_text(json.dumps({
            "name": "Alex Morgan", "company": "Example Corp", "job_title": "Senior SDET", "source": site["url"] + path,
            "contact": "Lewisville, TX | 555-0100 | alex@example.com | https://www.linkedin.com/in/alex-morgan",
            "files": {"resume": "Alex_Morgan_Resume", "cover_letter": "Alex_Morgan_Cover_Letter"}}))
        return folder

    wb = Workbook(); ws = wb.active; ws.title = "Applications"
    ws.append(["Company", "Job Title", "Status", "Date Applied", "Notes", "Folder"])
    ws.append(["Example Corp", "Senior SDET", "Prepared", None, None, "2026-12-10_Example_Corp_Senior_SDET"])
    wb.save(jp.TRACKER_NAME)
    return {"form": make("2026-12-10_Example_Corp_Senior_SDET", "/form/1"), "make": make, "site": site}


def result_of(folder):
    return json.loads((folder / ja.RESULT_FILE).read_text())


def test_a_question_without_an_answer_stops_the_application_and_is_written_down(jp, world):
    out = ja.run_apply([world["form"]], submit=True)[0]
    assert out["status"] == "Needs you" and "Why do you want to work at Example Corp" in out["detail"]
    assert world["site"]["records"] == []                                  # nothing was sent
    waiting = json.loads(ja.questions_file().read_text())
    entry = waiting["why do you want to work at example corp"]
    assert entry["answer"] == "" and entry["asked_by"] == ["Example Corp"] and entry["required"]
    assert any("consent box" in m for m in [out["detail"]])                # the "I acknowledge" box is yours to allow


def answer_everything(jp):
    known = ja.load_questions()
    known["why do you want to work at example corp"]["answer"] = "Your platform work matches my automation background."
    ja.questions_file().write_text(json.dumps(known))
    jp.SETTINGS["apply"]["accept_terms"] = True


def test_review_mode_fills_in_and_does_not_send(jp, world):
    ja.run_apply([world["form"]], submit=True)
    answer_everything(jp)
    out = ja.run_apply([world["form"]])[0]                                  # apply.submit is false by default
    assert out["status"] == "Ready for review" and (world["form"] / ja.PICTURE).exists()
    assert world["site"]["records"] == []
    assert load_workbook(jp.TRACKER_NAME)["Applications"].cell(2, 3).value == "Prepared"


def test_submit_sends_your_answers_and_updates_the_tracker(jp, world, capsys):
    ja.run_apply([world["form"]], submit=True)
    answer_everything(jp)
    out = ja.run_apply([world["form"]], submit=True)[0]
    assert out["status"] == "Submitted"
    sent = world["site"]["records"][0]
    assert (sent["first"], sent["last"], sent["email"], sent["phone"]) == ("Alex", "Morgan", "alex@example.com", "555-0100")
    assert sent["resume"] == "Alex_Morgan_Resume.pdf" and sent["cover"] == "Alex_Morgan_Cover_Letter.pdf"
    assert sent["li"].endswith("/in/alex-morgan")
    assert (sent["auth"], sent["spon"], sent["onsite"]) == ("Yes", "No", "y")   # from work_authorization and apply.answers
    assert sent["why"].startswith("Your platform work") and sent["agree"] is True
    # voluntary questions left empty in apply.eeo: the form's own "decline" choice, never a guess
    assert (sent["gender"], sent["race"], sent["dis"]) == ("Decline To Self Identify", "I don't wish to answer", "I do not want to answer")
    ws = load_workbook(jp.TRACKER_NAME)["Applications"]
    assert ws.cell(2, 3).value == "Applied" and ws.cell(2, 4).value and "Sent by JobPilot" in ws.cell(2, 5).value
    capsys.readouterr()
    assert ja.run_apply([world["form"]], submit=True) == [] and "already sent" in capsys.readouterr().out   # never twice


def test_your_eeo_answers_are_used_when_you_give_them(jp, world):
    ja.run_apply([world["form"]], submit=True)
    answer_everything(jp)
    jp.SETTINGS["apply"]["eeo"] = {"gender": "Male", "disability": "No"}
    ja.run_apply([world["form"]], submit=True)
    sent = world["site"]["records"][0]
    assert sent["gender"] == "Male" and sent["dis"] == "No, I do not have a disability" and sent["race"] == "I don't wish to answer"


def test_account_site_tries_your_default_login_then_creates_an_account(jp, world, monkeypatch):
    saved = {}
    monkeypatch.setattr(ja, "save_login", lambda cfg, s, user, secret: saved.update(site=s, user=user, secret=secret) or "the test store")
    jp.SETTINGS["apply"].update({"default_username": "alex@example.com", "default_password": "OldPassword1!"})
    portal = world["make"]("2026-12-10_Portal_Co_SDET", "/wd/portal/1")
    out = ja.run_apply([portal], submit=True)[0]
    assert out["status"] == "Submitted", out
    accounts = world["site"]["accounts"]
    assert list(accounts) == ["alex@example.com"]                           # your email, not an invented one
    assert accounts["alex@example.com"] == saved["secret"] != "OldPassword1!" and len(saved["secret"]) >= 16
    assert world["site"]["records"][0] == {"first": "Alex", "auth": "Yes"}  # both pages were filled in

    # next time the default login is tried first, and works: no second account
    world["site"]["accounts"]["alex@example.com"] = "OldPassword1!"
    saved.clear()
    again = world["make"]("2026-12-10_Portal_Co_SDET_2", "/wd/portal/2")
    assert ja.run_apply([again], submit=True)[0]["status"] == "Submitted" and not saved


def test_unsupported_site_and_easy_apply_are_left_to_you(jp, world, monkeypatch):
    other = world["make"]("2026-12-10_Other_Co_SDET", "/form/9")
    monkeypatch.setattr(ja, "site_name", lambda url: "")
    monkeypatch.setattr(ja, "find_employer_posting", lambda company, title: ("", ""))
    content = json.loads((other / "content.json").read_text())
    (other / "content.json").write_text(json.dumps({**content, "apply_url": "https://careers.other.example/jobs/9"}))
    assert "is not a site JobPilot can fill in yet: apply by hand" in ja.run_apply([other], submit=True)[0]["detail"]
    monkeypatch.setattr(ja, "apply_address", lambda url, data=None: "")
    detail = ja.run_apply([other], submit=True)[0]["detail"]
    assert "needs the employer's application page" in detail and ja.LINKS_NAME in detail


def test_passwords_go_to_the_password_store_not_the_tracker(jp, world, monkeypatch):
    kept = {}
    fake = types.SimpleNamespace(set_password=lambda service, user, secret: kept.__setitem__((service, user), secret),
                                 get_password=lambda service, user: kept.get((service, user)))
    monkeypatch.setitem(sys.modules, "keyring", fake)
    where = ja.save_login(ja.settings(), "acme.wd5.myworkdayjobs.com", "alex@example.com", "S3cret-Pass")
    assert where == "Windows Credential Manager" and kept[("JobPilot:acme.wd5.myworkdayjobs.com", "alex@example.com")] == "S3cret-Pass"
    row = [c.value for c in load_workbook(jp.TRACKER_NAME)["Accounts"][2]]
    assert row[:4] == ["acme.wd5.myworkdayjobs.com", "alex@example.com", None, "Windows Credential Manager"]   # no password in the file
    jp.SETTINGS["apply"]["password_store"] = "tracker"                       # your choice: plain text in the tracker
    ja.save_login(ja.settings(), "acme.wd5.myworkdayjobs.com", "alex@example.com", "S3cret-Pass")
    assert load_workbook(jp.TRACKER_NAME)["Accounts"].cell(2, 3).value == "S3cret-Pass"


def test_addresses_and_site_names(jp):
    assert ja.site_name("https://job-boards.greenhouse.io/acme/jobs/1") == "greenhouse"
    assert ja.site_name("https://acme.wd5.myworkdayjobs.com/en-US/careers/job/1") == "workday"
    assert ja.site_name("https://www.linkedin.com/jobs/view/1") == ""
    assert ja.apply_address("https://jobs.lever.co/acme/abc-123") == "https://jobs.lever.co/acme/abc-123/apply"
    assert ja.apply_address("https://www.linkedin.com/jobs/view/1", {"apply_url": "https://jobs.lever.co/acme/x"}) == "https://jobs.lever.co/acme/x/apply"
    assert ja.apply_address("https://jobs.ashbyhq.com/acme/abc?src=x") == "https://jobs.ashbyhq.com/acme/abc/application"


def test_linkedin_job_is_looked_up_on_the_employers_own_board(jp, monkeypatch):
    import jobpilot_search as js
    asked = []

    def http_get(url, as_json=True, timeout=30):
        asked.append(url)
        if url == "https://boards-api.greenhouse.io/v1/boards/examplecorp/jobs":
            return {"jobs": [{"title": "Staff Accountant", "absolute_url": "https://job-boards.greenhouse.io/examplecorp/jobs/1"},
                             {"title": "Senior SDET (Remote, US)", "absolute_url": "https://job-boards.greenhouse.io/examplecorp/jobs/2"}]}
        raise ConnectionError("404")

    monkeypatch.setattr(js, "http_get", http_get)
    assert ja.company_slugs("Example Corp, Inc.") == ["example"]
    assert ja.company_slugs("Acme Health Systems (AHS)") == ["acmehealthsystems", "acme-health-systems", "acme"]
    data = {"company": "ExampleCorp Technologies Inc", "job_title": "Senior SDET"}
    assert ja.apply_address("https://www.linkedin.com/jobs/view/senior-sdet-at-examplecorp-1", data) == "https://job-boards.greenhouse.io/examplecorp/jobs/2"
    assert data["apply_found"] == 'Greenhouse board "examplecorp"'
    # a different job at the same company is not mistaken for it
    assert ja.apply_address("https://www.linkedin.com/jobs/view/2", {"company": "ExampleCorp", "job_title": "Engineering Manager, Payments"}) == ""


def test_link_option_keeps_the_employers_page_for_the_application(jp, run, world, monkeypatch):
    seen = {}
    monkeypatch.setattr(ja, "run_apply", lambda folders, **kw: seen.update(folders=folders) or [])
    run("apply", str(world["form"]), "--link", "https://jobs.lever.co/acme/abc")
    assert json.loads((world["form"] / "content.json").read_text())["apply_url"] == "https://jobs.lever.co/acme/abc"


def test_apply_links_worklist_takes_the_pages_you_paste(jp, world, monkeypatch, capsys):
    real_site = ja.site_name
    monkeypatch.setattr(ja, "find_employer_posting", lambda company, title: ("", ""))
    # a job whose posting is on a board that hides its Apply link (like LinkedIn)
    hidden = world["make"]("2026-12-10_Hidden_Co_SDET", "/form/7")
    content = json.loads((hidden / "content.json").read_text())
    (hidden / "content.json").write_text(json.dumps({**content, "company": "Hidden Co",
                                                     "source": "https://www.linkedin.com/jobs/view/senior-sdet-at-hidden-co-1"}))
    monkeypatch.setattr(ja, "site_name", lambda url: "" if "linkedin.com" in url else real_site(url))
    out = ja.run_apply([hidden])[0]
    assert out["status"] == "Needs you" and "needs the employer's application page" in out["detail"]
    assert "need the employer's application page" in capsys.readouterr().out

    book = load_workbook(ja.links_file())
    ws = book.active
    head = [c.value for c in ws[1]]
    assert head == ["Company", "Job Title", "Posting", "Apply Link", "Result", "Details", "Folder"]
    assert ws.cell(2, 1).value == "Hidden Co" and ws.cell(2, 3).hyperlink.target.startswith("https://www.linkedin.com/jobs/view/")
    assert not ws.cell(2, 4).value and "paste" in ws.cell(2, 6).value
    ws.cell(2, 4, world["site"]["url"] + "/form/7")                         # you paste the employer's page
    book.save(ja.links_file())

    ja.run_apply([hidden], submit=True)                                     # stops at the unanswered question, on the right page
    answer_everything(jp)
    out = ja.run_apply([hidden], submit=True)[0]
    assert out["status"] == "Submitted" and world["site"]["records"][0]["first"] == "Alex"
    ws = load_workbook(ja.links_file()).active
    assert ws.cell(2, 4).value == world["site"]["url"] + "/form/7" and ws.cell(2, 5).value == "Submitted"   # your link is kept


# --- LinkedIn: Easy Apply, signed in as you ----------------------------------------------------------
@pytest.fixture
def linkedin(jp, world, monkeypatch):
    """A stand-in LinkedIn (/li/...) and a browser profile that counts as signed in."""
    monkeypatch.setattr(ja, "is_linkedin", lambda url: "/li/" in str(url))
    monkeypatch.setattr(ja, "find_employer_posting", lambda company, title: ("", ""))
    jp.SETTINGS["apply"]["linkedin"] = {"pause_seconds": [0, 0]}
    ja.linkedin_dir().mkdir(parents=True, exist_ok=True)
    (ja.linkedin_dir() / "signed_in.txt").write_text("now")
    return world["make"]("2026-12-17_Example_Corp_Easy", "/li/easy/4502145853")


def test_easy_apply_asks_you_for_answers_it_does_not_have(jp, world, linkedin):
    out = ja.run_apply([linkedin], submit=True)[0]
    assert out["status"] == "Needs you" and "years of work experience do you have with Playwright" in out["detail"]
    assert [r for r in world["site"]["records"] if r.get("easy")] == []         # nothing was sent
    waiting = ja.load_questions()["how many years of work experience do you have with playwright"]
    assert waiting["answer"] == "" and waiting["required"]


def test_easy_apply_review_then_send(jp, world, linkedin, capsys):
    jp.SETTINGS["apply"]["answers"]["experience do you have with Playwright"] = "4"
    out = ja.run_apply([linkedin])[0]                                            # review: filled in, saved as a draft
    assert out["status"] == "Ready for review" and (linkedin / ja.PICTURE).exists()
    assert world["site"]["records"] == [{"draft": True}]
    world["site"]["records"].clear()

    out = ja.run_apply([linkedin], submit=True)[0]
    assert out["status"] == "Submitted" and out["detail"] == "sent with LinkedIn Easy Apply"
    sent = world["site"]["records"][0]
    assert (sent["email"], sent["cc"], sent["phone"]) == ("alex@example.com", "United States (+1)", "555-0100")
    assert sent["resume"] == "Alex_Morgan_Resume.pdf" and (sent["years"], sent["auth"]) == ("4", "Yes")
    assert sent["follow"] is False                                               # "Follow company" is unticked
    assert ja.linkedin_today() == 1


def test_easy_apply_stops_at_the_daily_limit(jp, world, linkedin):
    jp.SETTINGS["apply"]["answers"]["experience do you have with Playwright"] = "4"
    jp.SETTINGS["apply"]["linkedin"]["max_per_day"] = 1
    ja.linkedin_today(add=1)
    out = ja.run_apply([linkedin], submit=True)[0]
    assert out["status"] == "Needs you" and "today's limit of 1" in out["detail"] and world["site"]["records"] == []


def test_a_wrong_answer_linkedin_refuses_is_reported(jp, world, linkedin):
    jp.SETTINGS["apply"]["answers"]["experience do you have with Playwright"] = "four years"
    out = ja.run_apply([linkedin], submit=True)[0]
    assert out["status"] == "Needs you" and "Enter a whole number" in out["detail"]


def test_linkedin_posting_with_an_outside_apply_button_is_followed_to_the_employer(jp, world, linkedin):
    outside = world["make"]("2026-12-17_Outside_Co_QA", "/li/outside/1")
    out = ja.run_apply([outside])[0]                                             # no pasting of links needed
    assert json.loads((outside / "content.json").read_text())["apply_url"].endswith("/form/55")
    assert out["site"] == "greenhouse" and out["status"] == "Needs you" and "Why do you want to work" in out["detail"]


def test_without_your_linkedin_sign_in_nothing_is_opened(jp, world, linkedin, capsys):
    (ja.linkedin_dir() / "signed_in.txt").unlink()
    out = ja.run_apply([linkedin], submit=True)[0]
    assert out["status"] == "Needs you" and "jobpilot apply --linkedin-login" in capsys.readouterr().out


# --- job links instead of folders: the application is created first --------------------------------------
def test_job_links_get_an_application_first_then_are_applied_to(jp, run, world, monkeypatch, capsys):
    link_new, link_old = world["site"]["url"] + "/form/21", world["site"]["url"] + "/form/1"
    made, applied = [], {}

    def fake_tailor(args):                                                   # stands in for the real tailoring
        made.extend(args.job)
        assert (args.force, args.ignore_fit, args.paste) == (False, False, False)   # same rules as jobpilot tailor
        for n, link in enumerate(args.job):
            if "not-a-fit" not in link:
                world["make"](f"2026-12-17_New_Co_{n}", link.replace(world["site"]["url"], ""))

    monkeypatch.setattr(jp, "cmd_tailor", fake_tailor)
    monkeypatch.setattr(ja, "run_apply", lambda folders, **kw: applied.update(folders=[f.name for f in folders], **kw) or [])
    Path("jobs.txt").write_text(f"# today's list\n{link_new}\n{link_old}\n{world['site']['url']}/form/not-a-fit\n")
    run("apply", "jobs.txt", "--submit")
    assert made == [link_new, world["site"]["url"] + "/form/not-a-fit"]      # the one with an application is not redone
    assert applied["folders"] == ["2026-12-17_New_Co_0", "2026-12-10_Example_Corp_Senior_SDET"] and applied["submit"] is True
    out = capsys.readouterr().out
    assert "2 of 3 job(s) have no application yet" in out and "No application for" in out

    applied.clear(); made.clear()
    run("apply", link_old)                                                   # a single link works the same way
    assert made == [] and applied["folders"] == ["2026-12-10_Example_Corp_Senior_SDET"]
    with pytest.raises(SystemExit, match="Not an application folder, a job link or a list file"):
        run("apply", "no-such-thing")
