"""The browser UI (jobpilot ui): a local server with a JSON API, protected by a key built into the page."""
import json
import threading
import time
import urllib.error
import urllib.request
from pathlib import Path

import pytest

import jobpilot_ui as ui
from test_config import configure

KEY = "test-key-123"


@pytest.fixture
def server(jp):
    srv = ui.make_server(port=0, token=KEY)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    yield f"http://127.0.0.1:{srv.server_address[1]}"
    srv.shutdown()
    srv.server_close()


def call(base, path, body=None, key=KEY, headers=None):
    request = urllib.request.Request(base + path, method="POST" if body is not None else "GET",
                                     data=json.dumps(body).encode() if body is not None else None)
    if key:
        request.add_header("X-JobPilot-Key", key)
    if body is not None:
        request.add_header("Content-Type", "application/json")
    for k, v in (headers or {}).items():
        request.add_header(k, v)
    try:
        with urllib.request.urlopen(request, timeout=10) as response:
            raw = response.read()
            return response.status, (json.loads(raw) if "json" in response.headers.get("Content-Type", "") else raw)
    except urllib.error.HTTPError as err:
        raw = err.read()
        try:
            return err.code, json.loads(raw)
        except ValueError:
            return err.code, raw


# --- the page and its protection --------------------------------------------------------------------
def test_page_has_the_key_and_version(jp, server):
    status, page = call(server, "/", key=None)
    assert status == 200 and KEY.encode() in page and jp.__version__.encode() in page


def test_api_needs_the_key(jp, server):
    assert call(server, "/api/status", key=None)[0] == 403
    assert call(server, "/api/status", key="wrong")[0] == 403
    assert call(server, "/api/settings", {"model": "x"}, key=None)[0] == 403


def test_other_host_names_are_refused(jp, server):
    # e.g. a website that points its own domain name at 127.0.0.1
    assert call(server, "/", key=None, headers={"Host": "evil.example"})[0] == 403
    assert call(server, "/api/status", headers={"Host": "evil.example"})[0] == 403


def test_status(jp, server):
    status, data = call(server, "/api/status")
    assert status == 200 and data["version"] == jp.__version__ and data["base_resume_words"] > 400


# --- lists ---------------------------------------------------------------------------------------------
def test_applications_list(jp, fake_model, job_file, run, server):
    fake_model.analysis["restrictions"] = {"security_clearance": "Preferred"}
    run("tailor", job_file)
    _, apps = call(server, "/api/applications")
    [a] = apps
    assert a["company"] == "Example Corp" and a["fit"] == 88 and a["ats"] == "PASS"
    assert a["ask"] == "$137,000" and a["flags"] == "Security clearance preferred"
    assert any(f.startswith("Resume_") for f in a["files"])


def test_skipped_list(jp, fake_model, job_file, run, server):
    fake_model.analysis["fit"] = {"score": 30, "blockers": [], "reason": "Mostly hardware."}
    run("tailor", job_file)
    _, rows = call(server, "/api/skipped")
    assert rows[0]["Company"] == "Example Corp" and "Mostly hardware." in rows[0]["Reason"]


# --- settings ------------------------------------------------------------------------------------------
def test_settings_round_trip_keeps_the_hidden_key(jp, server):
    configure(jp, anthropic_api_key="sk-ant-secret")
    _, settings = call(server, "/api/settings")
    assert settings["anthropic_api_key"] == ui.MASK              # never sent to the page
    settings["conditions"]["skip_if_requires"] = ["citizenship"]
    status, result = call(server, "/api/settings", settings)
    assert status == 200 and result["problems"] == []
    saved = json.loads(jp.SETTINGS_FILE.read_text(encoding="utf-8"))
    assert saved["anthropic_api_key"] == "sk-ant-secret"
    assert saved["conditions"]["skip_if_requires"] == ["citizenship"]
    assert jp.cfg("conditions.skip_if_requires") == ["citizenship"]  # applied right away


def test_settings_problems_are_returned(jp, server):
    _, result = call(server, "/api/settings", {"documents": {"resume_format": "rtf"}})
    assert any("resume_format" in p for p in result["problems"])


# --- running commands -----------------------------------------------------------------------------------
def test_tailor_request_becomes_a_command(jp):
    argv = ui.build_command({"command": "tailor", "jobs": ["https://www.linkedin.com/jobs/view/4123456789/", " "],
                             "description": "Senior QA role at Acme",
                             "options": {"parallel": "3", "study": True, "ignore_fit": True, "force": False}})
    assert argv[:2] == ["tailor", "https://www.linkedin.com/jobs/view/4123456789/"]
    pasted = Path(argv[2])
    assert pasted.parent.name == "_pasted" and pasted.read_text(encoding="utf-8") == "Senior QA role at Acme"
    assert argv[3:] == ["--parallel", "3", "--study", "--ignore-fit"]


@pytest.mark.parametrize("request_body", [
    {"command": "rm"},
    {"command": "tailor", "jobs": []},
    {"command": "study", "folder": "../secrets"},
    {"command": "study", "folder": "no_such_application"},
])
def test_bad_requests_are_refused(jp, request_body):
    with pytest.raises(ValueError):
        ui.build_command(request_body)


def test_a_command_runs_and_streams_its_output(jp, server, monkeypatch):
    monkeypatch.setenv("ANTHROPIC_API_KEY", "sk-ant-test")
    status, run = call(server, "/api/run", {"command": "check"})
    assert status == 200
    output, offset = "", 0
    for _ in range(100):
        _, state = call(server, f"/api/run/{run['id']}?offset={offset}")
        output += "".join(state["lines"])
        offset = state["offset"]
        if state["done"]:
            break
        time.sleep(0.2)
    assert state["done"] and f"JobPilot {jp.__version__}" in output and "Connection to Claude" in output


def test_one_command_at_a_time(jp, server, monkeypatch):
    class Busy:
        def poll(self):
            return None
    monkeypatch.setattr(ui.RUNS, "current", {"id": 99, "process": Busy(), "output": [], "started": time.time()})
    status, data = call(server, "/api/run", {"command": "check"})
    assert status == 409 and "still working" in data["error"]


# --- opening and downloading files -----------------------------------------------------------------------
def test_open_and_download(jp, fake_model, job_file, run, server, monkeypatch):
    run("tailor", job_file)
    opened = []
    monkeypatch.setattr(ui.Handler, "opener", staticmethod(opened.append))
    _, [app] = call(server, "/api/applications")
    resume = next(f for f in app["files"] if f.startswith("Resume_"))
    assert call(server, "/api/open", {"folder": app["folder"], "file": resume})[0] == 200
    assert call(server, "/api/open", {"folder": app["folder"]})[0] == 200
    assert [p.name for p in opened] == [resume, app["folder"]]
    assert call(server, "/api/open", {"folder": "..", "file": "settings.json"})[0] == 404
    status, data = call(server, f"/files/{app['folder']}/{resume}?key={KEY}", key=None)
    assert status == 200 and data[:2] == b"PK"                     # a real .docx
    assert call(server, f"/files/{app['folder']}/{resume}", key=None)[0] == 404        # needs the key
    assert call(server, f"/files/..%2F..%2Fhome/base_resume.txt?key={KEY}", key=None)[0] == 404


def test_search_request_becomes_a_command(jp):
    assert ui.build_command({"command": "search"}) == ["search"]
    assert ui.build_command({"command": "followups"}) == ["followups"]
    assert ui.build_command({"command": "search", "list_only": True}) == ["search", "--list-only"]


def test_apply_requests_become_commands(jp):
    assert ui.build_command({"command": "apply", "limit": 5, "show": True}) == ["apply", "--show", "--limit", "5"]
    assert ui.build_command({"command": "apply", "submit": True, "limit": "x"}) == ["apply", "--submit"]
    assert ui.build_command({"command": "apply", "linkedin_login": True, "submit": True}) == ["apply", "--linkedin-login"]
    with pytest.raises(ValueError):
        ui.build_command({"command": "apply", "folder": "../outside"})


def test_apply_tab_lists_questions_and_saves_your_answers(jp, server):
    import jobpilot_apply as ja
    ja.note_question("How many years of work experience do you have with Playwright?", [], "Example Corp", True)
    ja.note_question("Are you a veteran?", ["Yes", "No", "Decline"], "Acme", False)
    _, state = call(server, "/api/apply")
    assert state["linkedin_signed_in"] is False and state["sent_today"] == 0
    first = state["questions"][0]
    assert first["question"].startswith("How many years") and first["required"] and first["asked_by"] == ["Example Corp"]
    status, result = call(server, "/api/questions", {"answers": {first["key"]: " 4 ", "not a question": "x"}})
    assert status == 200 and result["saved"] == 1
    assert ja.load_questions()[first["key"]]["answer"] == "4"
    _, state = call(server, "/api/apply")
    assert state["questions"][-1]["answer"] == "4"                       # answered ones go to the bottom
    assert call(server, "/api/apply", key="wrong")[0] == 403


def test_apply_tab_works_in_a_browser(jp, server):
    sync_api = pytest.importorskip("playwright.sync_api")
    import jobpilot_apply as ja
    ja.note_question("Why do you want to work here?", [], "Example Corp", True)
    errors = []
    with sync_api.sync_playwright() as pw:
        try:
            browser = pw.chromium.launch(channel="chrome", headless=True, args=["--no-sandbox"])
        except Exception:
            browser = pw.chromium.launch(headless=True, args=["--no-sandbox"])
        page = browser.new_page()
        page.on("pageerror", lambda e: errors.append(str(e)))
        page.goto(server)
        page.click('nav button[data-tab="apply"]')
        page.wait_for_selector("#questions input")
        assert "not signed in" in page.inner_text("#li-state") and "1 unanswered" in page.inner_text("#questions-count")
        page.fill("#questions input", "Because of the platform work.")
        page.click("#save-answers")
        page.locator("#questions-count", has_text="0 unanswered").wait_for()
        browser.close()
    assert errors == [] and ja.load_questions()["why do you want to work here"]["answer"] == "Because of the platform work."


def test_apply_request_with_job_links(jp):
    assert ui.build_command({"command": "apply", "jobs": ["https://www.linkedin.com/jobs/view/1/", " "], "submit": True}) \
        == ["apply", "https://www.linkedin.com/jobs/view/1/", "--submit"]
    with pytest.raises(ValueError, match="Job links"):
        ui.build_command({"command": "apply", "jobs": ["--force"]})
