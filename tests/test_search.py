"""jobpilot search: several sites, one list, no duplicates, posting and company checks, applications, schedule."""
import json
from datetime import date, timedelta
from pathlib import Path

import pytest
from openpyxl import load_workbook

import jobpilot_search as js
from test_config import configure

TODAY = date.today()
LONG = ("Senior SDET at Example Corp. Build Playwright and REST API test automation in CI/CD with SQL checks. " * 8)


def iso(days_ago):
    return (TODAY - timedelta(days=days_ago)).isoformat() + "T09:00:00"


def linkedin_card(job_id, title, company, place, days_ago):
    return (f'<li><div class="base-card"><a class="base-card__full-link" '
            f'href="https://www.linkedin.com/jobs/view/{title.lower().replace(" ", "-")}-at-x-{job_id}?trk=abc"></a>'
            f'<h3 class="base-search-card__title">{title}</h3><h4 class="base-search-card__subtitle">{company}</h4>'
            f'<span class="job-search-card__location">{place}</span>'
            f'<time datetime="{(TODAY - timedelta(days=days_ago)).isoformat()}"></time></div></li>')


@pytest.fixture
def sites(jp, monkeypatch, fake_model):
    """Fake job sites. Change the dict in a test to change what a site returns.
    The resume match (the job analysis) answers with the test analysis, for the job it was given."""
    def analyze(base_resume, text, rules):
        first, second = text.splitlines()[:2]
        title, _, company = first.partition(" at ")
        fake_model.calls.append("ANALYZE_PROMPT")
        return {**json.loads(json.dumps(fake_model.analysis)), "company": company, "job_title": title,
                "job_location": second.replace("Location: ", ""), "job_description_raw": text}

    monkeypatch.setattr(jp, "analyze_job", analyze)
    monkeypatch.setattr(js, "posting_text",
                        lambda j: f"{j['title']} at {j['company']}\nLocation: {j['location']}\n\n{j['text']}")
    data = {
        "linkedin": linkedin_card(4000000001, "Senior SDET", "Example Corp", "Remote (US)", 1)
        + linkedin_card(4000000002, "QA Automation Engineer", "Northwind Health", "Dallas, TX", 3)
        + linkedin_card(4000000003, "QA Manager", "Contoso", "Austin, TX", 1)
        + linkedin_card(4000000004, "Senior SDET", "Old Corp", "Remote", 20),
        "remotive": {"jobs": [
            {"title": "Senior SDET", "company_name": "Example Corp", "url": "https://remotive.com/remote-jobs/qa/senior-sdet-1",
             "publication_date": iso(2), "candidate_required_location": "USA", "description": f"<p>{LONG}</p>"},
            {"title": "QA Engineer", "company_name": "Berlin GmbH", "url": "https://remotive.com/remote-jobs/qa/qa-2",
             "publication_date": iso(1), "candidate_required_location": "Germany", "description": LONG},
            {"title": "Test Automation Engineer", "company_name": "Fabrikam", "url": "https://remotive.com/remote-jobs/qa/tae-3",
             "publication_date": iso(1), "candidate_required_location": "Worldwide", "description": LONG}]},
    }
    pages = {}  # url -> ("open" | "closed" | "unknown", text)

    def http_get(url, as_json=True, timeout=30):
        if "linkedin.com" in url:
            return data["linkedin"] if "start=0" in url else ""
        if "remotive.com" in url:
            return data["remotive"]
        raise ConnectionError("site is down")

    monkeypatch.setattr(js, "http_get", http_get)
    monkeypatch.setattr(js, "fetch_posting", lambda url: pages.get(url, ("open", LONG)))
    monkeypatch.setattr(js.time, "sleep", lambda s: None)
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin", "remotive", "remoteok"],
                              "auto_create": False})
    return data, pages


def history():
    return json.loads(js.state_path().read_text(encoding="utf-8"))


def by_company():
    return {v["company"]: v for v in history().values()}


# --- small pieces -----------------------------------------------------------------------------------
@pytest.mark.parametrize("value, expected", [
    ("2026-11-20T10:00:00Z", date(2026, 11, 20)), ("2026-11-20", date(2026, 11, 20)),
    (1795000000, date(2026, 11, 18)), (1795000000000, date(2026, 11, 18)), ("", None), ("soon", None)])
def test_parse_date(jp, value, expected):
    assert js.parse_date(value) == expected


@pytest.mark.parametrize("title, fits", [
    ("Senior SDET", True), ("QA Automation Engineer", True), ("Software Engineer in Test", True),
    ("QA Manager", False), ("Director of Quality", False), ("Hardware Test Technician", False),
    ("Backend Engineer", False), ("QA Intern", False)])
def test_title_fits(jp, title, fits):
    assert js.title_fits(title, js.settings()) is fits


def entry(**kw):
    base = dict(source="LinkedIn", title="Senior SDET", company="Example Corp", url="https://x.example/1",
                posted=TODAY, location="Remote", description="", pay="")
    return {**base, **kw}


def test_same_job_on_two_sites_is_merged(jp):
    merged = js.merge([entry(url="https://www.linkedin.com/jobs/view/4000000001/", location="Remote (US)"),
                       entry(source="Remotive", url="https://remotive.com/jobs/1", location="Remote", description=LONG),
                       entry(source="LinkedIn", url="https://www.linkedin.com/jobs/view/4000000001/?trk=x"),
                       entry(company="Other Corp", url="https://x.example/2")])
    assert len(merged) == 2
    first = merged[0]
    assert first["sources"] == ["LinkedIn", "Remotive"] and first["also_on"] == ["https://remotive.com/jobs/1"]
    assert first["description"] == LONG          # the fuller text is kept


def test_same_title_in_another_city_is_a_different_job(jp):
    assert len(js.merge([entry(location="Dallas, TX"), entry(url="https://x.example/9", location="Austin, TX")])) == 2


@pytest.mark.parametrize("text, verdict", [
    (LONG, "OK"),
    (LONG + " Contact the hiring manager on Telegram.", "Check"),
    (LONG + " Message us on WhatsApp. A registration fee of $50 applies.", "Suspicious"),
    (LONG + " To apply send your resume to hr.dept@gmail.com and send your SSN.", "Suspicious")])
def test_company_check(jp, text, verdict):
    assert js.company_check({**entry(), "sources": ["LinkedIn"]}, text)[0] == verdict


def test_hidden_company_needs_a_look(jp):
    assert js.company_check({**entry(company="Confidential"), "sources": ["LinkedIn"]}, LONG)[0] == "Check"


# --- a whole search ----------------------------------------------------------------------------------
def test_search_lists_new_jobs_in_excel(jp, sites, capsys):
    result = js.run_search()
    out = capsys.readouterr().out
    assert "remoteok" in out and "failed" in out          # one site down does not stop the search
    assert result["found"] == 7 and result["new"] == 3    # Example (2 sites -> 1), Northwind, Fabrikam
    assert result["left_out"] == {"title does not fit": 1, "too old": 1, "outside your area": 1}
    rows = by_company()
    assert set(rows) == {"Example Corp", "Northwind Health", "Fabrikam"}
    assert rows["Example Corp"]["sources"] == ["LinkedIn", "Remotive"]
    ws = load_workbook(result["workbook"])["Jobs Found"]
    header = [c.value for c in ws[1]]
    table = [{h: c for h, c in zip(header, row)} for row in ws.iter_rows(min_row=2)]
    assert len(table) == 3
    example = next(r for r in table if r["Company"].value == "Example Corp")
    assert example["Job Link"].hyperlink.target.startswith("https://www.linkedin.com/jobs/view/")
    assert example["Also Listed At"].hyperlink.target == "https://remotive.com/remote-jobs/qa/senior-sdet-1"
    assert example["Posting"].value == "Open" and example["Company Check"].value == "OK"
    assert example["Fit %"].value == 88 and "Core Playwright" in example["Details"].value   # matched to the resume
    assert example["Age (days)"].value == 2 or example["Age (days)"].value == 1


def test_jobs_already_in_the_tracker_are_not_listed(jp, sites, fake_model, job_file, run):
    run("tailor", job_file)                               # Example Corp, Senior QA Automation Engineer
    data, _ = sites
    data["linkedin"] += linkedin_card(4000000009, "Senior QA Automation Engineer", "Example Corp", "Remote (US)", 1)
    js.run_search()
    titles = {(v["company"], v["title"]) for v in history().values()}
    assert ("Example Corp", "Senior QA Automation Engineer") not in titles
    assert ("Example Corp", "Senior SDET") in titles      # a different job at the same company is still listed


def test_second_search_lists_nothing_twice(jp, sites, capsys):
    js.run_search()
    capsys.readouterr()
    result = js.run_search()
    assert result["new"] == 0 and "3 listed by an earlier search" in capsys.readouterr().out
    assert len(history()) == 3


def test_closed_and_suspicious_postings_are_not_created(jp, sites, fake_model):
    _, pages = sites
    pages["https://www.linkedin.com/jobs/view/qa-automation-engineer-at-x-4000000002"] = ("closed", "No longer accepting applications")
    pages["https://remotive.com/remote-jobs/qa/tae-3"] = ("open", LONG + " Chat with us on WhatsApp; pay the training fee first.")
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin", "remotive"], "auto_create": True})
    result = js.run_search()
    rows = by_company()
    assert rows["Northwind Health"]["action"] == "Closed"
    assert rows["Fabrikam"]["action"] == "Suspicious"
    assert rows["Example Corp"]["action"] == "Created" and result["created"] == 1
    # only the good one is matched and created, and its analysis is used again, not repeated
    assert fake_model.calls == ["ANALYZE_PROMPT", "RESUME_PROMPT", "COVER_LETTER_PROMPT"]
    wb = load_workbook(result["workbook"])
    assert [r[4] for r in wb["Jobs Found"].iter_rows(min_row=2, values_only=True)] == ["Example Corp"]
    assert {r[4] for r in wb["Not Matched to Resume"].iter_rows(min_row=2, values_only=True)} == {"Northwind Health", "Fabrikam"}


def test_closed_on_one_site_but_open_on_the_other(jp, sites):
    _, pages = sites
    pages["https://www.linkedin.com/jobs/view/senior-sdet-at-x-4000000001"] = ("closed", "")
    js.run_search()
    example = by_company()["Example Corp"]
    assert example["posting"] == "Open" and example["url"] == "https://remotive.com/remote-jobs/qa/senior-sdet-1"


def test_created_applications_go_through_the_normal_checks(jp, sites, fake_model):
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin", "remotive"], "auto_create": True})
    fake_model.analysis["fit"] = {"score": 30, "blockers": [], "reason": "Mostly hardware."}
    result = js.run_search()
    assert result["created"] == 0 and result["not_matching"] == 3
    assert history() == {}                                # nothing that fails the match reaches the list
    assert "Mostly hardware." in Path("applications/skipped_not_a_fit.csv").read_text(encoding="utf-8-sig")
    fake_model.calls.clear()
    again = js.run_search()                               # and they are not matched (paid for) a second time
    assert fake_model.calls == [] and again["new"] == 0


def test_created_application_keeps_the_link_and_is_not_repeated(jp, sites, fake_model):
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin"], "auto_create": True,
                              "max_applications_per_run": 1})
    first = js.run_search()
    assert first["created"] == 1
    waiting = [v for v in history().values() if v["action"] == "New"]
    assert len(waiting) == 1 and "limit" in waiting[0]["detail"]
    [folder] = [p for p in Path("applications").glob("*") if p.is_dir() and not p.name.startswith("_")]
    content = json.loads((folder / "content.json").read_text(encoding="utf-8"))
    assert content["source"].startswith("https://www.linkedin.com/jobs/view/")
    second = js.run_search()                              # the waiting job is created on the next run
    assert second["created"] == 1 and second["new"] == 0
    assert all(v["action"] == "Created" for v in history().values())
    third = js.run_search()
    assert third["created"] == 0


def test_list_only_creates_nothing(jp, sites, fake_model):
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin"], "auto_create": True})
    js.run_search(list_only=True)
    assert fake_model.calls == ["ANALYZE_PROMPT", "ANALYZE_PROMPT"]      # matched to the resume, nothing written
    assert {v["action"] for v in history().values()} == {"New"} and all(v["fit"] == 88 for v in history().values())


def test_citizenship_requirement_is_skipped_without_a_model_call(jp, sites, fake_model):
    _, pages = sites
    for card in ("senior-sdet-at-x-4000000001", "qa-automation-engineer-at-x-4000000002"):
        pages[f"https://www.linkedin.com/jobs/view/{card}"] = ("open", LONG + " Must be a U.S. citizen.")
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin"], "auto_create": True},
              conditions={"skip_if_requires": ["citizenship"]})
    js.run_search()
    assert fake_model.calls == [] and history() == {}
    assert "requires U.S. citizenship" in Path("applications/skipped_not_a_fit.csv").read_text(encoding="utf-8-sig")


def test_search_command_and_settings(jp, sites, run, capsys):
    run("search", "--list-only")
    assert "Jobs from this search" in capsys.readouterr().out
    run("settings")
    assert "[job_search]" in capsys.readouterr().out


# --- schedule -----------------------------------------------------------------------------------------
def test_schedule_times_are_cleaned(jp):
    assert js.schedule_times({"schedule_times": ["8:00", "13:30", "25:00", "noon", "13:30"]}) == ["08:00", "13:30"]


def test_schedule_on_windows_creates_one_task_per_time(jp, monkeypatch, capsys):
    calls = []

    class Done:
        returncode, stdout, stderr = 0, '"\\JobPilot Search 1","N/A","Ready"\n', ""

    monkeypatch.setattr(js.sys, "platform", "win32")
    monkeypatch.setattr(js.subprocess, "run", lambda cmd, **kw: calls.append(cmd) or Done())
    configure(jp, job_search={"schedule_times": ["08:00", "18:00"]})
    assert js.schedule() == ["08:00", "18:00"]
    created = [c for c in calls if "/Create" in c]
    assert [c[c.index("/ST") + 1] for c in created] == ["08:00", "18:00"]
    assert any("/Delete" in c for c in calls)             # old tasks are replaced, not doubled
    runner = Path("jobpilot_search_task.bat").read_text(encoding="utf-8")
    assert " search >> " in runner and "cd /d" in runner
    assert "every day at 08:00, 18:00" in capsys.readouterr().out


def test_schedule_elsewhere_prints_crontab_lines(jp, monkeypatch, capsys):
    monkeypatch.setattr(js.sys, "platform", "linux")
    js.schedule()
    out = capsys.readouterr().out
    assert "crontab" in out and out.count(" search >> ") == 3


# --- where: your area plus remote ----------------------------------------------------------------------
DFW = {"center": "Dallas-Fort Worth Metroplex", "radius_miles": 40, "places": ["Dallas", "Plano", "Arlington", "Fort Worth"],
       "states": ["TX", "Texas"]}


@pytest.mark.parametrize("location, source, kind, kept", [
    ("Plano, TX", "The Muse", "", True),                 # a city in your list
    ("Arlington, VA", "The Muse", "", False),            # same city name, another state
    ("Austin, TX", "The Muse", "", False),               # Texas, but outside your area
    ("Southlake, TX", "LinkedIn", "local", True),        # the site's own 40-mile search found it
    ("United States", "LinkedIn", "remote", True),       # from the remote search
    ("Remote - US", "Greenhouse", "", True),
    ("New York, NY", "Greenhouse", "", False),
    ("USA", "Remotive", "", True),
    ("Germany", "Remotive", "", False)])
def test_local_area_or_remote(jp, location, source, kind, kept):
    configure(jp, job_search={"local_area": DFW, "include_remote": True})
    assert js.place_ok(entry(location=location, source=source, kind=kind), js.settings()) is kept


def test_remote_can_be_switched_off(jp):
    configure(jp, job_search={"local_area": DFW, "include_remote": False})
    cfg = js.settings()
    assert not js.place_ok(entry(location="United States", kind="remote"), cfg)
    assert js.place_ok(entry(location="Dallas, TX"), cfg)


def test_linkedin_searches_your_area_and_remote(jp, sites, monkeypatch):
    urls = []
    real = js.http_get
    monkeypatch.setattr(js, "http_get", lambda url, **kw: urls.append(url) or real(url, **kw))
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin"], "auto_create": False,
                              "local_area": DFW, "include_remote": True})
    js.run_search(list_only=True)
    first_pages = [u for u in urls if "start=0" in u]
    assert any("Dallas-Fort+Worth+Metroplex" in u and "distance=40" in u for u in first_pages)
    assert any("United+States" in u and "f_WT=2" in u for u in first_pages)


def test_without_an_area_the_old_settings_still_work(jp):
    configure(jp, job_search={"locations": ["United States"], "remote_only": True})
    cfg = js.settings()
    assert js.place_ok(entry(location="Remote"), cfg) and not js.place_ok(entry(location="Boston, MA", source="The Muse"), cfg)


def test_waiting_jobs_are_judged_again_when_the_area_changes(jp, sites, fake_model):
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin"], "auto_create": True})
    js.run_search(list_only=True)                         # nationwide: Example (Remote) and Northwind (Dallas) wait
    assert len(history()) == 2
    fake_model.calls.clear()
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": [], "auto_create": True, "include_remote": False,
                              "local_area": {"center": "Seattle, WA", "radius_miles": 40, "places": ["Seattle"]}})
    result = js.run_search()
    assert result["created"] == 0 and fake_model.calls == [] and history() == {}


def test_posting_that_cannot_be_opened_is_kept_apart(jp, sites, fake_model):
    _, pages = sites
    pages["https://www.linkedin.com/jobs/view/qa-automation-engineer-at-x-4000000002"] = ("unknown", "")
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin"], "auto_create": True})
    result = js.run_search()
    rows = by_company()
    assert rows["Northwind Health"]["action"] == "Not checked" and rows["Example Corp"]["action"] == "Created"
    wb = load_workbook(result["workbook"])
    assert [r[4] for r in wb["Not Matched to Resume"].iter_rows(min_row=2, values_only=True)] == ["Northwind Health"]


def test_only_so_many_matches_per_search(jp, sites, fake_model):
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin", "remotive"], "auto_create": False,
                              "max_checks_per_run": 2})
    first = js.run_search()
    assert fake_model.calls.count("ANALYZE_PROMPT") == 2 and len(history()) == 2
    second = js.run_search()                              # the third one is matched by the next search
    assert second["new"] == 1 and len(history()) == 3


def test_matching_can_be_switched_off(jp, sites, fake_model):
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin"], "auto_create": False,
                              "match_resume": False})
    js.run_search()
    assert fake_model.calls == [] and len(history()) == 2
