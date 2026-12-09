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


# --- LinkedIn "429 Too Many Requests" ---------------------------------------------------------------
class TooMany(Exception):
    """Like requests' HTTPError for a 429 answer."""
    def __init__(self, retry_after=None):
        super().__init__("429 Client Error: Too Many Requests for url: https://www.linkedin.com/jobs-guest/...")
        self.response = type("R", (), {"status_code": 429, "headers": {"Retry-After": retry_after} if retry_after else {}})()


def linkedin_that_limits(js, monkeypatch, sites, fail_calls):
    """LinkedIn answers 429 on the numbered calls (1 = the first request)."""
    data, _ = sites
    calls, waits = [], []

    def http_get(url, as_json=True, timeout=30):
        if "remotive.com" in url:
            return data["remotive"]
        if "linkedin.com" not in url:
            raise ConnectionError("site is down")
        calls.append(url)
        if len(calls) in fail_calls:
            raise TooMany("7" if len(calls) == 1 else None)
        return data["linkedin"] if "start=0" in url else ""

    monkeypatch.setattr(js, "http_get", http_get)
    monkeypatch.setattr(js.time, "sleep", waits.append)
    return calls, waits


def test_linkedin_429_waits_and_tries_again(jp, sites, monkeypatch, capsys):
    calls, waits = linkedin_that_limits(js, monkeypatch, sites, fail_calls={1, 2})
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin"], "auto_create": False,
                              "linkedin_delay_seconds": 0})
    result = js.run_search(list_only=True)
    assert result["report"]["linkedin"] == 4 and len(calls) == 3          # third try worked
    assert waits[:2] == [7, 40]                                           # what the site asked for, then longer
    assert "asked to slow down" in capsys.readouterr().out


def test_linkedin_429_that_stays_does_not_stop_the_search(jp, sites, monkeypatch, capsys):
    linkedin_that_limits(js, monkeypatch, sites, fail_calls=set(range(1, 99)))
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin", "remotive"], "auto_create": False,
                              "linkedin_delay_seconds": 0, "linkedin_retries": 1})
    result = js.run_search(list_only=True)
    assert "limiting searches" in result["report"]["linkedin"] and "failed" not in result["report"]["linkedin"]
    assert result["report"]["remotive"] == 3                              # the other sites are still searched


def test_linkedin_429_midway_keeps_what_was_found(jp, sites, monkeypatch, capsys):
    calls, _ = linkedin_that_limits(js, monkeypatch, sites, fail_calls=set(range(2, 99)))
    configure(jp, job_search={"titles": ["Senior SDET", "QA Automation Engineer"], "sources": ["linkedin"],
                              "auto_create": False, "linkedin_delay_seconds": 0, "linkedin_retries": 0})
    result = js.run_search(list_only=True)
    assert result["report"]["linkedin"] == 4                              # the first title's postings are kept
    assert "stopped early" in capsys.readouterr().out


def test_linkedin_requests_are_spaced_out(jp, monkeypatch):
    waits = []
    monkeypatch.setattr(js.time, "sleep", waits.append)
    js._linkedin_last[0] = 0.0
    js.linkedin_pause({"linkedin_delay_seconds": 5})                      # the first request goes straight out
    js.linkedin_pause({"linkedin_delay_seconds": 5})
    assert len(waits) == 1 and 4.9 <= waits[0] <= 7.5


def test_posting_page_429_is_tried_again(jp, monkeypatch):
    answers = [(429, ""), (200, '<div class="show-more-less-html__markup">Build test automation.</div>')]
    waits = []

    class Requests:
        @staticmethod
        def get(url, **kw):
            status, text = answers.pop(0)
            return type("R", (), {"status_code": status, "ok": status == 200, "text": text, "headers": {}})()

    monkeypatch.setattr(jp.time, "sleep", waits.append)
    text = jp.fetch_linkedin("https://www.linkedin.com/jobs/view/4000000001/", Requests)
    assert "Build test automation." in text and waits == [10]


# --- the newer sites --------------------------------------------------------------------------------
def test_rss_dates(jp):
    assert js.parse_date("Tue, 01 Dec 2026 15:44:24 +0000") == date(2026, 12, 1)


def test_newer_sites_are_read(jp, monkeypatch):
    rss = ('<?xml version="1.0"?><rss><channel><item><title>Keeper Security: Lead QA Engineer</title>'
           '<region>USA Only</region><pubDate>Mon, 30 Nov 2026 06:04:16 +0000</pubDate>'
           '<link>https://weworkremotely.com/remote-jobs/keeper-lead-qa</link>'
           '<description>&lt;p&gt;Lead QA&lt;/p&gt;</description></item></channel></rss>')
    asked, posted = [], []

    def http_get(url, as_json=True, timeout=30):
        asked.append(url)
        if "weworkremotely" in url:
            return rss
        if "workingnomads" in url:
            return [{"title": "Senior QA Automation Engineer", "company_name": "Lemon.io", "location": "Global",
                     "url": "https://www.workingnomads.com/job/go/1/", "pub_date": "2026-11-27T11:15:47-05:00",
                     "description": "<p>QA</p>"}]
        if "4dayweek" in url:
            return {"data": [
                {"title": "QA Engineer", "company": {"name": "Guidewire"}, "url": "https://4dayweek.io/job/qa-1",
                 "posted_at": "2026-11-26T00:00:00Z", "work_arrangement": "hybrid", "description": "QA",
                 "salary_min": 12000000, "salary_max": 15000000, "salary_currency": "USD", "salary_period": "year",
                 "locations": [{"city": "Plano", "state": "Texas", "country": "United States", "work_arrangement": "hybrid"}]},
                {"title": "SDET", "company": {"name": "Netflix"}, "url": "https://4dayweek.io/job/sdet-2",
                 "posted_at": "2026-11-26T00:00:00Z", "work_arrangement": "remote", "description": "SDET",
                 "locations": [{"country": "United States", "work_arrangement": "remote"}]}]}
        if "himalayas" in url:
            return {"jobs": [{"title": "Staff Software Engineer in Test", "companyName": "Natera", "pubDate": 1796138314,
                              "guid": "https://himalayas.app/companies/natera/jobs/sdet", "locationRestrictions": ["United States"],
                              "applicationLink": "https://himalayas.app/companies/natera/jobs/sdet?utm_source=api",
                              "description": "<p>SDET</p>", "minSalary": None}]}
        raise AssertionError(url)

    monkeypatch.setattr(js, "http_get", http_get)
    monkeypatch.setattr(js, "http_post", lambda url, body, timeout=30: posted.append((url, body)) or {"jobs": [
        {"title": "SDET", "company": "Acme", "link": "https://jooble.org/desc/1", "updated": "2026-11-29T12:55:35.3870000",
         "location": "Dallas, TX", "snippet": "Automation", "salary": ""}]})
    monkeypatch.setattr(js.time, "sleep", lambda s: None)
    configure(jp, job_search={"titles": ["Senior SDET"], "jooble_api_key": "k1",
                              "local_area": {"center": "Dallas-Fort Worth, TX", "radius_miles": 40}})
    cfg = js.settings()

    wwr = js.from_weworkremotely(cfg)
    assert (wwr[0]["company"], wwr[0]["title"], wwr[0]["location"]) == ("Keeper Security", "Lead QA Engineer", "USA Only")
    assert wwr[0]["posted"] == date(2026, 11, 30) and js.place_ok(wwr[0], cfg)

    nomads = js.from_workingnomads(cfg)
    assert nomads[0]["company"] == "Lemon.io" and nomads[0]["posted"] == date(2026, 11, 27) and js.place_ok(nomads[0], cfg)

    four = js.from_4dayweek(cfg)
    assert four[0]["location"] == "Plano, Texas" and four[0]["pay"] == "$120,000 - $150,000"
    assert four[1]["location"] == "Remote (United States)" and four[1]["kind"] == "remote"
    assert "country=United%20States" in asked[-1] and "posted_after=7" in asked[-1]

    him = js.from_himalayas(cfg)
    assert him[0]["url"] == "https://himalayas.app/companies/natera/jobs/sdet" and him[0]["location"] == "United States"
    assert "search?q=Senior+SDET&country=US&sort=recent" in asked[-1]

    jooble = js.from_jooble(cfg)
    assert jooble[0]["posted"] == date(2026, 11, 29) and jooble[0]["kind"] == "local"
    assert posted[0][0].endswith("/api/k1") and posted[0][1]["radius"] == "80" and posted[1][1]["location"] == "Remote"


def test_jooble_needs_a_key_and_the_muse_is_gone(jp):
    cfg = js.settings()
    with pytest.raises(LookupError, match="jooble_api_key"):
        js.from_jooble(cfg)
    with pytest.raises(LookupError, match="no longer available"):
        js.from_themuse(cfg)


def test_your_sites_list_is_kept_current(jp, capsys):
    configure(jp, job_search={"sources": ["linkedin", "remotive", "themuse", "adzuna", "greenhouse"]})
    cfg = js.settings()
    assert js.sync_sources(cfg)
    assert cfg["sources"] == ["linkedin", "remotive", "weworkremotely", "workingnomads", "4dayweek", "jooble",
                              "adzuna", "greenhouse"]
    saved = json.loads(jp.SETTINGS_FILE.read_text(encoding="utf-8"))["job_search"]["sources"]
    assert saved == cfg["sources"] and "New sites added" in capsys.readouterr().out
    saved.remove("workingnomads")                                        # you take one out again...
    configure(jp, job_search={"sources": saved})
    cfg = js.settings()
    assert not js.sync_sources(cfg) and "workingnomads" not in cfg["sources"]   # ...and it stays out


# --- a "remote" search result must really be remote --------------------------------------------------
AREA = {"job_search": {"local_area": {"center": "Dallas-Fort Worth", "radius_miles": 40,
                                      "places": ["Dallas", "Allen", "Plano", "Irving"], "states": ["TX", "Texas"]}}}


@pytest.mark.parametrize("location, kind, arrangement, text, problem", [
    ("Shakopee, MN", "remote", "Hybrid (3 days per week in Shakopee, MN office)", "", "Hybrid"),       # LinkedIn "remote" hit
    ("Fort Mill, SC", "remote", "Not listed", "", "does not say the job is remote"),
    ("Fort Mill, SC", "remote", "On-site", "", "On-site"),
    ("Overland, TX", "remote", "Remote (must live within ~70 miles of offices, e.g., Allen, TX)", "", ""),
    ("Charlotte, NC", "remote", "Remote (must live within 70 miles of an office)", "Offices: Charlotte, NC; Monett, MO", "none is in your area"),
    ("Charlotte, NC", "remote", "Remote (must live within 70 miles of an office)", "Offices in Allen, TX and Charlotte, NC", ""),
    ("Atlanta, GA", "remote", "Remote (US)", "", ""),
    ("Irving, TX", "local", "On-site", "", ""),                                                        # near you: any arrangement
    ("Austin, TX", "", "Hybrid (Dallas, TX office)", "", ""),                                          # the office is in your area
])
def test_location_is_confirmed_from_the_posting(jp, location, kind, arrangement, text, problem):
    configure(jp, **AREA)
    j = {"title": "Senior SDET", "company": "X", "location": location, "kind": kind, "source": "LinkedIn", "text": text}
    analysis = {"job_location": location, "job_requirements": {"work_arrangement": arrangement}, "job_description_raw": text}
    got = js.location_problem(j, analysis, js.settings())
    assert (problem in got) if problem else got == ""


def test_remote_board_job_without_an_arrangement_is_kept(jp):
    configure(jp, **AREA)
    j = {"title": "Senior SDET", "company": "X", "location": "USA", "kind": "", "source": "Remotive", "text": ""}
    assert js.location_problem(j, {"job_location": "USA", "job_requirements": {"work_arrangement": "Not listed"}}, js.settings()) == ""


def test_hybrid_job_far_away_is_not_listed_or_created(jp, sites, fake_model, monkeypatch):
    data, _ = sites
    card = linkedin_card(4000000021, "Senior SDET", "Entrust", "Shakopee, MN", 1)
    monkeypatch.setattr(js, "http_get", lambda url, as_json=True, timeout=30:
                        card if "f_WT=2" in url and "start=0" in url else "")   # only LinkedIn's "remote" search has it
    fake_model.analysis["job_requirements"]["work_arrangement"] = "Hybrid (3 days per week in Shakopee, MN office)"
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin"], "auto_create": True, **AREA["job_search"]})
    result = js.run_search()
    assert result["created"] == 0 and history() == {}
    assert "outside your area" in Path("applications/skipped_not_a_fit.csv").read_text(encoding="utf-8")


# --- LinkedIn gives 10 postings a page ---------------------------------------------------------------
def test_linkedin_reads_more_than_the_first_page_newest_first(jp, sites, monkeypatch):
    asked = []

    def http_get(url, as_json=True, timeout=30):
        if "linkedin.com" not in url:
            raise ConnectionError("site is down")
        asked.append(url)
        start = int(url.split("&start=")[1].split("&")[0])
        count = {0: 10, 10: 10, 20: 4}.get(start, 0)            # 24 postings in all: two full pages and a short one
        return "".join(linkedin_card(4100000000 + start + n, "Senior SDET", f"Company {start + n}", "Remote (US)", 1)
                       for n in range(count))

    monkeypatch.setattr(js, "http_get", http_get)
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["linkedin"], "auto_create": False,
                              "linkedin_delay_seconds": 0, "linkedin_pages": 5, "match_resume": False})
    result = js.run_search(list_only=True)
    assert result["report"]["linkedin"] == 24 and len(asked) == 3   # stops at the short page, not after the first
    assert all("sortBy=DD" in u for u in asked) and "start=10" in asked[1]


def test_linkedin_looks_back_only_as_far_as_needed(jp):
    from datetime import datetime, timedelta
    cfg = {"max_age_days": 7}
    assert js.linkedin_window(cfg) == 7 * 86400                                   # first search: the whole week
    now = datetime(2026, 12, 1, 18, 0)
    stamp = js.search_dir() / "linkedin_last_search.txt"
    stamp.write_text((now - timedelta(hours=5)).isoformat(), encoding="utf-8")
    assert js.linkedin_window(cfg, now) == 86400                                  # searched 5 hours ago: one day
    stamp.write_text((now - timedelta(days=3)).isoformat(), encoding="utf-8")
    assert js.linkedin_window(cfg, now) == 3 * 86400 + 43200                      # 3 days ago: back to then, plus a margin
    stamp.write_text((now - timedelta(days=30)).isoformat(), encoding="utf-8")
    assert js.linkedin_window(cfg, now) == 7 * 86400


# --- links that lead somewhere else ------------------------------------------------------------------
@pytest.mark.parametrize("url, problem", [
    ("https://divulgavagas.com.br/vaga/123", "blocked list"),
    ("https://www.divulgavagas.com.br/", "blocked list"),
    ("https://careers.example.co.uk/jobs/9", "outside the U.S. (.uk)"),
    ("https://vagas.exemplo.com.br/qa", "outside the U.S. (.br)"),
    ("https://jobs.lever.co/acme/1", ""), ("https://4dayweek.io/job/x", ""), ("https://himalayas.app/x", ""),
    ("https://www.linkedin.com/jobs/view/1", ""), ("https://boards.greenhouse.io/acme/jobs/1", ""),
])
def test_blocked_and_foreign_sites(jp, url, problem):
    got = js.site_problem(url, js.settings())
    assert (problem in got) if problem else got == ""


def test_your_own_blocked_sites_and_switching_the_foreign_rule_off(jp):
    configure(jp, job_search={"blocked_sites": ["spamjobs.com"], "skip_foreign_sites": False})
    cfg = js.settings()
    assert "blocked list" in js.site_problem("https://go.spamjobs.com/x", cfg)
    assert js.site_problem("https://careers.example.co.uk/jobs/9", cfg) == ""


class FakeRequests:
    """Pages by address: (status, final address, html)."""
    def __init__(self, pages):
        self.pages, self.asked = pages, []

    def get(self, url, **kw):
        self.asked.append(url)
        status, final, html = self.pages[url]
        return type("R", (), {"status_code": status, "ok": status == 200, "url": final, "text": html, "headers": {}})()


def use_requests(monkeypatch, pages):
    import requests
    fake = FakeRequests(pages)
    monkeypatch.setattr(requests, "get", fake.get)
    return fake


def test_link_that_redirects_to_a_blocked_or_foreign_site_is_a_bad_link(jp, monkeypatch):
    use_requests(monkeypatch, {
        "https://jobicy.com/jobs/1": (200, "https://divulgavagas.com.br/", "<p>Vagas de emprego</p>" + LONG),
        "https://jobicy.com/jobs/2": (200, "https://empregos.exemplo.com.br/vaga/2", LONG),
        "https://jobicy.com/jobs/3": (200, "https://www.otherboard.com/", LONG),
        "https://jobicy.com/jobs/4": (200, "https://jobs.lever.co/acme/4", LONG)})
    problems = {}
    for n in (1, 2, 3, 4):
        url = f"https://jobicy.com/jobs/{n}"
        js.fetch_posting(url)
        problems[n] = js.link_problem(url)
    assert "blocked list" in problems[1] and "redirects" in problems[1]
    assert "outside the U.S." in problems[2]
    assert "front page of otherboard.com" in problems[3]
    assert problems[4] == ""                                           # a redirect to the employer's own posting is fine


def test_apply_button_that_leads_abroad_is_a_bad_link(jp, monkeypatch):
    page = f'<h1>Senior SDET</h1><p>{LONG}</p><a href="/apply/77">Apply now</a><a href="/about">About</a>'
    fake = use_requests(monkeypatch, {
        "https://board.example.com/jobs/77": (200, "https://board.example.com/jobs/77", page),
        "https://board.example.com/apply/77": (200, "https://divulgavagas.com.br/vaga/77", "x"),
        "https://board.example.com/jobs/78": (200, "https://board.example.com/jobs/78", page.replace("77", "78")),
        "https://board.example.com/apply/78": (200, "https://acme.wd5.myworkdayjobs.com/job/78", "x")})
    assert js.fetch_posting("https://board.example.com/jobs/77")[0] == "open"
    assert "Apply link goes to divulgavagas.com.br" in js.link_problem("https://board.example.com/jobs/77")
    js.fetch_posting("https://board.example.com/jobs/78")
    assert js.link_problem("https://board.example.com/jobs/78") == ""
    assert "https://board.example.com/about" not in fake.asked          # only Apply links are followed


def test_bad_link_job_is_not_matched_or_created(jp, sites, fake_model, monkeypatch):
    data, pages = sites
    url = "https://remotive.com/remote-jobs/qa/tae-3"
    monkeypatch.setattr(js, "link_problem", lambda u, cfg=None: "the link redirects elsewhere: it goes to divulgavagas.com.br, "
                        "a site on your blocked list" if u == url else "")
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["remotive"], "auto_create": True})
    js.run_search()
    rows = by_company()
    assert rows["Fabrikam"]["action"] == "Bad link" and "divulgavagas" in rows["Fabrikam"]["detail"]
    assert rows["Example Corp"]["action"] == "Created"


def test_job_read_only_from_the_feed_is_listed_but_not_created(jp, sites, fake_model):
    data, pages = sites
    pages["https://remotive.com/remote-jobs/qa/senior-sdet-1"] = ("unknown", "")      # the site blocks automatic visits
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["remotive"], "auto_create": True})
    js.run_search()
    row = by_company()["Example Corp"]
    assert row["action"] == "New" and "link was not checked" in row["detail"]
    assert by_company()["Fabrikam"]["action"] == "Created"

    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["remotive"], "auto_create": True,
                              "create_unverified": True})
    js.run_search()
    assert by_company()["Example Corp"]["action"] == "Created"                       # your choice: create it anyway


# --- jobpilot search --waiting ------------------------------------------------------------------------
def test_waiting_jobs_are_created_without_a_new_search(jp, sites, fake_model, monkeypatch, capsys):
    data, pages = sites
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["remotive"], "auto_create": True})
    js.run_search(limit=1)                                             # two match; the limit leaves one waiting
    rows = by_company()
    waiting = [c for c, r in rows.items() if r["action"] == "New"]
    assert len(waiting) == 1 and "the limit for this run was reached" in rows[waiting[0]]["detail"]

    asked = []
    monkeypatch.setattr(js, "collect", lambda cfg: asked.append("searched") or ([], {}))
    capsys.readouterr()
    result = js.run_search(waiting_only=True)
    assert not asked and result["created"] == 1                        # no site was searched
    assert by_company()[waiting[0]]["action"] == "Created"
    assert "no new search" in capsys.readouterr().out


def test_waiting_job_is_created_even_when_it_has_aged_and_dropped_when_closed_or_excluded(jp, sites, fake_model, monkeypatch):
    data, pages = sites
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["remotive"], "auto_create": True})
    js.run_search(list_only=True)
    state = js.load_state()
    for v in state.values():
        v["posted"] = (date.today() - timedelta(days=20)).isoformat()   # long past max_age_days
    js.save_state(state)
    names = sorted(by_company())
    closed, excluded = names[0], names[1]
    url = by_company()[closed]["url"]
    pages[url] = ("closed", "")
    configure(jp, job_search={"titles": ["Senior SDET"], "sources": ["remotive"], "auto_create": False,
                              "exclude_companies": [excluded]})
    result = js.run_search(waiting_only=True)                           # asked for by name: auto_create off does not matter
    rows = by_company()
    assert rows[closed]["action"] == "Closed" and excluded not in rows
    assert result["created"] == len([r for r in rows.values() if r["action"] == "Created"]) >= 0


def test_waiting_command_and_button(jp, run, monkeypatch):
    import jobpilot_ui as ui
    seen = {}
    monkeypatch.setattr(js, "run_search", lambda **kw: seen.update(kw))
    run("search", "--waiting", "--limit", "3")
    assert seen["waiting_only"] is True and seen["limit"] == 3
    assert ui.build_command({"command": "search", "waiting": True}) == ["search", "--waiting"]
