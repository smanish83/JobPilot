"""JobPilot job search: find new jobs on several sites, list them in Excel, and create the applications.

    jobpilot search                 search now (uses the job_search section of your configuration)
    jobpilot search --list-only     only make the list; create no applications
    jobpilot search --schedule      run it automatically every day at job_search.schedule_times
    jobpilot search --unschedule    stop the automatic runs

What one run does:
  1. Searches every site in job_search.sources for your job titles, keeping postings up to max_age_days old.
  2. Merges the same job found on several sites into one entry (same link, or same company + title + place).
  3. Drops jobs you already prepared or applied for (tracker and applications folder), jobs skipped before as not
     a fit, and jobs listed by an earlier search.
  4. Opens each posting: is it still there and still taking applications? Does the company look genuine?
  5. Writes everything to Job_Search_Results.xlsx (next to your tracker), with the link to every posting.
  6. For open, genuine-looking postings whose title fits, runs the normal JobPilot steps (duplicate check, your
     conditions, fit score, then resume / cover letter / requirements), up to max_applications_per_run.
"""
from __future__ import annotations

import json
import random
import re
import subprocess
import sys
import time
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import quote_plus, urlparse

import jobpilot as jp

RESULTS_NAME = "Job_Search_Results.xlsx"
TASK_NAME = "JobPilot Search"

DEFAULTS = jp.DEFAULT_SETTINGS["job_search"]


def settings() -> dict:
    return jp._merge(DEFAULTS, jp.cfg("job_search", {}) or {})


def search_dir() -> Path:
    path = jp.OUTPUT_DIR / "_search"
    path.mkdir(parents=True, exist_ok=True)
    return path


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------
def http_get(url: str, as_json: bool = True, timeout: int = 30):
    """One GET request. Tests replace this function, so no test touches the internet."""
    import requests
    response = requests.get(url, headers=jp.HEADERS, timeout=timeout)
    response.raise_for_status()
    return response.json() if as_json else response.text


_linkedin_last = [0.0]  # when LinkedIn was last asked for a page


def linkedin_pause(cfg: dict | None = None):
    """Keeps a gap (job_search.linkedin_delay_seconds, plus a little) between two LinkedIn requests."""
    delay = max(0.0, float((cfg or settings()).get("linkedin_delay_seconds", 4) or 0))
    wait = _linkedin_last[0] + delay + random.uniform(0, delay / 2) - time.monotonic()
    if wait > 0 and _linkedin_last[0]:
        time.sleep(wait)
    _linkedin_last[0] = time.monotonic()


def rate_limited(err: Exception) -> bool:
    """True for 'Too Many Requests' (429) and LinkedIn's own 999."""
    status = getattr(getattr(err, "response", None), "status_code", None)
    return status in (429, 999) or bool(re.search(r"\b(429|999)\b|too many requests", str(err), re.I))


def retry_wait(err: Exception, attempt: int) -> int:
    """Seconds to wait before trying again: what the site asks for (Retry-After), else 20, 40, 80... up to 2 minutes."""
    headers = getattr(getattr(err, "response", None), "headers", None) or {}
    asked = str(headers.get("Retry-After") or "").strip()
    return min(int(asked), 120) if asked.isdigit() and int(asked) > 0 else min(20 * 2 ** attempt, 120)


def linkedin_get(url: str, cfg: dict) -> str:
    """One LinkedIn search page, paced, and tried again after a wait when LinkedIn answers 429."""
    retries = max(0, int(cfg.get("linkedin_retries", 3) or 0))
    for attempt in range(retries + 1):
        linkedin_pause(cfg)
        try:
            return http_get(url, as_json=False)
        except Exception as err:
            if not rate_limited(err) or attempt == retries:
                raise
            wait = retry_wait(err, attempt)
            print(f"  linkedin        asked to slow down (429); waiting {wait} seconds, then trying again "
                  f"({attempt + 1} of {retries})...", flush=True)
            time.sleep(wait)
    return ""


def http_post(url: str, body: dict, timeout: int = 30):
    """One POST request with a JSON body. Tests replace this function too."""
    import requests
    response = requests.post(url, json=body, headers=jp.HEADERS, timeout=timeout)
    response.raise_for_status()
    return response.json()


def parse_date(value) -> date | None:
    """A posting date from the many shapes job sites use (ISO text, RSS dates, epoch seconds or milliseconds)."""
    if value in (None, ""):
        return None
    if isinstance(value, str) and re.match(r"\s*[A-Za-z]{3},", value):  # RSS: "Tue, 01 Dec 2026 15:44:24 +0000"
        try:
            from email.utils import parsedate_to_datetime
            return parsedate_to_datetime(value.strip()).date()
        except (TypeError, ValueError):
            return None
    try:
        if isinstance(value, (int, float)) or str(value).strip().isdigit():
            number = float(value)
            return datetime.fromtimestamp(number / 1000 if number > 1e11 else number, tz=timezone.utc).date()
        text = str(value).strip().replace("Z", "+00:00")
        try:
            return datetime.fromisoformat(text).date()
        except ValueError:
            return datetime.strptime(text[:10], "%Y-%m-%d").date()
    except (ValueError, OverflowError, OSError):
        return None


def text_of(html) -> str:
    return jp.html_to_text(str(html)) if html else ""


def job(source, title, company, url, posted, location="", description="", pay="", kind="") -> dict:
    """kind: "local" when a site's own distance search found it near you, "remote" from a remote-jobs search."""
    return {"kind": kind, "source": source, "title": str(title or "").strip(), "company": str(company or "").strip(),
            "url": str(url or "").strip(), "posted": posted, "location": str(location or "").strip(),
            "description": str(description or "").strip(), "pay": str(pay or "").strip()}


# ---------------------------------------------------------------------------
# The sites. Each returns a list of job() entries; a failure in one never stops the others.
# ---------------------------------------------------------------------------
def local_area(cfg: dict) -> dict:
    area = cfg.get("local_area") or {}
    return area if str(area.get("center") or "").strip() else {}


LINKEDIN_PAGE = 10  # LinkedIn's public search gives 10 postings a page


def search_from_path() -> Path:
    return search_dir() / "search_from.txt"


def search_from() -> datetime | None:
    """The moment set by  jobpilot cleanup : only jobs posted from then on are searched for."""
    try:
        return datetime.fromisoformat(search_from_path().read_text(encoding="utf-8").strip())
    except (OSError, ValueError):
        return None


def linkedin_window(cfg: dict, now: datetime | None = None) -> int:
    """How far back to ask LinkedIn, in seconds. The first search looks back max_age_days; a search that follows
    a complete one looks back to that search plus half a day (at least a day), so its few pages hold what is new."""
    full = int(cfg["max_age_days"]) * 86400
    marks = [search_from()]
    try:
        marks.append(datetime.fromisoformat((search_dir() / "linkedin_last_search.txt").read_text(encoding="utf-8").strip()))
    except (OSError, ValueError):
        pass
    marks = [m for m in marks if m]
    if not marks:
        return full
    since = ((now or datetime.now()) - max(marks)).total_seconds()
    return full if since < 0 else int(min(full, max(86400, since + 43200)))


def from_linkedin(cfg: dict) -> list[dict]:
    from bs4 import BeautifulSoup
    found = []
    seconds = linkedin_window(cfg)
    pages = max(1, int(cfg.get("linkedin_pages", 3) or 1))
    area = local_area(cfg)
    if area:  # one search around you, one for remote jobs anywhere in the country
        searches = [(area["center"], f"&distance={int(float(area.get('radius_miles') or 25))}", "local")]
        if cfg["include_remote"]:
            searches.append(("United States", "&f_WT=2", "remote"))
    else:
        searches = [(place, "&f_WT=2" if cfg["remote_only"] else "", "remote" if cfg["remote_only"] else "")
                    for place in cfg["locations"] or ["United States"]]
    for title in cfg["titles"]:
        for place, extra, kind in searches:
            for start in range(0, pages * LINKEDIN_PAGE, LINKEDIN_PAGE):
                url = ("https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search"
                       f"?keywords={quote_plus(title)}&location={quote_plus(place)}&f_TPR=r{seconds}"
                       f"&sortBy=DD&start={start}{extra}")  # sortBy=DD: newest first
                try:
                    page = linkedin_get(url, cfg)
                except Exception as err:
                    if not rate_limited(err):
                        raise
                    if not found:
                        raise LookupError("is limiting searches from your connection right now (429 Too Many Requests). "
                                          "The other sites were searched; LinkedIn is tried again by the next search.")
                    cfg.setdefault("_notes", {})["linkedin"] = (
                        "LinkedIn started limiting requests (429), so its search stopped early with the postings "
                        "found so far. The next search picks up the rest.")
                    return found
                cards = BeautifulSoup(page, "html.parser").select("li")
                for card in cards:
                    link = card.select_one("a.base-card__full-link, a[href*='/jobs/view/']")
                    name = card.select_one(".base-search-card__title")
                    if not link or not name:
                        continue
                    company = card.select_one(".base-search-card__subtitle")
                    where = card.select_one(".job-search-card__location")
                    when = card.select_one("time")
                    found.append(job("LinkedIn", name.get_text(" ", strip=True),
                                     company.get_text(" ", strip=True) if company else "",
                                     link.get("href", "").split("?")[0],
                                     parse_date(when.get("datetime") if when else None) or date.today(),
                                     where.get_text(" ", strip=True) if where else "", kind=kind))
                if len(cards) < LINKEDIN_PAGE:
                    break
    try:  # a complete search: the next one only needs what is newer
        (search_dir() / "linkedin_last_search.txt").write_text(datetime.now().isoformat(timespec="seconds"), encoding="utf-8")
    except OSError:
        pass
    return found


def from_remotive(cfg: dict) -> list[dict]:
    found = []
    for title in cfg["titles"]:
        data = http_get(f"https://remotive.com/api/remote-jobs?search={quote_plus(title)}")
        for j in data.get("jobs", []):
            found.append(job("Remotive", j.get("title"), j.get("company_name"), j.get("url"),
                             parse_date(j.get("publication_date")), j.get("candidate_required_location") or "Remote",
                             text_of(j.get("description")), j.get("salary")))
    return found


def from_remoteok(cfg: dict) -> list[dict]:
    found = []
    for j in http_get("https://remoteok.com/api"):
        if isinstance(j, dict) and j.get("position"):
            found.append(job("Remote OK", j.get("position"), j.get("company"), j.get("url") or j.get("apply_url"),
                             parse_date(j.get("date") or j.get("epoch")), j.get("location") or "Remote",
                             text_of(j.get("description"))))
    return found


def from_jobicy(cfg: dict) -> list[dict]:
    found = []
    for tag in ("sdet", "quality assurance", "test automation"):  # Jobicy needs 3 letters or more, so not "qa"
        data = http_get(f"https://jobicy.com/api/v2/remote-jobs?count=50&geo=usa&tag={quote_plus(tag)}")
        for j in data.get("jobs", []):
            found.append(job("Jobicy", j.get("jobTitle"), j.get("companyName"), j.get("url"),
                             parse_date(j.get("pubDate")), j.get("jobGeo") or "Remote",
                             text_of(j.get("jobDescription") or j.get("jobExcerpt"))))
    return found


def from_himalayas(cfg: dict) -> list[dict]:
    """Himalayas' search (20 per page, newest first), one search per job title, for jobs open to the U.S."""
    found = []
    for title in cfg["titles"]:
        for page in (1, 2):
            data = http_get("https://himalayas.app/jobs/api/search"
                            f"?q={quote_plus(title)}&country=US&sort=recent&page={page}")
            jobs = data.get("jobs", [])
            for j in jobs:
                places = j.get("locationRestrictions") or []
                pay = (f"${j['minSalary']:,.0f} - ${j['maxSalary']:,.0f}"
                       if j.get("minSalary") and j.get("maxSalary") and str(j.get("currency") or "USD").upper() == "USD" else "")
                found.append(job("Himalayas", j.get("title"), j.get("companyName"),
                                 j.get("guid") or j.get("applicationLink"), parse_date(j.get("pubDate")),
                                 ", ".join(map(str, places)) if isinstance(places, list) else str(places) or "Remote",
                                 text_of(j.get("description") or j.get("excerpt")), pay))
            if len(jobs) < 20:
                break
            time.sleep(1)
    return found


def from_themuse(cfg: dict) -> list[dict]:
    raise LookupError("no longer available: The Muse closed its public job feed (its address answers 404). "
                      "Remove \"themuse\" from job_search.sources.")


WWR_FEEDS = ("remote-devops-sysadmin-jobs", "all-other-remote-jobs", "remote-programming-jobs",
             "remote-full-stack-programming-jobs", "remote-back-end-programming-jobs")  # QA jobs sit mostly in the first two


def from_weworkremotely(cfg: dict) -> list[dict]:
    """We Work Remotely's public RSS feeds. Titles come as "Company: Job title"."""
    import xml.etree.ElementTree as ET
    found = []
    for feed in WWR_FEEDS:
        root = ET.fromstring(http_get(f"https://weworkremotely.com/categories/{feed}.rss", as_json=False).encode("utf-8"))
        for item in root.iter("item"):
            get = lambda tag: (item.findtext(tag) or "").strip()
            company, _, title = get("title").partition(": ")
            if not title:
                company, title = "", get("title")
            found.append(job("We Work Remotely", title, company, get("link") or get("guid"), parse_date(get("pubDate")),
                             get("region") or "Remote", text_of(get("description"))))
    return found


def from_workingnomads(cfg: dict) -> list[dict]:
    data = http_get("https://www.workingnomads.com/api/exposed_jobs/")
    return [job("Working Nomads", j.get("title"), j.get("company_name"), j.get("url"), parse_date(j.get("pub_date")),
                j.get("location") or "Remote", text_of(j.get("description")))
            for j in (data if isinstance(data, list) else [])]


def from_4dayweek(cfg: dict) -> list[dict]:
    """4dayweek.io: jobs at companies with shorter weeks or flexible schedules; on-site, hybrid and remote."""
    found = []
    for title in cfg["titles"]:
        data = http_get("https://4dayweek.io/api/v2/jobs"
                        f"?q={quote_plus(title)}&country=United%20States&posted_after={int(cfg['max_age_days'])}&limit=100")
        for j in data.get("data", []):
            spots = [l for l in j.get("locations") or [] if str(l.get("country") or "") in ("United States", "")]
            near = next((l for l in spots if l.get("city")), None)
            remote = j.get("work_arrangement") == "remote" or any(l.get("work_arrangement") == "remote" for l in spots)
            where = ", ".join(x for x in ((near or {}).get("city"), (near or {}).get("state")) if x)
            where = (f"Remote ({where})" if where else "Remote (United States)") if remote else where or "United States"
            low, high = j.get("salary_min"), j.get("salary_max")
            pay = (f"${low / 100:,.0f} - ${high / 100:,.0f}"
                   if low and high and str(j.get("salary_currency") or "USD").upper() == "USD"
                   and str(j.get("salary_period") or "year").lower().startswith(("y", "annual")) else "")
            found.append(job("4 Day Week", j.get("title"), (j.get("company") or {}).get("name"), j.get("url"),
                             parse_date(j.get("posted_at")), where, str(j.get("description") or ""), pay,
                             kind="remote" if remote else ""))
        time.sleep(1.2)  # the site allows one request a second
    return found


def from_jooble(cfg: dict) -> list[dict]:
    """Jooble collects postings from many job boards and company sites (free key from jooble.org/api/about)."""
    key = str(cfg.get("jooble_api_key") or "").strip()
    if not key:
        raise LookupError("not set up: add your free jooble_api_key (jooble.org/api/about)")
    area = local_area(cfg)
    if area:
        km = min((0, 4, 8, 16, 26, 40, 80), key=lambda r: abs(r - float(area.get("radius_miles") or 25) * 1.609))
        searches = [(str(area["center"]), str(km), "local")] + ([("Remote", "", "remote")] if cfg["include_remote"] else [])
    else:
        searches = [("Remote" if cfg["remote_only"] else place, "", "remote" if cfg["remote_only"] else "")
                    for place in cfg["locations"] or ["United States"]]
    found = []
    for title in cfg["titles"]:
        for place, radius, kind in searches:
            body = {"keywords": title, "location": place, "page": "1", "ResultOnPage": "50"}
            if radius:
                body["radius"] = radius
            data = http_post(f"https://jooble.org/api/{key}", body)
            for j in data.get("jobs", []):
                found.append(job("Jooble", j.get("title"), j.get("company"), j.get("link"), parse_date(j.get("updated")),
                                 j.get("location"), text_of(j.get("snippet")), str(j.get("salary") or ""), kind=kind))
    return found


def from_adzuna(cfg: dict) -> list[dict]:
    if not (cfg["adzuna_app_id"] and cfg["adzuna_app_key"]):
        raise LookupError("not set up: add your free adzuna_app_id and adzuna_app_key (developer.adzuna.com)")
    found = []
    area = local_area(cfg)
    if area:
        city = re.split(r"[-,/]", str(area["center"]))[0].strip()
        km = round(float(area.get("radius_miles") or 25) * 1.609)
        searches = [(f"&where={quote_plus(city)}&distance={km}", "local")] + ([("", "")] if cfg["include_remote"] else [])
    else:
        searches = [("" if place.lower() in ("united states", "usa", "us", "remote") else f"&where={quote_plus(place)}", "")
                    for place in cfg["locations"] or [""]]
    for title in cfg["titles"]:
        for where, kind in searches:
            data = http_get("https://api.adzuna.com/v1/api/jobs/us/search/1"
                            f"?app_id={cfg['adzuna_app_id']}&app_key={cfg['adzuna_app_key']}&results_per_page=50"
                            f"&what={quote_plus(title)}{where}&max_days_old={int(cfg['max_age_days'])}"
                            "&sort_by=date&content-type=application/json")
            for j in data.get("results", []):
                pay = (f"${j['salary_min']:,.0f} - ${j['salary_max']:,.0f}"
                       if j.get("salary_min") and j.get("salary_max") and not j.get("salary_is_predicted") == "1" else "")
                found.append(job("Adzuna", j.get("title"), (j.get("company") or {}).get("display_name"),
                                 j.get("redirect_url"), parse_date(j.get("created")),
                                 (j.get("location") or {}).get("display_name"), text_of(j.get("description")), pay,
                                 kind=kind))
    return found


def from_greenhouse(cfg: dict) -> list[dict]:
    found = []
    for board in cfg["company_boards"].get("greenhouse", []):
        data = http_get(f"https://boards-api.greenhouse.io/v1/boards/{quote_plus(board)}/jobs?content=true")
        for j in data.get("jobs", []):
            found.append(job("Greenhouse", j.get("title"), j.get("company_name") or board.title(),
                             j.get("absolute_url"), parse_date(j.get("first_published") or j.get("updated_at")),
                             (j.get("location") or {}).get("name"),
                             text_of(__import__("html").unescape(j.get("content") or ""))))
    return found


def from_lever(cfg: dict) -> list[dict]:
    found = []
    for board in cfg["company_boards"].get("lever", []):
        for j in http_get(f"https://api.lever.co/v0/postings/{quote_plus(board)}?mode=json"):
            found.append(job("Lever", j.get("text"), board.title(), j.get("hostedUrl"), parse_date(j.get("createdAt")),
                             (j.get("categories") or {}).get("location"), j.get("descriptionPlain")))
    return found


def from_ashby(cfg: dict) -> list[dict]:
    found = []
    for board in cfg["company_boards"].get("ashby", []):
        data = http_get(f"https://api.ashbyhq.com/posting-api/job-board/{quote_plus(board)}")
        for j in data.get("jobs", []):
            found.append(job("Ashby", j.get("title"), board.title(), j.get("jobUrl"), parse_date(j.get("publishedAt")),
                             j.get("location"), j.get("descriptionPlain")))
    return found


SOURCES = {"linkedin": from_linkedin, "remotive": from_remotive, "remoteok": from_remoteok, "jobicy": from_jobicy,
           "himalayas": from_himalayas, "weworkremotely": from_weworkremotely, "workingnomads": from_workingnomads,
           "4dayweek": from_4dayweek, "themuse": from_themuse, "adzuna": from_adzuna, "jooble": from_jooble,
           "greenhouse": from_greenhouse, "lever": from_lever, "ashby": from_ashby}
REMOTE_BOARDS = {"Remotive", "Remote OK", "Jobicy", "Himalayas", "We Work Remotely", "Working Nomads"}
REMOTE_ONLY_SITES = ("remotive", "remoteok", "jobicy", "himalayas", "weworkremotely", "workingnomads")
FIRST_SOURCES = ["linkedin", "remotive", "remoteok", "jobicy", "himalayas", "themuse", "adzuna",
                 "greenhouse", "lever", "ashby"]  # the list before version 2.16: later sites are added for you once
RETIRED_SOURCES = {"themuse": "The Muse closed its public job feed"}


def sync_sources(cfg: dict) -> bool:
    """Keeps your own job_search.sources list current: adds sites JobPilot has learned since you last searched
    (once; a site you remove afterwards stays removed) and takes out sites that no longer exist. True if changed."""
    mine = [str(s).lower() for s in cfg["sources"]]
    memo = search_dir() / "known_sources.json"
    try:
        known = set(json.loads(memo.read_text(encoding="utf-8")))
    except (OSError, ValueError, TypeError):
        known = set(FIRST_SOURCES)
    added = [s for s in DEFAULTS["sources"] if s not in known and s not in mine]
    gone = [s for s in mine if s in RETIRED_SOURCES]
    memo.write_text(json.dumps(sorted(known | set(DEFAULTS["sources"]))), encoding="utf-8")
    if not added and not gone:
        return False
    keys = [s for s in mine if s not in RETIRED_SOURCES]
    spot = next((i for i, s in enumerate(keys) if s in ("adzuna", "jooble", "greenhouse", "lever", "ashby")), len(keys))
    cfg["sources"] = keys[:spot] + added + keys[spot:]
    for s in gone:
        print(f"  {s} was removed from your sites: {RETIRED_SOURCES[s]}.")
    if added:
        print(f"  New sites added to your search: {', '.join(added)}.")
    try:
        raw = jp.read_settings_file()
        if isinstance((raw.get("job_search") or {}).get("sources"), list):  # only a list you wrote yourself needs updating
            raw["job_search"]["sources"] = cfg["sources"]
            jp.SETTINGS_FILE.write_text(json.dumps(raw, indent=2), encoding="utf-8")
    except OSError:
        pass
    return True
COMPANY_SITES = {"Greenhouse", "Lever", "Ashby"}


def collect(cfg: dict) -> tuple[list[dict], dict]:
    """Every posting from every site, plus a per-site report: a count, or why the site gave nothing."""
    jobs, report = [], {}
    for name in cfg["sources"]:
        fetch = SOURCES.get(str(name).lower())
        if not fetch:
            report[name] = "unknown site name"
            continue
        if str(name).lower() in ("greenhouse", "lever", "ashby") and not cfg["company_boards"].get(str(name).lower()):
            report[name] = "no companies listed (job_search.company_boards)"
            continue
        if local_area(cfg) and not cfg["include_remote"] and str(name).lower() in REMOTE_ONLY_SITES:
            report[name] = "skipped (include_remote is off)"
            continue
        try:
            got = fetch(cfg)[: int(cfg["max_results_per_source"]) * max(1, len(cfg["titles"]))]
            jobs += got
            report[name] = len(got)
        except LookupError as err:
            report[name] = str(err)
        except Exception as err:  # a site that is down, blocked or changed must not stop the search
            report[name] = f"failed ({type(err).__name__}: {str(err)[:80]})"
    return jobs, report


# ---------------------------------------------------------------------------
# Filtering and merging
# ---------------------------------------------------------------------------
def title_fits(title: str, cfg: dict) -> bool:
    if any(jp.keyword_in(str(w), title) for w in cfg["title_exclude"]):
        return False
    return any(jp.keyword_in(str(w), title) for w in cfg["title_must_include_any"])


def in_local_area(where: str, area: dict) -> bool:
    """Does a posting's location text name one of your places (and not the same city name in another state)?"""
    states = [str(s).strip().lower() for s in area.get("states") or [] if str(s).strip()]
    if states:
        codes = re.findall(r",\s*([A-Z]{2})\b", where)
        if codes and not any(c.lower() in states for c in codes):
            return False
    names = [str(area.get("center") or "")] + [str(p) for p in area.get("places") or []]
    return any(n.strip() and jp.keyword_in(n.strip(), where) for n in names)


def remote_in_country(j: dict, cfg: dict) -> bool:
    where = j["location"]
    if j["source"] in REMOTE_BOARDS:
        return not where or any(jp.keyword_in(str(c), where) or str(c).lower() == where.lower() for c in cfg["countries_ok"])
    return j.get("kind") == "remote" or "remote" in where.lower() or "remote" in j["title"].lower()


def place_ok(j: dict, cfg: dict) -> bool:
    area = local_area(cfg)
    if area:  # near you (any work arrangement), or remote for the whole country
        if j.get("kind") == "local" or in_local_area(j["location"], area):
            return True
        return bool(cfg["include_remote"]) and remote_in_country(j, cfg)
    if j["source"] in REMOTE_BOARDS:
        return remote_in_country(j, cfg)
    if cfg["remote_only"]:
        return "remote" in j["location"].lower() or j.get("kind") == "remote"
    return True


def keep(j: dict, cfg: dict, today: date) -> str | None:
    """None to keep the posting, else the reason it is left out."""
    if not j["url"].lower().startswith("http") or not j["title"]:
        return "no link or title"
    if j["posted"] is None:
        return "no posting date"
    if (today - j["posted"]).days > int(cfg["max_age_days"]):
        return "too old"
    start = search_from()
    if start and j["posted"] < start.date():
        return "posted before your last cleanup"
    if not title_fits(j["title"], cfg):
        return "title does not fit"
    if not place_ok(j, cfg):
        return "outside your area"
    if any(str(c).strip().lower() in j["company"].lower() for c in cfg["exclude_companies"] if str(c).strip()):
        return "excluded company"
    if site_problem(j["url"], cfg):
        return "blocked or non-U.S. site"
    return None


def name_key(j: dict) -> str:
    return jp._same_job_name(j.get("company"), j.get("title"))


def _is_remote(j: dict) -> bool:
    return (j.get("kind") == "remote" or "remote" in j["location"].lower()
            or bool({j.get("source"), *j.get("sources", [])} & REMOTE_BOARDS))


def same_place(a: dict, b: dict) -> bool:
    """Same location, or both remote ("Remote (US)" on one site is "USA" on a remote-jobs board)."""
    return jp._same_location(a["location"], b["location"]) or (_is_remote(a) and _is_remote(b))


def merge(jobs: list[dict]) -> list[dict]:
    """The same job from several sites becomes one entry (the first site's link, the others under also_on)."""
    merged: list[dict] = []
    by_link, by_name = {}, {}
    for j in jobs:
        link = jp.job_key(j["url"]) or j["url"]
        same = by_link.get(link)
        if same is None and j["company"]:
            for candidate in by_name.get(name_key(j), []):
                if same_place(candidate, j):
                    same = candidate
                    break
        if same is not None:
            if link != (jp.job_key(same["url"]) or same["url"]) and j["url"] not in same["also_on"]:
                same["also_on"].append(j["url"])
                if j["source"] not in same["sources"]:
                    same["sources"].append(j["source"])
            if len(j["description"]) > len(same["description"]):
                same["description"] = j["description"]
            same["pay"] = same["pay"] or j["pay"]
            same["posted"] = min(same["posted"], j["posted"])
            by_link[link] = same
            continue
        entry = {**j, "sources": [j["source"]], "also_on": []}
        merged.append(entry)
        by_link[link] = entry
        by_name.setdefault(name_key(j), []).append(entry)
    return merged


def already_handled() -> tuple[dict, dict, dict]:
    """(applications by link, applications by company+title, jobs skipped earlier by link)."""
    linked, unlinked = jp.previous_applications(include_unlinked=True)
    by_name = {}
    for prev in list(linked.values()) + unlinked:
        by_name.setdefault(jp._same_job_name(prev.get("company"), prev.get("title")), []).append(prev)
    return linked, by_name, jp.previous_skips()


def applied_before(j: dict, linked: dict, by_name: dict) -> dict | None:
    for url in [j["url"], *j["also_on"]]:
        key = jp.job_key(url)
        if key and key in linked:
            return linked[key]
    for prev in by_name.get(name_key(j), []):
        if jp._same_location(prev.get("location"), j["location"]):
            return prev
    return None


# ---------------------------------------------------------------------------
# Checking a posting: still open? genuine-looking company?
# ---------------------------------------------------------------------------
CLOSED_MARKERS = ("no longer accepting applications", "no longer available", "job has expired", "this job is closed",
                  "position has been filled", "this position is no longer", "posting has expired",
                  "job is no longer", "this job has been closed", "job not found", "page not found",
                  "the job you are looking for")
SCAM_SIGNS = [
    (r"\b(telegram|whatsapp|signal app|google hangouts?)\b", "asks you to make contact on a chat app"),
    (r"\b(wire transfer|western union|moneygram|gift cards?|bitcoin|crypto(?:currency)? (?:payment|wallet))\b",
     "mentions money transfers, gift cards or crypto"),
    (r"\b(registration|processing|application|training|onboarding|equipment)\s+fees?\b", "mentions a fee you pay"),
    (r"\b(pay|purchase|buy)\s+(?:for\s+)?(?:your\s+own\s+)?(?:the\s+)?(?:training|equipment|starter kit|software licen[cs]e)\b",
     "asks you to pay for training or equipment"),
    (r"\b(send|provide|share)\s+(?:us\s+)?(?:your\s+)?(?:ssn|social security number|bank account|credit card)\b",
     "asks for your SSN or bank details up front"),
    (r"\bapply\b[^.]{0,60}\b[\w.+-]+@(gmail|yahoo|outlook|hotmail|aol|proton(?:mail)?)\.", "applications go to a personal email address"),
    (r"\b(no experience (?:needed|required)|earn \$?\d[\d,]* (?:per|a) (?:day|week) from home|quick money)\b",
     "too-good-to-be-true wording"),
]
VAGUE_COMPANIES = ("confidential", "undisclosed", "stealth", "hiring now", "recruiter", "n/a", "unknown")


def company_check(j: dict, text: str) -> tuple[str, str]:
    """('OK' | 'Check' | 'Suspicious', why). A screen for common scam signs, not proof that a company is real."""
    body = f"{j['title']} {text}"
    signs = [why for pattern, why in SCAM_SIGNS if re.search(pattern, body, re.I)]
    company = j["company"].strip().lower()
    if len(signs) >= 2 or (signs and not company):
        return "Suspicious", "; ".join(signs)
    if signs:
        return "Check", signs[0]
    if not company or any(v in company for v in VAGUE_COMPANIES):
        return "Check", "company name is missing or hidden"
    if set(j["sources"]) & COMPANY_SITES:
        return "OK", "posted on the company's own careers system"
    host = urlparse(j["url"]).netloc.lower()
    if re.search(r"(greenhouse\.io|lever\.co|ashbyhq\.com|myworkdayjobs\.com|icims\.com|smartrecruiters\.com|workable\.com)$", host):
        return "OK", "link goes to the company's careers system"
    if len(j["sources"]) > 1:
        return "OK", "listed on " + " and ".join(j["sources"])
    return "OK", "no warning signs found"


def site_of(url: str) -> str:
    return (urlparse(str(url)).netloc or "").lower().split(":")[0].removeprefix("www.")


def site_problem(url: str, cfg: dict | None = None) -> str:
    """Why a link's site is not wanted, or "": a site on job_search.blocked_sites, or (skip_foreign_sites) a site
    under another country's domain, such as .com.br or .co.uk."""
    cfg = cfg or settings()
    host = site_of(url)
    if not host:
        return ""
    for blocked in cfg.get("blocked_sites") or []:
        b = str(blocked).strip().lower().removeprefix("https://").removeprefix("http://").removeprefix("www.").strip("/")
        if b and (host == b or host.endswith("." + b)):
            return f"goes to {host}, a site on your blocked list"
    ending = host.rsplit(".", 1)[-1]
    allowed = {str(d).strip().lower().lstrip(".") for d in cfg.get("country_domains_ok") or []}
    if cfg.get("skip_foreign_sites", True) and len(ending) == 2 and ending.isalpha() and ending not in allowed:
        return f"goes to {host}, a site outside the U.S. (.{ending})"
    return ""


_trail: dict[str, dict] = {}  # what opening a posting showed: {"final": where the link ended up, "apply": [links]}


def link_problem(url: str, cfg: dict | None = None) -> str:
    """Why a posting's link cannot be trusted, or "". Uses what fetch_posting saw: where the link ended up after
    redirects, and where the page's own Apply links lead."""
    cfg = cfg or settings()
    bad = site_problem(url, cfg)
    if bad:
        return bad
    seen = _trail.get(url) or {}
    final = seen.get("final") or url
    if site_of(final) != site_of(url):
        bad = site_problem(final, cfg)
        if bad:
            return "the link redirects elsewhere: it " + bad
        if (urlparse(final).path or "/").strip("/") == "":
            return f"the link redirects to the front page of {site_of(final)}, not to a job"
    problems = [p for p in (site_problem(a, cfg) for a in seen.get("apply") or []) if p]
    if problems and len(problems) == len(seen.get("apply") or []):
        return "its Apply link " + problems[0]
    return ""


def apply_links(html: str, page_url: str, requests) -> list[str]:
    """Where the page's Apply buttons end up (up to 2 followed), for links that leave the page's own site."""
    from urllib.parse import urljoin
    from bs4 import BeautifulSoup
    out, here = [], site_of(page_url)
    try:
        anchors = BeautifulSoup(html, "html.parser").find_all("a", href=True)
    except Exception:
        return out
    for a in anchors:
        href = urljoin(page_url, a["href"])
        if not href.lower().startswith("http") or not re.search(r"\bapply\b", f"{a.get_text(' ')} {a['href']}", re.I):
            continue
        if site_of(href) == here and "apply" not in urlparse(href).path.lower():
            continue
        try:  # follow it: job boards hide the real address behind their own redirect
            end = requests.get(href, headers=jp.HEADERS, timeout=15, allow_redirects=True).url
        except Exception:
            end = href
        if site_of(end) != here and end not in out:
            out.append(end)
        if len(out) >= 2:
            break
    return out


def fetch_posting(url: str) -> tuple[str, str]:
    """('open' | 'closed' | 'unknown', page text). Never asks you to paste anything."""
    import requests
    _trail.pop(url, None)
    try:
        text = None
        if "linkedin.com" in url:
            linkedin_pause()
            text = jp.fetch_linkedin(url, requests)
            if text is None and getattr(jp.fetch_linkedin, "limited", False):
                return "unknown", ""  # LinkedIn is limiting requests: don't ask it again for the same posting
        if text is None:
            response = requests.get(url, headers=jp.HEADERS, timeout=30, allow_redirects=True)
            if response.status_code in (404, 410):
                return "closed", ""
            _trail[url] = {"final": str(getattr(response, "url", "") or url), "apply": []}
            if not response.ok:
                return "unknown", ""
            text = jp.html_to_text(response.text)
            _trail[url]["apply"] = apply_links(response.text, _trail[url]["final"], requests)
    except Exception:
        return "unknown", ""
    low = text.lower()
    if any(marker in low[:6000] for marker in CLOSED_MARKERS):
        return "closed", text
    if len(text) < 400 or any(m in low[:3000] for m in jp.BLOCKED_MARKERS):
        return "unknown", ""
    return "open", text[:20000]


def verify(j: dict) -> None:
    """Fills j['posting'] (Open / Closed / Could not check / Bad link), j['company_check'] and j['text']."""
    state, text = fetch_posting(j["url"])
    j["link_problem"] = link_problem(j["url"])
    if j["link_problem"]:
        j["posting"], j["text"] = "Bad link", j["description"]
        j["company_check"], j["company_why"] = "Not checked", ""
        return
    if state != "open":
        for other in j["also_on"]:
            other_state, other_text = fetch_posting(other)
            if other_state == "open":
                state, text, j["url"], j["also_on"] = "open", other_text, other, [j["url"]] + [u for u in j["also_on"] if u != other]
                break
    if state == "unknown" and len(j["description"]) >= 400:
        text = j["description"]  # the site's own feed gave the full text within the last few minutes
        j["posting"] = "Open (from the site's feed; page could not be opened)"
    else:
        j["posting"] = {"open": "Open", "closed": "Closed", "unknown": "Could not check"}[state]
    j["text"] = text if len(text) >= len(j["description"]) else j["description"]
    j["company_check"], j["company_why"] = company_check(j, j["text"])


# ---------------------------------------------------------------------------
# Creating the application for one job (the normal JobPilot steps)
# ---------------------------------------------------------------------------
def posting_text(j: dict) -> str:
    header = f"{j['title']} at {j['company']}\nLocation: {j['location']}\n" + (f"Pay: {j['pay']}\n" if j["pay"] else "")
    return j["text"] if j["title"].lower() in j["text"].lower()[:400] else header + "\n" + j["text"]


def location_problem(j: dict, analysis: dict, cfg: dict) -> str:
    """Why this job is outside your area after all, or "". A site's "remote" search (LinkedIn's above all) also
    returns hybrid and on-site jobs in other cities, so the posting itself has the last word: a job that is not
    near you must say it is remote."""
    area = local_area(cfg)
    if not area:
        return ""
    where = str(analysis.get("job_location") or j.get("location") or "").strip()
    arrangement = str((analysis.get("job_requirements") or {}).get("work_arrangement") or "").strip()
    if (j.get("kind") == "local" or in_local_area(str(j.get("location") or ""), area) or in_local_area(where, area)
            or in_local_area(arrangement, area)):
        return ""
    low = arrangement.lower()
    place = where or "its location"
    if re.match(r"\s*(hybrid|on-?site|onsite|in[- ]office|in[- ]person)", low):
        return f"work arrangement is {arrangement}; {place} is outside your area"
    if "remote" in low:
        tied = re.search(r"must (live|reside|be (located|based))|within [^.]{0,20}miles|commut|residents? of", low)
        names = [str(area.get("center") or "")] + [str(p) for p in area.get("places") or []]
        text = str(analysis.get("job_description_raw") or j.get("text") or "")
        if tied and not any(n.strip() and jp.keyword_in(n.strip(), text) for n in names):
            return f"remote only for people living near its offices ({arrangement}); none is in your area"
        return ""
    sources = {j.get("source"), *(j.get("sources") or [])} - {None, ""}
    if (sources and sources <= REMOTE_BOARDS) or re.search(r"\bremote\b", f"{j.get('title')} {j.get('location')}", re.I):
        return ""
    return f"the posting does not say the job is remote, and {place} is outside your area"


def match_resume(j: dict, base_resume: str, rules: list, by_name: dict, min_fit: int) -> tuple[bool, str]:
    """(matches, why). Compares the posting's requirements with your resume: your conditions first (no model
    call), then the job analysis (fit score, citizenship / green card / clearance, title, pay, arrangement).
    A match keeps its analysis in j["analysis"], so creating the application does not analyze it again."""
    text = posting_text(j)
    stub = {"company": j["company"], "job_title": j["title"], "job_location": j["location"]}
    required = {k: v for k, v in jp.required_restrictions_in_text(text).items() if k in jp.skip_restrictions()}
    reasons = [f"requires {jp.RESTRICTION_LABELS[k].lower().replace('u.s.', 'U.S.')}" for k in required]
    hits = jp.posting_mentions_blocked(text)
    if hits:
        reasons.append("posting mentions " + ", ".join(hits))
    if reasons:
        jp.log_not_a_fit(jp.NotAFit(stub, None, reasons), j["url"])
        return False, "; ".join(reasons)
    try:
        analysis = jp.analyze_job(base_resume, text, rules)
    except Exception as err:
        return False, f"could not be matched ({str(err)[:120]})"
    for prev in by_name.get(jp._same_job_name(analysis.get("company"), analysis.get("job_title")), []):
        if jp._same_location(prev.get("location"), analysis.get("job_location")):
            return False, "already done: " + jp.describe_previous(prev)
    score = jp.fit_score(analysis)
    reasons = jp.condition_failures(analysis)
    away = location_problem(j, analysis, settings())
    if away:
        reasons.append(away)
    if reasons or (min_fit and score is not None and score < min_fit):
        err = jp.NotAFit(analysis, score, reasons)
        jp.log_not_a_fit(err, j["url"])
        return False, "; ".join(reasons) if reasons else f"fit {score}%: {(analysis.get('fit') or {}).get('reason', '')}"
    fit = analysis.get("fit") or {}
    flags = jp.describe_restrictions(analysis)
    j["analysis"], j["fit"] = analysis, score
    j["detail"] = (f"FLAG: {flags}. " if flags else "") + str(fit.get("reason") or "")
    return True, j["detail"]


def create_application(j: dict, base_resume: str, rules: list, by_name: dict, min_fit: int) -> tuple[str, str, int | None]:
    """(action, detail, fit). Runs the duplicate check, your conditions, the fit check, then writes the documents."""
    text = posting_text(j)
    required = {k: v for k, v in jp.required_restrictions_in_text(text).items() if k in jp.skip_restrictions()}
    if required:
        return "Skipped", "requires " + ", ".join(jp.RESTRICTION_LABELS[k].lower() for k in required), None
    hits = jp.posting_mentions_blocked(text)
    if hits:
        return "Skipped", "posting mentions " + ", ".join(hits), None

    def check(analysis):
        for prev in by_name.get(jp._same_job_name(analysis.get("company"), analysis.get("job_title")), []):
            if jp._same_location(prev.get("location"), analysis.get("job_location")):
                raise jp.AlreadyDone(prev)
        score = jp.fit_score(analysis)
        reasons = jp.condition_failures(analysis)
        if reasons:
            raise jp.NotAFit(analysis, score, reasons)
        if min_fit and score is not None and score < min_fit:
            raise jp.NotAFit(analysis, score)

    try:
        data = jp._tailor_one(text, j["url"], base_resume, rules, check, jp.study_wanted(None),
                              analysis=j.get("analysis"))
        folder = jp.write_application(data)
    except jp.AlreadyDone as err:
        return "Already done", jp.describe_previous(err.previous), None
    except jp.NotAFit as err:
        jp.log_not_a_fit(err, j["url"])
        fit = err.analysis.get("fit") or {}
        return ("Skipped" if err.reasons else "Not a fit",
                "; ".join(err.reasons) if err.reasons else str(fit.get("reason", "")), err.score)
    except Exception as err:
        return "Failed", str(err)[:200], None
    by_name.setdefault(jp._same_job_name(data.get("company"), data.get("job_title")), []).append(
        {"company": data.get("company"), "title": data.get("job_title"), "location": data.get("job_location"),
         "date": data.get("applied_date"), "folder": folder.name})
    flags = data.get("restriction_flags")
    return "Created", folder.name + (f" [FLAG: {flags}]" if flags else ""), data.get("fit_score")


# ---------------------------------------------------------------------------
# The list: a small history file plus the Excel workbook made from it
# ---------------------------------------------------------------------------
def state_path() -> Path:
    return search_dir() / "search_history.json"


def load_state() -> dict:
    try:
        return json.loads(state_path().read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}


def save_state(state: dict):
    state_path().write_text(json.dumps(state, indent=1, default=str), encoding="utf-8")


def state_key(j: dict) -> str:
    return jp.job_key(j["url"]) or j["url"]


COLUMNS = [("Found", 17), ("Posted", 12), ("Age (days)", 9), ("Job Title", 38), ("Company", 24), ("Location", 22),
           ("Found On", 18), ("Job Link", 14), ("Also Listed At", 16), ("Posting", 22), ("Company Check", 14),
           ("Company Check Details", 36), ("Action", 14), ("Fit %", 8), ("Details", 50), ("Pay (posting)", 20)]
ACTION_COLORS = {"Created": "E3F4E8", "New": "FFF4D6", "Not a fit": "EEEEEE", "Skipped": "EEEEEE",
                 "Closed": "FDE7E5", "Bad link": "FDE7E5", "Suspicious": "FDE7E5", "Failed": "FDE7E5", "Already done": "EEEEEE"}


MATCHED_ACTIONS = ("New", "Created")


def _fill_sheet(ws, rows: list[dict]):
    from openpyxl.styles import Alignment, Font, PatternFill
    for col, (name, width) in enumerate(COLUMNS, 1):
        cell = ws.cell(row=1, column=col, value=name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F3A5F")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = width
    ws.freeze_panes = "E2"
    today = date.today()
    for r, entry in enumerate(rows, 2):
        posted = parse_date(entry.get("posted"))
        values = [entry.get("found", ""), posted, (today - posted).days if posted else "", entry.get("title", ""),
                  entry.get("company", ""), entry.get("location", ""), ", ".join(entry.get("sources", [])),
                  "Open posting", "", entry.get("posting", ""), entry.get("company_check", ""),
                  entry.get("company_why", ""), entry.get("action", ""), entry.get("fit"), entry.get("detail", ""),
                  entry.get("pay", "")]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=r, column=col, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=col in (4, 12, 15))
        link = ws.cell(row=r, column=8)
        link.hyperlink, link.font = entry.get("url", ""), Font(color="1F5FBF", underline="single")
        others = entry.get("also_on") or []
        if others:
            other = ws.cell(row=r, column=9, value=f"Other listing ({len(others)})" if len(others) > 1 else "Other listing")
            other.hyperlink, other.font = others[0], Font(color="1F5FBF", underline="single")
        ws.cell(row=r, column=2).number_format = "yyyy-mm-dd"
        color = ACTION_COLORS.get(entry.get("action", ""))
        if color:
            ws.cell(row=r, column=13).fill = PatternFill("solid", fgColor=color)
    ws.auto_filter.ref = ws.dimensions


def write_workbook(state: dict) -> Path | None:
    from openpyxl import Workbook
    path = jp.OUTPUT_DIR.resolve().parent / RESULTS_NAME
    wb = Workbook()
    rows = sorted(state.values(), key=lambda r: (r.get("found", ""), r.get("posted", "")), reverse=True)
    ws = wb.active
    ws.title = "Jobs Found"
    _fill_sheet(ws, [r for r in rows if r.get("action") in MATCHED_ACTIONS])
    _fill_sheet(wb.create_sheet("Not Matched to Resume"), [r for r in rows if r.get("action") not in MATCHED_ACTIONS])
    notes = wb.create_sheet("How to read this")
    for line in ["Made by  jobpilot search. It is rebuilt on every search; keep your own notes in the tracker.",
                 "Jobs Found: only jobs whose requirements were matched against your resume and passed (Fit % and "
                 "the reason are shown), plus the applications created from them.",
                 "Not Matched to Resume: postings that could not be opened for matching, closed postings and ones "
                 "with warning signs. Jobs that were matched and did not fit are in applications/skipped_not_a_fit.csv.",
                 "One row per job. The same job found on several sites is one row (see Also Listed At).",
                 "Jobs already in your tracker or applications folder are not listed.",
                 "Action: Created = documents are in the applications folder and the tracker. New = listed only "
                 "(auto_create is off, the per-run limit was reached, or the posting could not be checked).",
                 "Not a fit / Skipped = stopped by the fit score or one of your conditions (see Details).",
                 "Closed = the posting was gone or no longer taking applications. Suspicious = warning signs found.",
                 "Company Check is a screen for common scam signs. It is not proof that a company is real: "
                 "look the company up yourself before sharing personal details.",
                 "Rows older than 30 days are removed."]:
        notes.append([line])
    notes.column_dimensions["A"].width = 130
    try:
        wb.save(path)
    except PermissionError:
        print(f"Could not update {path.name}: it is open in Excel. Close it and run the search again "
              "(nothing found is lost).")
        return None
    return path


# ---------------------------------------------------------------------------
# One search run
# ---------------------------------------------------------------------------
def run_search(list_only: bool = False, limit: int | None = None, update_statuses: bool = True,
               waiting_only: bool = False) -> dict:
    """waiting_only: search no site; create the applications for jobs an earlier search listed as New and left
    waiting (the limit for that run was reached, or it was a list-only run)."""
    cfg = settings()
    if update_statuses and cfg["update_statuses_first"] and not waiting_only:
        # First bring the tracker up to date from your email, so the search works from current information.
        print("Updating the tracker from your email replies...")
        jp.run_status_update(quiet_when_not_set_up=True)
        print()
    today = date.today()
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M")
    area = local_area(cfg)
    where = (f"within {area.get('radius_miles')} miles of {area['center']}" + (" or remote" if cfg["include_remote"] else "")
             if area else ", ".join(cfg["locations"]) + (" (remote only)" if cfg["remote_only"] else ""))
    if waiting_only:
        print(f"JobPilot, {stamp}: creating applications for the jobs left waiting in {RESULTS_NAME} (no new search).")
    else:
        print(f"JobPilot search, {stamp}: {', '.join(cfg['titles'])}\n  Where: {where}. Postings up to {cfg['max_age_days']} days old.")
    since = search_from()
    if since and not waiting_only:
        print(f"  Only jobs posted since {since:%Y-%m-%d} (your last cleanup, {since:%Y-%m-%d %H:%M}).")
    if not waiting_only:
        sync_sources(cfg)
    found, report = ([], {"waiting": 0}) if waiting_only else collect(cfg)
    for name, result in report.items():
        print(f"  {name:15} {result if isinstance(result, str) else str(result) + ' postings'}")
    for note in (cfg.get("_notes") or {}).values():
        print(f"  Note: {note}")
    if not any(isinstance(v, int) for v in report.values()):
        print("No site could be searched. Check your internet connection, then run  jobpilot search  again.")

    left_out = {}
    kept = []
    for j in found:
        why = keep(j, cfg, today)
        if why:
            left_out[why] = left_out.get(why, 0) + 1
        else:
            kept.append(j)
    merged = merge(kept)
    linked, by_name, skips = already_handled()
    state = load_state()
    for key in [k for k, v in state.items()
                if (parse_date(v.get("found", "")[:10]) or today) < today - timedelta(days=30)]:
        del state[key]

    new, applied, skipped_before, seen_before = [], 0, 0, 0
    for j in merged:
        if applied_before(j, linked, by_name):
            applied += 1
        elif any((jp.job_key(u) or "") in skips for u in [j["url"], *j["also_on"]]):
            skipped_before += 1
        elif state_key(j) in state or any((jp.job_key(u) or u) in state for u in j["also_on"]):
            seen_before += 1
        else:
            new.append(j)
    if not waiting_only:
        print(f"\n{len(found)} postings read, {len(kept)} match your titles and dates, {len(merged)} after merging "
              f"the same job from different sites.")
        print(f"  {applied} already in your tracker, {skipped_before} skipped before as not a fit, "
              f"{seen_before} listed by an earlier search, {len(new)} new.")

    # Jobs listed earlier but not yet created (limit reached, or a list-only run) get another chance while fresh.
    if cfg["match_resume"]:  # jobs listed before resume matching existed are forgotten and matched afresh
        for key in [k for k, v in state.items() if v.get("action") == "New" and not v.get("analysis")]:
            del state[key]
    waiting = [dict(v, posted=parse_date(v.get("posted")), text=v.get("text", ""), description=v.get("text", ""))
               for v in state.values() if v.get("action") == "New" and v.get("posting", "").startswith("Open")
               and parse_date(v.get("posted"))
               and (waiting_only or (today - parse_date(v.get("posted"))).days <= int(cfg["max_age_days"]))
               and not applied_before(dict(v, also_on=v.get("also_on", [])), linked, by_name)]

    # Settings may have changed since a job was listed (titles, area): judge waiting jobs again. One that no
    # longer fits is forgotten, so a later search can list it afresh if it fits after all.
    for j in list(waiting):
        # asked for by name (waiting_only), a job is not dropped for its age: only for your other rules
        why = keep({**j, "source": (j.get("sources") or [""])[0], **({"posted": today} if waiting_only else {})}, cfg, today)
        if why:
            if waiting_only:
                print(f"  Dropped {j['title']} at {j['company']}: {why}")
            waiting.remove(j)
            state.pop(state_key(j), None)
            continue
        away = location_problem(j, j["analysis"], cfg) if isinstance(j.get("analysis"), dict) else ""
        if away:  # listed by an earlier search, before the posting's own location was checked
            print(f"  Dropped {j['title']} at {j['company']}: {away}")
            jp.log_not_a_fit(jp.NotAFit(j["analysis"], j.get("fit"), [away]), j["url"])
            waiting.remove(j)
            state.pop(state_key(j), None)

    if waiting_only and cfg["verify_postings"]:  # they were listed a while ago: are they still open?
        for n, j in enumerate(list(waiting), 1):
            print(f"  Checking {n} of {len(waiting)}: {j['title']} at {j['company']}")
            still, _ = fetch_posting(j["url"])
            bad = link_problem(j["url"])
            if still == "closed" or bad:
                entry = state.get(state_key(j), {})
                entry["action"], entry["posting"] = ("Bad link", "Bad link") if bad else ("Closed", "Closed")
                entry["detail"] = bad or "the posting is gone or no longer taking applications"
                print(f"    -> {entry['action']}: {entry['detail']}")
                waiting.remove(j)

    for n, j in enumerate(new, 1):
        if cfg["verify_postings"]:
            print(f"  Checking {n} of {len(new)}: {j['title']} at {j['company']}")
            verify(j)
        else:
            j["posting"], j["text"] = "Not checked", j["description"]
            j["company_check"], j["company_why"] = company_check(j, j["description"])
        if j["posting"] == "Bad link":
            j["action"], j["detail"] = "Bad link", j.get("link_problem") or "the link does not lead to the job"
        elif j["posting"] == "Closed":
            j["action"], j["detail"] = "Closed", "the posting is gone or no longer taking applications"
        elif j["company_check"] == "Suspicious":
            j["action"], j["detail"] = "Suspicious", j["company_why"]
        else:
            j["action"], j["detail"] = "New", ""

    for j in new:
        if j["action"] == "New" and not (j["posting"].startswith("Open") and len(j.get("text", "")) >= 400):
            j["action"] = "Not checked"
            j["detail"] = "the posting could not be opened, so it was not matched to your resume; open the link yourself"

    base_resume = jp.BASE_TEXT.read_text(encoding="utf-8") if jp.BASE_TEXT.exists() else ""
    rules = jp.load_rules()
    try:
        min_fit = int(float(jp.cfg("conditions.min_fit_score") or 0))
    except (TypeError, ValueError):
        min_fit = 70
    not_matching = 0
    to_match = [j for j in new if j["action"] == "New"]
    if cfg["match_resume"] and to_match:
        if not base_resume:
            sys.exit('No base resume yet, so jobs cannot be matched. Run:  jobpilot setup --resume "My_Resume.docx"')
        jp.check_api_key()
        checks = max(0, int(cfg["max_checks_per_run"]))
        print(f"\nMatching {min(len(to_match), checks)} posting(s) against your resume (minimum fit {min_fit}%)...")
        for n, j in enumerate(to_match, 1):
            if n > checks:  # left for the next search: not listed until it has been matched
                new.remove(j)
                continue
            ok, why = match_resume(j, base_resume, rules, by_name, min_fit)
            print(f"  {'MATCH   ' if ok else 'no match'} {j['title']} at {j['company']}: {why[:110]}")
            if not ok:
                not_matching += 1
                new.remove(j)
        if len(to_match) > checks:
            print(f"  {len(to_match) - checks} more will be matched by the next search (max_checks_per_run is {checks}).")

    create = (cfg["auto_create"] or waiting_only) and not list_only
    cap = int(limit if limit is not None else (10 ** 6 if waiting_only else cfg["max_applications_per_run"]))
    ready = [j for j in waiting + new if j.get("action") == "New" and j["posting"].startswith("Open")
             and (j["posting"] == "Open" or cfg.get("create_unverified"))
             and j.get("company_check") != "Suspicious" and len(j.get("text", "")) >= 400]
    for j in waiting + new:  # matched from the site's feed, but its page (and so its link) could not be checked
        if j.get("action") == "New" and j["posting"].startswith("Open (") and not cfg.get("create_unverified"):
            j["detail"] = ("matches your resume, but the site blocks automatic visits, so its link was not checked: "
                           "open it yourself, then run  jobpilot tailor \"<link or saved posting>\"")
    created = 0
    if create and ready:
        jp.check_api_key()
        if not base_resume:
            print('No base resume yet, so no applications were created. Run:  jobpilot setup --resume "My_Resume.docx"')
        else:
            print(f"\nCreating applications for {min(cap, len(ready))} of {len(ready)} open, matching jobs...")
            for j in ready:
                if created >= cap:
                    j["detail"] = "waiting: the limit for this run was reached (max_applications_per_run)"
                    continue
                print(f"\n{j['title']} at {j['company']}")
                j["action"], j["detail"], j["fit"] = create_application(j, base_resume, rules, by_name, min_fit)
                print(f"  -> {j['action']}: {j['detail']}")
                created += j["action"] == "Created"
    elif ready:
        for j in ready:
            j["detail"] = j.get("detail") or ("list only: run  jobpilot search  to create it" if list_only
                                              else "listed only (job_search.auto_create is off)")
    for j in new:
        if j["action"] == "New" and not j.get("detail"):
            j["detail"] = ("the posting could not be opened to check it; open the link yourself"
                           if not j["posting"].startswith("Open") else
                           "the posting text was too short to read; run it yourself with  jobpilot tailor")

    for j in waiting + new:
        key = state_key(j)
        previous = state.get(key, {})
        state[key] = {"found": previous.get("found", stamp), "posted": j["posted"].isoformat() if j["posted"] else "",
                      "title": j["title"], "company": j["company"], "location": j["location"],
                      "sources": j.get("sources", []), "url": j["url"], "also_on": j.get("also_on", []),
                      "posting": j.get("posting", ""), "company_check": j.get("company_check", ""),
                      "company_why": j.get("company_why", ""), "action": j["action"], "fit": j.get("fit"),
                      "detail": j.get("detail", ""), "pay": j.get("pay", ""), "kind": j.get("kind", ""),
                      "analysis": j.get("analysis") if j["action"] == "New" else None,
                      "text": j.get("text", "")[:20000] if j["action"] == "New" else ""}
    save_state(state)
    path = write_workbook(state)

    rows = [[j["action"], j["company"], j["title"], j["location"], ", ".join(j.get("sources", [])),
             (today - j["posted"]).days if j["posted"] else "", f"{j['fit']}%" if j.get("fit") is not None else "-",
             j.get("detail", "")]
            for j in waiting + new]
    if rows:
        print()
        jp.print_table(["Result", "Company", "Job title", "Location", "Found on", "Days", "Fit", "Details"], rows,
                       title=f"Jobs from this search: {created} created, {len(rows)} listed"
                             + (f", {not_matching} did not match your resume (see {jp.skip_log_path()})" if not_matching else ""))
    else:
        print("\nNo new jobs this time."
              + (f" {not_matching} new posting(s) did not match your resume (see {jp.skip_log_path()})." if not_matching else ""))
    if path:
        print(f"\nThe list with every link: {path}")
    return {"report": report, "found": len(found), "kept": len(kept), "merged": len(merged), "new": len(new),
            "created": created, "not_matching": not_matching, "left_out": left_out, "workbook": str(path) if path else ""}


# ---------------------------------------------------------------------------
# Running it by itself, a few times a day
# ---------------------------------------------------------------------------
def schedule_times(cfg: dict) -> list[str]:
    times = []
    for value in cfg["schedule_times"]:
        match = re.fullmatch(r"\s*(\d{1,2}):(\d{2})\s*", str(value))
        if match and int(match.group(1)) < 24 and int(match.group(2)) < 60:
            times.append(f"{int(match.group(1)):02d}:{match.group(2)}")
    return sorted(set(times))


def _existing_tasks() -> list[str]:
    done = subprocess.run(["schtasks", "/Query", "/FO", "CSV", "/NH"], capture_output=True, text=True, errors="replace")
    return sorted({line.split(",")[0].strip('"').lstrip("\\") for line in done.stdout.splitlines()
                   if TASK_NAME in line})


def unschedule() -> int:
    if not sys.platform.startswith("win"):
        print("Remove the JobPilot lines from your crontab:  crontab -e")
        return 0
    removed = 0
    for name in _existing_tasks():
        removed += subprocess.run(["schtasks", "/Delete", "/F", "/TN", name], capture_output=True).returncode == 0
    print(f"Removed {removed} scheduled search(es).")
    return removed


def schedule() -> list[str]:
    cfg = settings()
    times = schedule_times(cfg)
    if not times:
        sys.exit('No valid times in job_search.schedule_times. Use 24-hour times such as ["08:00", "13:00", "18:00"].')
    folder = Path.cwd()
    script = Path(jp.__file__).resolve()
    log = search_dir().resolve() / "search_log.txt"
    if not sys.platform.startswith("win"):
        print("Add these lines to your crontab (run  crontab -e ):")
        for t in times:
            hour, minute = t.split(":")
            print(f'  {int(minute)} {int(hour)} * * *  cd "{folder}" && "{sys.executable}" "{script}" search >> "{log}" 2>&1')
        return times
    runner = folder / "jobpilot_search_task.bat"
    runner.write_text("@echo off\r\n"
                      "rem Started by Windows Task Scheduler (made by: jobpilot search --schedule)\r\n"
                      f'cd /d "{folder}"\r\n'
                      "set PYTHONIOENCODING=utf-8\r\n"
                      f'echo ===== %date% %time% =====>> "{log}"\r\n'
                      f'"{sys.executable}" "{script}" search >> "{log}" 2>&1\r\n', encoding="utf-8")
    unschedule()
    for n, t in enumerate(times, 1):
        done = subprocess.run(["schtasks", "/Create", "/F", "/SC", "DAILY", "/ST", t, "/TN", f"{TASK_NAME} {n}",
                               "/TR", f'"{runner}"'], capture_output=True, text=True, errors="replace")
        if done.returncode != 0:
            sys.exit(f"Windows could not create the scheduled task for {t}:\n  {(done.stderr or done.stdout).strip()}")
    print(f"JobPilot will search every day at {', '.join(times)} (Windows Task Scheduler, while you are signed in "
          f"and the computer is on).\n  Each run adds to: {log}\n  Results: {folder / RESULTS_NAME}\n"
          "Change the times in job_search.schedule_times and run this command again. "
          "Stop with:  jobpilot search --unschedule")
    return times


def cmd_search(args):
    if getattr(args, "unschedule", False):
        unschedule()
    elif getattr(args, "schedule", False):
        schedule()
    else:
        run_search(list_only=getattr(args, "list_only", False), limit=getattr(args, "limit", None),
                   update_statuses=not getattr(args, "no_status_update", False),
                   waiting_only=getattr(args, "waiting", False))
