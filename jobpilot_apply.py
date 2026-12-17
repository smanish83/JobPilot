#!/usr/bin/env python3
"""jobpilot apply: fills in (and, when you allow it, submits) the employer's application form in a browser.

    jobpilot apply                      every "Prepared" application in the tracker
    jobpilot apply "<folder>" ...       only these applications
    jobpilot apply --submit             press Submit as well (default: fill, take a picture, stop for your review)
    jobpilot apply --show               show the browser windows instead of working hidden (headless)
    jobpilot apply --parallel 3         how many applications at the same time

What it will and will not do
  * Answers come from YOUR settings (apply.profile, apply.eeo, apply.answers) and from apply_questions.json.
    It never makes an answer up. A required question it has no answer for stops that application; the question is
    written to apply_questions.json, you type the answer once, and the next run uses it everywhere.
  * Race, gender, veteran and disability questions: your apply.eeo values; left empty, it picks the form's own
    "decline to answer" choice.
  * Sites that need an account: it tries apply.default_username / default_password first, then creates an account
    with your email and a new generated password, and reads the verification email from your Gmail.
  * It does NOT solve CAPTCHAs or other "are you a robot" checks. It stops and tells you to finish by hand.
  * LinkedIn Easy Apply works after you sign in once yourself (jobpilot apply --linkedin-login). It goes one
    posting at a time, slowly, with a daily limit. LinkedIn's rules do not allow automated applying, and an
    account that looks automated can be restricted: that risk is yours to weigh.
"""
from __future__ import annotations

import json
import os
import re
import secrets
import string
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime
from pathlib import Path
from urllib.parse import urlparse

import jobpilot as jp

DEFAULTS = jp.DEFAULT_SETTINGS.get("apply", {})
RESULT_FILE, PICTURE = "apply_result.json", "apply_review.png"
LINKS_NAME = "Apply_Links.xlsx"                            # your worklist: paste each employer's application page here
LINK_HEADS = [("Company", 26), ("Job Title", 36), ("Posting", 12), ("Apply Link", 60), ("Result", 16),
              ("Details", 70), ("Folder", 44)]
_lock = threading.Lock()

DECLINE = (r"decline|prefer not|do(n'?t| not) (wish|want|care)|not to (answer|disclose|say|identify|specify)"
           r"|choose not|rather not|no answer")
CAPTCHA = ('iframe[src*="recaptcha/api2/bframe"], iframe[src*="hcaptcha.com"][src*="challenge"], '
           'iframe[src*="challenges.cloudflare.com"], #px-captcha, .g-recaptcha:not([data-size="invisible"])')
SUCCESS = (r"application (has been |was )?(submitted|received|sent)|thank(s| you) for (applying|your (application|interest))"
           r"|we('ve| have) received your application|successfully (applied|submitted)")

SITES = {  # host pattern -> site name
    "greenhouse": r"(^|\.)greenhouse\.io$", "lever": r"(^|\.)lever\.co$", "ashby": r"(^|\.)ashbyhq\.com$",
    "workday": r"(^|\.)myworkdayjobs\.com$",
}
ACCOUNT_SITES = {"workday"}

# label on the form -> which of your answers fits. First match wins; apply.answers always comes before these.
RULES = [
    (r"first name|given name|forename", "first_name"), (r"last name|family name|surname", "last_name"),
    (r"^(full |legal |your )?name\b", "full_name"), (r"e-?mail", "email"),
    (r"(phone|mobile) country code|^country code", "phone_country"), (r"phone|mobile|telephone", "phone"),
    (r"linkedin", "linkedin"), (r"github", "github"), (r"portfolio|website|personal site", "website"),
    (r"current (company|employer|organi[sz]ation)|^(company|organi[sz]ation|org)$", "current_company"),
    (r"current (job )?(title|role|position)|^(job )?title$", "current_title"),
    (r"street|address( line)? ?1|^address$", "address"), (r"zip|postal", "zip"), (r"\bcountry\b", "country"),
    (r"\bstate\b|province", "state"), (r"\bcity\b", "city"),
    (r"location|where are you (currently )?(located|based)|where do you live", "location"),
    (r"sponsor", "needs_sponsorship"),
    (r"(authori[sz]ed|eligible|legally (able|permitted)|right) to work|work authori[sz]ation", "work_authorized"),
    (r"relocat", "willing_to_relocate"),
    (r"salary|compensation|pay (expectation|requirement)|desired pay", "salary_expectation"),
    (r"^(total |overall )?(number of )?years of (professional |relevant |work |overall |total )*experience\W*$", "years_experience"),
    (r"notice period|when can you start|start date|earliest .*start", "start_date"),
    (r"how did you (hear|find|learn)|where did you (hear|find)", "how_heard"),
    (r"\bgender\b|\bsex\b", "eeo.gender"), (r"hispanic|latin[oax]", "eeo.hispanic_latino"),
    (r"\brace\b|ethnic", "eeo.race"), (r"veteran", "eeo.veteran"), (r"disab", "eeo.disability"),
]
CONSENT = r"\bI (agree|acknowledge|consent|certify|understand|have read)|privacy (policy|notice)|terms (of|and)"


# ---------------------------------------------------------------------------
# Your answers
# ---------------------------------------------------------------------------
def settings() -> dict:
    return jp._merge(DEFAULTS, jp.SETTINGS.get("apply") or {})


def profile(cfg: dict, data: dict | None = None) -> dict:
    """apply.profile, with blanks filled from what your resume and settings already say."""
    p = {k: str(v).strip() for k, v in (cfg.get("profile") or {}).items()}
    data = data or {}
    contact = [c.strip() for c in str(data.get("contact") or "").split("|")]
    name = str(data.get("name") or "").split()
    guess = {
        "first_name": name[0] if name else "", "last_name": name[-1] if len(name) > 1 else "",
        "email": next((c for c in contact if re.fullmatch(r"[^@\s]+@[^@\s]+\.\w+", c)), ""),
        "phone": next((c for c in contact if re.fullmatch(r"[+()\d][\d\s().-]{6,}", c)), ""),
        "linkedin": next((c for c in contact if "linkedin.com" in c.lower()), ""),
        "github": next((c for c in contact if "github.com" in c.lower()), ""),
        "location": next((c for c in contact if re.fullmatch(r"[A-Za-z .'-]+,\s*[A-Z]{2}", c)), ""),
        "country": "United States", "how_heard": "LinkedIn", "phone_country": "United States (+1)",
    }
    auth = str(jp.cfg("work_authorization") or "").lower()
    if "authorized" in auth or "citizen" in auth:
        guess["work_authorized"] = "Yes"
    if re.search(r"no (visa )?sponsorship", auth):
        guess["needs_sponsorship"] = "No"
    for key, value in guess.items():
        if not p.get(key):
            p[key] = value
    if p.get("location") and "," in p["location"]:
        city, state = [x.strip() for x in p["location"].split(",", 1)]
        p["city"] = p.get("city") or city
        p["state"] = p.get("state") or state
    p["full_name"] = p.get("full_name") or f"{p.get('first_name', '')} {p.get('last_name', '')}".strip()
    return p


def norm(text: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[*:?]+", " ", str(text or ""))).strip().lower()


def questions_file() -> Path:
    return jp.SETTINGS_FILE.parent / "apply_questions.json"       # next to your settings file


def load_questions() -> dict:
    try:
        return json.loads(questions_file().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def note_question(label: str, options: list[str], company: str, required: bool):
    """A question with no answer goes into apply_questions.json for you to answer once."""
    with _lock:
        known = load_questions()
        entry = known.setdefault(norm(label), {"question": label.strip(), "answer": "", "options": [], "asked_by": []})
        entry["options"] = sorted(set(entry.get("options") or []) | set(options))[:40]
        entry["required"] = bool(entry.get("required") or required)
        if company and company not in entry["asked_by"]:
            entry["asked_by"].append(company)
        questions_file().parent.mkdir(parents=True, exist_ok=True)
        questions_file().write_text(json.dumps(known, indent=2), encoding="utf-8")


def your_answer(label: str, cfg: dict, prof: dict) -> tuple[str | None, bool]:
    """(answer or None, is it an equal-opportunity question). Your own answers first, then the built-in rules."""
    key = norm(label)
    for question, answer in (cfg.get("answers") or {}).items():
        if str(answer).strip() and norm(question) and norm(question) in key:
            return str(answer).strip(), False
    saved = load_questions().get(key) or {}
    if str(saved.get("answer") or "").strip():
        return str(saved["answer"]).strip(), False
    for pattern, field in RULES:
        if re.search(pattern, key, re.I):
            if field.startswith("eeo."):
                return str((cfg.get("eeo") or {}).get(field[4:]) or "").strip(), True
            return (prof.get(field) or None), False
    return None, False


def pick_option(answer: str, options: list[str], eeo: bool = False) -> str | None:
    """The form's own choice that says what your answer says; for an unanswered equal-opportunity question, the
    form's "decline to answer" choice."""
    real = [o for o in options if o.strip() and not re.fullmatch(r"(please )?(select|choose)( one| an option)?\W*|-+", o.strip(), re.I)]
    if eeo and not answer:
        return next((o for o in real if re.search(DECLINE, o, re.I)), None)
    want = norm(answer)
    if not want:
        return None
    for test in (lambda o: norm(o) == want, lambda o: norm(o).startswith(want + " ") or norm(o).startswith(want + ","),
                 lambda o: want in norm(o) and len(want) > 3, lambda o: norm(o) in want and len(norm(o)) > 3):
        hit = next((o for o in real if test(o)), None)
        if hit:
            return hit
    return None


# ---------------------------------------------------------------------------
# Reading and filling a form
# ---------------------------------------------------------------------------
FIELDS_JS = r"""
(rootSelector) => {
  const root = (rootSelector && document.querySelector(rootSelector)) || document;
  const txt = e => (e ? (e.innerText || e.textContent || '') : '').replace(/\s+/g, ' ').trim();
  const shown = e => { const s = getComputedStyle(e), r = e.getBoundingClientRect();
                       return s.visibility !== 'hidden' && s.display !== 'none' && r.width > 0 && r.height > 0; };
  const labelOf = e => {
    if (e.id) { const l = document.querySelector('label[for="' + CSS.escape(e.id) + '"]'); if (l) return txt(l); }
    const wrap = e.closest('label'); if (wrap) return txt(wrap);
    const by = e.getAttribute('aria-labelledby');
    if (by) { const t = by.split(/\s+/).map(i => txt(document.getElementById(i))).join(' ').trim(); if (t) return t; }
    return e.getAttribute('aria-label') || e.getAttribute('placeholder') || e.name || '';
  };
  const groupLabel = e => {
    const f = e.closest('fieldset'); if (f) { const l = f.querySelector('legend'); if (l && txt(l)) return txt(l); }
    const g = e.closest('[role=radiogroup],[role=group]');
    if (g) { const by = g.getAttribute('aria-labelledby'); if (by && txt(document.getElementById(by))) return txt(document.getElementById(by));
             if (g.getAttribute('aria-label')) return g.getAttribute('aria-label'); }
    return '';
  };
  const need = (e, label) => e.required || e.getAttribute('aria-required') === 'true' || /\*\s*$/.test(label)
                             || !!e.closest('.required,[data-required="true"]');
  const out = [], groups = {};
  let n = 0;
  for (const old of document.querySelectorAll('[data-jp]')) old.removeAttribute('data-jp');   // marks from the page before
  for (const e of root.querySelectorAll('input, select, textarea')) {
    const t = (e.tagName === 'INPUT' ? (e.type || 'text') : e.tagName).toLowerCase();
    if (['hidden', 'submit', 'button', 'reset', 'image', 'search', 'password'].includes(t) || e.disabled) continue;
    if (t !== 'file' && t !== 'radio' && t !== 'checkbox' && !shown(e)) continue;
    // upload boxes and tick boxes are often invisible themselves (a styled label stands in for them), but one on a
    // page or step that is not showing is not part of this form
    const p = e.parentElement;
    if (!(e.offsetParent || (p && (p.offsetParent || p === document.body)))) continue;
    if (t === 'radio' || (t === 'checkbox' && e.name && document.querySelectorAll('input[type=checkbox][name="' + CSS.escape(e.name) + '"]').length > 1)) {
      const key = t + ':' + (e.name || groupLabel(e));
      if (!groups[key]) { groups[key] = { kind: t, label: groupLabel(e) || e.name || '', required: false, options: [], ids: [], filled: false };
                          out.push(groups[key]); }
      const g = groups[key], id = 'jp' + (n++);
      e.setAttribute('data-jp', id); g.ids.push(id); g.options.push(labelOf(e));
      g.required = g.required || need(e, g.label); g.filled = g.filled || e.checked;
      continue;
    }
    const id = 'jp' + (n++), label = labelOf(e);
    e.setAttribute('data-jp', id);
    const combo = t !== 'select' && (e.getAttribute('role') === 'combobox' || e.getAttribute('aria-autocomplete') === 'list');
    out.push({ kind: combo ? 'combo' : (t === 'select' ? 'select' : t === 'textarea' ? 'textarea' : t), id, label,
               required: need(e, label), filled: t === 'checkbox' ? e.checked : !!e.value,
               options: t === 'select' ? [...e.options].map(o => o.textContent.trim()) : [] });
  }
  return out;
}
"""


def fill_form(page, cfg: dict, prof: dict, files: dict, company: str, root: str = "") -> list[str]:
    """Fills every field it has an answer for (inside `root` when given). Returns what stops this form from being
    sent: required questions without an answer (also written to apply_questions.json)."""
    missing = []
    for f in page.evaluate(FIELDS_JS, root):
        label, kind = f["label"], f["kind"]
        at = lambda i=None: f'[data-jp="{i or f.get("id")}"]'
        try:
            if kind == "file":
                which = "cover_letter" if re.search(r"cover", label, re.I) else "resume"
                if files.get(which) and (which == "resume" or f["required"] or re.search(r"cover", label, re.I)):
                    page.set_input_files(at(), str(files[which]))
                elif f["required"] and not f["filled"]:
                    missing.append(label or "file upload")
                continue
            if kind == "checkbox":
                if re.search(CONSENT, label, re.I):
                    if cfg.get("accept_terms"):
                        page.check(at(), force=True)
                    elif f["required"]:
                        missing.append(f"consent box (set apply.accept_terms to true): {label[:90]}")
                continue
            answer, eeo = your_answer(label, cfg, prof)
            if kind in ("select", "radio"):
                choice = pick_option(answer or "", f["options"], eeo)
                if choice is None:
                    if f["required"] and not f["filled"]:
                        missing.append(label)
                        note_question(label, f["options"], company, True)
                    elif not eeo and not f["filled"]:
                        note_question(label, f["options"], company, False)
                    continue
                if kind == "select":
                    page.select_option(at(), label=choice)
                else:
                    page.check(at(f["ids"][f["options"].index(choice)]), force=True)
                continue
            if kind == "combo":
                if not answer and not eeo:
                    if f["required"] and not f["filled"]:
                        missing.append(label)
                        note_question(label, [], company, True)
                    continue
                page.click(at())
                if answer:
                    page.fill(at(), answer[:40])
                page.wait_for_timeout(400)
                options = [o.strip() for o in page.locator('[role="option"]:visible').all_inner_texts()]
                choice = pick_option(answer or "", options, eeo)
                if choice is None:
                    page.keyboard.press("Escape")
                    page.fill(at(), "")
                    if f["required"]:
                        missing.append(label)
                        note_question(label, options, company, True)
                    continue
                page.locator('[role="option"]:visible', has_text=choice).first.click()
                continue
            if answer:                                     # plain text, email, tel, number, textarea
                if not f["filled"] or kind != "textarea":
                    page.fill(at(), answer)
            elif f["required"] and not f["filled"]:
                missing.append(label)
                note_question(label, [], company, True)
        except Exception as err:                           # one odd field must not lose the rest of the form
            if f["required"]:
                missing.append(f"{label} (could not be filled: {str(err).splitlines()[0][:80]})")
    return missing


# ---------------------------------------------------------------------------
# Passwords and accounts
# ---------------------------------------------------------------------------
def new_password() -> str:
    alphabet = string.ascii_letters + string.digits
    core = "".join(secrets.choice(alphabet) for _ in range(16))
    return f"{secrets.choice(string.ascii_uppercase)}{secrets.choice(string.ascii_lowercase)}{core}{secrets.choice(string.digits)}{secrets.choice('!#$%*+-?@')}"


def save_login(cfg: dict, site: str, username: str, password: str) -> str:
    """Keeps a job-site login. apply.password_store: "windows" = Windows Credential Manager (through the keyring
    package; encrypted for your Windows user); "tracker" = written into the tracker's Accounts tab as plain text."""
    store = str(cfg.get("password_store") or "windows").lower()
    where = ""
    if store != "tracker":
        try:
            import keyring
            keyring.set_password(f"JobPilot:{site}", username, password)
            keyring.set_password("JobPilot:sites", site, username)       # so the username can be found again
            where = "Windows Credential Manager"
        except Exception as err:
            where = f"NOT SAVED in the password store ({err}); written to the tracker instead"
            store = "tracker"
    _accounts_row(site, username, password if store == "tracker" else "", where or "the tracker (plain text)")
    return where or "the tracker's Accounts tab"


def saved_login(cfg: dict, site: str) -> tuple[str, str] | None:
    try:
        import keyring
        user = keyring.get_password("JobPilot:sites", site)
        secret = keyring.get_password(f"JobPilot:{site}", user) if user else None
        if user and secret:
            return user, secret
    except Exception:
        pass
    return None


def _accounts_row(site: str, username: str, password: str, where: str):
    """One line per job site in the tracker's Accounts tab (the password only when you chose the tracker)."""
    tracker = jp.OUTPUT_DIR.resolve().parent / jp.TRACKER_NAME
    if not tracker.exists():
        return
    with _lock:
        try:
            from openpyxl import load_workbook
            book = load_workbook(tracker)
            ws = book["Accounts"] if "Accounts" in book.sheetnames else book.create_sheet("Accounts")
            if ws.max_row == 1 and not ws.cell(1, 1).value:
                for c, head in enumerate(["Site", "Username", "Password", "Kept in", "Created"], 1):
                    ws.cell(1, c, head)
            row = next((r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value == site), ws.max_row + 1)
            for c, value in enumerate([site, username, password, where, datetime.now().strftime("%Y-%m-%d %H:%M")], 1):
                ws.cell(row, c, value)
            book.save(tracker)
        except Exception as err:
            print(f"  Could not note the {site} account in the tracker ({err}).")


def email_code_or_link(sender_hint: str, since: datetime, wait_seconds: int = 120) -> tuple[str, str]:
    """(code, link) from the newest email that arrived after `since` and mentions the site: the verification code
    and/or the confirm link. Reads your Gmail with the same app password as  jobpilot status."""
    import email
    import imaplib
    address, secret = os.environ.get("JOBSTATUS_GMAIL_ADDRESS"), os.environ.get("JOBSTATUS_GMAIL_APP_PASSWORD")
    if not (address and secret):
        return "", ""
    deadline = time.time() + wait_seconds
    while time.time() < deadline:
        try:
            box = imaplib.IMAP4_SSL("imap.gmail.com")
            box.login(address, secret)
            box.select("INBOX")
            _, found = box.search(None, f'(SINCE "{since:%d-%b-%Y}")')
            for num in reversed(found[0].split()[-25:]):
                _, raw = box.fetch(num, "(RFC822)")
                msg = email.message_from_bytes(raw[0][1])
                try:
                    when = email.utils.parsedate_to_datetime(msg.get("Date")) if msg.get("Date") else None
                except (TypeError, ValueError):
                    when = None
                if when and when.timestamp() < since.timestamp() - 120:   # older than this application: not ours
                    continue
                body = ""
                for part in msg.walk():
                    if part.get_content_type() in ("text/plain", "text/html"):
                        body += (part.get_payload(decode=True) or b"").decode(part.get_content_charset() or "utf-8", "replace")
                head = f"{msg.get('From', '')} {msg.get('Subject', '')}"
                if sender_hint.lower() not in (head + body[:3000]).lower():
                    continue
                code = re.search(r"(?<![\w/=-])(\d{6,8}|[A-Z0-9]{8})(?![\w/=-])", re.sub(r"<[^>]+>", " ", body))
                link = re.search(r'https?://[^\s"\'<>]*(verif|confirm|activate|validate)[^\s"\'<>]*', body, re.I)
                if code or link:
                    box.logout()
                    return (code.group(1) if code else ""), (link.group(0).replace("&amp;", "&") if link else "")
            box.logout()
        except Exception:
            pass
        time.sleep(8)
    return "", ""


def click_text(page, pattern: str, roles=("button", "link")) -> bool:
    for role in roles:
        target = page.get_by_role(role, name=re.compile(pattern, re.I)).first
        try:
            if target.count() and target.is_visible():
                target.click()
                return True
        except Exception:
            continue
    return False


def sign_in_or_create(page, cfg: dict, prof: dict, site: str) -> str:
    """On a site that wants an account: "" when signed in, otherwise why not. Order: a login JobPilot saved for
    this site, then apply.default_username / default_password, then a new account with a generated password."""
    def has_password_box():
        return page.locator('input[type="password"]:visible').count() > 0

    def try_login(user: str, secret: str) -> bool:
        if not has_password_box():
            click_text(page, r"^(sign in|log ?in)$")
            page.wait_for_timeout(800)
        if not has_password_box():
            return False
        page.locator('input[type="email"]:visible, input[type="text"]:visible').first.fill(user)
        page.locator('input[type="password"]:visible').first.fill(secret)
        if not click_text(page, r"^(sign in|log ?in|submit|continue)$", roles=("button",)):
            page.keyboard.press("Enter")
        page.wait_for_timeout(2500)
        return not has_password_box()

    page.wait_for_timeout(1000)
    if not has_password_box() and not page.get_by_role("link", name=re.compile(r"sign in|create account", re.I)).count() \
            and not page.get_by_role("button", name=re.compile(r"sign in|create account", re.I)).count():
        return ""                                          # no account asked for
    email_address = prof.get("email", "")
    tries = [saved_login(cfg, site)]
    if str(cfg.get("default_password") or "").strip():
        tries.append((str(cfg.get("default_username") or "").strip() or email_address, str(cfg["default_password"])))
    for login in [t for t in tries if t]:
        if try_login(*login):
            return ""
    if not cfg.get("create_accounts", True):
        return "the site needs an account and apply.create_accounts is off"
    if not click_text(page, r"create (an )?account|sign up|register|new user"):
        return "the site needs an account, and no way to create one was found"
    page.wait_for_timeout(1200)
    boxes = page.locator('input[type="password"]:visible')
    if not boxes.count():
        return "the create-account form was not understood"
    secret, started = new_password(), datetime.now()
    page.locator('input[type="email"]:visible, input[type="text"]:visible').first.fill(email_address)
    for i in range(boxes.count()):
        boxes.nth(i).fill(secret)
    box = page.locator('input[type="checkbox"]:visible')
    if box.count() and cfg.get("accept_terms"):
        box.first.check(force=True)
    if page.locator(CAPTCHA).count():
        return "the site shows a robot check (CAPTCHA) on account creation: create the account by hand"
    if not click_text(page, r"create (an )?account|sign up|register|submit|continue", roles=("button",)):
        page.keyboard.press("Enter")
    where = save_login(cfg, site, email_address, secret)   # saved before anything else can go wrong
    print(f"    new account on {site} for {email_address}; password kept in {where}")
    page.wait_for_timeout(3000)
    if re.search(r"verif|confirm your e-?mail|check your (e-?mail|inbox)|activation", page.inner_text("body")[:4000], re.I):
        code, link = email_code_or_link(site.split(".")[0], started)
        if link:
            page.goto(link)
        elif code and page.locator('input:visible').count():
            page.locator('input:visible').first.fill(code)
            page.keyboard.press("Enter")
        else:
            return "the site sent a verification email that could not be read (is Gmail set up for jobpilot status?)"
        page.wait_for_timeout(2500)
    if has_password_box() and not try_login(email_address, secret):
        return "the new account could not be signed in to"
    return ""


# ---------------------------------------------------------------------------
# One application
# ---------------------------------------------------------------------------
def site_name(url: str) -> str:
    host = (urlparse(url).netloc or "").lower().split(":")[0]
    return next((name for name, pattern in SITES.items() if re.search(pattern, host)), "")


def _words(text: str) -> set[str]:
    return set(re.findall(r"[a-z0-9+#]+", re.sub(r"\([^)]*\)", " ", str(text or "").lower()))) - {"the", "a", "an", "of", "and", "in", "at", "for", "to"}


def company_slugs(company: str) -> list[str]:
    """Likely names of a company's job board: "Example Corp, Inc." -> examplecorp, example-corp, example."""
    name = re.sub(r"\([^)]*\)", " ", str(company or "").lower())
    name = re.sub(r"\b(inc|llc|ltd|corp|corporation|co|company|group|holdings|technologies|technology)\b\.?", " ", name)
    parts = re.findall(r"[a-z0-9]+", name)
    out = ["".join(parts), "-".join(parts), parts[0] if parts else ""]
    return [s for s in dict.fromkeys(out) if len(s) >= 3]


def find_employer_posting(company: str, title: str) -> tuple[str, str]:
    """(address, where it was found) for the same job on the employer's own Greenhouse, Lever or Ashby job board,
    or ("", ""). LinkedIn does not show its outside Apply link to visitors who are not signed in, so the board is
    looked up by the company's name and the job is matched by its title: the same words, give or take two."""
    import jobpilot_search as js
    want = _words(title)
    if len(want) < 2:
        return "", ""
    boards = (("Greenhouse", "https://boards-api.greenhouse.io/v1/boards/{}/jobs", lambda d: [(j.get("title"), j.get("absolute_url")) for j in d.get("jobs", [])]),
              ("Lever", "https://api.lever.co/v0/postings/{}?mode=json", lambda d: [(j.get("text"), j.get("hostedUrl")) for j in d]),
              ("Ashby", "https://api.ashbyhq.com/posting-api/job-board/{}", lambda d: [(j.get("title"), j.get("jobUrl")) for j in d.get("jobs", [])]))
    for slug in company_slugs(company):
        for site, address, read in boards:
            try:
                jobs = read(js.http_get(address.format(slug)))
            except Exception:
                continue                                   # no board under this name
            best = max(((len(want & _words(t)) / max(len(want | _words(t)), 1), u) for t, u in jobs if t and u), default=(0, ""))
            if best[0] >= 0.75:
                return best[1], f"{site} board \"{slug}\""
    return "", ""


def apply_address(url: str, data: dict | None = None) -> str:
    """Where the form is: the link you gave for this application (--link), else the posting itself when it is on a
    site JobPilot can fill in, else the same job found on the employer's own job board."""
    data = data or {}
    given = str(data.get("apply_url") or "").strip()
    if given:
        url = given
    elif not site_name(url):
        url, where = find_employer_posting(data.get("company", ""), data.get("job_title", ""))
        data["apply_found"] = where
    if not url:
        return ""
    site, parts = site_name(url), urlparse(url)
    if site == "lever" and not parts.path.rstrip("/").endswith("/apply"):
        return url.split("?")[0].rstrip("/") + "/apply"
    if site == "ashby" and not parts.path.rstrip("/").endswith("/application"):
        return url.split("?")[0].rstrip("/") + "/application"
    return url


def documents(folder: Path, data: dict) -> dict:
    """The resume (and cover letter) to upload: PDF when there is one, else Word."""
    stems = data.get("files") or {}
    out = {}
    for kind in ("resume", "cover_letter"):
        names = [f"{stems.get(kind)}.pdf", f"{stems.get(kind)}.docx"] if stems.get(kind) else []
        hit = next((folder / n for n in names if (folder / n).exists()), None)
        if not hit:
            word = "cover" if kind == "cover_letter" else "resume"
            hit = next((p for ext in ("pdf", "docx") for p in sorted(folder.glob(f"*.{ext}"))
                        if word in p.name.lower() and ("cover" in p.name.lower()) == (kind == "cover_letter")), None)
        if hit:
            out[kind] = hit
    return out


def links_file() -> Path:
    return jp.OUTPUT_DIR.resolve().parent / LINKS_NAME


def read_links() -> dict[str, str]:
    """Folder name -> the employer's application page you pasted into Apply_Links.xlsx."""
    if not links_file().exists():
        return {}
    try:
        from openpyxl import load_workbook
        ws = load_workbook(links_file(), read_only=True).active
        rows = ws.iter_rows(values_only=True)
        head = [str(c or "") for c in next(rows, [])]
        at, folder = head.index("Apply Link"), head.index("Folder")
        return {str(r[folder]): str(r[at]).strip() for r in rows
                if len(r) > max(at, folder) and r[folder] and str(r[at] or "").strip().lower().startswith("http")}
    except Exception as err:
        print(f"  {LINKS_NAME} could not be read ({err}).")
        return {}


def write_links(results: list[dict]) -> int:
    """Rewrites Apply_Links.xlsx: one line per application from this run, the ones waiting for a link on top.
    Links you pasted are kept. Returns how many lines still need a link."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    pasted = read_links()
    waiting = lambda r: r["status"] == "Needs you" and not r.get("url")
    rows = sorted(results, key=lambda r: (not waiting(r), r["status"] == "Submitted", str(r.get("company", "")).lower()))
    book = Workbook()
    ws = book.active
    ws.title = "Apply links"
    for c, (name, width) in enumerate(LINK_HEADS, 1):
        cell = ws.cell(1, c, name)
        cell.font, cell.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864")
        ws.column_dimensions[cell.column_letter].width = width
    for n, r in enumerate(rows, 2):
        link = pasted.get(r["folder"]) or r.get("url") or ""
        values = [r.get("company", ""), r.get("title", ""), "Open posting" if r.get("posting") else "", link,
                  r["status"], "paste the employer's application page in column D" if waiting(r) and not link else r["detail"], r["folder"]]
        for c, value in enumerate(values, 1):
            cell = ws.cell(n, c, value)
            cell.alignment = Alignment(vertical="top", wrap_text=c in (2, 6))
        if r.get("posting"):
            ws.cell(n, 3).hyperlink, ws.cell(n, 3).font = r["posting"], Font(color="0563C1", underline="single")
        ws.cell(n, 4).fill = PatternFill("solid", fgColor="FFF2CC" if waiting(r) and not link else "FFFFFF")
    ws.freeze_panes = "A2"
    note = book.create_sheet("How to use")
    for n, line in enumerate([
            "1. Click \"Open posting\" (column C). In your browser, click Apply on the posting.",
            "2. Copy the address of the employer's application page and paste it into Apply Link (column D, yellow).",
            "3. Save and close this file, then run:  jobpilot apply",
            "JobPilot fills in Greenhouse, Lever, Ashby and Workday pages. Other sites come back as \"apply by hand\".",
            "LinkedIn Easy Apply jobs have no outside page: leave their Apply Link empty and apply on LinkedIn.",
            "This file is rewritten by every  jobpilot apply  run. The links you pasted are kept."], 1):
        note.cell(n, 1, line)
    note.column_dimensions["A"].width = 110
    try:
        book.save(links_file())
    except OSError as err:
        print(f"  {LINKS_NAME} was NOT updated ({err.strerror or err}): close it in Excel and run again.")
    return sum(1 for r in rows if waiting(r) and not pasted.get(r["folder"]))


# ---------------------------------------------------------------------------
# LinkedIn: Easy Apply, and reading the employer's page behind the Apply button
# ---------------------------------------------------------------------------
LI_MODAL = '.jobs-easy-apply-modal, div[role="dialog"]'
LI_SENT = r"application (was |has been )?sent|your application was sent|applied (to|\d)"


def is_linkedin(url: str) -> bool:
    return "linkedin.com" in (urlparse(str(url)).netloc or "").lower()


def linkedin_dir() -> Path:
    """A browser profile of its own for LinkedIn: you sign in there once, JobPilot never sees your password."""
    return jp.SETTINGS_FILE.parent / "linkedin_browser"


def linkedin_ready() -> bool:
    return (linkedin_dir() / "signed_in.txt").exists()


def linkedin_today(add: int = 0) -> int:
    """How many Easy Apply applications were sent today (kept so the daily limit holds across runs)."""
    path = jp.SETTINGS_FILE.parent / "linkedin_activity.json"
    try:
        log = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        log = {}
    today = date.today().isoformat()
    if add:
        log = {today: int(log.get(today, 0)) + add}
        path.write_text(json.dumps(log), encoding="utf-8")
    return int(log.get(today, 0))


def open_linkedin(pw, cfg: dict, show: bool):
    options = {"headless": bool(cfg.get("headless", True)) and not show, "args": list(cfg.get("browser_args") or []),
               "viewport": {"width": 1280, "height": 1400}}
    channel = str(cfg.get("browser") or "chrome")
    linkedin_dir().mkdir(parents=True, exist_ok=True)
    try:
        return pw.chromium.launch_persistent_context(str(linkedin_dir()), channel=None if channel == "chromium" else channel, **options)
    except Exception:
        return pw.chromium.launch_persistent_context(str(linkedin_dir()), **options)


def linkedin_login(wait_minutes: int = 10) -> bool:
    """Opens a browser window on LinkedIn's sign-in page and waits while YOU sign in. Nothing is typed for you."""
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        raise SystemExit("This needs the browser driver. Run once:  pip install playwright keyring")
    cfg = settings()
    print("A browser window is opening on LinkedIn. Sign in there yourself (password, and any code LinkedIn asks for).\n"
          f"JobPilot waits up to {wait_minutes} minutes and closes the window when you are in. It does not see your password.")
    with sync_playwright() as pw:
        context = open_linkedin(pw, cfg, show=True)
        page = context.pages[0] if context.pages else context.new_page()
        page.goto("https://www.linkedin.com/login", wait_until="domcontentloaded")
        deadline, ok = time.time() + wait_minutes * 60, False
        while time.time() < deadline:
            try:
                if any(c["name"] == "li_at" and c["value"] for c in context.cookies("https://www.linkedin.com")) \
                        and not re.search(r"/(login|checkpoint|uas)/?", page.url):
                    ok = True
                    break
                page.wait_for_timeout(2000)
            except Exception:
                break                                      # you closed the window
        if ok:
            (linkedin_dir() / "signed_in.txt").write_text(datetime.now().isoformat(timespec="seconds"), encoding="utf-8")
        context.close()
    print("Signed in. JobPilot can now use LinkedIn Easy Apply." if ok else "Not signed in: run it again when you are ready.")
    return ok


ERRORS_JS = r"""
(rootSelector) => {
  const root = document.querySelector(rootSelector) || document, out = [];
  for (const e of root.querySelectorAll('.artdeco-inline-feedback--error, [role="alert"], .fb-dash-form-element__error-text')) {
    const r = e.getBoundingClientRect(); if (!r.width || !(e.innerText || '').trim()) continue;
    const box = e.closest('fieldset, .fb-dash-form-element, .jobs-easy-apply-form-section__grouping, [data-test-form-element]') || e.parentElement;
    const q = box && (box.querySelector('legend, label') || {}).innerText;
    out.push([(q || '').replace(/\s+/g, ' ').trim(), e.innerText.replace(/\s+/g, ' ').trim()]);
  }
  return out;
}
"""


def easy_apply(page, folder: Path, cfg: dict, prof: dict, files: dict, company: str, submit: bool) -> tuple[str, str]:
    """Walks LinkedIn's Easy Apply window. (status, detail)."""
    li = cfg.get("linkedin") or {}
    in_modal = lambda pattern: page.locator(LI_MODAL).get_by_role("button", name=re.compile(pattern, re.I)).first

    def close(keep: bool):
        """Leaves the window: your answers stay on LinkedIn as a draft (keep) or are discarded."""
        try:
            page.locator(LI_MODAL).locator('button[aria-label="Dismiss"], button[aria-label*="Dismiss" i]').first.click(timeout=3000)
            page.wait_for_timeout(600)
            page.get_by_role("button", name=re.compile("^save$" if keep else "^discard$", re.I)).first.click(timeout=3000)
        except Exception:
            pass

    for step in range(15):
        page.wait_for_timeout(900)
        if not page.locator(LI_MODAL).count():
            break
        missing = fill_form(page, cfg, prof, files, company, root=LI_MODAL)
        try:
            page.screenshot(path=str(folder / PICTURE))
        except Exception:
            pass
        if missing:
            close(keep=True)
            return "Needs you", ("no answer for: " + "; ".join(m[:70] for m in missing[:6])
                                 + (f" (+{len(missing) - 6} more)" if len(missing) > 6 else "") + ". Fill them in apply_questions.json")
        send = in_modal(r"^submit application$")
        if send.count() and send.is_visible():
            follow = page.locator(LI_MODAL).locator('input[type="checkbox"][id*="follow" i]')
            if follow.count() and not li.get("follow_company"):
                try:
                    follow.first.uncheck(force=True)
                except Exception:
                    pass
            if not submit:
                close(keep=True)
                return "Ready for review", (f"filled in on LinkedIn and saved there as a draft, not sent: look at {PICTURE}, "
                                            "then run again with --submit (or open the posting and send it yourself)")
            send.click()
            page.wait_for_timeout(3500)
            if re.search(LI_SENT, page.inner_text("body")[:8000], re.I) or not in_modal(r"^submit application$").count():
                linkedin_today(add=1)
                try:
                    in_modal(r"^(done|dismiss|not now)$").click(timeout=2500)
                except Exception:
                    pass
                return "Submitted", "sent with LinkedIn Easy Apply"
            return "Needs you", f"sent, but LinkedIn did not confirm it: check {PICTURE} and the posting before applying again"
        onward = next((b for b in (in_modal(r"^review"), in_modal(r"^(next|continue)")) if b.count() and b.is_visible()), None)
        if onward is None:
            close(keep=True)
            return "Needs you", "the Easy Apply window was not understood (no Next, Review or Submit button): finish by hand"
        onward.click()
        page.wait_for_timeout(1200)
        errors = page.evaluate(ERRORS_JS, LI_MODAL)
        if errors:                                         # LinkedIn refused an answer, or wants one we did not see
            for question, _ in errors:
                if question:
                    note_question(question, [], company, True)
            close(keep=True)
            return "Needs you", ("LinkedIn wants an answer for: " + "; ".join(f"{q or '?'} ({why})"[:90] for q, why in errors[:5])
                                 + ". Fill them in apply_questions.json")
    return "Needs you", "the Easy Apply window had more steps than expected: finish by hand"


def linkedin_one(context, folder: Path, cfg: dict, submit: bool) -> dict | None:
    """One LinkedIn posting, signed in as you. Returns the result of an Easy Apply, or None after saving the
    employer's page (the posting's outside Apply link) for the normal form filler."""
    result = {"folder": folder.name, "status": "Needs you", "detail": "", "site": "linkedin", "url": "",
              "when": datetime.now().isoformat(timespec="seconds")}
    data = json.loads((folder / "content.json").read_text(encoding="utf-8"))
    company = str(data.get("company") or folder.name)
    result.update(company=company, title=str(data.get("job_title") or ""), posting=str(data.get("source") or ""))
    files = documents(folder, data)
    if "resume" not in files:
        return {**result, "status": "Skipped", "detail": "no resume file in this folder"}
    page = context.new_page()
    try:
        page.goto(result["posting"], wait_until="domcontentloaded", timeout=45000)
        page.wait_for_timeout(2500)
        if re.search(r"/(login|authwall|checkpoint|uas/login|signup)", page.url):
            (linkedin_dir() / "signed_in.txt").unlink(missing_ok=True)
            return {**result, "detail": "LinkedIn asks you to sign in again: run  jobpilot apply --linkedin-login"}
        if page.locator(CAPTCHA).count():
            return {**result, "detail": "LinkedIn shows a robot check: open LinkedIn yourself, and try again later"}
        body = page.inner_text("body")[:6000]
        if re.search(r"no longer accepting applications", body, re.I):
            return {**result, "status": "Skipped", "detail": "the posting no longer accepts applications"}
        if re.search(r"\bapplied \d+ \w+ ago|application submitted|you applied", body, re.I):
            return {**result, "status": "Skipped", "detail": "LinkedIn shows you already applied to this job"}
        button = page.locator('button.jobs-apply-button:visible, a.jobs-apply-button:visible, '
                              'button[aria-label*="Apply" i]:visible').first
        if not button.count():
            return {**result, "detail": "no Apply button was found on the LinkedIn posting: apply by hand"}
        label = f"{button.get_attribute('aria-label') or ''} {button.inner_text()}"
        if not re.search(r"easy apply", label, re.I):      # the job is applied for on the employer's own site
            try:
                with context.expect_page(timeout=12000) as opened:
                    button.click()
                outside = opened.value
                outside.wait_for_load_state("domcontentloaded", timeout=20000)
                address = outside.url
                outside.close()
            except Exception:
                return {**result, "detail": "the Apply button did not open the employer's page: apply by hand"}
            data["apply_url"] = address
            (folder / "content.json").write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
            print(f"    {company}: the posting leads to {urlparse(address).netloc}")
            return None
        if not (cfg.get("linkedin") or {}).get("easy_apply", True):
            return {**result, "detail": "an Easy Apply job, and apply.linkedin.easy_apply is off"}
        cap = int((cfg.get("linkedin") or {}).get("max_per_day", 25))
        if submit and linkedin_today() >= cap:
            return {**result, "detail": f"today's limit of {cap} Easy Apply applications is reached (apply.linkedin.max_per_day)"}
        button.click()
        page.wait_for_selector(LI_MODAL, timeout=10000)
        status, detail = easy_apply(page, folder, cfg, profile(cfg, data), files, company, submit)
        return {**result, "status": status, "detail": detail}
    except Exception as err:
        try:
            page.screenshot(path=str(folder / PICTURE))
            (folder / "apply_debug.html").write_text(page.content(), encoding="utf-8")
        except Exception:
            pass
        return {**result, "status": "Failed", "detail": f"{str(err).splitlines()[0][:130]} (page saved as apply_debug.html)"}
    finally:
        page.close()


def linkedin_pass(pw, folders: list[Path], cfg: dict, submit: bool, show: bool) -> dict[str, dict]:
    """LinkedIn postings, one after another with a pause in between (never in parallel, never fast)."""
    import random
    done = {}
    low, high = ((cfg.get("linkedin") or {}).get("pause_seconds") or [8, 20])[:2]
    context = open_linkedin(pw, cfg, show)
    try:
        for n, folder in enumerate(folders):
            if n:
                time.sleep(random.uniform(float(low), float(high)))
            result = linkedin_one(context, folder, cfg, submit)
            if result is not None:
                done[folder.name] = result
            if result and "sign in again" in result["detail"]:
                break                                      # no point trying the rest
    finally:
        context.close()
    return done


def apply_one(browser, folder: Path, cfg: dict, submit: bool, link: str = "") -> dict:
    """Fills one application. status: Submitted | Ready for review | Needs you | Skipped | Failed."""
    result = {"folder": folder.name, "status": "Failed", "detail": "", "site": "", "when": datetime.now().isoformat(timespec="seconds")}
    try:
        data = json.loads((folder / "content.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {**result, "status": "Skipped", "detail": "no content.json in this folder"}
    company = str(data.get("company") or folder.name)
    result["company"], result["title"] = company, str(data.get("job_title") or "")
    files = documents(folder, data)
    if "resume" not in files:
        return {**result, "status": "Skipped", "detail": "no resume file in this folder"}
    source = str(data.get("source") or "")
    result["posting"] = source if source.lower().startswith("http") else ""
    if link:
        data["apply_url"] = link                           # pasted by you into Apply_Links.xlsx
    if not result["posting"] and not data.get("apply_url"):
        return {**result, "status": "Needs you", "detail": "this application has no job link (it was made from pasted text): "
                                                           f"paste the employer's application page into {LINKS_NAME}"}
    address = apply_address(source, data)
    site = site_name(address) if address else ""
    result["site"], result["url"] = site, address
    if not address:
        board = urlparse(source).netloc.removeprefix("www.")
        return {**result, "status": "Needs you",
                "detail": f"needs the employer's application page: {board} hides its Apply link from programs and the job "
                          f"is not on a Greenhouse, Lever or Ashby board of this company. Paste the page into {LINKS_NAME}"}
    if not site or site not in [str(s).lower() for s in cfg.get("sites") or []]:
        return {**result, "status": "Needs you", "detail": f"{urlparse(address).netloc} is not a site JobPilot can fill in yet: apply by hand"}
    if data.get("apply_found"):
        print(f"    {company}: found the same job on its {data['apply_found']}")
    prof = profile(cfg, data)
    context = browser.new_context(accept_downloads=False, viewport={"width": 1280, "height": 1600})
    page = context.new_page()
    try:
        page.goto(address, wait_until="domcontentloaded", timeout=45000)
        page.wait_for_timeout(1500)
        if re.search(r"no longer (open|available|accepting)|position (has been |is )?(filled|closed)|job not found|page not found",
                     page.inner_text("body")[:3000], re.I):
            return {**result, "status": "Skipped", "detail": "the posting is closed"}
        if not page.locator("input[type=file], input[type=email], input[name*=name i]").count():
            click_text(page, r"^apply( now| for this job| manually)?$")
            page.wait_for_timeout(1500)
        if site in ACCOUNT_SITES:
            problem = sign_in_or_create(page, cfg, prof, urlparse(address).netloc)
            if problem:
                return {**result, "status": "Needs you", "detail": problem}
        missing, sent = [], False
        for step in range(8):                              # account sites ask over several pages
            page.wait_for_timeout(800)
            missing = fill_form(page, cfg, prof, files, company)
            page.screenshot(path=str(folder / PICTURE), full_page=True)
            if missing:
                break
            if site in ACCOUNT_SITES and click_text(page, r"^(save and continue|next|continue)$", roles=("button",)):
                continue
            if not submit:
                return {**result, "status": "Ready for review",
                        "detail": f"filled in, not sent: look at {PICTURE}, then run again with --submit"}
            if page.locator(CAPTCHA).count():
                return {**result, "status": "Needs you", "detail": "the site shows a robot check (CAPTCHA): finish by hand"}
            started = datetime.now()
            if not click_text(page, r"^submit( application| your application)?$|^send application$|^apply$", roles=("button",)):
                return {**result, "status": "Needs you", "detail": "the Submit button was not found: finish by hand"}
            page.wait_for_timeout(4000)
            body = page.inner_text("body")[:6000]
            if re.search(r"(security|verification) code", body, re.I) and not re.search(SUCCESS, body, re.I):
                code, _ = email_code_or_link(site, started)
                if not code:
                    return {**result, "status": "Needs you", "detail": "the site emailed a security code that could not be read"}
                boxes = page.locator('input[maxlength="1"]:visible')
                if boxes.count() >= len(code):
                    for i, ch in enumerate(code):
                        boxes.nth(i).fill(ch)
                else:
                    page.locator("input:visible").last.fill(code)
                click_text(page, r"submit|verify|continue", roles=("button",))
                page.wait_for_timeout(4000)
                body = page.inner_text("body")[:6000]
            page.screenshot(path=str(folder / PICTURE), full_page=True)
            if re.search(SUCCESS, body, re.I):
                sent = True
            elif page.locator(CAPTCHA).count():
                return {**result, "status": "Needs you", "detail": "the site asked for a robot check (CAPTCHA) on sending: finish by hand"}
            else:
                return {**result, "status": "Needs you",
                        "detail": f"sent, but the site did not confirm it: check {PICTURE} and your email before applying again"}
            break
        if sent:
            return {**result, "status": "Submitted", "detail": f"sent on {site}; the site confirmed it"}
        return {**result, "status": "Needs you",
                "detail": "no answer for: " + "; ".join(m[:70] for m in missing[:6])
                          + (f" (+{len(missing) - 6} more)" if len(missing) > 6 else "") + ". Fill them in apply_questions.json"}
    except Exception as err:
        try:
            page.screenshot(path=str(folder / PICTURE), full_page=True)
        except Exception:
            pass
        return {**result, "status": "Failed", "detail": str(err).splitlines()[0][:160]}
    finally:
        context.close()


def mark_applied(folder_name: str, site: str):
    """Tracker: Status -> Applied and today's date, for an application the site confirmed."""
    tracker = jp.OUTPUT_DIR.resolve().parent / jp.TRACKER_NAME
    if not tracker.exists():
        return
    with _lock:
        try:
            from openpyxl import load_workbook
            book = load_workbook(tracker)
            ws = book["Applications"] if "Applications" in book.sheetnames else book.active
            head = {str(c.value): i for i, c in enumerate(ws[1], 1) if c.value}
            for r in range(2, ws.max_row + 1):
                if str(ws.cell(r, head.get("Folder", 1)).value or "") == folder_name:
                    if "Status" in head and str(ws.cell(r, head["Status"]).value or "Prepared") == "Prepared":
                        ws.cell(r, head["Status"], "Applied")
                    if "Date Applied" in head and not ws.cell(r, head["Date Applied"]).value:
                        ws.cell(r, head["Date Applied"], date.today())
                    if "Notes" in head:
                        old = str(ws.cell(r, head["Notes"]).value or "")
                        ws.cell(r, head["Notes"], (old + " | " if old else "") + f"Sent by JobPilot on {site}, {date.today()}")
                    break
            book.save(tracker)
        except Exception as err:
            print(f"  Could not update the tracker for {folder_name} ({err}). Is it open in Excel?")


def prepared_folders() -> list[Path]:
    """Applications on the tracker with Status "Prepared" whose folder is still in applications\\."""
    tracker = jp.OUTPUT_DIR.resolve().parent / jp.TRACKER_NAME
    if not tracker.exists():
        return []
    from openpyxl import load_workbook
    book = load_workbook(tracker, read_only=True)
    ws = book["Applications"] if "Applications" in book.sheetnames else book.active
    rows = ws.iter_rows(values_only=True)
    head = [str(c or "") for c in next(rows, [])]
    out = []
    if "Folder" in head and "Status" in head:
        for r in rows:
            name, status = r[head.index("Folder")], r[head.index("Status")]
            if name and str(status or "") == "Prepared" and (jp.OUTPUT_DIR / str(name) / "content.json").exists():
                out.append(jp.OUTPUT_DIR / str(name))
    book.close()
    return out


def run_apply(folders: list[Path], submit: bool | None = None, show: bool = False, parallel: int | None = None,
              force: bool = False, limit: int | None = None) -> list[dict]:
    cfg = settings()
    submit = bool(cfg.get("submit")) if submit is None else submit
    todo = []
    for folder in folders:
        try:
            done = json.loads((folder / RESULT_FILE).read_text(encoding="utf-8"))
        except (OSError, ValueError):
            done = {}
        if done.get("status") == "Submitted" and not force:
            print(f"  already sent: {folder.name} ({done.get('when', '')[:10]})")
            continue
        todo.append(folder)
    todo = todo[:limit] if limit else todo
    if not todo:
        print("Nothing to apply to.")
        return []
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        raise SystemExit("jobpilot apply needs the browser driver. Run once:  pip install playwright keyring")
    links = read_links()

    def source_of(folder: Path) -> dict:
        try:
            return json.loads((folder / "content.json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}

    finished: dict[str, dict] = {}
    on_linkedin = [f for f in todo if is_linkedin(source_of(f).get("source", "")) and not links.get(f.name)
                   and not source_of(f).get("apply_url")]
    li = cfg.get("linkedin") or {}
    if on_linkedin and li.get("enabled", True):
        if linkedin_ready():
            print(f"LinkedIn: {len(on_linkedin)} posting(s), one at a time, signed in as you"
                  f"{' (Easy Apply is filled in, not sent)' if not submit else ''}.")
            with sync_playwright() as pw:
                finished = linkedin_pass(pw, on_linkedin, cfg, submit, show)
            for name, result in finished.items():
                folder = next(f for f in todo if f.name == name)
                (folder / RESULT_FILE).write_text(json.dumps(result, indent=2), encoding="utf-8")
                if result["status"] == "Submitted":
                    mark_applied(name, "LinkedIn Easy Apply")
                print(f"  {result['status']:17} {result.get('company', name)}: {result['detail'][:120]}")
            todo = [f for f in todo if f.name not in finished]
            print()
        else:
            print(f"LinkedIn: {len(on_linkedin)} posting(s) could use your LinkedIn sign-in (Easy Apply, and finding the "
                  "employer's page).\n  Sign in once with:  jobpilot apply --linkedin-login\n")
    if not todo:
        return _report(list(finished.values()))
    workers = max(1, min(int(parallel or cfg.get("parallel") or 1), 6, len(todo)))
    print(f"JobPilot apply: {len(todo)} application(s), {workers} at a time, "
          f"{'SENDING them' if submit else 'filling in only (not sending)'}"
          f"{'' if show or not cfg.get('headless', True) else ', browser hidden'}.\n")

    def work(batch: list[Path]) -> list[dict]:
        out = []
        with sync_playwright() as pw:                      # one browser per worker thread
            options = {"headless": bool(cfg.get("headless", True)) and not show, "args": list(cfg.get("browser_args") or [])}
            channel = str(cfg.get("browser") or "chrome")
            try:
                browser = pw.chromium.launch(channel=None if channel == "chromium" else channel, **options)
            except Exception:
                browser = pw.chromium.launch(**options)    # no Chrome: Playwright's own browser, if installed
            for folder in batch:
                result = apply_one(browser, folder, cfg, submit, links.get(folder.name, ""))
                (folder / RESULT_FILE).write_text(json.dumps(result, indent=2), encoding="utf-8")
                if result["status"] == "Submitted":
                    mark_applied(folder.name, result.get("site", ""))
                print(f"  {result['status']:17} {result.get('company', folder.name)}: {result['detail'][:120]}")
                out.append(result)
            browser.close()
        return out

    batches = [todo[i::workers] for i in range(workers)]
    with ThreadPoolExecutor(max_workers=workers) as pool:
        results = [r for part in pool.map(work, batches) for r in part]
    return _report(list(finished.values()) + results)


def _report(results: list[dict]) -> list[dict]:
    print()
    jp.print_table(["Company", "Job", "Site", "Result", "Details"],
                   [[r.get("company", r["folder"]), r.get("title", ""), r.get("site", ""), r["status"], r["detail"]] for r in results],
                   title=f"{sum(r['status'] == 'Submitted' for r in results)} sent, "
                         f"{sum(r['status'] == 'Ready for review' for r in results)} ready for review, "
                         f"{sum(r['status'] == 'Needs you' for r in results)} need you")
    need_link = write_links(results)
    if need_link:
        print(f"\n{need_link} application(s) need the employer's application page. Open {links_file()}\n"
              "  click each posting, click Apply, paste the address into the yellow Apply Link cell, save, close, "
              "and run  jobpilot apply  again.")
    waiting = [q for q in load_questions().values() if not str(q.get("answer") or "").strip() and q.get("required")]
    if waiting:
        print(f"\n{len(waiting)} question(s) need your answer in {questions_file()}\n"
              '  Type each answer between the quotes after "answer", save, and run  jobpilot apply  again.')
    return results


def applications_for(items: list[str], parallel: int = 1) -> list[Path]:
    """Job links (or a .txt list of links, such as jobs.txt) -> their application folders. A job that has no
    application yet gets one first, by the same steps as  jobpilot tailor : the posting is read, checked against
    your resume and your conditions, and the tailored resume and cover letter are written."""
    import argparse
    links = jp._read_job_list(argparse.Namespace(job=list(items), file=None))

    def existing() -> dict[str, Path | None]:
        known, out = jp.previous_applications(), {}
        for link in links:
            entry = known.get(jp.job_key(link) or "") or {}
            folder = jp.OUTPUT_DIR / str(entry.get("folder") or "-")
            out[link] = folder if (folder / "content.json").exists() else None
        return out

    have = existing()
    new = [link for link in links if have[link] is None]
    if new:
        print(f"{len(new)} of {len(links)} job(s) have no application yet: creating them first "
              "(the same steps as  jobpilot tailor).\n")
        try:
            jp.cmd_tailor(argparse.Namespace(job=new, file=None, parallel=max(1, min(int(parallel or 1), 5)), paste=False,
                                             force=False, study=False, questions=False, no_study=False, ignore_fit=False))
        except SystemExit as stop:                         # tailor stopped (say, no base resume): say why, apply to the rest
            if stop.code not in (None, 0):
                print(stop.code)
        have = existing()
        print()
    folders = []
    for link in links:
        if have[link] is None:
            print(f"  No application for {link}\n    (skipped as not a fit, already handled, or the posting could not be read: see above)")
        elif have[link] not in folders:
            folders.append(have[link])
    return folders


def cmd_apply(args):
    if getattr(args, "linkedin_login", False):
        linkedin_login()
        return
    given = [str(n) for n in getattr(args, "folders", []) or []]
    as_folder = lambda n: next((p for p in (Path(n), jp.OUTPUT_DIR / Path(n).name) if (p / "content.json").exists()), None)
    names = [n for n in given if as_folder(n)]
    jobs = [n for n in given if not as_folder(n)]          # job links, or a list file such as jobs.txt
    not_jobs = [n for n in jobs if not re.match(r"https?://", n, re.I) and not Path(n).is_file()]
    if not_jobs:
        raise SystemExit(f"Not an application folder, a job link or a list file: {not_jobs[0]}")
    folders = [as_folder(n) for n in names]
    if jobs:
        folders += [f for f in applications_for(jobs, getattr(args, "parallel", None) or 1) if f not in folders]
    elif not given:
        folders = prepared_folders()
    names = [Path(n) for n in names]
    link = str(getattr(args, "link", "") or "").strip()
    if link:                                               # the employer's application page, given by you
        if len(names) != 1 or not link.lower().startswith("http"):
            raise SystemExit('--link goes with exactly one application:  jobpilot apply "<folder>" --link "https://..."')
        content = folders[0] / "content.json"
        data = json.loads(content.read_text(encoding="utf-8"))
        data["apply_url"] = link
        content.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    run_apply(folders, submit=True if getattr(args, "submit", False) else None, show=getattr(args, "show", False),
              parallel=getattr(args, "parallel", None), force=getattr(args, "force", False), limit=getattr(args, "limit", None))
