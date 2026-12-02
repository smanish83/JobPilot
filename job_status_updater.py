#!/usr/bin/env python3
"""
job_status_updater.py - JobPilot's application status updater  (also:  jobpilot status)

Reads your Gmail, finds replies to your job applications (confirmations,
rejections, interview invites, assessments), and updates Job_Application_Tracker.xlsx:

  * Status, Date Applied and Notes on the "Applications" tab
  * New teal columns AB:AI  (confirmation date, first-response date, response
    type, REJECTION DATE, REJECTION REASON as stated, days to response, email link,
    match confidence)
  * "Response Times" tab  - how long each company took to answer + summary stats
  * Row colours (Excel conditional formatting, follows the Status drop-down):
      red = rejected | orange = no response / withdrawn / role filled or cancelled
      dark green = interview stages (darker = further along) | gold = offer
      light orange = applied 14+ days with no reply | light blue = applied | grey = prepared
  * "Email Log" tab       - every email that was read, what it was classified as,
    and which tracker row it was matched to (or why it was not matched)

It never deletes anything. Already-processed emails are skipped (Message-ID is
kept in the Email Log), so you can run it as often as you like.

ONE-TIME SETUP (Windows)
  1. Gmail needs an APP PASSWORD here, not your normal password:
       - turn on 2-Step Verification at myaccount.google.com/security
       - create one at myaccount.google.com/apppasswords (name it "JobPilot"); copy the 16 letters
     Your normal password gives "Application-specific password required". Changing your
     Google password revokes app passwords: create a new one afterwards.
  2. In a terminal:
        setx JOBSTATUS_GMAIL_ADDRESS "you@gmail.com"
        setx JOBSTATUS_GMAIL_APP_PASSWORD "xxxx xxxx xxxx xxxx"
        pip install openpyxl tzdata
     (close and re-open the terminal after setx)

RUN MANUALLY
     python job_status_updater.py                  # last 30 days (or since the last run)
     python job_status_updater.py --dry-run        # show what would change, write nothing
     python job_status_updater.py --since 2026-10-01
     python job_status_updater.py --tracker "C:\\path\\Job_Application_Tracker.xlsx"

RUN AUTOMATICALLY (daily 8:00 AM via Windows Task Scheduler)
     python job_status_updater.py --install-schedule 08:00
   (remove with:  schtasks /Delete /TN JobStatusUpdater /F)

NOTE: close the tracker in Excel before running - Excel locks the file.
Only the read-only IMAP connection is used; the script cannot send or delete mail.
"""
from __future__ import annotations

import argparse
import email
import html as _html
import imaplib
import os
import re
import subprocess
import sys
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta, timezone
from email.header import decode_header, make_header
from email.utils import parsedate_to_datetime
from pathlib import Path

try:
    from zoneinfo import ZoneInfo
    CHI = ZoneInfo("America/Chicago")
except Exception:  # tzdata missing on Windows -> fixed offset fallback (CDT)
    CHI = timezone(timedelta(hours=-5))

TRACKER_NAME = "Job_Application_Tracker.xlsx"
APPS = "Applications"

# --- Applications-tab column numbers (match jobpilot.TRACKER_COLUMNS) ----------
C_DATE, C_COMPANY, C_TITLE, C_LINK = 1, 2, 3, 17
C_STATUS, C_DATE_APPLIED, C_NOTES = 20, 21, 27
# --- columns added by this script (teal headers) -----------------------------------------
NEW_COLS = [  # (col, header, width)
    (28, "Application Confirmed (email)", 16),
    (29, "First Response Date", 14),
    (30, "Response Type", 20),
    (31, "Rejection Date", 13),
    (32, "Rejection Reason (as stated in email)", 48),
    (33, "Days to First Response", 12),
    (34, "Email Link", 12),
    (35, "Match Confidence", 16),
    (36, "Manual Rejection Override", 16),
    (37, "Manual Rejection Date", 14),
    (38, "Rejected via", 14),
]
C_CONF, C_FIRST, C_RTYPE, C_REJ, C_REASON, C_DAYS, C_ELINK, C_MCONF = 28, 29, 30, 31, 32, 33, 34, 35

STATUS_RANK = {"": 0, "Prepared": 1, "Applied": 2, "No Response": 2, "Recruiter Screen": 3,
               "Technical Interview": 4, "Final Interview": 5, "Offer": 6, "Rejected": 5, "Withdrawn": 99}

# =========================================================================================
# 1. EMAIL CLASSIFICATION
# =========================================================================================
Q = r"['\u2019]"  # straight or curly apostrophe
REJECT_PATTERNS = [
    rf"decided not to (?:move|proceed|continue)", rf"not (?:be )?(?:moving|proceeding) forward",
    rf"will not be (?:moving|proceeding|continuing)", rf"(?:moving|move|proceed) forward with (?:other|another)",
    rf"(?:decided|chosen|chose|opted) to (?:pursue|go with|select) (?:other|another|a candidate)",
    rf"pursue (?:other|another) (?:candidate|applicant)", rf"concentrate (?:our )?attention on other",
    rf"not (?:been )?selected", rf"no longer (?:under|being) consider", rf"position (?:has been|was) filled",
    rf"didn{Q}t work out", rf"(?:isn{Q}t|not) an? (?:ideal|good|strong) (?:fit|match)",
    rf"unfortunately[^.]{{0,100}}(?:not|unable|no longer)", rf"we regret to inform",
    rf"better match", rf"other candidates (?:who|whose|with)",
]
CLOSED_PATTERNS = [r"(?:role|position|requisition|job)[^.]{0,40}(?:has been|is|was) (?:cancel+ed|closed|put on hold)",
                   r"at this time, the role has been cancel+ed"]
INTERVIEW_PATTERNS = [r"interview (?:is )?(?:confirmed|scheduled|invitation|slot|reminder)", r"schedule (?:a |your )?(?:virtual )?interview",
                      r"invite[ds]? (?:you )?(?:to|for) (?:a |an |the )?(?:screening|interview|pre-screen|call)",
                      r"pre-?screen", r"phone screen", r"screening (?:call|with)", r"video interview", r"f2f interview",
                      r"onsite interview", r"on-site interview", r"would like to (?:speak|talk|connect|set up)"]
ASSESS_PATTERNS = [r"assessment", r"coding (?:challenge|test)", r"hackerrank", r"codility", r"take-?home"]
ACTION_PATTERNS = [r"consent", r"document request", r"eeo self-identification", r"complete (?:your|the) (?:form|profile)"]
ACK_PATTERNS = [r"received (?:your|the) application", r"confirm that we have received", r"application (?:has been |was )?(?:received|submitted|sent)",
                r"thank you for (?:applying|your application|your interest|showing interest|taking the time to (?:apply|submit))",
                r"thanks for applying", r"your application was sent to", r"application confirmation", r"confirmation of application"]
REASON_CUES = re.compile(r"(more closely|closely match|better match|best meet|better suited|qualified (?:applicants|candidates)|"
                         r"many (?:qualified )?(?:applicants|candidates)|high volume|ideal fit|cancel+ed|has been filled|"
                         r"skills and (?:background|experience)|experience that align|other (?:candidates|applicants)|didn.t work out)", re.I)


def _any(patterns, text):
    return any(re.search(p, text, re.I) for p in patterns)


def classify(subject: str, body: str) -> tuple[str, str]:
    """Return (category, reason). Category: REJECTION, ROLE_CLOSED, INTERVIEW, INTERVIEW_CANCELLED,
    ASSESSMENT, ACTION, ACK or OTHER.  reason is only filled for REJECTION / ROLE_CLOSED."""
    subj, text = subject or "", f"{subject}\n{(body or '')[:6000]}"
    if re.match(r"\s*(?:canceled|cancelled)\b", subj, re.I):
        return "INTERVIEW_CANCELLED", ""
    if _any(REJECT_PATTERNS, text):
        return "REJECTION", extract_reason(body)
    if _any(CLOSED_PATTERNS, text):
        return "ROLE_CLOSED", extract_reason(body) or "Role cancelled by the employer"
    if _any(INTERVIEW_PATTERNS, text):
        return "INTERVIEW", ""
    if _any(ASSESS_PATTERNS, text):
        return "ASSESSMENT", ""
    if _any(ACTION_PATTERNS, text):
        return "ACTION", ""
    if _any(ACK_PATTERNS, text):
        return "ACK", ""
    return "OTHER", ""


def extract_reason(body: str) -> str:
    """Pick the sentence that states WHY (companies mostly send form letters, so this is often generic)."""
    flat = re.sub(r"\s+", " ", re.sub(r"https?://\S+|\[[^\]]*\]\([^)]*\)", " ", body or ""))
    sentences = re.split(r"(?<=[.!?])\s+", flat)
    for s in sentences:
        if REASON_CUES.search(s) and not re.search(r"keep (?:an eye|your)|stay (?:connected|in touch)", s, re.I):
            return s.strip()[:260]
    for s in sentences:  # fall back to the sentence that carries the decision itself
        if _any(REJECT_PATTERNS, s):
            return s.strip()[:260] + "  [no specific reason given]"
    return "No specific reason given in the email"


# =========================================================================================
# 2. MATCHING AN EMAIL TO A TRACKER ROW
# =========================================================================================
GENERIC = {"technologies", "technology", "solutions", "software", "systems", "group", "services", "inc", "llc", "corp",
           "corporation", "company", "global", "america", "americas", "north", "health", "talent", "staffing", "consulting",
           "partners", "digital", "the", "and", "investments", "stores", "financial", "recruiting", "ventures", "labs"}
TITLE_STOP = {"the", "and", "of", "for", "in", "at", "a", "an", "to", "with", "on", "remote", "hybrid", "us", "usa", "full",
              "time", "-", "&", "i", "ii", "iii"}
SYN = {"sr": "senior", "sw": "software", "engineering": "engineer", "engineers": "engineer", "developer": "developer"}


def company_keys(name: str) -> tuple[str, set[str]]:
    # short parentheticals are aliases ("VIZIO (Walmart)"); long ones are recruiter blurbs and are ignored
    alias = " ".join(m for m in re.findall(r"\(([^)]*)\)", name or "") if len(m.split()) <= 2)
    base = re.sub(r"\(.*?\)", " ", name or "")
    base = re.sub(r"[^a-z0-9 &.-]", " ", base.lower())
    words = [w for w in re.split(r"\s+", base) if w]
    full = " ".join(w for w in words if w not in {"inc", "inc.", "llc", "corp", "corporation", "ltd", "co"}).strip()
    toks = {w.strip(".-") for w in words if len(w.strip(".-")) >= 4 and w.strip(".-") not in GENERIC}
    toks |= {w for w in re.findall(r"[a-z0-9]+", alias.lower()) if len(w) >= 4 and w not in GENERIC}
    return full, toks


def title_tokens(text: str) -> set[str]:
    words = re.findall(r"[a-z0-9+#]+", (text or "").lower())
    return {SYN.get(w, w) for w in words if w not in TITLE_STOP and len(w) > 1}


REQ_RE = re.compile(r"\b(?:JR|REQ_?|R)?-?\d{5,}(?:-\d+)?\b|\bJR\d+\b|\b\d{4}-\d{5,}\b", re.I)


@dataclass
class Row:
    n: int
    company: str
    title: str
    link: str
    date: date | None
    status: str


@dataclass
class Mail:
    msg_id: str
    when: datetime            # timezone-aware
    sender: str
    subject: str
    body: str
    link: str = ""
    category: str = ""
    reason: str = ""
    override_status: str = ""  # optional: force "Recruiter Screen" etc.
    force_rows: list = field(default_factory=list)  # optional: tracker rows chosen by a human/agent
    force_note: str = ""
    first_response: bool = True   # False = later-stage email whose true first reply is unknown


@dataclass
class Match:
    rows: list[Row] = field(default_factory=list)
    confidence: str = "None"   # High / Medium / Low / None
    note: str = ""


def match_mail(mail: Mail, rows: list[Row]) -> Match:
    hay_subject, hay_from = mail.subject.lower(), mail.sender.lower()
    hay_body = (mail.body or "")[:1500].lower()
    best, best_score = {}, 0
    for r in rows:  # score each distinct company
        full, toks = company_keys(r.company)
        if not full:
            continue
        score = 0
        if full in hay_subject: score += 5
        if full in hay_from: score += 4
        if full in hay_body: score += 2
        for t in toks:
            if re.search(rf"\b{re.escape(t)}(?:s|\u2019s|'s)?\b", hay_subject): score += 3
            if re.search(rf"(?<![a-z0-9]){re.escape(t)}", hay_from): score += 3
            if re.search(rf"\b{re.escape(t)}(?:s|\u2019s|'s)?\b", hay_body): score += 1
        if score:
            best.setdefault(r.company, [0, []])
            best[r.company][0] = max(best[r.company][0], score)
            best[r.company][1].append(r)
    if not best:
        return Match(note="No company in the tracker matches this email")
    ranked = sorted(best.items(), key=lambda kv: -kv[1][0])
    if ranked[0][1][0] < 3 or (len(ranked) > 1 and ranked[0][1][0] == ranked[1][1][0]
                               and company_keys(ranked[0][0])[0] != company_keys(ranked[1][0])[0]
                               and not _same_family(ranked[0][0], ranked[1][0])):
        return Match(note="Company match too weak or ambiguous")
    cands = _dedupe_family(ranked[0][1][1], ranked)  # rows of the winning company (+ aliases, e.g. LTM/LTIMindtree)
    # 1) requisition id present in email AND in the row's link/title
    reqs = {x.upper().strip("-") for x in REQ_RE.findall(f"{mail.subject} {mail.body[:3000]}")}
    for r in cands:
        blob = f"{r.link} {r.title}".upper()
        if any(q in blob for q in reqs if len(q) >= 6):
            return _finish(mail, [r], "High", "Requisition ID matches the job link", strong=True)
    # 1b) the email names a requisition and every employer-site link names a DIFFERENT one -> another job
    long_ids = {q for q in reqs if len(re.sub(r"\D", "", q)) >= 6}
    def employer_id(r):
        if not r.link or re.search(r"linkedin\.com|indeed\.com|dice\.com", r.link, re.I):
            return None
        m = re.findall(r"\d{6,}", r.link)
        return m[-1] if m else None
    if long_ids and cands and all(employer_id(r) and not any(employer_id(r) in q for q in long_ids) for r in cands):
        return Match(confidence="Low", note=f"Email is about requisition {sorted(long_ids)[0]}; the tracker row is a different posting")
    # 2) title overlap
    email_tokens = title_tokens(f"{mail.subject} {mail.body[:1200]}")
    scored = []
    for r in cands:
        tt = title_tokens(r.title)
        scored.append((len(tt & email_tokens) / len(tt) if tt else 0.0, r))
    scored.sort(key=lambda x: -x[0])
    top = scored[0][0]
    tied = [r for s, r in scored if abs(s - top) < 1e-9]
    if len({r.title.lower() for r in tied}) == 1 and len(tied) > 1:      # same job prepared more than once
        return _finish(mail, tied, "High" if top >= 0.75 else "Medium", "Duplicate tracker rows - all updated")
    if len(tied) > 1:
        return Match(note=f"{len(tied)} {ranked[0][0]} rows fit equally well - review manually")
    runner = scored[1][0] if len(scored) > 1 else 0.0
    if len({(r.title, r.link) for r in cands}) == 1:
        conf = "Medium" if top < 0.75 else "High"; why = "Only one tracker row for this company"
    elif top >= 0.75 and top - runner >= 0.15:
        conf, why = "High", f"Job title matches ({top:.0%})"
    elif top >= 0.4 and top - runner >= 0.15:
        conf, why = "Medium", f"Job title partly matches ({top:.0%})"
    else:
        return Match(note=f"Several {ranked[0][0]} rows, job title not distinctive - review manually")
    return _finish(mail, [scored[0][1]], conf, why)


def _same_family(a: str, b: str) -> bool:
    ka, kb = company_keys(a)[1], company_keys(b)[1]
    return bool(ka & kb) or company_keys(a)[0] in company_keys(b)[0] or company_keys(b)[0] in company_keys(a)[0]


def _dedupe_family(rows, ranked):
    names = {rows[0].company}
    for name, (_, rs) in ranked[1:]:
        if _same_family(rows[0].company, name):
            rows = rows + rs
    return list({r.n: r for r in rows}.values())


def _finish(mail: Mail, rows: list[Row], conf: str, why: str, strong: bool = False) -> Match:
    note = why
    for r in rows:   # an email older than the row's own prepared-date cannot be a reply to that package
        if r.date and mail.when.astimezone(CHI).date() < r.date - timedelta(days=2):
            exact = len(title_tokens(r.title) & title_tokens(f"{mail.subject} {mail.body[:1200]}")) == len(title_tokens(r.title))
            if not strong and not exact:
                return Match(confidence="Low", note=f"Email ({mail.when.astimezone(CHI):%m/%d}) predates tracker row ({r.date:%m/%d}) and the job title is not an exact match - probably a different application")
            conf = "Medium"; note += f"; email ({mail.when.astimezone(CHI):%m/%d}) predates the tracker row date ({r.date:%m/%d}) - verify"
    return Match(rows=rows, confidence=conf, note=note)


# =========================================================================================
# 3. WRITING TO THE WORKBOOK
# =========================================================================================
def load_rows(ws) -> list[Row]:
    out = []
    for n in range(2, ws.max_row + 1):
        company = ws.cell(n, C_COMPANY).value
        if not company:
            continue
        cell = ws.cell(n, C_LINK)
        d = ws.cell(n, C_DATE).value
        out.append(Row(n, str(company), str(ws.cell(n, C_TITLE).value or ""),
                       str((cell.hyperlink.target if cell.hyperlink else cell.value) or ""),
                       d.date() if isinstance(d, datetime) else d, str(ws.cell(n, C_STATUS).value or "")))
    return out


def ensure_columns(ws):
    from openpyxl.styles import Alignment, Font, PatternFill
    for col, header, width in NEW_COLS:
        c = ws.cell(1, col, header)
        c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor="0F766E")
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[ws.cell(1, col).column_letter].width = width
    ws.auto_filter.ref = f"A1:{ws.cell(1, NEW_COLS[-1][0]).column_letter}1000"
    if not any("AJ" in str(dv.sqref) for dv in ws.data_validations.dataValidation):
        from openpyxl.worksheet.datavalidation import DataValidation
        d1 = DataValidation(type="list", formula1='"Rejected"', allow_blank=True); d1.add("AJ2:AJ1000"); ws.add_data_validation(d1)
        d2 = DataValidation(type="list", formula1='"LinkedIn,Email,Phone,Recruiter,Other"', allow_blank=True); d2.add("AL2:AL1000"); ws.add_data_validation(d2)
    for n in range(2, ws.max_row + 1):
        if ws.cell(n, C_COMPANY).value and ws.cell(n, C_DAYS).value is None:
            c = ws.cell(n, C_DAYS, f'=IF({ws.cell(n, C_FIRST).coordinate}="","",{ws.cell(n, C_FIRST).coordinate}-'
                                    f'IF({ws.cell(n, C_CONF).coordinate}<>"",{ws.cell(n, C_CONF).coordinate},{ws.cell(n, C_DATE).coordinate}))')
            c.number_format = "0"; c.font = Font(name="Arial", size=10)


def _set(ws, n, col, value, fmt=None, overwrite=False):
    from openpyxl.styles import Font
    c = ws.cell(n, col)
    if c.value in (None, "") or overwrite:
        c.value = value
        c.font = Font(name="Arial", size=10)
        if fmt: c.number_format = fmt
        return True
    return False


def status_for(mail: Mail, current: str) -> str:
    cat = mail.category
    if cat in ("REJECTION", "ROLE_CLOSED"):
        new = "Rejected"
    elif mail.override_status:
        new = mail.override_status
    elif cat == "RECRUITER":
        new = "Recruiter Screen"
    elif cat == "INTERVIEW":
        t = f"{mail.subject}".lower()
        new = "Final Interview" if re.search(r"onsite|on-site|f2f|final|panel", t) else \
              "Technical Interview" if re.search(r"technical", t) else "Recruiter Screen"
    elif cat in ("ASSESSMENT", "ACTION", "ACK", "INTERVIEW_CANCELLED"):
        new = "Applied" if cat in ("ACK", "ASSESSMENT", "ACTION") else current
    else:
        return current
    if current == "Withdrawn" or current == "Offer":
        return current
    if new == "Rejected" or STATUS_RANK.get(new, 0) > STATUS_RANK.get(current or "", 0):
        return new
    return current


RESPONSE_LABEL = {"RECRUITER": "Recruiter contact", "REJECTION": "Rejection", "ROLE_CLOSED": "Role cancelled", "INTERVIEW": "Interview / screening invite",
                  "ASSESSMENT": "Assessment request", "ACTION": "Paperwork / consent request"}


def apply_mail(ws, mail: Mail, match: Match, today: date) -> list[str]:
    """Write one classified email to its matched rows. Returns a short change list."""
    changes = []
    d = mail.when.astimezone(CHI).date()
    for r in match.rows:
        n = r.n
        cur = str(ws.cell(n, C_STATUS).value or "")
        if mail.category == "ACK":
            if _set(ws, n, C_CONF, d, "yyyy-mm-dd"): changes.append(f"row {n}: application confirmed {d}")
            _set(ws, n, C_DATE_APPLIED, d, "yyyy-mm-dd")
        elif mail.category in RESPONSE_LABEL:
            if mail.first_response and _set(ws, n, C_FIRST, d, "yyyy-mm-dd"):
                _set(ws, n, C_RTYPE, RESPONSE_LABEL[mail.category])   # type of the FIRST reply only
            if mail.category in ("REJECTION", "ROLE_CLOSED"):
                ws.cell(n, C_REJ, d).number_format = "yyyy-mm-dd"
                ws.cell(n, C_REASON, mail.reason)
                ws.cell(n, C_REASON).alignment = __import__("openpyxl").styles.Alignment(wrap_text=True, vertical="top")
        elif mail.category == "INTERVIEW_CANCELLED":
            pass
        new = status_for(mail, cur)
        if new != cur:
            ws.cell(n, C_STATUS, new); changes.append(f"row {n}: status {cur or '-'} -> {new}")
        if match.confidence != "None":
            ws.cell(n, C_MCONF, match.confidence)
        if mail.link:
            c = ws.cell(n, C_ELINK, "Open email"); c.hyperlink = mail.link
        tag = f"[auto {today:%Y-%m-%d}] "
        label = {"INTERVIEW_CANCELLED": "Interview cancelled by employer"}.get(mail.category, RESPONSE_LABEL.get(mail.category, ""))
        if label:
            line = f"{tag}{label} on {d:%m/%d}" + (f" - {mail.reason}" if mail.reason and mail.category == "REJECTION" else "")
            if match.confidence == "Medium": line += " (medium confidence - " + match.note + ")"
            old = ws.cell(n, C_NOTES).value
            ws.cell(n, C_NOTES, f"{old}\n{line}" if old else line)
    return changes



# --- Row colours -----------------------------------------------------------------------
STALE_DAYS = 14   # an "Applied" row with no reply after this many days turns light orange
# (name, fill, font colour, legend text). First matching rule wins (stop-if-true).
COLOR_LEGEND = [
    ("orange",  "F79646", "000000", "No response / withdrawn / role filled, closed or cancelled (not going ahead)"),
    ("red",     "E53935", "FFFFFF", "Rejected (including manual override in column AJ)"),
    ("gold",    "FFC000", "000000", "Offer"),
    ("final",   "0B3D1E", "FFFFFF", "Final interview (darkest green)"),
    ("tech",    "14532D", "FFFFFF", "Technical interview (dark green)"),
    ("screen",  "2E7D32", "FFFFFF", "Recruiter screen / interview scheduled (green)"),
    ("stale",   "FCE4D6", "000000", f"Applied, no reply after {STALE_DAYS}+ days (light orange)"),
    ("applied", "DDEBF7", "000000", "Applied, waiting (light blue)"),
    ("prepared", "F2F2F2", "595959", "Prepared, not yet applied (grey)"),
]


def _color_formulas(last_row: int) -> dict:
    t, u, ac, ad, af = "$T2", "$U2", "$AC2", "$AD2", "$AF2"
    closed = "OR(" + ",".join(f'ISNUMBER(SEARCH("{w}",{af}))' for w in ("filled", "cancel", "on hold", "closed")) + f',{ad}="Role cancelled")'
    return {
        "orange":  f'AND($AJ2<>"Rejected",OR({t}="No Response",{t}="Withdrawn",AND({t}="Rejected",{closed})))',
        "red":     f'OR({t}="Rejected",$AJ2="Rejected")',
        "gold":    f'{t}="Offer"',
        "final":   f'{t}="Final Interview"',
        "tech":    f'{t}="Technical Interview"',
        "screen":  f'{t}="Recruiter Screen"',
        "stale":   f'AND({t}="Applied",ISNUMBER({u}),{ac}="",TODAY()-{u}>={STALE_DAYS})',
        "applied": f'{t}="Applied"',
        "prepared": f'{t}="Prepared"',
    }


def apply_status_colors(ws):
    """(Re)build the whole-row colour rules on the Applications tab. Safe to run repeatedly:
    it replaces only its own rules (ranges starting at A2) and keeps the tracker's other rules."""
    from openpyxl.formatting.formatting import ConditionalFormattingList
    from openpyxl.formatting.rule import Rule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.styles.differential import DifferentialStyle
    last_row = max(ws.max_row, 1000)
    rng = f"A2:{ws.cell(1, C_MCONF).column_letter}{last_row}"
    keep = [(cf.sqref, r) for cf in ws.conditional_formatting if not str(cf.sqref).startswith("A2:") for r in cf.rules]
    formulas = _color_formulas(last_row)
    ours = []
    for key, fill, font, _ in COLOR_LEGEND:
        dxf = DifferentialStyle(font=Font(color=font), fill=PatternFill("solid", start_color=fill, end_color=fill))
        ours.append((rng, Rule(type="expression", dxf=dxf, formula=[formulas[key]], stopIfTrue=True)))
    # follow-up date rule (column W) stays on top, then the row colours, then the other status-cell rules
    follow = [x for x in keep if str(x[0]).startswith("W")]
    rest = [x for x in keep if not str(x[0]).startswith("W")]
    new = ConditionalFormattingList()
    for i, (sq, rule) in enumerate(follow + ours + rest, start=1):
        rule.priority = i
        new.add(str(sq), rule)
    ws.conditional_formatting = new


def ensure_color_legend(wb):
    if "How to use" not in wb.sheetnames:
        return
    from openpyxl.styles import Font, PatternFill
    hw = wb["How to use"]
    if any(str(hw.cell(r, 1).value or "").startswith("Row colours") for r in range(1, hw.max_row + 1)):
        return
    r = hw.max_row + 2
    hw.cell(r, 1, "Row colours (set automatically from the Status column, first match wins):").font = Font(name="Arial", bold=True, size=10)
    for _, fill, font, text in COLOR_LEGEND:
        r += 1
        c = hw.cell(r, 1, text)
        c.fill = PatternFill("solid", start_color=fill, end_color=fill)
        c.font = Font(name="Arial", size=10, color=font)

# --- Response Times tab ----------------------------------------------------------------
def ensure_response_sheet(wb):
    from openpyxl.styles import Alignment, Font, PatternFill
    if "Response Times" in wb.sheetnames:
        del wb["Response Times"]
    ws = wb.create_sheet("Response Times", index=min(1, len(wb.sheetnames)))
    last_app = max(wb[APPS].max_row + 60, 250)
    H0, R0 = 22, 23                       # header row / first data row of the table
    last = R0 + last_app - 2
    navy, teal = PatternFill("solid", fgColor="1F3A5F"), PatternFill("solid", fgColor="0F766E")
    bold, white = Font(name="Arial", bold=True, size=10), Font(name="Arial", bold=True, color="FFFFFF", size=10)
    norm = Font(name="Arial", size=10)
    ws["A1"] = "How long do companies take to respond?"; ws["A1"].font = Font(name="Arial", bold=True, size=14, color="1F3A5F")
    ws["A2"] = ("Days are counted from the application-confirmation email when one was found, otherwise from the tracker's "
                "'Applied Date' (an estimate - see Baseline Source). 'First response' = first email that is not just a receipt.")
    ws["A2"].font = Font(name="Arial", italic=True, size=9, color="555555")
    rng = lambda col: f"${col}${R0}:${col}${last}"
    stats = [
        ("Applications tracked", f"=COUNTA(Applications!$B$2:$B$1000)"),
        ("  with an application-confirmation email", f'=COUNTIF({rng("E")},"Email confirmation")'),
        ("Companies that have responded (any kind)", f"=COUNT({rng('H')})+COUNTIF({rng('H')},\"n/a*\")"),
        ("  response rate (of tracked applications)", "=IFERROR(B6/B4,0)"),
        ("Rejections received", f'=COUNTIF({rng("C")},"Rejected")'),
        ("Interview / screening invites", f'=COUNTIF({rng("G")},"Interview*")'),
        ("Average days to first response", f'=IF(COUNT({rng("H")})=0,"",AVERAGE({rng("H")}))'),
        ("Fastest response (days)", f'=IF(COUNT({rng("H")})=0,"",MIN({rng("H")}))'),
        ("Slowest response (days)", f'=IF(COUNT({rng("H")})=0,"",MAX({rng("H")}))'),
        ("Average days to a rejection", f'=IF(COUNT({rng("J")})=0,"",AVERAGE({rng("J")}))'),
        ("  ...counting only email-confirmed applications", f'=IFERROR(AVERAGEIFS({rng("J")},{rng("E")},"Email confirmation"),"")'),
        ("Average days to an interview invite", f'=IFERROR(AVERAGEIFS({rng("H")},{rng("G")},"Interview*"),"")'),
        ("Still waiting (status = Applied, no reply)", f"=COUNT({rng('K')})"),
        ("  longest wait so far (days)", f'=IF(COUNT({rng("K")})=0,"",MAX({rng("K")}))'),
    ]
    for i, (label, formula) in enumerate(stats):
        r = 4 + i
        ws.cell(r, 1, label).font = bold if not label.startswith("  ") else norm
        c = ws.cell(r, 2, formula); c.font = norm; c.alignment = Alignment(horizontal="left")
        c.number_format = "0%" if "rate" in label else "0.0" if label.startswith(("Average", "  ...")) else "0"
    ws["G3"], ws["H3"] = "Days to first reply", "Replies"
    for c in (ws["G3"], ws["H3"]):
        c.font, c.fill = white, navy
    buckets = [("Same day / next day (0-1)", 0, 1), ("2-3 days", 2, 3), ("4-7 days", 4, 7), ("8-14 days", 8, 14), ("15+ days", 15, 999)]
    for i, (label, lo, hi) in enumerate(buckets):
        ws.cell(4 + i, 7, label).font = norm
        ws.cell(4 + i, 8, f'=COUNTIFS({rng("H")},">={lo}",{rng("H")},"<={hi}")').font = norm
        ws.cell(4 + i, 8).alignment = Alignment(horizontal="left")
    ws.cell(19, 1, "Replies marked n/a (reply arrived before the tracker's estimated apply date) are left out of the averages and speed buckets.").font = Font(name="Arial", italic=True, size=9, color="555555")
    ws.cell(20, 1, "Duplicate tracker rows for the same job (e.g. CVS Staff Quality Engineer) are counted separately.").font = Font(name="Arial", italic=True, size=9, color="555555")
    heads = [("Company", 50), ("Job Title", 42), ("Status", 18), ("Applied (baseline)", 14), ("Baseline Source", 22), ("First Response", 14),
             ("Response Type", 26), ("Days to First Response", 14), ("Rejection Date", 14), ("Days to Rejection", 12), ("Days Waiting (no reply)", 14)]
    for i, (h, w) in enumerate(heads, 1):
        c = ws.cell(H0, i, h); c.font, c.fill = white, teal
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[H0].height = 32
    for k in range(last - R0 + 1):
        r, a = R0 + k, 2 + k
        f = {
            1: f'=IF(Applications!B{a}="","",Applications!B{a})',
            2: f'=IF(A{r}="","",Applications!C{a})',
            3: f'=IF(A{r}="","",Applications!T{a})',
            4: f'=IF(A{r}="","",IF(Applications!AB{a}<>"",Applications!AB{a},Applications!A{a}))',
            5: f'=IF(A{r}="","",IF(Applications!AB{a}<>"","Email confirmation","Tracker date (estimate)"))',
            6: f'=IF(OR(A{r}="",Applications!AC{a}=""),"",Applications!AC{a})',
            7: f'=IF(F{r}="","",Applications!AD{a})',
            8: f'=IF(F{r}="","",IF(F{r}<D{r},"n/a (reply predates baseline)",F{r}-D{r}))',
            9: f'=IF(OR(A{r}="",Applications!AE{a}=""),"",Applications!AE{a})',
            10: f'=IF(I{r}="","",IF(I{r}<D{r},"n/a (reply predates baseline)",I{r}-D{r}))',
            11: f'=IF(AND(A{r}<>"",F{r}="",C{r}="Applied"),TODAY()-D{r},"")',
        }
        for col, formula in f.items():
            c = ws.cell(r, col, formula); c.font = norm
            if col in (4, 6, 9): c.number_format = "yyyy-mm-dd"
            if col in (8, 10, 11): c.number_format = "0"
    ws.freeze_panes = ws.cell(R0, 3)
    ws.auto_filter.ref = f"A{H0}:K{last}"
    return ws


# --- Email Log tab -----------------------------------------------------------------------
LOG_HEADS = ["Received (Chicago time)", "Company / sender", "Subject", "Category", "Tracker row(s)", "Match confidence",
             "Reason stated / match note", "Message-ID", "Email link"]


def ensure_log_sheet(wb):
    from openpyxl.styles import Alignment, Font, PatternFill
    if "Email Log" in wb.sheetnames:
        ws = wb["Email Log"]
        if ws.cell(1, 10).value != "Sender email":  # added later: used by  jobpilot followups
            c = ws.cell(1, 10, "Sender email"); c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
            c.fill = PatternFill("solid", fgColor="1F3A5F"); ws.column_dimensions["J"].width = 34
        return ws
    ws = wb.create_sheet("Email Log")
    for i, (h, w) in enumerate(zip(LOG_HEADS, [20, 30, 52, 20, 14, 14, 70, 26, 12]), 1):
        c = ws.cell(1, i, h); c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor="1F3A5F"); c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[c.column_letter].width = w
    c = ws.cell(1, 10, "Sender email"); c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    c.fill = PatternFill("solid", fgColor="1F3A5F"); ws.column_dimensions["J"].width = 34
    ws.freeze_panes = "A2"; ws.auto_filter.ref = "A1:J2000"
    return ws


def log_mail(ws, mail: Mail, match: Match):
    from openpyxl.styles import Alignment, Font
    r = ws.max_row + 1
    rows = ", ".join(str(x.n) for x in match.rows) if match.rows else "-"
    sender = re.sub(r"<.*?>", "", mail.sender).strip().strip('"') or mail.sender
    note = (mail.reason + "  |  " if mail.reason else "") + match.note
    vals = [mail.when.astimezone(CHI).replace(tzinfo=None), sender, mail.subject, mail.category, rows,
            match.confidence if match.rows else "Not applied", note, mail.msg_id, "Open" if mail.link else ""]
    for i, v in enumerate(vals, 1):
        c = ws.cell(r, i, v); c.font = Font(name="Arial", size=10); c.alignment = Alignment(vertical="top", wrap_text=i in (3, 7))
    ws.cell(r, 1).number_format = "yyyy-mm-dd hh:mm"
    if mail.link:
        ws.cell(r, 9).hyperlink = mail.link
    address = re.search(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", mail.sender or "")
    if address:
        ws.cell(r, 10, address.group(0)).font = Font(name="Arial", size=10)


def logged_ids(ws) -> set[str]:
    return {str(ws.cell(r, 8).value) for r in range(2, ws.max_row + 1) if ws.cell(r, 8).value}


def process_mails(wb, mails: list[Mail], today: date | None = None, dry_run=False, log=print) -> dict:
    """Core loop shared by the IMAP runner and the one-off Gmail-connector import."""
    today = today or datetime.now(CHI).date()
    ws = wb[APPS]
    ensure_columns(ws)
    lg = ensure_log_sheet(wb)
    seen = logged_ids(lg)
    rows = load_rows(ws)
    stats = {"read": 0, "new": 0, "applied": 0, "unmatched": 0, "skipped_other": 0}
    for m in sorted(mails, key=lambda x: x.when):
        stats["read"] += 1
        if m.msg_id in seen:
            continue
        stats["new"] += 1
        if not m.category:
            m.category, m.reason = classify(m.subject, m.body)
        if m.category == "OTHER":
            stats["skipped_other"] += 1
            continue
        match = match_mail(m, rows)
        if m.force_rows:
            match = Match([r for r in rows if r.n in m.force_rows], "Medium", m.force_note or "Matched manually")
        if match.rows:
            changes = [] if dry_run else apply_mail(ws, m, match, today)
            stats["applied"] += 1
            log(f"[{match.confidence:6}] {m.when.astimezone(CHI):%m/%d} {m.category:<19} rows {[x.n for x in match.rows]}  {m.subject[:60]}")
            for ch in changes: log("          " + ch)
            rows = load_rows(ws)  # statuses changed
        else:
            stats["unmatched"] += 1
            log(f"[no row ] {m.when.astimezone(CHI):%m/%d} {m.category:<19} {m.subject[:60]}  ({match.note})")
        if not dry_run:
            log_mail(lg, m, match)
    if not dry_run:
        ensure_response_sheet(wb)
        apply_status_colors(ws)
        ensure_color_legend(wb)
        wb.calculation.fullCalcOnLoad = True
    return stats


# =========================================================================================
# 4. GMAIL (IMAP) READER
# =========================================================================================
def _dec(v) -> str:
    try:
        return str(make_header(decode_header(v or "")))
    except Exception:
        return v or ""


def _body_text(msg) -> str:
    plain, html = "", ""
    for part in msg.walk() if msg.is_multipart() else [msg]:
        ctype = part.get_content_type()
        if ctype not in ("text/plain", "text/html") or part.get_filename():
            continue
        try:
            txt = part.get_payload(decode=True).decode(part.get_content_charset() or "utf-8", "replace")
        except Exception:
            continue
        if ctype == "text/plain": plain += txt
        else: html += txt
    if plain.strip():
        return plain
    html = re.sub(r"(?is)<(script|style).*?</\1>", " ", html)
    return _html.unescape(re.sub(r"\s+", " ", re.sub(r"(?s)<[^>]+>", " ", html)))


def fetch_mails(address: str, password: str, since: date) -> list[Mail]:
    M = imaplib.IMAP4_SSL("imap.gmail.com")
    M.login(address, password.replace(" ", ""))
    M.select('"[Gmail]/All Mail"', readonly=True)         # read-only: nothing is marked read/moved/deleted
    q = f'after:{since:%Y/%m/%d} -from:me -category:promotions -category:social'
    typ, data = M.search(None, "X-GM-RAW", f'"{q}"')
    out = []
    for num in data[0].split():
        typ, d = M.fetch(num, "(X-GM-THRID RFC822)")
        if not d or not d[0]:
            continue
        msg = email.message_from_bytes(d[0][1])
        try:
            when = parsedate_to_datetime(msg["Date"]).astimezone(timezone.utc)
        except Exception:
            continue
        mid = (msg["Message-ID"] or f"{when.isoformat()}-{msg['Subject']}").strip("<> ")
        thr = re.search(rb"X-GM-THRID (\d+)", d[0][0] if isinstance(d[0][0], bytes) else b"")
        link = f"https://mail.google.com/mail/u/0/#all/{int(thr.group(1)):x}" if thr else ""
        out.append(Mail(mid, when, _dec(msg["From"]), _dec(msg["Subject"]), _body_text(msg)[:8000], link))
    M.logout()
    return out


# =========================================================================================
# 5. COMMAND LINE
# =========================================================================================
def install_schedule(hhmm: str):
    script = Path(__file__).resolve()
    cmd = ["schtasks", "/Create", "/SC", "DAILY", "/ST", hhmm, "/TN", "JobStatusUpdater", "/F",
           "/TR", f'"{sys.executable}" "{script}"']
    print(" ".join(cmd))
    if os.name == "nt":
        subprocess.run(cmd, check=False)
        print("Scheduled. It runs daily at", hhmm, "(the PC must be on and the tracker closed in Excel).")
    else:
        print("Not Windows - run the command above on your PC (or add a cron entry).")


def main():
    ap = argparse.ArgumentParser(description="Update Job_Application_Tracker.xlsx from Gmail replies")
    ap.add_argument("--tracker", help="path to Job_Application_Tracker.xlsx (default: the folder you run it from, "
                                      "else next to this script)")
    ap.add_argument("--out", help="save to this file instead of overwriting the tracker")
    ap.add_argument("--since", help="YYYY-MM-DD (default: day of the last logged email, else 30 days ago)")
    ap.add_argument("--dry-run", action="store_true", help="show what would change; write nothing")
    ap.add_argument("--recolor", action="store_true", help="only re-apply the row colours (no Gmail needed)")
    ap.add_argument("--install-schedule", metavar="HH:MM", help="create a daily Windows scheduled task")
    a = ap.parse_args()
    if a.install_schedule:
        return install_schedule(a.install_schedule)
    here = Path.cwd() / TRACKER_NAME
    path = Path(a.tracker) if a.tracker else (here if here.exists() else Path(__file__).resolve().parent / TRACKER_NAME)
    if a.recolor:
        from openpyxl import load_workbook
        wb = load_workbook(path)
        apply_status_colors(wb[APPS]); ensure_color_legend(wb)
        dest = Path(a.out) if a.out else path
        try:
            wb.save(dest); return print("Row colours applied. Saved", dest)
        except PermissionError:
            sys.exit(f"Could not save {dest.name}: it is open in Excel. Close it and run again (or use --out).")
    address, pw = os.environ.get("JOBSTATUS_GMAIL_ADDRESS"), os.environ.get("JOBSTATUS_GMAIL_APP_PASSWORD")
    if not (address and pw):
        sys.exit("Set JOBSTATUS_GMAIL_ADDRESS and JOBSTATUS_GMAIL_APP_PASSWORD first (see the top of this file).")
    from openpyxl import load_workbook
    wb = load_workbook(path)
    if a.since:
        since = date.fromisoformat(a.since)
    else:
        lg = wb["Email Log"] if "Email Log" in wb.sheetnames else None
        last = max((lg.cell(r, 1).value for r in range(2, lg.max_row + 1) if isinstance(lg.cell(r, 1).value, datetime)), default=None) if lg else None
        since = (last.date() - timedelta(days=1)) if last else date.today() - timedelta(days=30)
    print(f"Reading Gmail ({address}) since {since} ...")
    mails = fetch_mails(address, pw, since)
    stats = process_mails(wb, mails, dry_run=a.dry_run)
    print(stats)
    if a.dry_run:
        return print("Dry run - nothing saved.")
    dest = Path(a.out) if a.out else path
    try:
        wb.save(dest)
        print("Saved", dest)
    except PermissionError:
        sys.exit(f"Could not save {dest.name}: it is open in Excel. Close it and run again.")


if __name__ == "__main__":
    main()
