"""JobPilot follow-ups: ready-to-send follow-up emails for applications that are waiting on a recruiter.

    jobpilot followups              make or refresh Job_Followup_Emails.xlsx (next to your tracker)

It reads Job_Application_Tracker.xlsx (run  jobpilot status  first, so it is up to date) and lists every
application that is in an interview stage, plus applications with a known recruiter contact that have had no reply
for a while. Each row has the company, a reference, the recruiter's email, a subject and the email text.

JobPilot never sends email. You send each one yourself (copy it into your mail program), then fill in "Sent On".
Recruiter emails, names, notes and "Sent On" that you type in are kept when the file is refreshed.
"""
from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path

import jobpilot as jp

FILE_NAME = "Job_Followup_Emails.xlsx"
INTERVIEW_STAGES = ("Recruiter Screen", "Technical Interview", "Final Interview", "Offer")
EMAIL = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
# Addresses that no person reads: scheduling robots, applicant systems, calendars.
ROBOTS = re.compile(r"no-?reply|do-?not-?reply|donotreply|notification|calendar|mailer|paradox|greenhouse|workday|"
                    r"icims|lever\.co|ashbyhq|smartrecruiters|jobvite|taleo|successfactors|invite\.|bounce|"
                    r"onmicrosoft\.com|linkedin\.com|indeed\.com|glassdoor|dice\.com|applyonline|oraclecloud|"
                    r"adp\.com|dayforce|jobalerts|alerts?@|notify@|noreplies|^(?:talent|careers|jobs|hr|recruiting|"
                    r"recruitment|info|support|hello|team)@|\.hr@|sender@|workflow", re.I)
COLUMNS = [("Company", 24), ("Action", 22), ("Reference", 40), ("Recruiter Email", 34), ("Recruiter Name", 20), ("Subject", 44),
           ("Mail Content", 90), ("Status", 18), ("Last Contact", 13), ("Days Waiting", 9), ("Sent On", 13),
           ("Notes", 40)]
KEPT = ("Action", "Recruiter Email", "Recruiter Name", "Sent On", "Notes")  # yours: never overwritten by a refresh
ACTIONS = ["Send follow-up email", "Follow-up sent", "Wait", "Got rejection", "Not going ahead"]  # the Action choices
SEND, SENT, CLOSED = "Send follow-up email", "Follow-up sent", ("Got rejection", "Not going ahead")
ACTION_COLORS = {"Send follow-up email": "DDEBF7", "Follow-up sent": "E2EFDA", "Wait": "FFF2CC",
                 "Got rejection": "F8CBAD", "Not going ahead": "D9D9D9"}


def actions() -> list[str]:
    """The choices offered in the Action column: the built-in ones plus any of your own (followups.actions)."""
    own = [str(a).strip() for a in settings().get("actions") or [] if str(a).strip()]
    return ACTIONS + [a for a in own if a.lower() not in {x.lower() for x in ACTIONS}]


def action_rank(entry: dict) -> int:
    """Sort order: to send first, then waiting, then sent, then closed (rejected / not going ahead)."""
    action = str(entry.get("Action") or "")
    return 3 if action in CLOSED else 2 if entry.get("Sent On") or action == SENT else 1 if action == "Wait" else 0


def settings() -> dict:
    return jp._merge({"after_days": 3, "applied_after_days": 14, "your_name": "", "your_phone": "", "actions": []},
                     jp.cfg("followups", {}) or {})


def _as_date(value) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return datetime.fromisoformat(str(value)[:10]).date()
    except (TypeError, ValueError):
        return None


def _clean(text) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(text or "").lower()).strip()


def row_key(company: str, title: str) -> str:
    return f"{_clean(company)}|{_clean(title)}"


def person_name(sender: str) -> str:
    """'Bianca Convento' from a sender such as 'Bianca Convento' or 'bianca.convento@ziosk.com'; '' for a company."""
    sender = str(sender or "").strip()
    match = EMAIL.search(sender)
    name = re.sub(r"<.*?>", "", sender).replace(match.group(0) if match else "", "").strip(' "')
    if not name and match and not ROBOTS.search(match.group(0)):
        local = re.sub(r"\d+", "", match.group(0).split("@")[0])
        parts = [p for p in re.split(r"[._-]+", local) if p]
        name = " ".join(p.capitalize() for p in parts) if 1 < len(parts) <= 3 else ""
    words = name.split()
    if not (1 < len(words) <= 3) or any(w.lower() in ("stores", "inc", "llc", "calendar", "recruitment", "careers",
                                                       "talent", "team", "insurance", "google", "hr", "sender",
                                                       "acquisition", "notifications") for w in words):
        return ""
    return name


def read_tracker(path: Path) -> tuple[list[dict], dict]:
    """(application rows, emails per tracker row number from the Email Log tab)."""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    ws = wb["Applications"]
    header = [str(c.value or "") for c in ws[1]]
    rows = []
    for n, values in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        row = dict(zip(header, values))
        if row.get("Company"):
            rows.append({**row, "_row": n})
    mails: dict[int, list[dict]] = {}
    if "Email Log" in wb.sheetnames:
        log = wb["Email Log"]
        heads = [str(c.value or "") for c in log[1]]
        for values in log.iter_rows(min_row=2, values_only=True):
            entry = dict(zip(heads, values))
            sender = " ".join(str(entry.get(k) or "") for k in ("Company / sender", "Sender email"))
            for number in re.findall(r"\d+", str(entry.get("Tracker row(s)") or "")):
                mails.setdefault(int(number), []).append(
                    {"when": _as_date(entry.get("Received (Chicago time)")), "sender": sender,
                     "subject": str(entry.get("Subject") or ""), "category": str(entry.get("Category") or "")})
    return rows, mails


def contact_for(row: dict, mails: list[dict], mine: str = "") -> tuple[str, str]:
    """(email, name) of a person to write to: your Contact column first, then the newest email from a person."""
    mails = [m for m in mails if not (mine and mine.lower() in m["sender"].lower())]  # not your own messages
    contact = str(row.get("Contact") or "")
    found = EMAIL.search(contact)
    if found:
        return found.group(0), person_name(contact)
    email = name = ""
    for mail in sorted(mails, key=lambda m: m["when"] or date.min, reverse=True):
        match = EMAIL.search(mail["sender"])
        if match and not ROBOTS.search(match.group(0)) and not email:
            email, name = match.group(0), person_name(mail["sender"])
        if not name:
            name = person_name(mail["sender"])
        if email and name:
            break
    return email, name


def tidy_title(title: str) -> str:
    """The job title without location or arrangement tags: 'SDET (on-site)' -> 'SDET', '[Remote-US]' removed."""
    title = re.sub(r"\[[^\]]*\]", " ", str(title or ""))
    title = re.sub(r"\((?:[^)]*\b(?:remote|on-?site|hybrid|contract|full[- ]?time|usa?|u\.s\.)\b[^)]*)\)", " ", title, flags=re.I)
    return re.sub(r"\s{2,}", " ", title).strip(" -,") or "the role"


def write_email(row: dict, name: str, last: date | None, me: str, phone: str, interviewed: bool) -> tuple[str, str]:
    title, company = tidy_title(row.get("Job Title")), str(row.get("Company") or "your company")
    status = str(row.get("Status") or "")
    hello = f"Hi {name.split()[0]}," if name else "Hello,"
    when = f" on {last:%B} {last.day}" if last else ""
    sign = f"Best regards,\n{me}" + (f"\n{phone}" if phone else "")
    if status == "Offer":
        return (f"Following up on the {title} offer",
                f"{hello}\n\nThank you again for the offer for the {title} position at {company}. I wanted to follow up "
                f"on the next steps and check whether you need anything further from me.\n\n"
                f"I look forward to hearing from you.\n\n{sign}")
    if status in ("Technical Interview", "Final Interview"):
        return (f"Following up on my interview for the {title} position",
                f"{hello}\n\nThank you again for the opportunity to interview for the {title} position at {company}"
                f"{when}. I enjoyed the conversations and remain very interested in the role.\n\n"
                f"I wanted to check whether there is any update on the decision or the next steps. "
                f"I am happy to provide any additional information that would help.\n\n"
                f"Thank you for your time.\n\n{sign}")
    if interviewed:
        return (f"Following up on the {title} position",
                f"{hello}\n\nThank you for your time regarding the {title} position at {company}. I am following up "
                f"on our last contact{when} and remain very interested in the role.\n\n"
                f"Could you let me know whether there is any update on the next steps or the timeline? "
                f"I am happy to provide any additional information that would help.\n\n"
                f"Thank you.\n\n{sign}")
    return (f"Checking in on my application for {title}",
            f"{hello}\n\nI applied for the {title} position at {company}{when} and wanted to check on the status of "
            f"my application. I am still very interested in the role and would welcome the chance to talk about how "
            f"my test automation experience fits your team.\n\n"
            f"Please let me know if you need anything further from me.\n\n{sign}")


def previous_entries(path: Path) -> dict:
    if not path.exists():
        return {}
    from openpyxl import load_workbook
    try:
        ws = load_workbook(path)["Follow-ups"]
    except Exception:
        return {}
    header = [str(c.value or "") for c in ws[1]]
    found = {}
    for values in ws.iter_rows(min_row=2, values_only=True):
        entry = dict(zip(header, values))
        if entry.get("Company"):
            found[str(entry.get("Key") or "")] = entry
    return found


def build(tracker: Path, out: Path, today: date | None = None, extra_contacts: dict | None = None) -> list[dict]:
    """The follow-up rows (also written to `out`). extra_contacts: {tracker row number: (email, name, note)}."""
    cfg = settings()
    today = today or date.today()
    rows, mails = read_tracker(tracker)
    base = jp.BASE_TEXT.read_text(encoding="utf-8").splitlines() if jp.BASE_TEXT.exists() else []
    me = str(cfg["your_name"]).strip() or (base[0].strip() if base else "")
    mine = next((m.group(0) for line in base[:6] for m in [EMAIL.search(line)] if m), "")
    phone = str(cfg["your_phone"]).strip()
    kept = previous_entries(out)
    entries, seen = [], []
    for row in rows:
        status = str(row.get("Status") or "")
        interviewed = status in INTERVIEW_STAGES
        if not interviewed and status not in ("Applied", "No Response"):
            continue
        row_mails = mails.get(row["_row"], [])
        dates = [m["when"] for m in row_mails if m["when"]] + \
                [d for d in (_as_date(row.get("First Response Date")), _as_date(row.get("Date Applied"))) if d]
        last = max(dates) if dates else None
        email, name = contact_for(row, row_mails, mine)
        note = ""
        if extra_contacts and row["_row"] in extra_contacts:
            email, name, note = extra_contacts[row["_row"]]
        waiting = (today - last).days if last else None
        if interviewed:
            if waiting is not None and waiting < int(cfg["after_days"]):
                continue
        elif not (email and name) or waiting is None or waiting < int(cfg["applied_after_days"]):
            continue  # a plain application is listed only when there is a named person to write to
        title = str(row.get("Job Title") or "")
        company = str(row.get("Company") or "")
        # the same job entered twice in the tracker (e.g. "Ziosk" and "Tabletop Media LLC d/b/a Ziosk")
        if any(_clean(title) == t and (c in _clean(company) or _clean(company) in c) for c, t in seen):
            continue
        seen.append((_clean(company), _clean(title)))
        key = row_key(company, title)
        old = kept.get(key, {})
        email = str(old.get("Recruiter Email") or "").strip() or email
        name = str(old.get("Recruiter Name") or "").strip() or name
        subject, body = write_email(row, name, last if interviewed else _as_date(row.get("Date Applied")) or last,
                                    me, phone, interviewed)
        if old.get("Sent On"):  # already sent: keep exactly what was sent
            subject, body = old.get("Subject") or subject, old.get("Mail Content") or body
        request = next((m.group(0) for mm in row_mails for m in [re.search(r"\(?\b\d{4,6}-\d\b\)?|\b(?:JR|REQ|R)-?\d{4,}\b",
                                                                           mm["subject"])] if m), "")
        reference = " | ".join(x for x in (title, request.strip("()"), f"last contact {last:%b} {last.day}" if last else "",
                                           f"tracker row {row['_row']}") if x)
        action = str(old.get("Action") or "").strip() or SEND
        if old.get("Sent On") and action == SEND:
            action = SENT
        entries.append({"Company": company, "Action": action, "Reference": reference, "Recruiter Email": email, "Recruiter Name": name,
                        "Subject": subject, "Mail Content": body, "Status": status, "Last Contact": last,
                        "Days Waiting": waiting, "Sent On": old.get("Sent On"),
                        "Notes": old.get("Notes") or note or ("" if email else "No recruiter email found: add it here"),
                        "Key": key})
    entries.sort(key=lambda e: (action_rank(e), -(e["Days Waiting"] or 0)))
    write_workbook(entries, out)
    return entries


def write_workbook(entries: list[dict], path: Path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "Follow-ups"
    heads = COLUMNS + [("Key", 10)]
    for col, (name, width) in enumerate(heads, 1):
        cell = ws.cell(row=1, column=col, value=name)
        cell.font = Font(bold=True, color="FFFFFF" if name not in KEPT else "000000")
        cell.fill = PatternFill("solid", fgColor="1F3A5F" if name not in KEPT else "FFE699")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = width
    ws.column_dimensions[ws.cell(row=1, column=len(heads)).column_letter].hidden = True
    ws.freeze_panes = "C2"
    from openpyxl.worksheet.datavalidation import DataValidation
    names = [name for name, _ in heads]
    action_col = ws.cell(row=1, column=names.index("Action") + 1).column_letter
    choice = DataValidation(type="list", formula1='"' + ",".join(a.replace(",", " ") for a in actions()) + '"',
                            allow_blank=True, showErrorMessage=False)  # other text is allowed too
    ws.add_data_validation(choice)
    choice.add(f"{action_col}2:{action_col}{max(len(entries) + 1, 2) + 200}")
    for r, entry in enumerate(entries, 2):
        for col, (name, _) in enumerate(heads, 1):
            cell = ws.cell(row=r, column=col, value=entry.get(name))
            cell.alignment = Alignment(vertical="top", wrap_text=name in ("Reference", "Subject", "Mail Content", "Notes"))
            if name in ("Last Contact", "Sent On") and entry.get(name):
                cell.number_format = "yyyy-mm-dd"
        if not entry.get("Recruiter Email"):
            ws.cell(row=r, column=names.index("Recruiter Email") + 1).fill = PatternFill("solid", fgColor="FDE7E5")
        action = str(entry.get("Action") or "")
        if action in ACTION_COLORS:
            ws.cell(row=r, column=names.index("Action") + 1).fill = PatternFill("solid", fgColor=ACTION_COLORS[action])
        if action in CLOSED:  # nothing more to send: grey the row
            for col in range(1, len(heads) + 1):
                ws.cell(row=r, column=col).font = Font(color="808080")
    ws.auto_filter.ref = ws.dimensions
    notes = wb.create_sheet("How to use")
    for line in ["Made by  jobpilot followups  from your application tracker. Run  jobpilot status  first for current statuses.",
                 "One row per application that is waiting on a recruiter: every interview stage, plus applications with "
                 "a known recruiter contact and no reply.",
                 "Yellow columns are yours and are kept when the file is refreshed: Action, Recruiter Email, "
                 "Recruiter Name, Sent On, Notes.",
                 "Action is your decision for each row, picked from the list in the cell: Send follow-up email (the "
                 "default), Follow-up sent, Wait, Got rejection, Not going ahead. You can also type your own words.",
                 "Rows are ordered: to send first, then Wait, then sent, then Got rejection / Not going ahead (grey). "
                 "The tracker's own Status is not changed by this file.",
                 "A red Recruiter Email cell means no person's address was found (only a scheduling robot or none): "
                 "add it yourself, or reply inside the original email thread.",
                 "To send: copy the Subject and Mail Content into your mail program, read it, adjust it, send it. "
                 "Then type the date in Sent On; the row then keeps its text and moves to the bottom.",
                 "JobPilot never sends email."]:
        notes.append([line])
    notes.column_dimensions["A"].width = 130
    wb.save(path)


def cmd_followups(args):
    tracker = jp.OUTPUT_DIR.resolve().parent / jp.TRACKER_NAME
    if not tracker.exists():
        raise SystemExit("There is no tracker yet. It is created with your first application.")
    if not getattr(args, "no_status_update", False):
        print("Updating the tracker from your email replies...")
        jp.run_status_update(quiet_when_not_set_up=True)
        print()
    out = tracker.parent / FILE_NAME
    try:
        entries = build(tracker, out)
    except PermissionError:
        raise SystemExit(f"Could not write {FILE_NAME}: it is open in Excel. Close it and run this again.")
    if not entries:
        print("No application is waiting on a recruiter right now.")
        return
    rows = [[e["Company"], e["Status"], e["Days Waiting"] if e["Days Waiting"] is not None else "-",
             e["Recruiter Email"] or "(add it)", e["Subject"],
             e["Action"] + (" " + str(e["Sent On"])[:10] if e["Sent On"] else "")]
            for e in entries]
    to_send = sum(1 for e in entries if action_rank(e) == 0)
    jp.print_table(["Company", "Status", "Days", "Recruiter email", "Subject", "Action"], rows,
                   title=f"{to_send} follow-up email(s) ready to send, {len(entries)} listed")
    print(f"\nThe emails: {out}\nJobPilot does not send them: copy each one into your mail program, then fill in Sent On.")
