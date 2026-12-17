"""JobPilot UI: a small web page on your own computer for everything JobPilot does.

Start it with  jobpilot ui  (or  python jobpilot.py ui ). It opens in your browser at http://127.0.0.1:8765.
Only this computer can reach it: the server listens on 127.0.0.1, and every change needs a random key that is
built into the page when it opens, so other websites cannot use it.

Nothing extra to install: it uses only Python's standard library and the jobpilot module next to it. Each job runs
as a normal `jobpilot` command in the background, so the results are exactly what the command line gives you.
"""
from __future__ import annotations

import csv
import json
import os
import re
import secrets
import subprocess
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

import jobpilot as jp

SCRIPT = Path(jp.__file__).resolve()
ALLOWED_COMMANDS = {"tailor", "study", "check", "track", "search", "status", "followups", "cleanup", "apply"}
MAX_BODY = 2_000_000  # bytes; a pasted job description is far smaller


# ---------------------------------------------------------------------------
# Reading what JobPilot has made
# ---------------------------------------------------------------------------
def _tracker_rows() -> dict:
    """Your own columns from the tracker (Status, Date Applied ...), keyed by folder name."""
    path = jp.OUTPUT_DIR.resolve().parent / jp.TRACKER_NAME
    if not path.exists():
        return {}
    try:
        from openpyxl import load_workbook
        ws = load_workbook(path, read_only=True, data_only=True)["Applications"]
        rows = ws.iter_rows(values_only=True)
        header = [str(h or "") for h in next(rows)]
        col = {h: i for i, h in enumerate(header)}
        found = {}
        for row in rows:
            folder = row[col["Folder"]] if "Folder" in col else None
            if folder:
                found[str(folder)] = {"status": row[col["Status"]] if "Status" in col else None,
                                      "date_applied": str(row[col["Date Applied"]])[:10]
                                      if "Date Applied" in col and row[col["Date Applied"]] else ""}
        return found
    except Exception:
        return {}  # open in Excel, or an older layout: the list still works without statuses


def list_applications() -> list[dict]:
    tracker = _tracker_rows()
    apps = []
    for content in sorted(jp.OUTPUT_DIR.glob("*/content.json"), reverse=True):
        try:
            d = json.loads(content.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        folder = content.parent
        ats = d.get("ats") or {}
        sal = d.get("salary")
        req = d.get("job_requirements") or {}
        files = sorted(p.name for p in folder.iterdir() if p.suffix.lower() in (".docx", ".pdf"))
        labels = {"resume": "Resume", "cover_letter": "Cover letter", "requirements": "Requirements",
                  "study": "Study guide", "questions": "Interview Q&A"}
        kinds = {stem: labels[kind] for kind, stem in (d.get("files") or {}).items() if kind in labels}
        apps.append({
            "folder": folder.name,
            "date": d.get("applied_date", ""),
            "company": d.get("company", ""),
            "title": d.get("job_title", ""),
            "location": d.get("job_location", ""),
            "arrangement": req.get("work_arrangement", ""),
            "fit": d.get("fit_score"),
            "ats": ("PASS" if ats.get("passed") else "FIX") if ats.get("checks") else "",
            "ats_problems": jp.ats_problems(ats),
            "keywords": ats.get("required_score", ats.get("score")) if ats.get("total") else None,
            "ask": jp.money(sal["suggested"], sal["period"]) if sal else "",
            "pay": req.get("compensation", ""),
            "flags": d.get("restriction_flags") or "",
            "source": d.get("source", ""),
            "status": (tracker.get(folder.name) or {}).get("status") or "",
            "date_applied": (tracker.get(folder.name) or {}).get("date_applied") or "",
            "gaps": d.get("gaps") or [],
            "has_study": bool((d.get("study") or {}).get("topics")),
            "has_questions": bool((d.get("interview_qa") or {}).get("questions")),
            "files": files,
            "file_kinds": {f: kinds[f.rsplit(".", 1)[0]] for f in files if f.rsplit(".", 1)[0] in kinds},
        })
    return apps


def list_skipped() -> list[dict]:
    path = jp.skip_log_path()
    if not path.exists():
        return []
    try:
        with path.open(newline="", encoding="utf-8-sig") as f:
            return list(reversed(list(csv.DictReader(f))))
    except (OSError, csv.Error):
        return []


def status() -> dict:
    auth = jp.resolve_auth()
    words = len(jp.BASE_TEXT.read_text(encoding="utf-8").split()) if jp.BASE_TEXT.exists() else 0
    return {"version": jp.__version__,
            "connection": jp.describe_auth(auth) if auth else "",
            "base_resume_words": words,
            "base_resume_path": str(jp.BASE_TEXT),
            "settings_path": str(jp.SETTINGS_FILE),
            "applications_path": str(jp.OUTPUT_DIR.resolve()),
            "problems": jp.settings_problems()}


# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------
MASK = "(saved, hidden)"


def apply_state() -> dict:
    """What the Apply tab shows: is LinkedIn signed in, how many were sent today, and the questions waiting."""
    import jobpilot_apply as ja
    cfg = ja.settings()
    questions = [{"key": key, "question": q.get("question") or key, "answer": str(q.get("answer") or ""),
                  "options": list(q.get("options") or [])[:40], "asked_by": list(q.get("asked_by") or [])[:8],
                  "required": bool(q.get("required"))} for key, q in ja.load_questions().items()]
    questions.sort(key=lambda q: (bool(q["answer"]), not q["required"], q["question"].lower()))
    return {"linkedin_signed_in": ja.linkedin_ready(), "sent_today": ja.linkedin_today(),
            "max_per_day": int((cfg.get("linkedin") or {}).get("max_per_day", 25)),
            "submit_default": bool(cfg.get("submit")), "questions": questions,
            "questions_file": str(ja.questions_file()), "links_file": str(ja.links_file()) if ja.links_file().exists() else ""}


def save_answers(body: dict) -> int:
    """Writes the answers typed in the Apply tab into apply_questions.json. Returns how many changed."""
    import jobpilot_apply as ja
    answers = body.get("answers")
    if not isinstance(answers, dict):
        raise ValueError("expected answers")
    known, changed = ja.load_questions(), 0
    for key, answer in answers.items():
        if key in known and isinstance(answer, str) and len(answer) <= 4000 and known[key].get("answer", "") != answer.strip():
            known[key]["answer"] = answer.strip()
            changed += 1
    if changed:
        ja.questions_file().write_text(json.dumps(known, indent=2), encoding="utf-8")
    return changed


def get_settings() -> dict:
    current = jp._merge(jp.DEFAULT_SETTINGS, jp.upgrade_settings(jp.read_settings_file()))
    if current.get("anthropic_api_key"):
        current["anthropic_api_key"] = MASK
    return current


def save_settings(new: dict) -> list[str]:
    if not isinstance(new, dict):
        raise ValueError("settings must be a JSON object")
    current = jp._merge(jp.DEFAULT_SETTINGS, jp.upgrade_settings(jp.read_settings_file()))
    if new.get("anthropic_api_key") == MASK:
        new["anthropic_api_key"] = current.get("anthropic_api_key", "")
    merged = jp._merge(current, new)
    jp.HOME.mkdir(parents=True, exist_ok=True)
    jp.SETTINGS_FILE.write_text(json.dumps(merged, indent=2), encoding="utf-8")
    jp.SETTINGS.clear()
    jp.SETTINGS.update(jp.load_settings())
    jp._AUTH.clear()
    return jp.settings_problems()


# ---------------------------------------------------------------------------
# Running JobPilot commands in the background
# ---------------------------------------------------------------------------
class Runs:
    """One command at a time (several jobs in one command can still run in parallel)."""

    def __init__(self):
        self.lock = threading.Lock()
        self.current: dict | None = None
        self.counter = 0

    def start(self, argv: list[str]) -> dict:
        with self.lock:
            if self.current and self.current["process"].poll() is None:
                raise RuntimeError("JobPilot is still working on the last request. Wait for it to finish.")
            self.counter += 1
            env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1", COLUMNS="150")
            process = subprocess.Popen([sys.executable, "-u", str(SCRIPT), *argv], cwd=os.getcwd(), env=env,
                                       stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                                       stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace")
            run = {"id": self.counter, "argv": argv, "process": process, "output": [], "started": time.time()}
            threading.Thread(target=self._read, args=(run,), daemon=True).start()
            self.current = run
            return run

    @staticmethod
    def _read(run: dict):
        for line in run["process"].stdout:
            run["output"].append(line)
        run["process"].wait()
        run["finished"] = True

    def state(self, run_id: int, offset: int) -> dict:
        run = self.current
        if not run or run["id"] != run_id:
            return {"error": "unknown run"}
        finished = run.get("finished", False)  # read before the lines, so no line is missed
        lines = run["output"][offset:]
        return {"id": run["id"], "done": finished, "returncode": run["process"].returncode if finished else None,
                "lines": lines, "offset": offset + len(lines), "seconds": round(time.time() - run["started"])}


RUNS = Runs()


def build_command(request: dict) -> list[str]:
    """Turn a request from the page into jobpilot arguments. Only known commands and options are accepted."""
    command = request.get("command")
    if command not in ALLOWED_COMMANDS:
        raise ValueError(f"unknown command: {command}")
    argv = [command]
    if command == "tailor":
        jobs = [j.strip() for j in request.get("jobs", []) if isinstance(j, str) and j.strip()]
        description = str(request.get("description") or "").strip()
        if description:
            inbox = jp.OUTPUT_DIR / "_pasted"
            inbox.mkdir(parents=True, exist_ok=True)
            path = inbox / f"posting_{time.strftime('%Y%m%d_%H%M%S')}.txt"
            path.write_text(description, encoding="utf-8")
            jobs.append(str(path))
        if not jobs:
            raise ValueError("Add at least one job link, or paste a job description.")
        argv += jobs
        options = request.get("options") or {}
        try:
            parallel = max(1, min(5, int(options.get("parallel") or 1)))
        except (TypeError, ValueError):
            parallel = 1
        if parallel > 1:
            argv += ["--parallel", str(parallel)]
        for flag in ("study", "questions", "force", "ignore_fit", "no_study"):
            if options.get(flag):
                argv.append("--" + flag.replace("_", "-"))
    elif command == "search":
        if request.get("list_only"):
            argv.append("--list-only")
        if request.get("waiting"):
            argv.append("--waiting")
    elif command == "cleanup":
        if request.get("dry_run"):
            argv.append("--dry-run")
    elif command == "apply":
        if request.get("linkedin_login"):
            return argv + ["--linkedin-login"]
        folder = str(request.get("folder") or "")
        if folder:
            if not _safe_folder(folder):
                raise ValueError("unknown application folder")
            argv.append(str(jp.OUTPUT_DIR / folder))
        jobs = [j.strip() for j in request.get("jobs") or [] if isinstance(j, str) and j.strip()]
        if any(not re.match(r"https?://\S+$", j, re.I) for j in jobs):
            raise ValueError("Job links must start with http:// or https://, one per line.")
        argv += jobs[:200]
        for flag in ("submit", "show", "force"):
            if request.get(flag):
                argv.append("--" + flag)
        try:
            limit = int(request.get("limit") or 0)
        except (TypeError, ValueError):
            limit = 0
        if limit > 0:
            argv += ["--limit", str(min(limit, 200))]
    elif command == "study":
        folder = str(request.get("folder") or "")
        if not _safe_folder(folder):
            raise ValueError("unknown application folder")
        argv.append(str(jp.OUTPUT_DIR / folder))
        if request.get("questions"):
            argv.append("--questions")
    return argv


def _safe_folder(name: str) -> Path | None:
    if not name or "/" in name or "\\" in name or name.startswith("."):
        return None
    path = (jp.OUTPUT_DIR / name).resolve()
    root = jp.OUTPUT_DIR.resolve()
    return path if path.parent == root and path.is_dir() else None


def _safe_file(folder: str, name: str) -> Path | None:
    base = _safe_folder(folder)
    if not base or not name or "/" in name or "\\" in name:
        return None
    path = (base / name).resolve()
    return path if path.parent == base and path.is_file() else None


def open_on_computer(path: Path):
    if sys.platform.startswith("win"):
        os.startfile(str(path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


# ---------------------------------------------------------------------------
# The web server
# ---------------------------------------------------------------------------
CONTENT_TYPES = {".pdf": "application/pdf",
                 ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}


class Handler(BaseHTTPRequestHandler):
    server_version = "JobPilotUI"
    token = ""
    opener = staticmethod(open_on_computer)

    def log_message(self, *args):  # keep the terminal quiet
        pass

    # -- helpers
    def _send(self, code: int, body: bytes, content_type: str, extra: dict | None = None):
        self.send_response(code)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        for key, value in (extra or {}).items():
            self.send_header(key, value)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, data, code: int = 200):
        self._send(code, json.dumps(data, default=str).encode("utf-8"), "application/json; charset=utf-8")

    def _host_ok(self) -> bool:
        host = (self.headers.get("Host") or "").split(":")[0]
        return host in ("127.0.0.1", "localhost")

    def _authorized(self) -> bool:
        return self._host_ok() and secrets.compare_digest(self.headers.get("X-JobPilot-Key", ""), self.token)

    def _body(self) -> dict:
        length = int(self.headers.get("Content-Length") or 0)
        if length > MAX_BODY:
            raise ValueError("request too large")
        data = json.loads(self.rfile.read(length) or b"{}")
        if not isinstance(data, dict):
            raise ValueError("expected a JSON object")
        return data

    # -- GET
    def do_GET(self):
        if not self._host_ok():
            return self._send(403, b"Forbidden", "text/plain")
        url = urlparse(self.path)
        if url.path in ("/", "/index.html"):
            page = PAGE.replace("__TOKEN__", self.token).replace("__VERSION__", jp.__version__)
            return self._send(200, page.encode("utf-8"), "text/html; charset=utf-8",
                              {"Content-Security-Policy": "default-src 'self'; style-src 'unsafe-inline'; "
                                                          "script-src 'unsafe-inline'; img-src 'self' data:"})
        if url.path.startswith("/api/") and not self._authorized():
            return self._json({"error": "forbidden"}, 403)
        if url.path == "/api/status":
            return self._json(status())
        if url.path == "/api/applications":
            return self._json(list_applications())
        if url.path == "/api/skipped":
            return self._json(list_skipped())
        if url.path == "/api/settings":
            return self._json(get_settings())
        if url.path == "/api/apply":
            return self._json(apply_state())
        if url.path.startswith("/api/run/"):
            query = parse_qs(url.query)
            try:
                run_id = int(url.path.rsplit("/", 1)[1])
                offset = int((query.get("offset") or ["0"])[0])
            except ValueError:
                return self._json({"error": "bad run id"}, 400)
            return self._json(RUNS.state(run_id, offset))
        if url.path.startswith("/files/"):
            parts = url.path.split("/", 3)
            query = parse_qs(url.query)
            if len(parts) == 4 and secrets.compare_digest((query.get("key") or [""])[0], self.token):
                path = _safe_file(unquote(parts[2]), unquote(parts[3]))
                if path:
                    return self._send(200, path.read_bytes(),
                                      CONTENT_TYPES.get(path.suffix.lower(), "application/octet-stream"),
                                      {"Content-Disposition": f'attachment; filename="{path.name}"'})
            return self._send(404, b"Not found", "text/plain")
        return self._send(404, b"Not found", "text/plain")

    # -- POST
    def do_POST(self):
        if not self._authorized():
            return self._json({"error": "forbidden"}, 403)
        path = urlparse(self.path).path
        try:
            body = self._body()
            if path == "/api/run":
                run = RUNS.start(build_command(body))
                return self._json({"id": run["id"], "argv": run["argv"]})
            if path == "/api/settings":
                return self._json({"saved": True, "problems": save_settings(body)})
            if path == "/api/questions":
                return self._json({"saved": save_answers(body)})
            if path == "/api/open":
                target = (_safe_file(body.get("folder", ""), body["file"]) if body.get("file")
                          else _safe_folder(body.get("folder", "")))
                if not target:
                    return self._json({"error": "not found"}, 404)
                self.opener(target)
                return self._json({"opened": target.name})
        except (ValueError, KeyError, json.JSONDecodeError) as err:
            return self._json({"error": str(err)}, 400)
        except RuntimeError as err:
            return self._json({"error": str(err)}, 409)
        return self._json({"error": "not found"}, 404)


def make_server(port: int = 8765, token: str | None = None) -> ThreadingHTTPServer:
    handler = type("JobPilotHandler", (Handler,), {"token": token or secrets.token_urlsafe(24)})
    return ThreadingHTTPServer(("127.0.0.1", port), handler)


def serve(port: int = 8765, open_browser: bool = True):
    try:
        server = make_server(port)
    except OSError:
        sys.exit(f"Port {port} is busy (is the JobPilot UI already open?). Try:  jobpilot ui --port {port + 1}")
    url = f"http://127.0.0.1:{server.server_address[1]}/"
    print(f"JobPilot UI is running at {url}\n"
          f"Applications folder: {jp.OUTPUT_DIR.resolve()}\n"
          "Keep this window open while you use it. Press Ctrl+C to stop.")
    if open_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nJobPilot UI stopped.")
    finally:
        server.server_close()


PAGE = r"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>JobPilot</title>
<style>
:root {
  --bg: #f6f7f9; --panel: #ffffff; --ink: #1c2430; --muted: #5d6b7c; --line: #e2e6eb;
  --accent: #1f3a5f; --accent-ink: #ffffff; --accent-soft: #e8eef6;
  --ok: #1e7b3a; --ok-soft: #e3f4e8; --warn: #8a5a00; --warn-soft: #fff4d6; --bad: #b42318; --bad-soft: #fde7e5;
  --code: #0f1720; --code-ink: #d7e0ea; --shadow: 0 1px 2px rgba(16,24,40,.06), 0 1px 3px rgba(16,24,40,.08);
}
@media (prefers-color-scheme: dark) {
  :root {
    --bg: #0f141a; --panel: #161d25; --ink: #e6ebf1; --muted: #93a1b1; --line: #263240;
    --accent: #6c9bd2; --accent-ink: #0f141a; --accent-soft: #1d2a3a;
    --ok: #5cc27e; --ok-soft: #17301f; --warn: #e2b354; --warn-soft: #33290f; --bad: #f07b70; --bad-soft: #3a1b18;
    --code: #0a0e13; --code-ink: #cfd8e3; --shadow: none;
  }
}
* { box-sizing: border-box; }
body { margin: 0; background: var(--bg); color: var(--ink);
  font: 14px/1.45 "Segoe UI", system-ui, -apple-system, Roboto, Helvetica, Arial, sans-serif; }
header { display: flex; align-items: center; gap: 16px; padding: 14px 24px; background: var(--panel);
  border-bottom: 1px solid var(--line); position: sticky; top: 0; z-index: 2; flex-wrap: wrap; }
header h1 { font-size: 18px; margin: 0; letter-spacing: .2px; }
header h1 span { color: var(--muted); font-weight: 400; font-size: 13px; margin-left: 6px; }
.status { display: flex; gap: 8px; flex-wrap: wrap; margin-left: auto; }
.pill { padding: 3px 10px; border-radius: 999px; font-size: 12px; background: var(--accent-soft); color: var(--ink); }
.pill.ok { background: var(--ok-soft); color: var(--ok); } .pill.bad { background: var(--bad-soft); color: var(--bad); }
nav { display: flex; gap: 4px; padding: 0 24px; background: var(--panel); border-bottom: 1px solid var(--line); }
nav button { border: 0; background: none; color: var(--muted); padding: 12px 14px; font: inherit; cursor: pointer;
  border-bottom: 2px solid transparent; }
nav button[aria-selected="true"] { color: var(--ink); border-bottom-color: var(--accent); font-weight: 600; }
main { max-width: 1240px; margin: 0 auto; padding: 20px 24px 60px; }
section[hidden] { display: none; }
.card { background: var(--panel); border: 1px solid var(--line); border-radius: 10px; padding: 18px 20px;
  box-shadow: var(--shadow); margin-bottom: 16px; }
.card h2 { font-size: 15px; margin: 0 0 12px; }
.grid { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
@media (max-width: 860px) { .grid { grid-template-columns: 1fr; } }
label { display: block; font-weight: 600; margin: 10px 0 4px; }
.hint { color: var(--muted); font-size: 12.5px; margin: 2px 0 6px; font-weight: 400; }
textarea, input[type=text], input[type=number], input[type=password], select {
  width: 100%; padding: 8px 10px; border: 1px solid var(--line); border-radius: 7px; background: var(--bg);
  color: var(--ink); font: inherit; }
textarea { min-height: 120px; resize: vertical; font-family: ui-monospace, Consolas, monospace; font-size: 12.5px; }
.checks { display: flex; flex-wrap: wrap; gap: 6px 18px; margin-top: 8px; }
.checks label { font-weight: 400; display: flex; align-items: center; gap: 6px; margin: 0; }
.row { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; margin-top: 14px; }
button.primary, button.secondary { border-radius: 7px; padding: 8px 16px; font: inherit; font-weight: 600; cursor: pointer; }
button.primary { background: var(--accent); color: var(--accent-ink); border: 1px solid var(--accent); }
button.secondary { background: var(--panel); color: var(--ink); border: 1px solid var(--line); }
button:disabled { opacity: .55; cursor: default; }
button.link { border: 0; background: none; color: var(--accent); padding: 1px 0; font: inherit; cursor: pointer;
  text-decoration: underline; text-underline-offset: 2px; text-align: left; }
a { color: var(--accent); text-underline-offset: 2px; }
td.docs { white-space: nowrap; } td.docs a.save { color: var(--muted); font-size: 12px; margin-left: 6px; }
pre.log { background: var(--code); color: var(--code-ink); border-radius: 8px; padding: 14px; min-height: 140px;
  max-height: 520px; overflow: auto; font: 12px/1.4 ui-monospace, Consolas, monospace; white-space: pre; margin: 0; }
.toolbar { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; margin-bottom: 12px; }
.toolbar input { max-width: 320px; }
.count { color: var(--muted); font-size: 13px; }
.table-wrap { overflow-x: auto; }
table { width: 100%; border-collapse: collapse; font-size: 13px; }
th, td { text-align: left; padding: 8px 10px; border-bottom: 1px solid var(--line); vertical-align: top; }
th { font-size: 12px; color: var(--muted); font-weight: 600; text-transform: uppercase; letter-spacing: .4px;
  position: sticky; top: 0; background: var(--panel); }
td.num { font-variant-numeric: tabular-nums; white-space: nowrap; }
.tag { display: inline-block; padding: 1px 8px; border-radius: 999px; font-size: 12px; font-weight: 600; white-space: nowrap; }
.tag.ok { background: var(--ok-soft); color: var(--ok); } .tag.warn { background: var(--warn-soft); color: var(--warn); }
.tag.bad { background: var(--bad-soft); color: var(--bad); } .tag.plain { background: var(--accent-soft); }
.flag { color: var(--bad); font-weight: 600; font-size: 12.5px; }
.sub { color: var(--muted); font-size: 12px; }
details.more summary { cursor: pointer; color: var(--accent); font-size: 12.5px; }
.empty { color: var(--muted); padding: 24px 0; text-align: center; }
.toast { position: fixed; right: 20px; bottom: 20px; background: var(--ink); color: var(--bg); padding: 10px 14px;
  border-radius: 8px; box-shadow: var(--shadow); max-width: 420px; display: none; }
fieldset { border: 1px solid var(--line); border-radius: 8px; padding: 10px 14px 14px; margin: 0 0 14px; }
legend { font-weight: 700; padding: 0 6px; }
.problems { color: var(--bad); }
</style>
</head>
<body>
<header>
  <h1>JobPilot <span>v__VERSION__</span></h1>
  <div class="status" id="status"></div>
</header>
<nav role="tablist">
  <button role="tab" data-tab="new" aria-selected="true">New application</button>
  <button role="tab" data-tab="apps" aria-selected="false">Applications</button>
  <button role="tab" data-tab="apply" aria-selected="false">Apply</button>
  <button role="tab" data-tab="skipped" aria-selected="false">Skipped jobs</button>
  <button role="tab" data-tab="settings" aria-selected="false">Settings</button>
</nav>
<main>
<section id="tab-new">
  <div class="grid">
    <div class="card">
      <h2>Jobs</h2>
      <label for="links">Job links <span class="hint">one per line (LinkedIn, Indeed, Dice, company sites) or a saved file path</span></label>
      <textarea id="links" placeholder="https://www.linkedin.com/jobs/view/1234567890/"></textarea>
      <label for="desc">Or paste a job description <span class="hint">use this when a site blocks automatic reading (often Indeed)</span></label>
      <textarea id="desc" placeholder="Paste the full posting here"></textarea>
    </div>
    <div class="card">
      <h2>Options</h2>
      <div class="checks">
        <label><input type="checkbox" id="opt-study"> Study guide</label>
        <label><input type="checkbox" id="opt-questions"> Interview Q&amp;A</label>
        <label><input type="checkbox" id="opt-force"> Create again if already done</label>
        <label><input type="checkbox" id="opt-ignore-fit"> Ignore fit check and conditions</label>
      </div>
      <label for="parallel">Jobs at the same time</label>
      <select id="parallel"><option>1</option><option>2</option><option selected>3</option><option>4</option><option>5</option></select>
      <p class="hint">Each job takes about a minute. Jobs that are already done, not a fit, or that require citizenship,
        a green card or a clearance (if you set that) are skipped before the resume is written.</p>
      <div class="row">
        <button class="primary" id="run">Create applications</button>
        <button class="secondary" id="check">Check setup</button>
      </div>
      <h2 style="margin-top:18px">Find jobs for me</h2>
      <p class="hint">Searches several job sites for your titles, leaves out jobs you already applied to, checks each
        posting, and writes Job_Search_Results.xlsx. Set the titles and sites under Settings.</p>
      <div class="row">
        <button class="primary" id="search-run">Search and create applications</button>
        <button class="secondary" id="search-list">Search, list only</button>
        <button class="secondary" id="search-waiting" title="No new search: builds the resumes for jobs listed as New that were left waiting because the limit for a run was reached">Create waiting jobs</button>
        <span class="count" id="run-state"></span>
      </div>
    </div>
  </div>
  <div class="card">
    <h2>Progress</h2>
    <pre class="log" id="log">Results appear here while JobPilot works.</pre>
  </div>
</section>

<section id="tab-apps" hidden>
  <div class="card">
    <div class="toolbar">
      <input type="text" id="search" placeholder="Search company, job, status or flag">
      <button class="secondary" id="refresh-apps">Refresh</button>
      <button class="secondary" id="track">Rebuild tracker</button>
      <button class="secondary" id="status-update" title="Reads replies in your Gmail: confirmations, rejections, interview invites">Update statuses from email</button>
      <button class="secondary" id="followups" title="Writes Job_Followup_Emails.xlsx for interviews and applications waiting on a recruiter">Write follow-up emails</button>
      <button class="secondary" id="cleanup-plan" title="Shows what a cleanup would do, without changing anything">Cleanup: show plan</button>
      <button class="secondary" id="cleanup" title="Re-reads your email into the tracker, sets unused resumes aside, starts the job search list again. Nothing is deleted.">Deep cleanup</button>
      <span class="count" id="apps-count"></span>
    </div>
    <div class="table-wrap"><table>
      <thead><tr><th>Date</th><th>Company / job</th><th>Fit</th><th>ATS</th><th>Ask</th><th>Status</th><th>Documents</th><th></th></tr></thead>
      <tbody id="apps"></tbody>
    </table></div>
  </div>
</section>

<section id="tab-apply" hidden>
  <div class="card">
    <h2>Apply for your prepared applications</h2>
    <p class="hint">JobPilot opens each application form in a browser and fills it in from your settings. "Fill in for review"
      stops before sending and saves a picture (apply_review.png) in each application folder. Employer sites
      (Greenhouse, Lever, Ashby, Workday) and LinkedIn Easy Apply are supported; anything else is reported as "apply by hand".</p>
    <div class="toolbar">
      <span id="li-state" class="count"></span>
      <button class="secondary" id="li-login" title="Opens a browser window on LinkedIn. You sign in yourself; JobPilot never sees your password.">Sign in to LinkedIn</button>
    </div>
    <p class="hint">LinkedIn does not allow automated applying, and an account that looks automated can be restricted.
      JobPilot goes one posting at a time with pauses and a daily limit (Settings &gt; apply.linkedin), but the risk is yours.</p>
    <label for="apply-jobs">Job links, one per line (optional). A job that has no application yet gets one first, the same way as
      on the New application tab. Leave empty to work through every prepared application.</label>
    <textarea id="apply-jobs" rows="4" style="width:100%" placeholder="https://www.linkedin.com/jobs/view/..."></textarea>
    <div class="toolbar">
      <label>At most <input type="number" id="apply-limit" min="1" max="200" value="10" style="width:5em"> applications</label>
      <label><input type="checkbox" id="apply-show"> Show the browser</label>
      <button id="apply-review">Fill in for review</button>
      <button class="secondary" id="apply-send" title="Fills in and presses Submit. Applications go to real employers under your name.">Fill in and send</button>
    </div>
  </div>
  <div class="card">
    <h2>Questions waiting for your answer</h2>
    <p class="hint">Forms asked these and JobPilot had no answer, so those applications were not sent. Type each answer once:
      it is used on every form that asks the same thing. For a choice, use the wording of one of the options.</p>
    <div class="toolbar"><button id="save-answers">Save answers</button><button class="secondary" id="refresh-apply">Refresh</button>
      <span class="count" id="questions-count"></span></div>
    <div class="table-wrap"><table>
      <thead><tr><th>Question</th><th>Your answer</th><th>Asked by</th></tr></thead>
      <tbody id="questions"></tbody>
    </table></div>
  </div>
</section>

<section id="tab-skipped" hidden>
  <div class="card">
    <div class="toolbar"><button class="secondary" id="refresh-skipped">Refresh</button><span class="count" id="skipped-count"></span></div>
    <p class="hint">Jobs skipped because they were not a fit or broke one of your conditions. To try one again, run it with
      "Ignore fit check and conditions".</p>
    <div class="table-wrap"><table>
      <thead><tr><th>Date</th><th>Company / job</th><th>Fit</th><th>Why</th><th>Link</th></tr></thead>
      <tbody id="skipped"></tbody>
    </table></div>
  </div>
</section>

<section id="tab-settings" hidden>
  <form id="settings-form" class="card">
    <h2>Settings</h2>
    <p class="hint" id="settings-path"></p>
    <div class="grid">
      <div>
        <fieldset><legend>Connection</legend>
          <label for="s-auth">How to reach Claude</label>
          <select id="s-auth" data-path="auth">
            <option value="auto">Automatic: local key, then Claude Code sign-in, then ANTHROPIC_API_KEY</option>
            <option value="claude_cli">Claude Code sign-in only</option>
            <option value="api_key">API key only</option>
          </select>
          <label for="s-key">API key saved locally <span class="hint">optional; leave empty to use Claude Code or ANTHROPIC_API_KEY</span></label>
          <input type="password" id="s-key" data-path="anthropic_api_key" autocomplete="off">
          <label for="s-model">Model</label>
          <input type="text" id="s-model" data-path="model">
          <label for="s-auth-line">Work-authorization line <span class="hint">shown under your contact details; empty hides it</span></label>
          <input type="text" id="s-auth-line" data-path="work_authorization">
        </fieldset>
        <fieldset><legend>Documents</legend>
          <div class="checks">
            <label><input type="checkbox" data-path="documents.cover_letter"> Cover letter</label>
            <label><input type="checkbox" data-path="documents.requirements_document"> Job requirements document</label>
          </div>
          <label>Resume format</label><select data-path="documents.resume_format"><option>docx</option><option>pdf</option><option>both</option></select>
          <label>Cover letter format</label><select data-path="documents.cover_letter_format"><option>docx</option><option>pdf</option><option>both</option></select>
          <label>Resume file name <span class="hint">e.g. {name}_Resume; also {first} {last} {company} {title} {date}</span></label>
          <input type="text" data-path="documents.resume_file_name">
          <label>Cover letter file name</label>
          <input type="text" data-path="documents.cover_letter_file_name">
          <label>Name used in file names <span class="hint">what {name} stands for; empty = the name on your resume</span></label>
          <input type="text" data-path="documents.name_in_file_names">
          <label>Requirements format</label><select data-path="documents.requirements_format"><option>docx</option><option>pdf</option><option>both</option></select>
          <label>Resume page limit</label><input type="number" min="1" max="4" data-path="resume.max_pages" data-type="number">
        </fieldset>
      </div>
      <div>
        <fieldset><legend>Which jobs to skip</legend>
          <label>Minimum fit score (%) <span class="hint">0 turns the fit check off</span></label>
          <input type="number" min="0" max="100" data-path="conditions.min_fit_score" data-type="number">
          <label>Skip postings that require</label>
          <div class="checks">
            <label><input type="checkbox" data-list="conditions.skip_if_requires" value="citizenship"> U.S. citizenship</label>
            <label><input type="checkbox" data-list="conditions.skip_if_requires" value="green_card"> Green card</label>
            <label><input type="checkbox" data-list="conditions.skip_if_requires" value="security_clearance"> Security clearance</label>
          </div>
          <label>Skip job titles with <span class="hint">comma separated, e.g. VP, Director, Intern</span></label>
          <input type="text" data-path="conditions.skip_job_titles_with" data-type="list">
          <label>Skip postings that mention <span class="hint">comma separated</span></label>
          <input type="text" data-path="conditions.skip_if_posting_mentions" data-type="list">
          <label>Only these work arrangements <span class="hint">comma separated, e.g. Remote, Hybrid; empty = any</span></label>
          <input type="text" data-path="conditions.allowed_work_arrangements" data-type="list">
          <label>Minimum salary (yearly, 0 = off)</label>
          <input type="number" min="0" step="1000" data-path="conditions.min_salary" data-type="number">
        </fieldset>
        <fieldset><legend>Job search</legend>
          <label>Job titles to search for <span class="hint">comma separated</span></label>
          <input type="text" data-path="job_search.titles" data-type="list">
          <label>Your area <span class="hint">city or metro to search around, e.g. Dallas-Fort Worth Metroplex; empty = whole country</span></label>
          <input type="text" data-path="job_search.local_area.center">
          <label>Distance (miles)</label>
          <input type="number" min="5" max="100" data-path="job_search.local_area.radius_miles" data-type="number">
          <label>Cities that count as your area <span class="hint">comma separated; used for sites that can't search by distance</span></label>
          <input type="text" data-path="job_search.local_area.places" data-type="list">
          <label>States for those cities <span class="hint">e.g. TX, Texas</span></label>
          <input type="text" data-path="job_search.local_area.states" data-type="list">
          <div class="checks">
            <label><input type="checkbox" data-path="job_search.include_remote"> Also remote jobs anywhere in the country</label>
            <label><input type="checkbox" data-path="job_search.update_statuses_first"> Update statuses from email before each search</label>
            <label><input type="checkbox" data-path="job_search.verify_postings"> Check each posting and company</label>
            <label><input type="checkbox" data-path="job_search.auto_create"> Create applications for good matches</label>
          </div>
          <label>Newest postings only (days)</label>
          <input type="number" min="1" max="30" data-path="job_search.max_age_days" data-type="number">
          <label>Applications per search, at most</label>
          <input type="number" min="0" max="20" data-path="job_search.max_applications_per_run" data-type="number">
          <label>Automatic search times <span class="hint">comma separated, 24-hour; then run  jobpilot search --schedule  once</span></label>
          <input type="text" data-path="job_search.schedule_times" data-type="list">
        </fieldset>
        <fieldset><legend>Study material</legend>
          <div class="checks">
            <label><input type="checkbox" data-path="study_material.enabled"> Study guide for every job</label>
            <label><input type="checkbox" data-path="study_material.interview_questions"> Interview Q&amp;A too</label>
            <label><input type="checkbox" data-path="study_material.learning_links"> Course and video links</label>
          </div>
          <label>Number of interview questions</label>
          <input type="number" min="5" max="60" data-path="study_material.question_count" data-type="number">
          <label>Format</label><select data-path="study_material.format"><option>pdf</option><option>docx</option><option>both</option></select>
        </fieldset>
      </div>
    </div>
    <div class="row"><button class="primary" type="submit">Save settings</button><span id="settings-msg" class="count"></span></div>
  </form>
</section>
</main>
<div class="toast" id="toast" role="status"></div>
<script>
"use strict";
const KEY = "__TOKEN__";
const $ = (id) => document.getElementById(id);
const el = (tag, attrs = {}, ...children) => {
  const node = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (k === "class") node.className = v; else if (k.startsWith("on")) node.addEventListener(k.slice(2), v);
    else node.setAttribute(k, v);
  }
  for (const child of children) if (child !== null && child !== undefined) node.append(child);
  return node;
};
async function api(path, body) {
  const options = { headers: { "X-JobPilot-Key": KEY } };
  if (body !== undefined) { options.method = "POST"; options.headers["Content-Type"] = "application/json"; options.body = JSON.stringify(body); }
  const res = await fetch(path, options);
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.error || res.statusText);
  return data;
}
function toast(message) {
  const t = $("toast"); t.textContent = message; t.style.display = "block";
  clearTimeout(toast.timer); toast.timer = setTimeout(() => { t.style.display = "none"; }, 4000);
}

// Tabs
document.querySelectorAll("nav button").forEach((button) => button.addEventListener("click", () => {
  document.querySelectorAll("nav button").forEach((b) => b.setAttribute("aria-selected", String(b === button)));
  document.querySelectorAll("main section").forEach((s) => { s.hidden = s.id !== "tab-" + button.dataset.tab; });
  if (button.dataset.tab === "apps") loadApps();
  if (button.dataset.tab === "apply") loadApply();
  if (button.dataset.tab === "skipped") loadSkipped();
  if (button.dataset.tab === "settings") loadSettings();
}));

// Status
async function loadStatus() {
  const s = await api("/api/status");
  const box = $("status"); box.replaceChildren();
  box.append(el("span", { class: "pill " + (s.connection ? "ok" : "bad") }, s.connection ? "Claude: " + s.connection : "Claude: not connected"));
  box.append(el("span", { class: "pill " + (s.base_resume_words ? "ok" : "bad") },
    s.base_resume_words ? `Base resume: ${s.base_resume_words} words` : "No base resume"));
  if (s.problems.length) box.append(el("span", { class: "pill bad", title: s.problems.join("\n") }, "Settings need attention"));
}

// Running commands
let polling = null;
async function startRun(request) {
  const log = $("log");
  try {
    const run = await api("/api/run", request);
    log.textContent = "> jobpilot " + run.argv.join(" ") + "\n";
    setBusy(true);
    poll(run.id, 0);
  } catch (err) { toast(err.message); }
}
function setBusy(busy) {
  ["run", "check", "track", "search-run", "search-list", "search-waiting", "status-update", "followups", "cleanup", "cleanup-plan", "apply-review", "apply-send", "li-login"].forEach((id) => { $(id).disabled = busy; });
  $("run-state").textContent = busy ? "Working..." : "";
}
async function poll(id, offset) {
  clearTimeout(polling);
  const state = await api(`/api/run/${id}?offset=${offset}`).catch(() => null);
  if (!state || state.error) { setBusy(false); return; }
  const log = $("log");
  if (state.lines.length) {
    const atBottom = log.scrollTop + log.clientHeight >= log.scrollHeight - 20;
    log.textContent += state.lines.join("");
    if (atBottom) log.scrollTop = log.scrollHeight;
  }
  $("run-state").textContent = state.done ? "" : `Working... ${state.seconds}s`;
  if (state.done) {
    setBusy(false);
    log.textContent += state.returncode === 0 ? "\nFinished." : `\nStopped (exit code ${state.returncode}).`;
    log.scrollTop = log.scrollHeight;
    loadStatus(); loadApps();
    return;
  }
  polling = setTimeout(() => poll(id, state.offset), 800);
}
$("run").addEventListener("click", () => {
  const jobs = $("links").value.split(/\n+/).map((s) => s.trim()).filter(Boolean);
  const description = $("desc").value.trim();
  if (!jobs.length && !description) { toast("Add a job link or paste a job description."); return; }
  startRun({ command: "tailor", jobs, description, options: {
    study: $("opt-study").checked, questions: $("opt-questions").checked, force: $("opt-force").checked,
    ignore_fit: $("opt-ignore-fit").checked, parallel: $("parallel").value } });
});
$("check").addEventListener("click", () => startRun({ command: "check" }));
$("status-update").addEventListener("click", () => { document.querySelector('[data-tab="new"]').click(); startRun({ command: "status" }); });
// Apply tab
async function loadApply() {
  const s = await api("/api/apply").catch(() => null);
  if (!s) return;
  $("li-state").textContent = s.linkedin_signed_in
    ? `LinkedIn: signed in. Easy Apply sent today: ${s.sent_today} of ${s.max_per_day}.`
    : "LinkedIn: not signed in (Easy Apply and LinkedIn postings are skipped).";
  $("li-login").textContent = s.linkedin_signed_in ? "Sign in to LinkedIn again" : "Sign in to LinkedIn";
  const body = $("questions"); body.replaceChildren();
  s.questions.forEach((q, n) => {
    const list = el("datalist", { id: "q-options-" + n }, ...q.options.map((o) => el("option", { value: o })));
    const input = el("input", { type: "text", value: q.answer, "data-key": q.key, list: "q-options-" + n, style: "width:100%",
                                placeholder: q.options.length ? "one of: " + q.options.slice(0, 4).join(" / ") : "your answer" });
    body.append(el("tr", {}, el("td", {}, q.question + (q.required ? " *" : "")), el("td", {}, input, list), el("td", {}, q.asked_by.join(", "))));
  });
  const open = s.questions.filter((q) => !q.answer && q.required).length;
  $("questions-count").textContent = s.questions.length ? `${open} unanswered, ${s.questions.length} in all` : "No questions yet.";
}
function applyRun(extra) {
  const jobs = $("apply-jobs").value.split(/\s+/).filter(Boolean);
  const request = Object.assign({ command: "apply", limit: Number($("apply-limit").value) || 10, show: $("apply-show").checked, jobs }, extra);
  document.querySelector('[data-tab="new"]').click();
  startRun(request);
}
$("apply-review").addEventListener("click", () => applyRun({}));
$("apply-send").addEventListener("click", () => {
  if (window.confirm("Fill in AND SEND these applications? They go to real employers under your name.")) applyRun({ submit: true });
});
$("li-login").addEventListener("click", () => { document.querySelector('[data-tab="new"]').click(); startRun({ command: "apply", linkedin_login: true }); });
$("refresh-apply").addEventListener("click", loadApply);
$("save-answers").addEventListener("click", async () => {
  const answers = {};
  document.querySelectorAll("#questions input[data-key]").forEach((i) => { answers[i.dataset.key] = i.value; });
  try { const r = await api("/api/questions", { answers }); toast(r.saved ? `Saved ${r.saved} answer(s).` : "Nothing changed."); loadApply(); }
  catch (err) { toast(err.message); }
});

$("followups").addEventListener("click", () => { document.querySelector('[data-tab="new"]').click(); startRun({ command: "followups" }); });
$("cleanup-plan").addEventListener("click", () => { document.querySelector('[data-tab="new"]').click(); startRun({ command: "cleanup", dry_run: true }); });
$("cleanup").addEventListener("click", () => { document.querySelector('[data-tab="new"]').click(); startRun({ command: "cleanup" }); });
$("search-run").addEventListener("click", () => startRun({ command: "search" }));
$("search-list").addEventListener("click", () => startRun({ command: "search", list_only: true }));
$("search-waiting").addEventListener("click", () => startRun({ command: "search", waiting: true }));
$("track").addEventListener("click", () => { document.querySelector('[data-tab="new"]').click(); startRun({ command: "track" }); });

// Applications
let apps = [];
async function loadApps() {
  apps = await api("/api/applications").catch(() => []);
  renderApps();
}
function tag(text, kind) { return el("span", { class: "tag " + kind }, text); }
function renderApps() {
  const q = $("search").value.trim().toLowerCase();
  const rows = apps.filter((a) => !q || [a.company, a.title, a.status, a.flags, a.location].join(" ").toLowerCase().includes(q));
  $("apps-count").textContent = `${rows.length} of ${apps.length} applications`;
  const body = $("apps"); body.replaceChildren();
  if (!rows.length) { body.append(el("tr", {}, el("td", { colspan: "8", class: "empty" }, apps.length ? "No matches." : "No applications yet."))); return; }
  for (const a of rows) {
    const fit = a.fit == null ? "-" : a.fit + "%";
    const fitKind = a.fit == null ? "plain" : a.fit >= 85 ? "ok" : a.fit >= 70 ? "warn" : "bad";
    const ats = a.ats ? tag(a.ats + (a.keywords != null ? ` ${a.keywords}%` : ""), a.ats === "PASS" ? "ok" : "bad") : "-";
    const job = el("td", {}, el("strong", {}, a.company), el("div", {}, a.title),
      el("div", { class: "sub" }, [a.location, a.arrangement].filter(Boolean).join(" · ")),
      a.flags ? el("div", { class: "flag" }, "FLAG: " + a.flags) : null,
      a.ats_problems ? el("div", { class: "sub" }, a.ats_problems) : null);
    const docs = el("td", { class: "docs" });
    for (const f of a.files) {
      const kind = { Resume: "Resume", CoverLetter: "Cover letter", JobRequirements: "Requirements",
        StudyGuide: "Study guide", InterviewQA: "Interview Q&A" }[f.split("_")[0]] || f.replace(/\.\w+$/, "");
      const named = (a.file_kinds || {})[f];
      const label = `${named || kind} (${f.split(".").pop()})`;
      docs.append(el("div", {}, el("button", { class: "link", title: "Open " + f, onclick: () => openFile(a.folder, f) }, label),
        el("a", { href: `/files/${encodeURIComponent(a.folder)}/${encodeURIComponent(f)}?key=${KEY}`, class: "save",
          title: "Download " + f }, "download")));
    }
    const actions = el("td", {},
      el("div", {}, el("button", { class: "link", onclick: () => openFile(a.folder) }, "Open folder")),
      a.has_study ? null : el("div", {}, el("button", { class: "link", onclick: () => study(a.folder, false) }, "Make study guide")),
      a.has_questions ? null : el("div", {}, el("button", { class: "link", onclick: () => study(a.folder, true) }, "Make interview Q&A")),
      a.source && /^https?:/.test(a.source) ? el("div", {}, el("a", { href: a.source, target: "_blank", rel: "noopener noreferrer" }, "Posting")) : null,
      a.gaps.length ? el("details", { class: "more" }, el("summary", {}, `Gaps (${a.gaps.length})`), el("ul", {}, ...a.gaps.map((g) => el("li", {}, g)))) : null);
    body.append(el("tr", {},
      el("td", { class: "num" }, a.date, a.date_applied ? el("div", { class: "sub" }, "applied " + a.date_applied) : null),
      job, el("td", {}, tag(fit, fitKind)), el("td", {}, ats),
      el("td", { class: "num" }, a.ask || "-", a.pay ? el("div", { class: "sub" }, a.pay) : null),
      el("td", {}, a.status || el("span", { class: "sub" }, "set in tracker")), docs, actions));
  }
}
async function openFile(folder, file) {
  try { const r = await api("/api/open", { folder, file }); toast("Opened " + r.opened); } catch (err) { toast(err.message); }
}
function study(folder, questions) {
  document.querySelector('[data-tab="new"]').click();
  startRun({ command: "study", folder, questions });
}
$("search").addEventListener("input", renderApps);
$("refresh-apps").addEventListener("click", loadApps);

// Skipped
async function loadSkipped() {
  const rows = await api("/api/skipped").catch(() => []);
  $("skipped-count").textContent = `${rows.length} skipped`;
  const body = $("skipped"); body.replaceChildren();
  if (!rows.length) { body.append(el("tr", {}, el("td", { colspan: "5", class: "empty" }, "No skipped jobs."))); return; }
  for (const r of rows) {
    const link = r["Job Link"] || "";
    body.append(el("tr", {}, el("td", { class: "num" }, r.Date || ""),
      el("td", {}, el("strong", {}, r.Company || "-"), el("div", {}, r["Job Title"] || ""), el("div", { class: "sub" }, r["Role Type"] || "")),
      el("td", {}, r["Fit %"] ? r["Fit %"] + "%" : "-"), el("td", {}, r.Reason || ""),
      el("td", {}, /^https?:/.test(link) ? el("a", { href: link, target: "_blank", rel: "noopener noreferrer" }, "Posting") : el("span", { class: "sub" }, link))));
  }
}
$("refresh-skipped").addEventListener("click", loadSkipped);

// Settings
const getPath = (obj, path) => path.split(".").reduce((o, k) => (o == null ? undefined : o[k]), obj);
const setPath = (obj, path, value) => { const keys = path.split("."); let o = obj;
  keys.slice(0, -1).forEach((k) => { o = o[k] = o[k] || {}; }); o[keys.at(-1)] = value; };
async function loadSettings() {
  const s = await api("/api/settings");
  const status = await api("/api/status");
  $("settings-path").textContent = "Saved in " + status.settings_path;
  document.querySelectorAll("#settings-form [data-path]").forEach((input) => {
    const value = getPath(s, input.dataset.path);
    if (input.type === "checkbox") input.checked = !!value;
    else if (input.dataset.type === "list") input.value = (value || []).join(", ");
    else input.value = value ?? "";
  });
  document.querySelectorAll("#settings-form [data-list]").forEach((box) => {
    box.checked = (getPath(s, box.dataset.list) || []).includes(box.value);
  });
}
$("settings-form").addEventListener("submit", async (event) => {
  event.preventDefault();
  const out = {};
  document.querySelectorAll("#settings-form [data-path]").forEach((input) => {
    let value = input.type === "checkbox" ? input.checked : input.value;
    if (input.dataset.type === "number") value = Number(value || 0);
    if (input.dataset.type === "list") value = value.split(",").map((s) => s.trim()).filter(Boolean);
    setPath(out, input.dataset.path, value);
  });
  const lists = {};
  document.querySelectorAll("#settings-form [data-list]").forEach((box) => {
    lists[box.dataset.list] = lists[box.dataset.list] || [];
    if (box.checked) lists[box.dataset.list].push(box.value);
  });
  for (const [path, value] of Object.entries(lists)) setPath(out, path, value);
  try {
    const r = await api("/api/settings", out);
    const msg = $("settings-msg");
    msg.className = r.problems.length ? "count problems" : "count";
    msg.textContent = r.problems.length ? r.problems.join(" ") : "Saved.";
    loadStatus();
  } catch (err) { toast(err.message); }
});

loadStatus().catch((err) => toast(err.message));
</script>
</body>
</html>
"""
