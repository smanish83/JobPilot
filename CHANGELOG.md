# Changelog

## 2.25.0 (2026-12-17)

- **`jobpilot apply` takes job links.** Give it links or a list file such as `jobs.txt`: a job that has no application yet gets one first, by the same steps and checks as `jobpilot tailor`, and then everything is filled in (LinkedIn Easy Apply one at a time with its pauses, other sites in parallel). The window's Apply tab has a box for the links.

## 2.24.0 (2026-12-17)

- **LinkedIn Easy Apply.** After a one-time `jobpilot apply --linkedin-login` (you sign in yourself in a browser window; JobPilot never sees the password), `jobpilot apply` walks the Easy Apply window for prepared applications that came from LinkedIn: contact details, the tailored resume, and the questions, from your settings. Without `--submit` it saves the answers on LinkedIn as a draft; with it, it sends. One posting at a time, with pauses and a daily limit (`apply.linkedin`). Unanswered questions go to `apply_questions.json`.
- **LinkedIn postings with an ordinary Apply button** are followed to the employer's page automatically once you are signed in, so those links no longer need pasting.
- **Apply tab in the window:** LinkedIn sign-in, fill in for review, fill in and send, and a list of the questions waiting for your answer that you can fill in and save there.
- LinkedIn's rules do not allow automated applying; the risk of an account restriction is the user's. JobPilot does not disguise itself and stops at LinkedIn's robot checks.

## 2.23.0 (2026-12-11)

- **`Apply_Links.xlsx`: a worklist for application pages.** Every `jobpilot apply` run writes it next to the tracker: one line per application, the ones that need the employer's application page on top, each with a link to its posting and a yellow Apply Link cell. Paste the pages in, run `jobpilot apply` again, and they are used. Pasted links are kept; the Result column shows how each application went.

## 2.22.1 (2026-12-10)

- **`jobpilot apply` and LinkedIn postings.** LinkedIn does not show its outside Apply link to visitors who are not signed in, so every LinkedIn job ended as "no outside application page found". JobPilot now looks for the same job on the employer's own Greenhouse, Lever or Ashby board (company name and job title), and `jobpilot apply "<folder>" --link "<address>"` gives it the employer's page when that fails. The message now says what to do.

## 2.22.0 (2026-12-10)

- **`jobpilot apply`.** Fills in the employer's application form in a (hidden) browser for prepared applications, several at a time: Greenhouse, Lever and Ashby, and Workday as experimental. Uploads the resume and cover letter, answers from `apply.profile`, `apply.eeo` and `apply.answers`, and with `--submit` sends the form and marks the tracker row Applied. Default is fill-and-review: a picture of each filled form is saved and nothing is sent.
- Required questions without an answer stop the application and are collected in `apply_questions.json` to answer once. Voluntary equal-opportunity questions left empty get the form's "decline to answer" choice.
- Account sites: saved login, then `apply.default_username` / `default_password`, then a new account with a generated password kept in Windows Credential Manager (or, by choice, the tracker's Accounts tab); verification emails are read from Gmail.
- It does not solve CAPTCHAs and does not use LinkedIn Easy Apply. Tested against stand-in pages, not yet against the live sites.

## 2.21.0 (2026-12-09)

- **`jobpilot search --waiting`.** Creates the applications for jobs an earlier search listed as New and left waiting because the limit for that run was reached, without searching again. It checks each posting is still open first; `--limit N` caps how many. In the window: **Create waiting jobs**.

## 2.20.0 (2026-12-08)

- **`jobpilot cleanup`.** One command for a deep tidy-up: backs up the tracker, reads your email again for the last 120 days into it, moves never-sent resumes to the Not Applied tab and `not_applied\`, moves application folders the tracker does not list to `not_applied\_untracked\`, archives the job-search history and workbook and starts them again, and puts stray `*.bak` files in `Backup\`. Nothing is deleted; `--dry-run` shows the plan; `--no-mail` skips the email step.
- **The search starts from your last cleanup.** Cleanup saves the date and time, and `jobpilot search` then only takes jobs posted from that day on (LinkedIn is asked only that far back).
- New `cleanup` settings; **Cleanup: show plan** and **Deep cleanup** buttons in the window.

## 2.19.0 (2026-12-04)

- **Links are checked for where they lead.** A posting whose link, or whose Apply button, ends up on a blocked site (`job_search.blocked_sites`, starting with `divulgavagas.com.br`), on a site under another country's domain (`skip_foreign_sites`), or on the front page of a different site is marked **Bad link** and ignored.
- **No application without a checked page.** When a job board blocks automatic visits, the job is still matched from the board's feed and listed, but no application is created until you have opened the link yourself (`create_unverified` turns this off).

## 2.18.0 (2026-12-02)

- **Preferred skills in bold.** The skills a posting lists under its preferred qualifications are set in bold wherever they appear in the resume (summary, Core Skills, bullets, projects), so it is easier to scan. Nothing is added or reworded. `resume.bold_skills` chooses `"preferred"` (default), `"required"`, `"all"` or `"off"`.

## 2.17.1 (2026-12-02)

- **Gmail app password instructions.** HOW_TO_USE now walks through creating the app password step by step, explains the "tap Yes on your phone" prompt, and lists what each sign-in error means. When Gmail rejects the sign-in, `jobpilot status` now says what to do.

## 2.17.0 (2026-12-01)

- **Projects section.** Personal projects in your base resume (a `Projects` section, one per line as `Name (link): ...`) now reach the tailored resume: the 1-3 that fit the job, after Professional Experience. They are never presented as employer work, and a skill found only in a project is not listed under Core Skills. A GitHub link in your contact line is kept.

## 2.16.2 (2026-12-01)

- **LinkedIn search read only the first 10 postings per title.** LinkedIn's public search gives 10 postings a page; JobPilot expected 25 and stopped after the first page. It now reads `job_search.linkedin_pages` pages (default 3) per title and search, **newest first** instead of LinkedIn's "most relevant" order.
- After a complete LinkedIn search, the next one only looks back to that search plus half a day (at least 24 hours), so the pages it reads hold what is new.

## 2.16.1 (2026-12-01)

- **A "remote" search result must really be remote.** LinkedIn's remote filter also returns hybrid and on-site jobs in other cities, and those were listed and created. Now, when a job is not in your area, the posting itself decides: hybrid or on-site elsewhere is skipped, so is a posting that never says it is remote, and so is "remote, but you must live near our offices" when none of the offices is in your area. Skipped jobs go to `skipped_not_a_fit.csv` with the reason. Jobs waiting from an earlier search are checked the same way.

## 2.16.0 (2026-12-01)

- **LinkedIn "429 Too Many Requests" is handled.** LinkedIn requests are spaced out (`job_search.linkedin_delay_seconds`, default 4, also while postings are checked); after a 429 the search waits and tries again (`linkedin_retries`, default 3). If the limit stays, the postings already found are kept, the other sites are searched, and the output says so instead of "failed".
- **More sites:** We Work Remotely, Working Nomads, 4dayweek.io (on-site, hybrid and remote) and Jooble (free key, `jooble_api_key`; searches by distance around your area).
- **Himalayas** now uses its search (per job title, U.S., newest first) instead of the 20 newest jobs of any kind. **Jobicy** is asked for U.S. jobs, and no longer with a keyword it rejects.
- **The Muse is removed:** it closed its public job feed (404).
- Your own `sources` list is kept current: new sites are added once, retired ones taken out.

## 2.15.0 (2026-11-30)

- **Action column in `Job_Followup_Emails.xlsx`.** Each row has your decision, picked from a list in the cell: *Send follow-up email* (default), *Follow-up sent*, *Wait*, *Got rejection*, *Not going ahead*, or your own words. It is kept on every refresh, colors the cell, and orders the rows: to send first, closed ones in grey at the bottom. A date in Sent On sets it to *Follow-up sent*. `followups.actions` adds your own choices.

## 2.14.0 (2026-11-30)

- **Follow-up emails.** `jobpilot followups` writes `Job_Followup_Emails.xlsx` next to the tracker: one ready-to-send email (Company, Reference, Recruiter Email, Recruiter Name, Subject, Mail Content, Status, Last Contact, Days Waiting) for each interview stage with no news and each older application a real person wrote to you about. The recruiter's address comes from the tracker's Contact column or the person who emailed you; automated senders are never used.
- Recruiter Email, Recruiter Name, Sent On and Notes that you type in are kept on every refresh; rows marked as sent move to the bottom.
- New `followups` settings (`after_days`, `applied_after_days`, `your_name`, `your_phone`) and a **Write follow-up emails** button in the window. JobPilot never sends email.
- The status updater's Email Log now records the sender's address.

## 2.13.0 (2026-11-30)

- **Application status updater is part of JobPilot.** `job_status_updater.py` (also `jobpilot status`) reads your Gmail replies over read-only IMAP and updates the tracker: status, date applied, rejection date and reason, response times, row colors, a Response Times tab and an Email Log tab. Options: `--dry-run`, `--since`, `--recolor`.
- **Every job search updates statuses first** (`job_search.update_statuses_first`, on by default; `jobpilot search --no-status-update` skips it once). A missing Gmail setup or a tracker open in Excel never stops the search.
- The window has an **Update statuses from email** button.

## 2.12.0 (2026-11-30)

- **Your own file names.** `documents.resume_file_name` and `cover_letter_file_name` set the names of the two files you send, with `{name}`, `{first}`, `{last}`, `{company}`, `{title}` and `{date}`; for example `{name}_Resume` gives `Jane_Doe_Resume.docx`. `name_in_file_names` sets what `{name}` stands for. PDF copies, the tracker link and the window follow the new names, and `render` renames an older application's files.

## 2.11.0 (2026-11-29)

- **Jobs are matched to your resume before they are listed.** The search now runs the job analysis on every new, open posting and adds it to `Job_Search_Results.xlsx` only if it passes your conditions and the minimum fit score; the fit % and reason are shown. Postings that don't match go to `skipped_not_a_fit.csv` and are not matched again. The analysis is reused when the application is created, so nothing is analyzed twice.
- The workbook has two sheets: **Jobs Found** (matched jobs and created applications) and **Not Matched to Resume** (postings that could not be opened, closed or suspicious ones).
- New settings: `job_search.match_resume` and `max_checks_per_run`.

## 2.10.0 (2026-11-29)

- **Job search by area.** New `job_search.local_area` (center, `radius_miles`, `places`, `states`) and `include_remote`: the search keeps jobs near you, whatever the work arrangement, plus remote jobs open to the whole country. LinkedIn and Adzuna are searched by distance around the center; for other sites a posting's city is matched against `places`. Also in the window's Settings tab.

## 2.9.0 (2026-11-29)

- **Job search.** `jobpilot search` finds postings up to 7 days old on LinkedIn, Remotive, Remote OK, Jobicy, Himalayas, The Muse, Adzuna (free key) and the Greenhouse / Lever / Ashby career pages you name. The same job on several sites is merged into one entry; jobs already in the tracker, skipped before or listed by an earlier search are left out.
- **Posting and company checks.** Each new posting is opened to confirm it still exists and takes applications, and screened for common scam signs. Closed or suspicious postings are listed but never created.
- **`Job_Search_Results.xlsx`** lists every job with its links, checks and what was done.
- **Applications for good matches** go through the normal duplicate, conditions and fit checks, up to `max_applications_per_run` per search.
- **Schedule.** `jobpilot search --schedule` runs the search daily at `job_search.schedule_times` (Windows Task Scheduler; crontab lines on Mac/Linux); `--unschedule` stops it.
- The window has **Find jobs for me** buttons and job-search settings.
- 35 new tests, with stand-in job sites.

## 2.8.0 (2026-11-29)

- **The JobPilot window.** `jobpilot ui` (or double-click `jobpilot_ui.bat` / run `./jobpilot_ui.sh`) opens JobPilot in your browser, with four tabs:
  - **New application:** links or a pasted description, options, live progress.
  - **Applications:** fit, ATS, salary ask, tracker status and citizenship / green card / clearance flags, with open, download, study guide and Q&A buttons, and search.
  - **Skipped jobs.**
  - **Settings:** the whole configuration as a form.
- It runs only on your computer: the server listens on 127.0.0.1, accepts only localhost host names, and every API call needs a random key built into the page. It runs the normal `jobpilot` commands, needs no extra libraries and works on Windows, macOS and Linux.
- 16 new tests.

## 2.7.0 (2026-11-29)

- **Citizenship, green card and security clearance check.** New condition `skip_if_requires` (any of `citizenship`, `green_card`, `security_clearance`): postings that require them are skipped. Clear wording ("must be a U.S. citizen", "citizens or green card holders only", "active Secret clearance required", "TS/SCI") is caught before any model call; other wording is judged by the job analysis (Required / Preferred / Not mentioned). Eligibility lists that include visa or EAD holders, and plain "no sponsorship" lines, are not treated as requirements.
- **Flags.** Any mention is flagged in the terminal, the details and summary tables, the JobRequirements document and the tracker's Sponsorship (Posting) column, and saved in content.json (`restriction_flags`).
- 28 new tests.

## 2.6.1 (2026-11-13)

- **Fix: the Claude Code sign-in is really used.** Claude Code uses `ANTHROPIC_API_KEY` ahead of your account sign-in whenever that variable is set, so with a key set (for example with `setx`), requests still went to the API key ("Using: Claude Code CLI (the API key Claude Code uses)"). JobPilot now leaves that variable out of Claude Code's environment, so Claude Code uses your sign-in. If Claude Code has no sign-in of its own, JobPilot uses the environment key directly, as before.
- `jobpilot tailor jobs.txt` now recognizes a file of links (or job files) and runs each job, the same as `--file jobs.txt`. A job description saved as `.txt` is still read as one posting.

## 2.6.0 (2026-11-13)

- **Use your Claude Code sign-in.** JobPilot now looks for a connection in this order: a local API key in the configuration file, then Claude Code (`claude`) installed and signed in, then the `ANTHROPIC_API_KEY` environment variable, and only then asks for a key. Through Claude Code no API key is needed: requests run with `claude -p` from an empty temporary folder, with Claude Code's tools turned off, and count toward that account's usage limits. Older Claude Code versions that lack some flags still work.
- New settings: `auth` (`auto`, `claude_cli` or `api_key`) and `claude_cli_path`. A local `anthropic_api_key` now comes before the environment variable.
- Every run prints which connection it uses; `jobpilot check` and `jobpilot init` show it too. When nothing is found, the message explains both options.
- 15 new tests, using a stand-in `claude` program.

## 2.5.0 (2026-11-12)

- **Results as tables.** A single job ends with a details table (company, job, location, fit, ATS result, keyword coverage, pay, suggested ask, sponsorship, folder and files), the ATS checklist with OK / FIX for each check, and a table of gaps. Several jobs end with one summary table: result, company, job title, fit, ATS, keyword coverage, suggested ask, and the folder or the reason it was skipped (for FIX, the failed checks are named). Tables wrap to the terminal width and use plain ASCII borders, so they show correctly in every terminal.

## 2.4.0 (2026-11-12)

- **Study material, only when asked.** `--study` adds a study guide for the job: prioritized topics (gaps first), what to learn, a hands-on exercise, and links to the official docs (each checked) and to course and video searches on YouTube, Pluralsight, LinkedIn Learning, Coursera and Udemy. `--questions` adds an Interview Q&A document with likely questions and model answers based on your resume. Both default to PDF. Turn them on for every job in the `study_material` section, make them later with `jobpilot study <folder>`, or skip them for one run with `--no-study`.
- **Configuration file.** `settings.json` now has sections you can edit with `jobpilot settings --edit`:
  - `documents`: cover letter on or off (off also saves a model call), the JobRequirements document on or off, and `docx`, `pdf` or `both` for each document. PDFs are made with Microsoft Word or LibreOffice.
  - `resume`: page limit and how to shorten.
  - `conditions`: minimum fit score, words that rule a posting out before any model call, job-title words to skip (e.g. VP, Director), allowed work arrangements and a minimum salary.
  - `anthropic_api_key`: optional, used when the environment variable is not set.
  - Older flat settings files are upgraded automatically, keeping your values (backup: `settings.json.bak`). `jobpilot check` reports configuration mistakes.
- **Automated tests.** A pytest suite (`tests/`) runs JobPilot end to end with a fake model and the sample resume: no API key or internet needed. GitHub Actions runs it on Windows and Linux with Python 3.10 and 3.13.
- **Sample resume.** `examples/sample_resume.docx` and `.txt`: a complete resume for a fictional QA engineer that shows the expected structure. `jobpilot setup --sample` (or typing `sample` in `jobpilot init`) loads it so you can try JobPilot end to end.

## 2.3.0 (2026-11-12)

First public release as **JobPilot** (previously `jobapply`).

- **Role-fit check.** The job analysis scores how well each posting matches your real work experience (0-100%). Jobs below `min_fit_score` (default 70%) are skipped before the resume and cover letter are written: VP or Director roles, "automation" that means ATM, kiosk, PLC or RPA work, a required clearance or license, or a mandatory stack you have never used. Skipped jobs are recorded in `applications/skipped_not_a_fit.csv`, so the same link is not analyzed (or paid for) twice. Use `--ignore-fit` to create one anyway.
- The fit score appears in the terminal and in the JobRequirements document.
- Renamed to JobPilot: the command is `jobpilot`, the main file is `jobpilot.py`, and the environment variables are `JOBPILOT_MODEL` and `JOBPILOT_WORK_AUTH` (the old `JOBAPPLY_*` names still work).
- Released under the MIT License.

## Earlier versions (as jobapply)

- **2.2:** duplicate detection (by job link, and by company and title after the analysis step), and wording alignment with the posting's own phrases.
- **2.1 and before:** tailored resume, cover letter and JobRequirements document in Word format; ATS checks and keyword boost; experience rules; two-page limit; salary guidance; the Excel application tracker; several jobs at once (`--file`, `--parallel`); guided setup (`init`, `check`, `settings`).
