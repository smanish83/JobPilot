---
title: "JobPilot: User Guide"
subtitle: "Setup and how to use (version 2.14.0)"
---


*Runs the whole application workflow for you, from the posting to the tracker.*

**Tailor your resume to any job posting, get a matching cover letter, and keep track of every application. Everything comes out as Word documents.**

Give JobPilot a job link (LinkedIn, Indeed or a company careers page) or a saved job description. About a minute later you get a folder with:

| File | What it is |
|---|---|
| `Resume_<Company>_<Job>.docx` | Your resume rewritten for this job, using only what is in your own resume, and checked against ATS rules |
| `CoverLetter_<Company>_<Job>.docx` | A cover letter for this job, written from that tailored resume |
| `JobRequirements_<Company>_<Job>.docx` | The job broken down: requirements you meet / partly meet / miss, keywords, salary, a suggested salary ask, likely interview topics and the full original posting |
| `StudyGuide_...pdf`, `InterviewQA_...pdf` | Only if you ask: what to learn for this job, with links, and likely interview questions with model answers |

Every application is also added to **`Job_Application_Tracker.xlsx`**, where you track status, follow-ups, contacts and the salary you asked for.

![JobPilot in the browser](docs/ui-applications.png)

## What it does for you

- **Tailors honestly.** It reorders, rephrases and emphasizes your real experience to match the posting. It is told never to invent employers, titles, dates, tools or numbers. Anything the job wants that you do not have is listed as a gap to prepare for, not added to your resume.
- **Speaks the posting's language.** Where your experience is described in different words, it uses the posting's exact phrases for the same experience.
- **Gets past ATS screening.** It uses the posting's exact keywords, standard headings, plain single-column formatting and consistent dates, then runs an ATS checklist and shows the result.
- **Keeps the resume to two pages.** If it runs long, it shortens your oldest role first (you can change this).
- **Experience rules.** Extra experience that should appear only for certain jobs, for example "if the job mentions Playwright, add my Playwright bullets".
- **Salary guidance.** When a posting lists a maximum, it suggests what to ask for and records it in the tracker.
- **No duplicates.** Jobs you've already prepared or applied for are recognized by their link and skipped.
- **Skips jobs that aren't a fit.** Before writing anything, it scores how well the job matches your real experience. A VP role, "automation" that means ATM or factory equipment, or a must-have stack you've never used scores below 70%, so it is skipped with the reason, and you save the time and API cost.
- **Study material, when you ask.** For any job: a study guide with the topics to learn (gaps first), hands-on exercises and links to the official docs and to courses and videos on YouTube, Pluralsight, LinkedIn Learning, Coursera and Udemy, plus an optional PDF of likely interview questions with answers based on your resume.
- **Citizenship and clearance check.** Postings that require U.S. citizenship, a green card or a security clearance can be skipped before anything is written (often before any model call), and any posting that mentions them is flagged in the terminal, the requirements document and the tracker.
- **Configurable.** One configuration file decides whether you get a cover letter, Word or PDF (or both) for each document, the page limit, which jobs to skip (titles such as VP, on-site jobs, pay below your minimum, words like "security clearance"), whether you want study material and, optionally, your API key.
- **Keeps the tracker current from your inbox.** `jobpilot status` reads your Gmail replies and fills in statuses, rejection dates and reasons, interview stages and response times. Every job search runs it first.
- **Follow-up emails, written for you.** `jobpilot followups` lists every interview and application still waiting on a recruiter in `Job_Followup_Emails.xlsx`, with the recruiter's address, a subject and the email text ready to send. It never sends anything itself.
- **Finds jobs for you.** `jobpilot search` searches LinkedIn, several remote-job boards, Adzuna and company career pages for postings from the last 7 days, merges the same job from different sites, leaves out everything already in your tracker, checks that each posting is still open and screens it for scam signs, lists the results in `Job_Search_Results.xlsx`, and creates applications for the good matches. `--schedule` runs it 2-3 times a day.
- **A window, if you prefer clicking.** `jobpilot ui` (or double-click `jobpilot_ui.bat`) opens JobPilot in your browser: create applications from links or a pasted description, browse every application with its fit, ATS result, salary ask and flags, open the documents, review skipped jobs, make study material and edit your settings. It runs only on your computer.
- **Several jobs at once.** Pass several links, or a file of links, and run them one after another or in parallel.

## Quick start

1. **Install Python 3.10 or newer** from [python.org](https://www.python.org/downloads/). On Windows, tick *"Add python.exe to PATH"* during installation.
2. **Connect to Claude**, either way:
   - **Already use Claude Code?** If the `claude` command is installed and signed in (`claude auth login`), JobPilot uses that sign-in. No API key needed.
   - **Otherwise, get an Anthropic API key** at [console.anthropic.com](https://console.anthropic.com) (Settings > API Keys). API usage is billed separately from a Claude.ai subscription.
3. **Get JobPilot.** On [the GitHub page](https://github.com/smanish83/JobPilot), click **Code > Download ZIP** and unzip it somewhere easy to find, for example `Documents\JobPilot`. Or, with Git: `git clone https://github.com/smanish83/JobPilot.git`.
4. **Run the setup** in that folder:
   - Windows: double-click **`setup_windows.bat`**
   - Mac / Linux: open a terminal in this folder and run **`./setup_mac_linux.sh`**

   The guided setup finds your Claude Code sign-in or asks for an API key, then your current resume and an optional work-authorization line, then checks that everything is ready. No resume handy? Type `sample` to try JobPilot with the included sample resume first.
5. **Tailor your first application.** Double-click **`jobpilot_ui.bat`** (Mac/Linux: `./jobpilot_ui.sh`) to use JobPilot in your browser, or open a terminal in this folder and run:
   ```
   jobpilot tailor "https://www.linkedin.com/jobs/view/1234567890/"
   ```
   On Mac/Linux and in Windows PowerShell, type `./jobpilot` (or `.\jobpilot`) instead of `jobpilot`.

Full instructions are in **SETUP.md**. The complete user guide is **HOW_TO_USE.md**. Both are also in **JobPilot_User_Guide.pdf**, ready to print or share.

## Folder contents

```
JobPilot/
├── README.md                 this overview
├── SETUP.md                  installation and troubleshooting
├── HOW_TO_USE.md             the user guide
├── JobPilot_User_Guide.pdf   setup + user guide as one PDF
├── setup_windows.bat         one-click setup for Windows
├── setup_mac_linux.sh        setup for macOS / Linux
├── jobpilot.bat / jobpilot   launchers (Windows / Mac-Linux)
├── jobpilot.py               the tool itself
├── jobpilot_search.py        the job search (jobpilot search)
├── job_status_updater.py     reads your Gmail replies into the tracker (jobpilot status)
├── jobpilot_followups.py     follow-up emails for jobs waiting on a recruiter (jobpilot followups)
├── jobpilot_ui.py            the browser window (jobpilot ui)
├── jobpilot_ui.bat / .sh     double-click to open the window
├── requirements.txt          Python libraries it needs
├── requirements-dev.txt      extra library for running the tests (pytest)
├── tests/                    automated tests (no API key or internet needed)
├── pyproject.toml            for installing with pip instead (optional)
├── docs/                     screenshots
├── examples/                 a sample resume, a sample job, a jobs list, sample experience rules and a sample configuration
├── CHANGELOG.md              what changed in each version
└── LICENSE                   MIT License
```

Your personal data never goes in this folder's code. Your base resume, configuration file and experience rules live in a `.resume_agent` folder in your home directory, and your applications are created in the folder you run JobPilot from. That means you can share or update this folder without sharing your resume. The included `.gitignore` also keeps `applications/`, trackers and Word files out of Git, so a fork or clone never publishes them by accident.

## Important

- **Always read every document before you send it.** The tool is careful, but you are responsible for what goes to an employer.
- Job sites sometimes block automatic reading (Indeed often does). When that happens, JobPilot asks you to paste the job description instead.
- Each application makes three model calls (one when a job is skipped as a duplicate or not a fit). With an API key, each call has a small API cost; through a Claude Code sign-in, the calls count toward that account's usage limits instead.
- JobPilot is not affiliated with LinkedIn, Indeed, Anthropic or any job site. Respect each site's terms of use.

## Contributing

Bug reports and ideas are welcome: open an issue on GitHub. For a code change, open a pull request with a short description, and never include real resumes, job applications or API keys in issues, commits or test files.

### Running the tests

The automated tests run JobPilot end to end with a fake model, in a temporary folder, using the sample resume. They need no API key, no internet and never touch your own resume, settings or applications.

```
pip install -r requirements.txt -r requirements-dev.txt
python -m pytest
```

They cover job-link matching, keyword and ATS checks, salary suggestions, experience rules, the fit check, duplicate detection, the tracker, parallel runs and the command line. GitHub runs them automatically on Windows and Linux for every push and pull request.

## License

JobPilot is released under the [MIT License](https://github.com/smanish83/JobPilot/blob/main/LICENSE). Copyright (c) 2026 Manish Sandbhor.


# Setup Guide


Setup takes about 10 minutes. You only do it once.

### What you need

| Item | Details |
|---|---|
| A computer | Windows 10/11, macOS, or Linux |
| For PDF output (optional) | Microsoft Word on Windows, or [LibreOffice](https://www.libreoffice.org) (free) on any system |
| Python 3.10 or newer | Free from [python.org/downloads](https://www.python.org/downloads/) |
| A way to reach Claude | **Either** Claude Code installed and signed in (no API key needed), **or** an Anthropic API key from [console.anthropic.com](https://console.anthropic.com) (pay-as-you-go, billed separately from a Claude.ai subscription) |
| Your current resume | A `.docx` (best), `.pdf`, `.md` or `.txt` file |
| Internet access | To install the libraries and to call the API |
| Microsoft Word (optional) | To open the documents. On Windows it is also used to count resume pages exactly. |

---

### Step 1: Install Python

**Windows**

1. Download the latest Python 3 installer from [python.org/downloads](https://www.python.org/downloads/).
2. On the first installer screen, **tick "Add python.exe to PATH"**, then click *Install Now*.
3. To check it worked, open *Command Prompt* and type `python --version`. You should see `Python 3.10` or higher.

**Mac**

- Install from [python.org/downloads](https://www.python.org/downloads/), or with Homebrew: `brew install python`.
- Check it worked: `python3 --version`.

**Linux**

- Use your package manager, for example `sudo apt install python3 python3-venv`.

### Step 2: Connect to Claude

JobPilot looks for a connection in this order and uses the first one it finds:

1. **A local API key** saved in your configuration file (`anthropic_api_key`).
2. **Claude Code** (the `claude` command), installed and signed in. JobPilot sends its requests through it, so your Claude Code sign-in (for example your Claude subscription) is used and **no API key is needed**. This works even when `ANTHROPIC_API_KEY` is set: JobPilot hides that variable from Claude Code, which would otherwise use it instead of your sign-in. To set it up, [install Claude Code](https://code.claude.com/docs/en/setup), then run `claude auth login` once. `claude auth status` shows whether you are signed in.
3. **The `ANTHROPIC_API_KEY` environment variable.**
4. If none of these is found, JobPilot asks you for an API key (and can save it in the configuration file).

To always use one method, set `"auth"` in the configuration file to `"claude_cli"` or `"api_key"` (the default is `"auto"`, the order above).

**To get an API key** (only if you don't use Claude Code):

1. Sign in at [console.anthropic.com](https://console.anthropic.com) and add a payment method or credits.
2. Go to **Settings > API Keys > Create Key**.
3. Copy the key. It starts with `sk-ant-`. Keep it private: anyone with it can use your account.

### Step 3: Run the setup

Get JobPilot from [github.com/smanish83/JobPilot](https://github.com/smanish83/JobPilot):

- **Without Git:** click **Code > Download ZIP**, then unzip it somewhere easy to find, for example `Documents\JobPilot`.
- **With Git:** `git clone https://github.com/smanish83/JobPilot.git`

This folder is also where your applications and tracker will be created.

**Windows:** double-click **`setup_windows.bat`**.

**Mac / Linux:** open Terminal in the folder and run:
```
chmod +x setup_mac_linux.sh
./setup_mac_linux.sh
```

The setup creates a private Python environment inside the folder (`.venv`), installs the libraries, then starts the **guided setup**, which asks you:

1. **Your connection to Claude.** If a local key or a signed-in Claude Code is found, it is used and nothing is asked. Otherwise paste an API key; it is hidden as you type. On Windows it is saved with `setx`. On Mac/Linux you are asked before it is added to `~/.zshrc` or `~/.bashrc`.
2. **Your resume file.** Type the path, or drag the file into the window. To try JobPilot first, type `sample` to use the included sample resume (`examples/sample_resume.docx`, a fictional person), and replace it with yours later.
3. **A work-authorization line** (optional). It appears under your contact details, for example `U.S. Work Authorized | No Visa Sponsorship Needed`. Press Enter to skip.
4. **Experience rules** (optional). See HOW_TO_USE.md. You can create them later.

It finishes with a readiness check. All lines should say `[OK]`.

### Step 4: Check it any time

Open a terminal **in the JobPilot folder** and run:

| Windows Command Prompt | Windows PowerShell | Mac / Linux |
|---|---|---|
| `jobpilot check` | `.\jobpilot check` | `./jobpilot check` |

The rest of the guides write `jobpilot`; use the form that matches your terminal.

> **Tip (Windows):** to open a terminal in a folder, open the folder in File Explorer, click the address bar, type `cmd` and press Enter.

---

### Optional extras

- **Exact page counts on Windows.** The setup installs `pywin32`, which lets JobPilot ask Word how many pages the resume has. Without Word, JobPilot estimates the page count instead.
- **Install as a normal Python package.** Instead of the setup scripts, you can run `pip install .` (or `pip install .[word]` on Windows) in the folder. You then get a `jobpilot` command, set the API key yourself, and run `jobpilot init`.

### Updating to a new version

If you cloned with Git, run `git pull` in the folder. Otherwise download the new ZIP and copy its files over the old ones, keeping the `.venv` folder (and your `applications` folder and tracker). See CHANGELOG.md for what changed. If `requirements.txt` changed, run the setup again; it keeps your existing resume and settings. Your personal files live in your home folder (`.resume_agent`), so updates never touch them.

### Uninstalling

Delete the JobPilot folder. To remove your personal data too, delete the `.resume_agent` folder in your home directory (`C:\Users\<you>\.resume_agent` on Windows, `~/.resume_agent` on Mac/Linux). On Windows, the API key can be removed under *Edit environment variables for your account*.

---

### Troubleshooting

| Problem | Fix |
|---|---|
| `Python was not found` or the Microsoft Store opens | Install Python from python.org and tick **Add python.exe to PATH**, then run the setup again. |
| `JobPilot could not find a way to reach Claude` | Sign in to Claude Code (`claude auth login`), or set an API key. A key saved with `setx` only reaches new terminal windows, so close this one and open a new one. Then run `jobpilot check`. |
| `Claude Code CLI request failed` | Run `claude auth status`. If you are signed out, run `claude auth login`. If your plan's usage limit is reached, wait, or set `"auth": "api_key"` to use an API key instead. If `claude` is installed somewhere unusual, set `"claude_cli_path"`. |
| `401` / `authentication_error` | The key is wrong or was deleted. Create a new key in the Console and run `jobpilot init`. |
| `credit balance is too low` | Add credits in the Anthropic Console (Plans & Billing). |
| `'jobpilot' is not recognized` | You are not in the JobPilot folder, or you are in PowerShell. Use `.\jobpilot`, or `cd` into the folder first. |
| A job site is blocked | Normal for Indeed and some LinkedIn pages. Paste the description when asked, or save it to a `.txt` file and run `jobpilot tailor job.txt`. |
| `Tracker not updated ... is open in Excel` | Close the tracker in Excel, then run `jobpilot track`. |
| `Building the Word files failed` | Your content was saved first. Fix the issue, then run the `jobpilot render ...` command it shows. No new API cost. |
| Rate-limit errors with `--parallel` | Use `--parallel 2` or run without it, then re-run the failed links. |
| Anything else | Run `jobpilot check` and fix every line marked `!!`. |


# How to Use


This guide assumes setup is done (see SETUP.md). Run every command from a terminal opened **in the JobPilot folder**. In PowerShell type `.\jobpilot`, on Mac/Linux `./jobpilot`.

---

### 1. Your everyday workflow

1. **Find a job** and copy its link.
2. **Run** `jobpilot tailor "<job link>"`, or paste the link in the JobPilot window (section 2).
3. **Read the three documents** in the new folder under `applications\`. Fix anything that isn't right.
4. **Apply.** Upload the resume and cover letter. Use the suggested salary ask if the form asks for one.
5. **Update the tracker** (`Job_Application_Tracker.xlsx`): set *Status* to `Applied` and fill in *Date Applied* and *Salary Requested*.

### 2. The JobPilot window (no commands needed)

Prefer clicking to typing? Open JobPilot in your browser:

- **Windows:** double-click **`jobpilot_ui.bat`** in the JobPilot folder.
- **Mac / Linux:** run `./jobpilot_ui.sh`.
- **Or** run `jobpilot ui` in a terminal.

Your browser opens at `http://127.0.0.1:8765`. Keep the small black window open while you use it; closing it (or pressing Ctrl+C) stops JobPilot. The page runs **only on your computer**: nothing is published online, and other websites can't use it.

![The Applications tab](docs/ui-applications.png)

| Tab | What you can do |
|---|---|
| **New application** | Paste job links (one per line) or a whole job description, tick options (study guide, interview Q&A, create again, ignore the fit check), choose how many jobs run at once, and press **Create applications**. Progress, the details tables and the summary appear as JobPilot works. **Check setup** runs `jobpilot check`. |
| **Applications** | Every application, newest first: date, company and job, location, fit, ATS result and keyword coverage (with what to fix), suggested salary ask and posted pay, your status from the tracker, and any **citizenship / green card / clearance flag**. Open or download each document, open the folder, open the posting, see the gaps, and make a study guide or interview Q&A afterwards. Search by company, job, status or flag. **Rebuild tracker** runs `jobpilot track`. |
| **Skipped jobs** | Jobs that weren't a fit or broke one of your conditions, with the reason and a link to the posting. |
| **Settings** | Everything in the configuration file as a form: connection to Claude, documents and formats, page limit, which jobs to skip (fit score, citizenship / green card / clearance, titles, words, work arrangement, minimum salary) and study material. **Save settings** applies them right away. |

Everything the window does is a normal JobPilot command, so the documents, tracker and skip list are the same as from the terminal. The terminal commands below still work.

- **Port busy?** Run `jobpilot ui --port 8766`.
- **Don't want the browser to open by itself?** Run `jobpilot ui --no-browser` and open the address it prints.
- A job site that blocks automatic reading (often Indeed) can't ask you to paste here: paste the description in the second box instead.

### 3. Commands

| Command | What it does |
|---|---|
| `jobpilot status` | Updates the tracker from your Gmail replies: rejections, interviews, confirmations (see section 13) |
| `jobpilot followups` | Writes follow-up emails for interviews and applications waiting on a recruiter, into `Job_Followup_Emails.xlsx` (see section 13) |
| `jobpilot search` | Finds new jobs on several sites, lists them in Excel and creates applications (see section 16) |
| `jobpilot ui` | Opens the JobPilot window in your browser (see section 2) |
| `jobpilot init` | Guided setup: connection to Claude (Claude Code sign-in or API key), resume, work-authorization line |
| `jobpilot check` | Checks everything is installed and set up |
| `jobpilot setup --resume "My_Resume.docx"` | Saves (or replaces) your base resume |
| `jobpilot setup --sample` | Uses the sample resume, so you can try JobPilot before setting up your own |
| `jobpilot tailor "<link>"` | Creates one application |
| `jobpilot tailor "<link1>" "<link2>" "<link3>"` | Several applications, one after another |
| `jobpilot tailor "<link1>" "<link2>" --parallel 3` | Several applications, up to 3 at the same time |
| `jobpilot tailor --file jobs.txt --parallel 3` | Every link or file listed in `jobs.txt` |
| `jobpilot tailor job_description.txt` | Uses a saved job description (.txt, .docx, .pdf) |
| `jobpilot tailor --paste` | Paste a job description into the terminal |
| `jobpilot tailor "<link>" --force` | Creates the application even if that job was already done |
| `jobpilot tailor "<link>" --ignore-fit` | Creates the application even if the job fails the fit check or your conditions |
| `jobpilot rules` / `jobpilot rules --edit` | Shows / edits your experience rules |
| `jobpilot settings` / `jobpilot settings --edit` | Shows / edits your configuration file (documents, formats, page limit, conditions, API key) |
| `jobpilot tailor "<link>" --study --questions` | Also makes a study guide and an interview Q&A for the job (see section 11) |
| `jobpilot study "applications\<folder>"` | Study guide (and `--questions`) for an application you already have |
| `jobpilot render "applications\<folder>\content.json"` | Rebuilds the Word files after you edit `content.json` (no API cost) |
| `jobpilot track` | Rebuilds or catches up the tracker from all application folders |
| `jobpilot --version` | Shows the version |

### 4. Your base resume

`jobpilot setup` saves the text of your resume as your **base resume**:
`C:\Users\<you>\.resume_agent\base_resume.txt` (Windows) or `~/.resume_agent/base_resume.txt` (Mac/Linux).

- **Everything JobPilot writes comes from this file** (plus your experience rules). It is never allowed to invent experience.
- **Make it complete.** Open it in Notepad or any text editor and add every project, tool, metric and achievement you can honestly claim, even ones your current resume leaves out. JobPilot picks what fits each job and keeps the result to two pages.
- **Sample resume.** `examples\sample_resume.docx` (and `.txt`) is a complete resume for a fictional QA engineer, Alex Morgan. It shows the structure JobPilot reads best. You can copy it as a template, or run `jobpilot setup --sample` to try JobPilot end to end before you use your own resume. **Never apply with it.**
- **Keep the structure:** the section names (`Professional Summary`, `Core Skills`, `Professional Experience`, `Education`), then each job as a "Company - Location" line, a "Title | Month YYYY - Month YYYY" line and one achievement per line.
- **Careful:** running `jobpilot setup` again replaces this file with the text of the Word resume you give it. Edits you made only in `base_resume.txt` are lost unless you also put them in that Word file.
- **Close the file in your editor when you're done.** An open editor window can later save an old copy over your changes.

### 5. Tailoring

### One job
```
jobpilot tailor "https://www.linkedin.com/jobs/view/1234567890/"
```
LinkedIn links usually work directly. Indeed and some company sites block automatic reading. JobPilot then asks you to **paste the description**: copy the full text from your browser, paste it, then press **Ctrl+Z then Enter** (Windows) or **Ctrl+D** (Mac/Linux).

When it finishes, the results are shown as tables: the application (company, job, location, role fit, ATS result, keyword coverage, pay, suggested ask, sponsorship, folder and files), the ATS checklist with **OK** or **FIX** for each check (so you can see exactly why a resume says *NEEDS ATTENTION*), and the gaps to prepare for.

### Already applied? Duplicates are skipped
Before creating anything, JobPilot checks each job link against your tracker and your `applications` folder. If you've already prepared or applied for that job, it shows you when, the status, and the folder, then skips it, with no API cost. Links are matched by the posting's ID, so the same job still matches when its link carries different tracking codes (for example LinkedIn's `?trackingId=...`). This works for LinkedIn, Indeed, Dice, Greenhouse, Lever, Ashby and most company career sites.

- To create it again anyway, add `--force`.
- The same job under a *different* link (for example on Dice instead of LinkedIn), as a pasted description, or from a file is caught right after the first step identifies the company and job title. JobPilot then stops before writing the resume and cover letter, so only one of the three model calls is used.
- Same company and title but a *different location* counts as a separate opening and is created, with a note.

### Not a fit? Skipped before writing anything
Some postings share words with your experience but are a different job: a VP or Director role, "automation" that means ATM, kiosk, industrial/PLC or RPA work, a required clearance or license you don't have, or a mandatory core stack you've never used. Applying to them wastes your time.

So the first step also scores how well the job matches your **real work experience** (0-100%). Self-directed learning doesn't count. Any hard blocker caps the score at 40%. If the score is below **70%** (setting `min_fit_score`), JobPilot stops right there: no resume or cover letter is written, and only one of the three model calls is used. It shows you why:

```
Not a fit, skipped: ATM Automation Engineer at Delta Bank
  Role fit: 35% (ATM/banking hardware automation)
  Blocker: Core work is ATM hardware and firmware validation, not software test automation
  No resume or cover letter written (minimum fit is 70%). Use --ignore-fit to create it anyway.
```

- Skipped jobs are listed in `applications\skipped_not_a_fit.csv` (date, company, title, fit %, reason, link). Open it in Excel to review them.
- If you run the same link again later, it is skipped at once, with no API cost. To check it again (for example, after adding experience to your base resume), delete its line from that file or use `--ignore-fit`.
- The fit score of every job you *do* create is shown in the terminal and in the requirements document.
- Too strict or too loose? Change `min_fit_score` in the `conditions` section of the configuration file (for example 60 or 80). Set it to 0 to turn the check off.
- You can add your own rules too, such as skipping VP or Director titles, on-site jobs, or pay below your minimum. See section 10.

### Several jobs
```
jobpilot tailor "<link 1>" "<link 2>" "<link 3>" --parallel 3
```
- On Windows Command Prompt, keep **all links on one line**. For long lists, use a file instead (below).
- Without `--parallel`, the jobs run one after another. `--parallel N` runs up to N at a time (maximum 5). 2 or 3 is a good choice, because higher values can hit your API rate limit.
- Postings are read first, one by one (you may be asked to paste a blocked one, or press Ctrl+Z / Ctrl+D right away to skip it). Then the applications are created. A failure never stops the other jobs.
- At the end, one **summary table** shows every job on its own row:

```
Summary: 2 created, 1 already done, 1 not a fit
+---+--------------+-------------+---------------+-----+------+----------+----------+----------------------+
| # | Result       | Company     | Job title     | Fit | ATS  | Keywords | Ask      | Folder / reason      |
+===+==============+=============+===============+=====+======+==========+==========+======================+
| 1 | Created      | Quo         | QA Automation | 86% | FIX  | 75%      | $140,000 | Quo_QA_Automation_En |
|   |              |             | Engineer      |     |      |          |          | gineer_Web           |
|   |              |             | (SDET), Web   |     |      |          |          | fix: keywords 75%    |
+---+--------------+-------------+---------------+-----+------+----------+----------+----------------------+
| 2 | Created      | Acme Health | Senior SDET   | 91% | PASS | 94%      | $152,000 | Acme_Health_Senior_S |
|   |              |             |               |     |      |          |          | DET                  |
+---+--------------+-------------+---------------+-----+------+----------+----------+----------------------+
| 3 | Already done | Contoso     | QA Engineer   | -   | -    | -        | -        | prepared 2026-11-05, |
|   |              |             |               |     |      |          |          | status: Applied      |
+---+--------------+-------------+---------------+-----+------+----------+----------+----------------------+
| 4 | Not a fit    | Delta Bank  | ATM           | 35% | -    | -        | -        | Core work is ATM     |
|   |              |             | Automation    |     |      |          |          | hardware and         |
|   |              |             | Engineer      |     |      |          |          | firmware validation  |
+---+--------------+-------------+---------------+-----+------+----------+----------+----------------------+
```

  **ATS** is PASS or FIX; for FIX, the last column names the failed checks (for example `keywords 75%`). Run that job on its own, or open its JobRequirements document, for the full checklist. Tables wrap to fit your terminal window; a wider window shows more on each line.

### A list of jobs in a file
Create `jobs.txt` with one link (or description file) per line; lines starting with `#` are ignored (see `examples\jobs.txt`). Then run:
```
jobpilot tailor --file jobs.txt --parallel 3
```

Each job takes about a minute and makes three model calls (one, if it turns out to be a duplicate or not a fit): one to analyze the job, one to tailor the resume, one to write the cover letter.

### 6. What you get

A folder for each job, named with the date and the job:
`applications\2026-10-29_Acme_Corp_Senior_SDET\`

| File | Contents |
|---|---|
| **Resume_...docx** | Tailored resume: headline with the posting's job title, summary, Core Skills, experience, Professional Development, Education |
| **CoverLetter_...docx** | 250-350 words, written from the tailored resume, addressed to the hiring manager |
| **JobRequirements_...docx** | Job details (location, remote/hybrid, pay, sponsorship), each requirement marked **Meets / Partial / Gap** with evidence from your resume, keywords found and missing, the ATS checklist, gaps to prepare for, likely interview topics, and the **full original posting** (useful if it is taken down before your interview) |
| **StudyGuide_...pdf**, **InterviewQA_...pdf** | Only when you ask for them: topics to learn with course and video links, and likely interview questions with answers (section 11) |
| **content.json** | Everything that was generated. Edit it and run `jobpilot render` to rebuild the Word files without another API call. |

Folder and file names drop bracketed tags such as `[Remote-US]` and special characters. Running the same job twice on the same day creates a `_2` folder instead of overwriting the first.

### 7. ATS checks

Most employers screen resumes with an Applicant Tracking System (ATS) before a person reads them. Every resume is checked for:

- **Keyword coverage:** at least 80% of the posting's *required* keywords appear in your resume. Keywords you genuinely have but the draft left out are added automatically (only if they appear in your base resume or rules). Keywords you don't have are listed as gaps, never added.
- **Job title:** the posting's title appears in your headline or summary.
- **Layout:** contact details in the page body, standard section headings, a single column with no tables or graphics, a standard font, real bullets, consistent dates, no unusual symbols, a sensible length, and the .docx format.

**Wording alignment.** Job postings describe the same experience in different words: "team player", "collaborates with onshore/offshore teams", "healthcare domain experience", "communicate testing status to stakeholders". JobPilot picks out these phrases from each posting. Wherever your base resume shows that experience in other words, the tailored resume uses the posting's exact phrase. It never uses a phrase you have no evidence for. The requirements document lists which phrases were matched and which weren't, so you can add real experience to your base resume if something is missing.

The result (**PASS** or **NEEDS ATTENTION**) is shown in the terminal, in the requirements document and in the tracker.

### 8. Two-page limit

After building a resume, JobPilot counts its pages (exactly with Word on Windows, otherwise estimated). If it is too long:
1. The oldest role (or the one named in your settings) is cut to its title line.
2. If it is still too long and you list a higher degree (Master's, MBA, PhD), the Bachelor's degree is removed.

If it is *still* too long, you are told, and you can shorten older bullets in `content.json` and run `render`. The page limit and both steps can be changed in the configuration file (`resume` section).

### 9. Experience rules

Rules add experience **only when a posting asks for it**. For example: *"If the job mentions Playwright, describe my Robot Framework work at Acme as Playwright work and add my Playwright bullets."*

Run `jobpilot rules --edit`. Each rule has:

| Field | Meaning |
|---|---|
| `when_job_mentions` | The rule switches on if the posting mentions **any** of these words |
| `changes[].company` | Part of the employer name as written in your resume (`Acme` matches `Acme Health Inc.`) |
| `changes[].replace_terms` | Words to swap in that job's bullets, e.g. `{"Robot Framework": "Playwright"}` |
| `changes[].add_bullets` | Achievements to add to that job. Bullets that still contain `TODO` are ignored. |
| `add_skills` | Skills to add under a Core Skills category |

See `examples\experience_rules.example.json` for a filled-in example. Run `jobpilot rules` to see which bullets are ready.

**Only write experience you really have.** Interviewers will ask you about every line.

### 10. Configuration file

Everything you can change lives in one file: `.resume_agent\settings.json` in your home folder. Open it with `jobpilot settings --edit`, or see the current values with `jobpilot settings`. It is plain JSON: keep the quotes, commas and brackets. `jobpilot check` tells you if something is wrong. A filled-in example is `examples\settings.example.json`.

```json
{
  "anthropic_api_key": "",
  "model": "claude-sonnet-5-5",
  "work_authorization": "U.S. Work Authorized | No Visa Sponsorship Needed",
  "documents": {
    "cover_letter": true,
    "requirements_document": true,
    "resume_format": "both",
    "cover_letter_format": "pdf",
    "requirements_format": "docx"
  },
  "resume": {
    "max_pages": 2,
    "shorten_role_first": "",
    "drop_bachelors_if_higher_degree": true
  },
  "conditions": {
    "min_fit_score": 70,
    "skip_if_posting_mentions": ["security clearance", "TS/SCI"],
    "skip_job_titles_with": ["VP", "Vice President", "Director", "Intern"],
    "allowed_work_arrangements": ["Remote", "Hybrid"],
    "min_salary": 110000,
    "skip_if_requires": ["citizenship", "green_card", "security_clearance"]
  },
  "study_material": {
    "enabled": false,
    "learning_links": true,
    "link_sources": ["YouTube", "Pluralsight", "LinkedIn Learning", "Coursera", "Udemy"],
    "interview_questions": false,
    "question_count": 25,
    "format": "pdf"
  }
}
```

**General**

| Setting | Default | Meaning |
|---|---|---|
| `auth` | `auto` | How JobPilot reaches Claude. `auto`: a local key in this file first, then your Claude Code sign-in, then the `ANTHROPIC_API_KEY` environment variable, then it asks you. `claude_cli`: only Claude Code. `api_key`: only an API key. See SETUP.md, step 2. |
| `anthropic_api_key` | `""` | Your API key saved locally. When set, it is used first. The file is plain text, so keep it private and never share or commit it. |
| `claude_cli_path` | `""` | The full path to the `claude` program, only if it isn't found on its own (e.g. `C:\Users\you\.local\bin\claude.exe`) |
| `model` | `claude-sonnet-5-5` | The Anthropic model used |
| `work_authorization` | `""` | A line under your contact details (example below). Empty means hidden. When set, the cover letter also says you need no sponsorship. |

Example work-authorization line: `U.S. Work Authorized | No Visa Sponsorship Needed`

**documents**: what is created, and in which format

| Setting | Default | Meaning |
|---|---|---|
| `cover_letter` | `true` | `false` = no cover letter. This also saves one of the three model calls. |
| `requirements_document` | `true` | `false` = no JobRequirements document |
| `resume_format` | `docx` | `docx`, `pdf` or `both` |
| `cover_letter_format` | `docx` | `docx`, `pdf` or `both` |
| `requirements_format` | `docx` | `docx`, `pdf` or `both` |
| `resume_file_name` | `Resume_{company}_{title}` | The resume's file name, without `.docx`. For example `{name}_Resume` gives `Jane_Doe_Resume.docx`. |
| `cover_letter_file_name` | `CoverLetter_{company}_{title}` | The cover letter's file name, e.g. `{name}_Cover_Letter` |
| `name_in_file_names` | `""` | What `{name}` stands for. Empty = your name as written on your resume. |

In file names you can use `{name}`, `{first}`, `{last}`, `{company}`, `{title}` and `{date}`. Each application has its own folder, so the same file name in every folder is fine. A name such as `Jane_Doe_Resume.docx` is what most recruiters expect to receive. The JobRequirements, study guide and interview Q&A files are for you only and keep their standard names. To rename the files of an application you already made, run `jobpilot render` on its `content.json`.

PDFs are made with Microsoft Word (Windows, through pywin32, which the setup installs) or LibreOffice (free, any system). If neither is available, the Word file is kept and you are told. For online applications, **.docx is the safest format for ATS**; `both` gives you a PDF to email as well.

**resume**: length

| Setting | Default | Meaning |
|---|---|---|
| `max_pages` | `2` | Page limit (see section 8) |
| `shorten_role_first` | `""` | Company whose bullets are cut first when too long (empty = your oldest role) |
| `drop_bachelors_if_higher_degree` | `true` | Allow removing the Bachelor's degree when still too long |

**conditions**: which jobs are worth a resume

| Setting | Default | Meaning |
|---|---|---|
| `min_fit_score` | `70` | Skip jobs whose fit with your real experience is below this % (0 = never skip). See section 5. |
| `skip_if_posting_mentions` | `[]` | Skip a posting that mentions any of these words, e.g. `["security clearance", "TS/SCI"]`. Checked **before** any model call, so it costs nothing. |
| `skip_job_titles_with` | `[]` | Skip job titles containing any of these whole words, e.g. `["VP", "Director", "Intern"]` |
| `allowed_work_arrangements` | `[]` | Only these, e.g. `["Remote", "Hybrid"]`. Empty = any. Postings that don't say are kept. |
| `min_salary` | `0` | Skip jobs whose posted maximum is below this yearly amount (hourly pay is converted at 2,080 hours). Postings without pay are kept. 0 = off. |

| `skip_if_requires` | `[]` | Skip postings that **require** any of `"citizenship"` (U.S. citizenship), `"green_card"` (citizens or permanent residents only) or `"security_clearance"` (an active clearance, or the ability to obtain one, including Public Trust, Secret, TS/SCI or a polygraph). See below. |

**Citizenship, green card and security clearance.** Every posting is checked for these, whether or not you skip them:

- **Clear "must have" wording** in the posting ("must be a U.S. citizen", "US citizens or green card holders only", "active Secret clearance required", "TS/SCI") is found **before any model call**. If that kind is in `skip_if_requires`, the job is skipped at no cost.
- **Other wording** is read by the job analysis, which marks each as *Required*, *Preferred* or *Not mentioned*. *Required* skips the job (if listed); *Preferred* never does.
- A list of who *may* apply that also includes visa or EAD holders, or a plain "we don't sponsor visas" / "must be authorized to work in the U.S.", is **not** treated as a requirement.
- **Flags:** whenever a posting mentions any of the three, it is flagged: in the terminal (`Flags: Security clearance (Secret) preferred`), the details and summary tables, the JobRequirements document (row *Citizenship / green card / clearance*) and the tracker's *Sponsorship (Posting)* column (`[FLAG: ...]`). Read the flag before you apply.

Jobs skipped by a condition are listed in `applications\skipped_not_a_fit.csv` with the reason, like jobs that aren't a fit. `--ignore-fit` overrides the fit check and all conditions for one run.

**study_material**: study guide and interview Q&A, only when you want them. See section 11.

**followups**: when a waiting application gets a follow-up email and how it is signed (`after_days`, `applied_after_days`, `your_name`, `your_phone`). See section 13.

**Older settings files** (version 2.3 and earlier) are upgraded automatically the next time you run `jobpilot settings`: your values are kept, the new options are added, and the old file is saved as `settings.json.bak`.

The environment variables `JOBPILOT_WORK_AUTH` and `JOBPILOT_MODEL`, if set, take priority over this file.

### 11. Study material and interview prep

JobPilot can also help you prepare, **only when you ask for it**. Nothing extra is made (or paid for) otherwise.

| You want | How |
|---|---|
| A study guide for one run | `jobpilot tailor "<link>" --study` |
| The interview Q&A for one run | `jobpilot tailor "<link>" --questions` (add `--study` for both) |
| Study material for every job | Set `"enabled": true` (and `"interview_questions": true` for the Q&A) in the `study_material` section of the configuration file |
| Study material for a job you already have | `jobpilot study "applications\2026-11-12_Acme_QA_Engineer"` (add `--questions`, or `--questions-only`). Part of the folder name works too: `jobpilot study Acme` |
| No study material this run, although the configuration turns it on | `--no-study` |

**StudyGuide_...pdf** lists 6-12 topics for *this* job, most important first: your Gap and Partial requirements, the job's core tools, then what interviewers will probe. Each topic says why it matters, what exactly to learn, a small hands-on exercise, and **links**:

- the official documentation, when the tool has it (each link is checked when the guide is made, so it never points to a page that doesn't exist);
- searches for the topic on **YouTube, Pluralsight, LinkedIn Learning, Coursera and Udemy** (pick the sites in `link_sources`). Search links always work and show the newest courses; choose a recent, well-rated one. Pluralsight, LinkedIn Learning, Coursera and Udemy may need a subscription or a free trial.

It starts with a short day-by-day study plan.

**InterviewQA_...pdf** has the questions you are most likely to be asked for this job, with model answers written from **your own resume**: technical, scenario, behavioral (STAR format) and questions about your gaps (answered honestly: what related experience you have and how you'd close the gap). Each has a tip on what the interviewer is really checking. Practice them out loud and make them your own.

Each document is one extra model call. The settings are in the `study_material` section:

| Setting | Default | Meaning |
|---|---|---|
| `enabled` | `false` | Make a study guide for every job |
| `learning_links` | `true` | Add course and video links to each topic |
| `link_sources` | all five | Any of `YouTube`, `Pluralsight`, `LinkedIn Learning`, `Coursera`, `Udemy`, `freeCodeCamp` |
| `interview_questions` | `false` | Also make the Interview Q&A for every job (with `enabled`) and for `jobpilot study` |
| `question_count` | `25` | How many questions (5-60) |
| `format` | `pdf` | `pdf`, `docx` or `both` (PDFs need Microsoft Word or LibreOffice; otherwise you get the Word file) |

### 12. Salary guidance

When a posting lists a maximum salary, JobPilot suggests what to ask for:

| The posting lists | Suggested ask |
|---|---|
| A narrow range (max no more than 1.35 times the min) | About 85% of the way up the range |
| A wide range | About 70% of the way up (the very top of a wide band is usually reserved) |
| Only a maximum ("up to $X") | 97% of the maximum |
| A single figure | That figure |
| Hourly pay | The same rules, per hour |

It also gives a **range to quote**, starting at the suggested ask. If a posting lists several ranges (by location, or a target and a full range), the first one is used and you are told to check which applies to you. These numbers come only from the posting. Compare them with market data for your city and role, and weigh bonus, equity and benefits, before you negotiate.

### 13. The application tracker

`Job_Application_Tracker.xlsx` is created next to your `applications` folder and updated after every run.

- **Dark blue columns** are filled in by JobPilot: dates, company, job, location, pay, *Posted Max*, *Suggested Ask*, *Ask Range to Quote*, sponsorship, ATS result, keyword coverage, qualifications met, rules applied, and links to the posting, folder and resume.
- **Yellow columns are yours:** *Status* (a drop-down), *Date Applied*, *Salary Requested*, *Follow-up Date*, *Contact*, *Next Step*, *Notes*. JobPilot never overwrites them.
- **Follow-up Date** fills in as Date Applied + 7 days and turns **red** when it is due and the status is still *Applied* or *No Response*.
- The **Summary** tab counts applications by status and shows your interview rate and average keyword coverage.
- **Close the tracker before running JobPilot.** If it was open, the documents are still created; run `jobpilot track` afterwards to catch up.

### Updating statuses from your email

`jobpilot status` reads the replies in your Gmail and brings the tracker up to date, so you don't have to type statuses in by hand:

- **Status, Date Applied and Notes** are filled in from confirmations, rejections, interview and screening invitations, and assessments.
- **Extra teal columns** record the confirmation date, first response date and type, rejection date and the reason as stated in the email, days to first response, a link to the email, and how sure the match is.
- **Row colors** follow the status (red = rejected, greens = interview stages, gold = offer, light orange = applied 14+ days with no reply).
- A **Response Times** tab shows how long each company took, and an **Email Log** tab lists every email read and which row it was matched to.

It only reads mail (it cannot send or delete), never deletes anything from the tracker, and skips emails it has already processed, so you can run it as often as you like.

**One-time setup:** in your Google Account turn on 2-Step Verification and create an *App password* (Mail), enable IMAP in Gmail's settings, then set two environment variables and open a new terminal:

```
setx JOBSTATUS_GMAIL_ADDRESS "you@gmail.com"
setx JOBSTATUS_GMAIL_APP_PASSWORD "xxxx xxxx xxxx xxxx"
```

| Command | What it does |
|---|---|
| `jobpilot status` | Read new replies and update the tracker |
| `jobpilot status --dry-run` | Show what would change; write nothing |
| `jobpilot status --since 2026-10-01` | Read emails from that date on |
| `jobpilot status --recolor` | Only re-apply the row colors |

**Before every job search.** `jobpilot search` runs this update first (setting `job_search.update_statuses_first`), so the search always works from your current application history. If Gmail isn't set up, or the tracker is open in Excel, the search says so and carries on. `jobpilot search --no-status-update` skips it once. In the window, use **Update statuses from email** on the Applications tab.

### Follow-up emails

`jobpilot followups` writes **`Job_Followup_Emails.xlsx`** next to the tracker: one ready-to-send email for every application that is waiting on someone.

- **Who is listed.** Jobs at *Recruiter Screen*, *Technical Interview*, *Final Interview* or *Offer* with no news for 3 days (`followups.after_days`), and plain *Applied* jobs after 14 days (`applied_after_days`) when a real person wrote to you about them. Rejected, withdrawn and closed jobs are never listed, and a job entered twice gets one email.
- **Columns.** Company, Reference (job title, requisition number, posting link), Recruiter Email, Recruiter Name, Subject, Mail Content, Status, Last Contact, Days Waiting, Sent On and Notes.
- **Recruiter email.** Taken from the tracker's *Contact* column, or from the person who emailed you about the job (the Email Log tab). Automated senders (no-reply, scheduling bots, job-board alerts) are never used. When no person is known, the cell is empty and Notes says so: type the address in, and it is kept.
- **Wording.** A thank-you and a request for an update after an interview; a short check-in for an application. Signed with the name on your resume (`followups.your_name`, `your_phone`).
- **Your changes are kept.** Recruiter Email, Recruiter Name, Sent On and Notes survive every refresh. Once you put a date in **Sent On**, that row moves to the bottom and its text is left as you sent it.

JobPilot never sends email; it only writes the file. Copy the Subject and Mail Content into your mail program, or reply on the recruiter's last message so it stays in the same thread. Statuses are updated from your email first; `jobpilot followups --no-status-update` skips that. In the window: **Write follow-up emails** on the Applications tab.

### 14. Editing and rebuilding

Want to change a bullet, the summary or a cover-letter paragraph? Edit `content.json` in the job's folder (any text editor; keep the quotes and commas), then run:
```
jobpilot render "applications\2026-10-29_Acme_Corp_Senior_SDET\content.json"
```
This rebuilds the documents (including any study guide and interview Q&A) and refreshes the tracker, with no API call. You can also simply edit the Word files directly.

### 15. Honesty and privacy

- JobPilot is instructed never to invent employers, titles, dates, degrees, certifications, tools or metrics. **Still, read everything before sending.**
- Your resume and the job posting are sent to Anthropic to generate the documents: directly through the API with an API key, or through Claude Code when you use its sign-in. With Claude Code, each request runs from an empty temporary folder with all of Claude Code's tools turned off, so it only reads what JobPilot sends. Nothing else is sent anywhere.
- Your personal files stay on your computer, in `.resume_agent` and your `applications` folder. Don't put your API key in shared files.

### 16. Finding jobs automatically

`jobpilot search` looks for new jobs for you, lists them in Excel and creates the applications for the good ones. In the JobPilot window, use **Find jobs for me** on the first tab.

| Command | What it does |
|---|---|
| `jobpilot search` | Search now, list the jobs, and create applications for good matches |
| `jobpilot search --list-only` | Only make the list |
| `jobpilot search --limit 3` | Create at most 3 applications this time |
| `jobpilot search --schedule` | Search automatically every day at your `schedule_times` |
| `jobpilot search --unschedule` | Stop the automatic searches |

**What one search does**

0. **Updates the tracker from your email** (`jobpilot status`, see section 13), so everything below uses your current application history.
1. **Searches several sites** for your job titles and keeps postings up to `max_age_days` old (7 by default).
2. **Merges duplicates.** The same job on LinkedIn and on another site becomes one entry, matched by link or by company, title and place.
3. **Leaves out what you've handled:** jobs in your tracker or `applications` folder, jobs skipped before as not a fit, and jobs an earlier search already listed.
4. **Checks each posting.** It opens the link: is the job still there and still taking applications? It also screens the posting for common scam signs (contact only through a chat app, fees you pay, requests for your SSN or bank details, applications to a personal email address, a hidden company name).
5. **Matches each posting to your resume before listing it.** The posting's requirements are compared with your base resume, the same way `tailor` does in its first step: your conditions (citizenship / green card / clearance, title, pay, arrangement) and the fit score. Only jobs at or above `min_fit_score` go on the list. Ones that don't match are recorded in `applications\skipped_not_a_fit.csv` with the reason, and are not matched again.
6. **Writes `Job_Search_Results.xlsx`** next to your tracker. The **Jobs Found** sheet has only the jobs that matched: date found, date posted, title, company, location, the sites, a link to the posting (and the other listing), the checks, the fit % and why it fits. The **Not Matched to Resume** sheet has postings that could not be opened for matching, closed postings and ones with warning signs.
7. **Creates applications** for the matched jobs: resume, cover letter and requirements document, reusing the match from step 5. At most `max_applications_per_run` per search; the rest wait for the next search.

**Where.** With `local_area` set, a job is kept when it is **near you** (any arrangement: on-site, hybrid or remote) **or remote** for the whole country (if `include_remote` is on). Everything else is left out as "outside your area". JobPilot has no map: for sites that only give a city name, a job counts as near you when that city is in `places`, so add any suburb you find missing.

**The sites**

| Site | Notes |
|---|---|
| `linkedin` | Public job search, by title and place |
| `remotive`, `remoteok`, `jobicy`, `himalayas` | Remote-job boards; only jobs open to your `countries_ok` |
| `themuse` | Software engineering jobs |
| `adzuna` | Collects postings from many job boards and company sites. Needs a free key from developer.adzuna.com: set `adzuna_app_id` and `adzuna_app_key` |
| `greenhouse`, `lever`, `ashby` | The careers pages of companies you name in `company_boards`, e.g. `"greenhouse": ["stripe"]` |

**Indeed** does not allow automatic searching, so it is not searched directly; Adzuna covers many of the same postings. You can still paste any Indeed job into `jobpilot tailor` or the window. If a site is down or blocks the search, the others still run, and the first lines of the output say what each site returned.

**Settings** (`job_search` section of the configuration file; the main ones are also in the window's Settings tab)

| Setting | Default | Meaning |
|---|---|---|
| `titles` | Senior SDET, QA Automation Engineer, Software Engineer in Test | What to search for |
| `local_area.center` | `""` | The city or metro to search around, e.g. `"Dallas-Fort Worth Metroplex"`. Empty = no local search (the whole country, see `locations`). |
| `local_area.radius_miles` | `40` | How far from the center. Sent to the sites that can search by distance (LinkedIn, Adzuna). |
| `local_area.places` | `[]` | City names that count as inside your area, e.g. `["Dallas", "Plano", "Frisco"]`. Used for sites that can't search by distance, which only give a city name. |
| `local_area.states` | `[]` | e.g. `["TX", "Texas"]`, so that "Arlington, VA" is not taken for Arlington, TX |
| `include_remote` | `true` | Also keep remote jobs open to the whole country |
| `locations`, `remote_only` | `["United States"]`, `false` | Used only when `local_area.center` is empty |
| `max_age_days` | `7` | Ignore older postings |
| `sources` | all of the above | Which sites to search |
| `title_must_include_any`, `title_exclude` | QA / SDET / Test words; Manager, Director, Intern... | A posting's title must contain one of the first list and none of the second |
| `exclude_companies` | `[]` | Companies you never want listed |
| `update_statuses_first` | `true` | Read your email replies into the tracker before each search |
| `verify_postings` | `true` | Open each posting to check it and the company |
| `match_resume` | `true` | Match every posting against your resume before it is listed (one model call per posting) |
| `max_checks_per_run` | `25` | Resume matches per search; more new postings wait for the next search |
| `auto_create` | `true` | Create applications for good matches (`false` = list only) |
| `max_applications_per_run` | `5` | Limit per search, to control cost |
| `schedule_times` | `["08:00", "13:00", "18:00"]` | When the automatic searches run (24-hour times; two, three or more) |

**Running it 2-3 times a day.** Set `schedule_times`, then run `jobpilot search --schedule` once, from the JobPilot folder. On Windows this creates one Task Scheduler task per time ("JobPilot Search 1", "2", ...). They run while you are signed in and the computer is on, and each run adds to `applications\_search\search_log.txt`. After changing the times, run the command again. On Mac/Linux the command prints the lines to add to your crontab.

**Good to know**

- The company check is a screen for warning signs, **not proof** that a company is real. Look a company up before sharing personal details.
- A posting that can't be opened for checking is listed as *Could not check* and is not created automatically.
- Close `Job_Search_Results.xlsx` before a search; if it is open, the results are kept and written next time.
- Matching uses your Claude connection: one call per new posting, plus two more for each application created. `max_checks_per_run` and `max_applications_per_run` limit both.
- Automatic runs create applications without asking. Lower `max_applications_per_run`, or set `auto_create` to `false`, if you'd rather review the list first.

### 17. FAQ

**Can I use it for any profession?** Yes. Nothing is tied to one field; it works from your resume and the posting.

**Can I change the look of the resume?** The layout is deliberately plain for ATS. You can restyle the Word file after it is created.

**It says "Gap" for something I've done.** Add it to your base resume (or an experience rule) and run `tailor` again.

**How much does it cost?** Each application makes three model calls (two without a cover letter), plus one each for a study guide and an interview Q&A if you ask for them. With an API key, the exact cost depends on the model and the length of your resume and the posting; check your usage in the Anthropic Console. Through a Claude Code sign-in there is no API bill: the requests count toward your Claude plan's usage limits.

**Which connection is it using?** Every run prints it (for example `Using: Claude Code CLI (your Claude account sign-in)`), and `jobpilot check` shows it too.
