# JobAgent

A job-search assistant that runs inside [Claude Code](https://claude.com/claude-code). You answer a short set of questions once and upload your resume. After that it finds real, currently open roles that fit you, writes a tailored version of your resume for each one, and keeps a spreadsheet of everything.

**You always submit the applications yourself.** JobAgent never fills out an employer's form, creates an account for you, types a password, or presses Submit.

## What you get

- **Setup interview** that captures your target roles, location, pay, and deal-breakers
- **Career-site sweep** that reads the employers you choose directly, at wake and hourly, so new roles surface the day they post
- **Daily search** that checks employer career pages, screens out duplicates, and scores each role against your criteria, with no high score without evidence
- **Resume Q&A** that asks about the weakest requirements so each resume gets stronger, and **outreach drafts** you send yourself
- **Experience bank** built from your own old resumes, annual reviews, and quarterly summaries. Every entry cites a verbatim quote from your documents, ratings and pay are never copied, and only entries you confirm are used for tailoring
- **Tailored resume per role** that reorders and re-emphasizes what is already true about you, and never invents anything
- **One-page cover letter per role**, checked in code for length and formatting, with an honest note on real gaps
- **Application folders** with the tailored resume, cover letter, the apply link, and a saved copy of the posting. Folders move into `Applied/` once you mark them submitted, and each has a double-click "Mark Applied" file
- **Tracker spreadsheet** (`Job_Search_Log.xlsx`) with status for every application
- **Optional Gmail add-on** that saves recruiter and confirmation emails to the right folder

## Install

You need [Claude Code](https://claude.com/claude-code), Python 3.10 or newer, and (for resume page checks) the free [LibreOffice](https://www.libreoffice.org/download).

In Claude Code:

```
/plugin marketplace add ryanhohnbaum/job-agent
/plugin install job-agent@job-agent
```

Then say: **"Set up job agent."**

## How it works

```
  Setup (once)          Find                        Judge                        You
 ┌────────────┐   ┌──────────────────┐   ┌───────────────────────────┐   ┌──────────────────┐
 │ Interview  │   │ Career-site sweep│   │ Verify on employer page   │   │ Answer resume    │
 │ Resume     │──▶│ (at wake, hourly)│──▶│ Skip duplicates           │──▶│ questions        │
 │ Old docs   │   │ Daily web search │   │ Score against evidence    │   │ Apply yourself   │
 └────────────┘   └──────────────────┘   │ Tailor resume and letter  │   │ Say you applied  │
                                         │ Folder, outreach drafts   │   └──────────────────┘
                                         └───────────────────────────┘
```

1. **Set up once.** Answer the interview and upload your resume. Optionally drop old resumes and reviews into `Evidence/` to build an experience bank, and list the employers you care most about.
2. **Find.** The sweep is plain code that reads those employers' career sites when your computer wakes, then hourly. It filters on titles, keywords, and location. The daily search also looks beyond your list.
3. **Score.** Claude reads each description and scores it. Every main requirement needs evidence, and a must-have without it keeps the role below 8.0.
4. **Prepare.** Roles at or above your threshold get a tailored resume, cover letter, application folder, and outreach drafts.
5. **Refine.** Claude asks a few questions about the weakest requirements. What you confirm goes into the experience bank and into the resume.
6. **Apply and track.** You submit. Tell it you did, and it updates the tracker.

A sweep popup means a new posting passed the filter, not that it fits. Fit is decided at step 3. By default only your priority employers pop up before scoring, and any role scored 8.0 or higher pops up after.

### A daily rhythm that works

| When | What runs |
|---|---|
| Computer wakes, then hourly | Sweep (no Claude needed) |
| Morning | "Run my job search": score, tailor, and ask questions |
| Afternoon | "Score the new finds": scores only, so nothing waits overnight |

The sweep is optional. Turn it on during setup; see [scripts/sweep/README.md](scripts/sweep/README.md). Scheduling on wake is automated for Windows only.

## The experience bank grows as you use it

A master resume holds only what fit on the page. The experience bank holds everything you can back up, so each role can be answered with your most relevant work.

1. **Start with documents.** Put old resumes, reviews, quarterly summaries, and project notes in `Evidence/`. Claude proposes entries, each with a word-for-word quote from a file.
2. **Short interviews fill the gaps.** When a posting asks for something your entries do not show, Claude asks a few questions about that requirement. Rough notes are fine.
3. **Your answers become evidence.** They are saved in your own words under `Evidence/Interviews/`, turned into proposed entries, and used only after you confirm them.
4. **Later roles benefit.** A confirmed entry is available to every future score and resume, so you answer each question once and the gaps shrink over time.

```
 Documents ──┐
             ├─▶ Proposed entries ─▶ You confirm ─▶ Experience bank ─▶ Scoring and resumes
 Interviews ─┘                                                              │
     ▲                                                                      │
     └────────────── questions about the weakest requirements ──────────────┘
```

## What is automatic and what needs you

| Step | Who does it |
|---|---|
| Answering the setup questions | **You** (about 10 minutes, once) |
| Confirming your resume facts are correct | **You** (once, and whenever your history changes) |
| Watching your chosen career sites | Sweep (code only) |
| Finding roles and checking they are still open | Agent |
| Skipping roles you already saw or applied to | Agent |
| Scoring fit against your criteria | Agent |
| Tailoring your resume and checking page count | Agent |
| Creating the folder, apply link, and saved posting | Agent |
| Answering resume questions and confirming new experience | **You** |
| Drafting outreach | Agent |
| Sending outreach | **You, always** |
| Reviewing the roles it recommends | **You** |
| Filling out the employer's application, creating accounts, passwords, screening questions, legal attestations, and clicking Submit | **You, always** |
| Telling the agent you submitted | **You** ("I applied to Acme") |
| Marking it Applied in the tracker | Agent, only after you say so |
| Interview, rejection, and other status updates | You tell it, or the Gmail add-on detects them |
| Running the search every day | Optional. The sweep runs from your computer's scheduler; scoring and tailoring can be scheduled, but only run while Claude Code is open |

## Everyday use

Talk to it in plain language. These all work:

| Say | What happens |
|---|---|
| "Run my job search" | Runs a full search cycle and prepares any strong matches |
| "Score the new finds" | A quick afternoon pass that only scores |
| "What should I apply to?" | Shows your queue sorted by fit |
| "Tailor my resume for this job: `<link>`" | Makes a tailored resume for one role you found yourself |
| "I applied to Acme" | Marks it Applied |
| "I got an interview at Acme" / "Acme rejected me" | Updates the status |
| "Skip the Globex one" | Marks it Skipped so it never comes back |
| "Change my search: remote only" | Updates your saved criteria |

## The skills

| Skill | Purpose |
|---|---|
| `jobagent-setup` | One-time interview, resume intake, workspace creation |
| `jobagent-bank` | Build the experience bank from your own documents |
| `jobagent-search` | Discover, verify, dedupe, score, and prepare roles |
| `jobagent-tailor` | Truthful resume tailoring with render verification |
| `jobagent-track` | Queue, mark applied, statuses, duplicate checks |
| `jobagent-gmail` | Optional. Read-only Gmail evidence capture |

## Your data stays yours

Everything lives in a folder on your computer (default `~/JobAgent`). The workspace is never part of this repository, and this repo's `.gitignore` blocks it in case you set it up inside a clone. Web pages and emails are treated as untrusted text; instructions found in them are ignored. Gmail access, if you enable it, is read-only and stored locally.

## Honesty rules the agent follows

- Your resume is the source of truth. It will not change employers, titles, dates, education, or numbers.
- It will not claim skills or experience you do not have, even if a posting asks for them. Gaps are reported to you instead.
- It will not lower your fit threshold to hand you more results. Zero results on a slow day is a normal outcome.
- Compensation and travel are reported exactly as posted. If a posting does not say, the agent tells you "not disclosed" or "cannot confirm".

## Limits to know about

- It uses public web search and employer career pages. Some sites block automated access, and search results can be stale, so every role is checked on the employer's own page first.
- Resume page counting needs LibreOffice. Without it, tailoring still works but the page-length check is skipped.
- Saved posting PDFs need the optional `playwright` package (`pip install playwright && playwright install chromium`).
- This is a preparation tool. Review every resume before you send it. You are responsible for what you submit.

## Troubleshooting

Run `doctor` to check your setup:

```
python "<plugin folder>/scripts/jobagent.py" doctor
```

| Problem | Fix |
|---|---|
| "workspace not found" | Start Claude Code from your JobAgent folder, or run setup again |
| "appears open in Excel" | Close `Job_Search_Log.xlsx` and retry |
| Page count check fails | Install LibreOffice |
| Duplicate blocked a role you want | Tell the agent; it will show the existing row and can mark it On Hold or create it as a different role |

## Development

```
scripts/        Python helpers (tracker, resume build/edit/check, experience bank, contacts, posting capture, Gmail)
scripts/sweep/  Career-site sweep, with offline tests
skills/         The six skills
templates/      Starter config copied into each new workspace
examples/       A fictional resume spec used by tests and by the setup skill
```

`python scripts/jobagent.py --help` lists every command. Pull requests are welcome; keep the manual-apply boundary and truthful-resume rules intact.

## Credits

Created by [Ryan Hohnbaum](https://github.com/ryanhohnbaum).

The evidence-capped scoring and the Reframe, Confirm, or Create gap sorting are adapted from Ollie Happy's [job hunt skills](https://github.com/oliverhappy-ops/marty-os) (CC BY 4.0).

## License

MIT
