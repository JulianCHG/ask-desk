# Ask Desk — a local Q&A chatbot over your team's report folder

A local chat assistant (it runs on your own computer) that answers an HR team's everyday "what's the latest number?" questions (headcount, absence, overtime, how a rate is calculated) straight from the team's own report folder, and names the file and sheet or slide each answer came from.

> **All data in this repository is made up.** "Northwind Assembly" and every name, employee ID, figure and policy in the demo and the screenshot are invented by `demo\make_demo.py`. There is no real company or employee data here.

## Problem

An HR team gets the same questions every week: what is the latest headcount, what was last week's absence rate, how is attrition calculated. The answers already exist, spread over dozens of weekly decks, monthly Excel reports and policy documents. Finding the right file, the newest period and the right sheet takes time, and two people can quote two different numbers for the same month.

## What was built / Approach

**What it is.** Ask Desk is a small chat page that runs on your own Windows computer. You point it at a shared folder of Excel reports, PowerPoint decks, Word documents and PDFs. Then anyone at that computer can ask questions in plain English (or Chinese) and get a short answer **that names the file and sheet/slide it came from**. It is a personal project, built by an HR professional with AI (Claude), and it handles questions like "What is the latest DL headcount?", "What was the unplanned absence rate last week by department?" or "How is the attrition rate calculated?".

![Ask Desk answering a question from the demo folder](docs/screenshot.png)

## Why it's different from uploading files to a chatbot
- **Always up to date, nothing to upload.** A background job re-reads changed files every 15 minutes into a plain-text copy on your own computer. Save a report and it can be asked about a few minutes later.
- **Two engines, you pick one per question:**
  - **Claude** uses [Claude Code](https://docs.anthropic.com/en/docs/claude-code) on your own Claude plan. Best answers, can calculate breakdowns, follows your team's rules in `CLAUDE.md`.
  - **Local** uses a model running on your own computer through [Ollama](https://ollama.com) (default `qwen3:8b`). **Nothing leaves the computer** and it costs nothing.
- **Knows what "latest" means.** It reads the period from file and folder names (`W49`, `1129-1205`, `202611`, `Y2026Q3`, "29 Nov to 5 Dec"), so "latest" means the newest week or month, not the file someone touched last.
- **Guarded against made-up numbers.** The Local engine only gets passages the server found. Every number in its answer must appear in what it read. If a number doesn't, the model is asked to check again, and anything still unconfirmed is shown with a ⚠ warning.
- **Reads real-world office files.** Excel (including HR-system exports), PowerPoint text, tables, chart data and speaker notes, Word, PDF, and scanned PDFs and pictures on slides through Windows' built-in OCR. Old versions and backups are marked "not official".
- **Leaves your files alone.** It only reads the team folder. The Claude engine can't use Claude Code's edit or write tools. It may run Python for calculations, and its rules tell it never to write files.
- **"Report a problem"** on every answer saves the question, the answer and the steps taken to `data\reports\open\` so someone can review it and fix the rule behind it.

## How it works
```
team folder ──(app\mirror.mjs, every 15 min)──> data\mirror\  text copy + file index (period, newest first)
                                                     │
browser page (app\page.html) ──> app\server.py ──┬── Claude engine: claude -p in this folder, rules in CLAUDE.md
                                                  └── Local engine: passage search + routes → Ollama model → number check
```

## What you need
| | Needed for |
|---|---|
| Windows 10 or 11 | everything (the OCR, the scheduled refresh and the desktop shortcut use Windows features) |
| [Node.js](https://nodejs.org) 18 or newer | the indexer that reads the files |
| [Python](https://python.org) 3.10 or newer | the chat server (standard library only) and the demo generator |
| [Claude Code](https://docs.anthropic.com/en/docs/claude-code), installed and signed in | optional: the Claude engine |
| [Ollama](https://ollama.com) with a model such as `qwen3:8b` (about 5 GB; a GPU with 8 GB helps) | optional: the Local engine |

You need at least one of the two engines to get answers.

## Try it with the demo data
The demo is a made-up factory, "Northwind Assembly". `demo\make_demo.py` creates six files in `demo\files\`:
a headcount dashboard with a staff list (Excel), weekly HR decks for weeks 48 and 49 (PowerPoint), a November overtime report (Excel), a leave policy (Word) and a short note on how rates are calculated.

Open PowerShell in the folder where you want the app and run:
```powershell
git clone <this repo> ask-desk; cd ask-desk
npm install                                   # file readers (jszip, pdfjs-dist)
pip install openpyxl python-pptx python-docx  # only needed to build the demo files
python demo\make_demo.py                      # creates demo\files (made-up data)
copy config\desk.config.example.json config\desk.config.json
copy config\routes.example.json config\routes.json
copy CLAUDE.example.md CLAUDE.md
ollama pull qwen3:8b                          # optional, for the Local engine
node app\mirror.mjs                           # first index: builds data\mirror\
powershell -ExecutionPolicy Bypass -File app\install.ps1   # optional: 15-minute refresh task + desktop shortcut
```
If `python` isn't found, try `py` instead (the Windows Python launcher).

**Start it:** double-click the desktop shortcut that `install.ps1` made, or run `python app\server.py` and open http://localhost:8765.
**Try:** click one of the example questions on the page, for example "What was the unplanned absence rate last week, by department?". The answer should come from `Weekly report\W49\Weekly_HR_report_WK49.pptx`, slide 2.

## Use it on your own folder
1. In `config\desk.config.json`, set `source_folder` to your team folder (a full path, or a path relative to the `config` folder). The other settings are optional:

   | Setting | What it does |
   |---|---|
   | `desk_name`, `shortcut_name` | title of the page, name of the scheduled task and the desktop shortcut |
   | `data_folder` | where the text copy, logs and reports go (default `..\data`) |
   | `skip_top_folders`, `skip_folder_pattern`, `skip_file_pattern` | folders and files to leave out |
   | `working_copy_pattern` | paths that are drafts, backups or old versions (answered only if asked for) |
   | `port` | web page port (default 8765) |
   | `local_model` | Ollama model for the Local engine |
   | `python` | full path to `python.exe`, if it isn't the one on your PATH |
   | `examples` | example questions shown on the start page |
2. Describe your folders, sources and team words in `CLAUDE.md`. This is what makes answers right (for example "headcount comes from the dashboard, not the old recruitment report").
3. For the Local engine, add `routes` to `config\routes.json` for your common topics (question pattern → file + sheet/slide).
4. Run `node app\mirror.mjs` once, then `app\install.ps1` again. When an answer is wrong, click **Report a problem**, then fix the rule or route the report points to.

Your own data stays in `data\` (text copy, OCR cache, question log, reports). `.gitignore` keeps it out of git, together with `config\desk.config.json`, `config\routes.json` and `CLAUDE.md`.

## Files
| Path | What it does |
|---|---|
| `app\server.py` | local web server + both engines (Python standard library only) |
| `app\page.html` | the chat page (no external scripts); `?ask=…&engine=local` asks straight away, and with Claude the question is only filled in |
| `app\mirror.mjs` / `app\readers.mjs` | the indexer and the Excel / PowerPoint / Word / PDF / OCR readers |
| `app\ocr-pdf.ps1` | Windows built-in OCR for scanned PDFs and slide pictures |
| `app\install.ps1`, `app\start-desk.vbs`, `app\run-hidden.vbs` | scheduled refresh, desktop shortcut, hidden launchers |
| `config\*.example.json`, `CLAUDE.example.md` | starting points for your own settings and rules |
| `demo\make_demo.py` | generates the made-up demo folder |
| `docs\take_screenshot.py` | re-takes the README screenshot (needs Microsoft Edge and `pip install websocket-client`) |

## Limits and safety
- Built for Windows. OCR, the scheduled task and the shortcut only work there.
- The server only listens on this computer (`127.0.0.1`) and refuses requests from other websites. Sharing it with colleagues means hosting it somewhere they can reach. Check with your IT team first, especially for personal data.
- With the Claude engine, the questions and the passages Claude reads are sent to Anthropic under your Claude plan. Use the Local engine for anything that must stay on the computer.
- The Local engine is a small model. It is good at reading the passages it is given and weak at unusual questions and calculations. Use Claude for anything important.
- Password-protected files can't be read.

## License
MIT — see [LICENSE](LICENSE).
