# Automated Job Scanner & Tracker

Local Python pipeline that polls 11 public ATS and remote job sources, filters for U.S. Remote or Greater Cincinnati / Northern Kentucky roles, scores postings against your tailored `.docx` resumes using a local LLM (Ollama) or Gemini API, syncs application statuses from Gmail, and serves a hardened dark-mode dashboard backed by SQLite.

## Features

- **11 Public Job Sources**: Polls Greenhouse (with job descriptions), Lever, Ashby, Workday (paginated), SmartRecruiters, Remotive, Jobicy, RemoteOK, Himalayas, The Muse, and We Work Remotely (automatically resolving direct free ATS/search links).
- **Strict Location & Title Filtering**: Rejects non-U.S. locations, state-restricted remote roles outside KY/OH, and non-matching roles (e.g. sales, director, design, GRC, legal).
- **Batch Resume Matching**: Scores postings (`0–10`) in batches of 8 (configurable via `BATCH_SIZE`) with live ETA using local **Ollama** (`qwen2.5:3b`, `temperature=0`, `num_ctx=8192`) or **Gemini API** (`gemini-2.5-flash`).
- **SQLite Tracker & Dark-Mode Dashboard**: Displays qualifying matches (`score >= 6`) and active tracked applications with rationales, live search, track/status filters (including `rejected`), and CSRF-protected quick-update actions.
- **Chunked Gmail Sync & Google Sheets Webhook**: Scans Gmail via IMAP (`--sync-gmail`) with thread/subject deduplication and word-boundary matching, and optionally appends `Applied` clicks to Google Sheets via `GSHEET_WEBHOOK_URL`.
- **Historical Import & Weekly Export**: Imports prior application logs (`--import`) and exports weekly KY unemployment work-search CSVs (`--export-ky` or `/export-ky` in `--serve`).

## Requirements

- Python 3.10+
- Optional local LLM: [Ollama](https://ollama.com/) (`ollama pull qwen2.5:3b`)
- Python packages:
  ```bash
  pip install -r requirements.txt
  ```

## Configuration (Environment Variables & `profile.json`)

Do **not** hardcode credentials in source files. Set them in your shell or Windows User Environment (`setx`), and optionally copy `profile.example.json` to `profile.json` (git-ignored) for your name, summary, and fallback profiles. Place your `.docx` resumes in `resumes/`.

| Variable | Purpose | Default |
| --- | --- | --- |
| `LLM_BACKEND` | `ollama` or `gemini` | `ollama` |
| `OLLAMA_MODEL` | Local Ollama model name | `qwen2.5:3b` |
| `BATCH_SIZE` | Jobs per LLM scoring call | `8` |
| `GEMINI_API_KEY` | Required only if `LLM_BACKEND=gemini` | — |
| `GMAIL_USER` | Gmail address for `--sync-gmail` | — |
| `GMAIL_APP_PASSWORD` | 16-character Google App Password | — |
| `SYNC_DAYS` | Days of Gmail history to scan | `14` |
| `MIN_DISPLAY_SCORE` | Minimum score shown on dashboard | `6` |
| `SERVE_PORT` | Local HTTP server port for `--serve` | `8765` |
| `GSHEET_WEBHOOK_URL` | Optional Apps Script Web App URL for `Applied` sync | — |
| `GSHEET_WEBHOOK_SECRET` | Shared secret for the Apps Script webhook | — |

## Usage

```powershell
# Scan job boards, score new jobs, and launch the interactive dashboard
python .\job_scanner_dashboard.py --scan --serve

# Scan and sync Gmail application confirmations
python .\job_scanner_dashboard.py --scan --sync-gmail

# Clean up duplicate Gmail-synced or duplicate-URL rows in job_tracker.db
python .\job_scanner_dashboard.py --cleanup

# Import historical applications from CSV
python .\job_scanner_dashboard.py --import .\historical_import.csv

# Export weekly unemployment work-search CSV
python .\job_scanner_dashboard.py --export-ky
```

## Windows Task Scheduler Automation

Point Task Scheduler directly to `python.exe` with arguments:

```text
.\job_scanner_dashboard.py --scan --sync-gmail
```