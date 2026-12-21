"""
Automated Job Scanner, Resume Matcher, SQLite Tracker & Dark-Mode Dashboard
Features:
  - Public ATS JSON polling (Greenhouse, Lever, Ashby, Workday)
  - Strict location filter: Remote (US) OR Hybrid/Onsite in Cincinnati / Northern KY
  - Dashboard filter: shows only jobs scoring >= 6.0 (hides dismissed jobs)
  - Match rationale shown under each job title + live search & track/status filters
  - 1-click Weekly KY Unemployment Log CSV export (--export-ky or /export-ky in --serve)
  - Historical import: --import historical_import.csv merges 2025 + 2026 logs safely
  - Chunked Gmail auto-sync (--sync-gmail) & Interactive local server (--serve)
  - 5-resume matching, 8-job batch scoring, live ETA, Ollama ($0) or Gemini API

Requirements:
  pip install requests python-docx google-genai
"""

import argparse
import csv
import datetime
import email
from email.header import decode_header
from email.utils import parsedate_to_datetime
import hashlib
import html as html_lib
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import imaplib
import io
import json
import os
import re
import secrets
import sqlite3
import ssl
import time
from urllib.parse import parse_qs, quote, urlparse
import webbrowser
import xml.etree.ElementTree as ET
from pathlib import Path
import requests

try:
    from docx import Document
except ImportError:
    Document = None

try:
    from google import genai
    from google.genai import types
except ImportError:
    genai = None

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
DB_PATH = Path("job_tracker.db")
RESUMES_DIR = Path("resumes")
MASTER_RESUME_PATH = Path(os.getenv("MASTER_RESUME_PATH", "MASTER_RESUME.md"))
DASHBOARD_PATH = Path("job_dashboard.html")

LLM_BACKEND = os.getenv("LLM_BACKEND", "lmstudio").lower()
LMSTUDIO_URL = os.getenv("LMSTUDIO_URL", "http://localhost:1234/v1/chat/completions")
LMSTUDIO_MODEL = os.getenv("LMSTUDIO_MODEL", "gemma-4-26b-a4b-it-heretic-apex")
OLLAMA_URL = os.getenv("OLLAMA_URL", "http://localhost:11434/api/generate")
OLLAMA_MODEL = os.getenv("OLLAMA_MODEL", "qwen2.5:3b")
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash")
BATCH_SIZE = int(os.getenv("BATCH_SIZE", "8"))
MIN_DISPLAY_SCORE = float(os.getenv("MIN_DISPLAY_SCORE", "6"))

GMAIL_USER = os.getenv("GMAIL_USER", "")
PROFILE_PATH = Path(os.getenv("PROFILE_PATH", "profile.json"))
GMAIL_APP_PASSWORD = os.getenv("GMAIL_APP_PASSWORD", "").replace(" ", "")
SYNC_DAYS = int(os.getenv("SYNC_DAYS", "14"))
SERVE_PORT = int(os.getenv("SERVE_PORT", "8765"))
GSHEET_WEBHOOK_URL = os.getenv("GSHEET_WEBHOOK_URL", "").strip()
GSHEET_WEBHOOK_SECRET = os.getenv("GSHEET_WEBHOOK_SECRET", "").strip()

GREENHOUSE_COMPANIES = [
    "gleanwork", "kalepa", "conga", "knowbe4", "chainguard",
    "tines", "datadog", "cloudflare", "elastic",
    "okta", "twilio", "stripe", "airtable", "figma",
    "vercel", "anthropic", "scaleai",
    "colabsoftware", "pindropsecurity", "perfectserve",
    "gitlab", "discord", "reddit", "dropbox",
]
LEVER_COMPANIES = [
    "palantir", "spotify", "includedhealth", "anchorage",
]
ASHBY_COMPANIES = [
    "runpod", "binance.us", "ashby", "render", "ramp", "replit", "cohere",
    "sophos", "clickhouse", "e2b", "stninc", "rallyuxr",
]
SMARTRECRUITERS_COMPANIES = [
    "Siemens", "BoschGroup", "Equifax", "Experian",
]
# (display_name, tenant, wd_cluster, site_id)
WORKDAY_SITES = [
    ("Procter & Gamble", "pg", "wd5", "1000"),
    ("Fifth Third Bank", "fifththird", "wd5", "53careers"),
    ("CVS Health", "cvshealth", "wd1", "cvs_health_careers"),
    ("CIS Security", "cisecurity", "wd1", "cis_external_career_site"),
    ("ServiceTitan", "servicetitan", "wd1", "servicetitan"),
    ("Leidos", "leidos", "wd5", "External"),
    ("Visa", "visa", "wd5", "Visa"),
    ("Fidelity Investments", "fmr", "wd5", "FidelityCareers"),
    ("Motorola Solutions", "motorolasolutions", "wd5", "careers"),
    ("Northern Trust", "ntrs", "wd1", "northerntrust"),
    ("Enbridge", "enbridge", "wd3", "enbridge_careers"),
    ("Granicus", "granicus", "wd5", "granicus"),
    ("ICF", "icf", "wd5", "ICFExternal_Career_Site"),
]
WORKDAY_SEARCH_TERMS = ["Support", "Site Reliability", "Security"]

LOCAL_CINCY_NKY_UNAMBIGUOUS = [
    "cincinnati", "northern kentucky", "nky", "covington", "erlanger",
    "fort mitchell", "hebron", "blue ash", "west chester", "sharonville", "norwood",
]
LOCAL_CINCY_NKY_QUALIFIED = [
    "bellevue", "newport", "florence", "mason", "fairfield", "milford",
]
VALID_ROLES = {
    "Platform & SRE", "Security & SOC",
    "Deskside & Endpoint", "Workload & NOC", "Surge / Quick-Hire",
}
NON_US_MARKERS = [
    "india", "uk", "united kingdom", "london", "canada", "toronto", "vancouver",
    "europe", "emea", "apac", "latam", "latin america", "brazil", "colombia",
    "bogota", "medellin", "argentina", "chile", "peru", "costa rica",
    "germany", "berlin", "munich", "poland", "romania", "france", "paris",
    "spain", "australia", "sydney", "singapore", "japan", "tokyo", "israel",
    "tel aviv", "ireland", "dublin", "mexico", "netherlands", "amsterdam",
    "philippines", "manila", "armenia", "anywhere in the world", "worldwide",
    "select locations",
]
RESTRICTED_US_STATES = [
    "california", "oregon", "washington", "massachusetts", "new york", "texas",
    "colorado", "illinois", "virginia", "florida", "georgia", "north carolina",
    "new jersey", "pennsylvania", "maryland", "arizona", "utah", "minnesota",
]
TITLE_KEYWORDS = [
    "technical support", "application support", "customer support", "support engineer",
    "support specialist", "site reliability", "sre", "platform engineer",
    "platform support", "platform operations", "platform security",
    "security engineer", "security analyst", "soc", "threat", "endpoint",
    "deskside", "desktop support", "it support",
    "control-m", "workload", "noc", "command center", "infrastructure engineer",
    "systems engineer", "system administrator", "cloud operations",
]
SURGE_KEYWORDS = [
    "help desk", "helpdesk", "service desk", "desktop support", "deskside",
    "it support", "field technician", "field service technician",
    "data center technician", "noc technician", "tier 1", "tier 2",
    "it specialist", "workplace support", "technical support specialist",
    "customer support specialist", "deployment technician",
]
TITLE_EXCLUDE_WORDS = [
    "sales", "account executive", "business development", "director", "vp",
    "vice president", "design systems", "product designer", "ux", "ui",
    "grc", "legal", "attorney", "counsel", "retail", "cashier",
    "marketing", "recruiter", "talent", "accounting", "finance",
    "teamcenter", "plm", "cad/plm",
]

DEFAULT_PROFILE = {
    "name": "Candidate",
    "summary": "15+ yrs IT/Cloud/Support/Security, US Citizen, remote US or Greater Cincinnati/NKY, no relocation",
    "resumes": {
        "Platform_Support_Engineer.docx": "Senior Platform Operations Engineer | Cloud Infrastructure & SRE: Kubernetes, Docker, AWS/GCP/Azure, Linux, observability, P1/P2 RCA, CI/CD, Python/Bash.",
        "Technical_Support_Engineer.docx": "Senior Technical Support Engineer | Enterprise SaaS, Endpoint Security, Windows/Linux Internals, L2/L3 escalation & RCA.",
    },
}


def load_profile() -> dict:
    if PROFILE_PATH.exists():
        try:
            data = json.loads(PROFILE_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return {
                    "name": data.get("name") or DEFAULT_PROFILE["name"],
                    "summary": data.get("summary") or DEFAULT_PROFILE["summary"],
                    "resumes": data.get("resumes") or DEFAULT_PROFILE["resumes"],
                }
        except Exception as exc:
            print(f"[!] Could not parse {PROFILE_PATH}: {exc}", flush=True)
    return dict(DEFAULT_PROFILE)


STATUS_RANK = {
    "scanned": 0, "applied": 1, "replied": 2,
    "recruiter_call": 3, "interview": 4, "offer": 5, "rejected": 2, "dismissed": 0,
}


# ---------------------------------------------------------------------------
# Database Setup, Import & KY Export
# ---------------------------------------------------------------------------
def init_db():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS jobs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            external_id TEXT UNIQUE,
            source TEXT,
            company TEXT,
            title TEXT,
            location TEXT,
            url TEXT,
            score REAL,
            best_resume TEXT,
            role_category TEXT,
            rationale TEXT,
            status TEXT DEFAULT 'scanned',
            scanned_date TEXT,
            applied_date TEXT,
            last_updated TEXT,
            posted_at TEXT
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS events (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            job_id INTEGER,
            event_type TEXT,
            event_date TEXT,
            notes TEXT,
            FOREIGN KEY(job_id) REFERENCES jobs(id)
        )
    """)
    try:
        conn.execute("ALTER TABLE jobs ADD COLUMN posted_at TEXT")
    except sqlite3.OperationalError:
        pass
    conn.execute("CREATE INDEX IF NOT EXISTS idx_jobs_status ON jobs(status)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_jobs_score ON jobs(score)")
    conn.commit()
    return conn


def import_history_csv(conn, csv_path: Path):
    if not csv_path.exists():
        print(f"[!] Import file not found: {csv_path}")
        return
    added = 0
    with open(csv_path, encoding="utf-8") as f:
        for row in csv.DictReader(f):
            ext_id = row["external_id"]
            if conn.execute("SELECT id FROM jobs WHERE external_id=?", (ext_id,)).fetchone():
                continue
            cur = conn.execute(
                """INSERT INTO jobs (external_id, source, company, title, location, url, score, best_resume, role_category, rationale, status, scanned_date, applied_date, last_updated)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    ext_id, row["source"], row["company"], row["title"],
                    row["location"], row["url"], (float(row["score"]) if row.get("score") else None),
                    row["best_resume"], row["role_category"], row["rationale"],
                    row["status"], row["date"], row["date"], row["date"],
                ),
            )
            job_id = cur.lastrowid
            if row.get("is_followup") == "1":
                conn.execute(
                    "INSERT INTO events (job_id, event_type, event_date, notes) VALUES (?, 'followup', ?, 'Imported')",
                    (job_id, row["date"]),
                )
            added += 1
    conn.commit()
    print(f"[+] Imported {added} historical records from {csv_path.name}.", flush=True)


def sync_to_gsheet(conn, job_id: int, event_date: str) -> str:
    url = GSHEET_WEBHOOK_URL or os.getenv("GSHEET_WEBHOOK_URL", "").strip()
    if not url:
        return ""
    row = conn.execute(
        "SELECT company, title, source, url FROM jobs WHERE id=?",
        (job_id,),
    ).fetchone()
    if not row:
        return ""
    company, title, source, job_url = row
    payload = {
        "secret": GSHEET_WEBHOOK_SECRET or os.getenv("GSHEET_WEBHOOK_SECRET", "").strip(),
        "date": event_date,
        "activity_type": "Job Application",
        "company": company or "",
        "title": title or "",
        "method": source or "Online",
        "contact": "Online Application",
        "url": job_url or "",
        "status": "Applied",
    }
    try:
        r = requests.post(url, json=payload, timeout=8)
        if r.status_code == 200 and r.text.strip() in ("OK", ""):
            return "Synced to Google Sheet."
        if r.status_code == 200:
            return f"Sheet sync rejected: {r.text.strip()[:80]}"
        return f"Sheet sync HTTP {r.status_code}"
    except Exception as exc:
        return f"Sheet sync failed: {exc}"


def update_job_status(conn, job_id: int, status: str = None, followup: bool = False, event_date: str = None, force: bool = False) -> bool:
    today = event_date or datetime.date.today().isoformat()
    changed = False
    if status:
        row = conn.execute("SELECT status FROM jobs WHERE id=?", (job_id,)).fetchone()
        cur_status = row[0] if row else "scanned"
        if not force and status != "dismissed":
            if status == cur_status or STATUS_RANK.get(status, 0) < STATUS_RANK.get(cur_status, 0):
                return False
        if status == "dismissed":
            conn.execute("UPDATE jobs SET status='dismissed', last_updated=? WHERE id=?", (today, job_id))
        elif status == "applied":
            conn.execute(
                "UPDATE jobs SET status='applied', applied_date=COALESCE(applied_date, ?), last_updated=? WHERE id=?",
                (today, today, job_id),
            )
            if cur_status != "applied":
                msg = sync_to_gsheet(conn, job_id, today)
                if msg:
                    print(f"[+] {msg}", flush=True)
        else:
            conn.execute(
                "UPDATE jobs SET status=?, last_updated=? WHERE id=?",
                (status, today, job_id),
            )
        conn.execute("INSERT INTO events (job_id, event_type, event_date) VALUES (?, ?, ?)", (job_id, status, today))
        changed = True
    if followup:
        conn.execute("INSERT INTO events (job_id, event_type, event_date) VALUES (?, 'followup', ?)", (job_id, today))
        changed = True
    conn.commit()
    return changed


def build_ky_export_csv(conn) -> str:
    today = datetime.date.today()
    monday = (today - datetime.timedelta(days=today.weekday())).isoformat()
    rows = conn.execute(
        """SELECT COALESCE(applied_date, last_updated), status, company, title, source, url
           FROM jobs
           WHERE status IN ('applied', 'replied', 'recruiter_call', 'interview', 'offer')
             AND COALESCE(applied_date, last_updated) >= ?
           ORDER BY COALESCE(applied_date, last_updated) DESC""",
        (monday,),
    ).fetchall()

    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["Date", "Activity Type", "Company / Organization Name", "Position Title / Job ID", "Method / Platform", "Confirmation / Reference / URL", "Status / Outcome"])
    def _csv_safe(v) -> str:
        s = str(v or "")
        return "'" + s if s[:1] in ("=", "+", "-", "@", "\t", "\r") else s

    for dt, st, comp, title, src, url in rows:
        act = "Interview / Screening" if st == "interview" else ("Outreach / Follow-Up" if st in ("replied", "recruiter_call") else "Job Application")
        w.writerow([_csv_safe(x) for x in (dt, act, comp, title, src, url, st.replace("_", " ").title())])
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Chunked Gmail IMAP Sync
# ---------------------------------------------------------------------------
def _decode_hdr(val: str) -> str:
    if not val:
        return ""
    out = []
    for chunk, enc in decode_header(val):
        if isinstance(chunk, bytes):
            out.append(chunk.decode(enc or "utf-8", errors="replace"))
        else:
            out.append(chunk)
    return re.sub(r"\s+", " ", "".join(out)).strip()


def sync_gmail(conn) -> str:
    gmail_user = GMAIL_USER or os.getenv("GMAIL_USER", "")
    pw = GMAIL_APP_PASSWORD or os.getenv("GMAIL_APP_PASSWORD", "").replace(" ", "")
    if not gmail_user or not pw:
        msg = "[!] GMAIL_USER or GMAIL_APP_PASSWORD not set. Set them via setx before running --sync-gmail."
        print(msg, flush=True)
        return msg

    since_date = (datetime.date.today() - datetime.timedelta(days=SYNC_DAYS)).strftime("%d-%b-%Y")
    updated_count = 0
    logged_new = 0

    try:
        mail = imaplib.IMAP4_SSL("imap.gmail.com", ssl_context=ssl.create_default_context())
        mail.login(gmail_user, pw)
        mail.select('"[Gmail]/All Mail"', readonly=True)
        status, data = mail.search(None, f'(SINCE "{since_date}")')
        if status != "OK":
            mail.select("INBOX", readonly=True)
            status, data = mail.search(None, f'(SINCE "{since_date}")')

        msg_ids = data[0].split() if data and data[0] else []
        total_msgs = len(msg_ids)
        print(f"[*] Scanning {total_msgs} Gmail messages from the last {SYNC_DAYS} days (chunked 100/call)...", flush=True)

        t_sync = time.time()
        chunk_size = 100
        fetched_headers = []
        for start in range(0, total_msgs, chunk_size):
            chunk = msg_ids[start:start + chunk_size]
            _, msg_data = mail.fetch(b",".join(chunk), "(BODY.PEEK[HEADER.FIELDS (SUBJECT FROM DATE)])")
            for item in msg_data or []:
                if isinstance(item, tuple) and len(item) >= 2 and isinstance(item[1], bytes):
                    fetched_headers.append(item[1])
            done_m = min(start + chunk_size, total_msgs)
            el = time.time() - t_sync
            eta_m = (el / done_m) * (total_msgs - done_m) if done_m else 0
            print(f"  [Gmail {done_m}/{total_msgs}] ({int(done_m / total_msgs * 100) if total_msgs else 100}%) | Elapsed: {fmt_eta(el)} | ETA: {fmt_eta(eta_m)}", flush=True)

        known_jobs = conn.execute("SELECT id, company, title, status FROM jobs WHERE status != 'dismissed'").fetchall()

        for hdr_bytes in fetched_headers:
            msg = email.message_from_bytes(hdr_bytes)
            subj = _decode_hdr(msg.get("Subject", ""))
            frm = _decode_hdr(msg.get("From", ""))
            if gmail_user.lower() in frm.lower():
                continue
            try:
                dt = parsedate_to_datetime(msg.get("Date", "")).strftime("%Y-%m-%d")
            except Exception:
                dt = datetime.date.today().isoformat()

            text = f"{subj} {frm}".lower()
            if any(k in text for k in ["security code", "verification code", "one-time", "passcode", "confirm your email"]) or _has_word("otp", text):
                continue
            new_status = None
            if any(k in text for k in ["invitation to interview", "schedule an interview", "schedule a call", "phone screen", "interview preparation"]):
                new_status = "interview"
            elif any(k in text for k in ["thank you for applying", "thanks for applying", "application received", "we received your application", "application confirmation"]):
                new_status = "applied"
            elif any(k in text for k in ["unfortunately", "not moving forward", "other candidates", "position has been filled"]):
                new_status = "rejected"
            elif any(k in text for k in ["right to represent", "submittal"]) or _has_word("rtr", text):
                new_status = "replied"

            if not new_status:
                continue

            comp_matches = []
            for jid, comp, title, cur_stat in known_jobs:
                c_low = (comp or "").lower().strip()
                if len(c_low) >= 4 and _has_word(c_low, text):
                    t_words = {w for w in re.findall(r"[a-z0-9]+", (title or "").lower()) if len(w) > 2}
                    s_words = set(re.findall(r"[a-z0-9]+", subj.lower()))
                    overlap = len(t_words & s_words)
                    comp_matches.append((overlap, jid, cur_stat))

            matched_job = None
            if len(comp_matches) == 1:
                matched_job = (comp_matches[0][1], comp_matches[0][2])
            elif len(comp_matches) > 1:
                comp_matches.sort(reverse=True)
                if comp_matches[0][0] >= 2:
                    matched_job = (comp_matches[0][1], comp_matches[0][2])

            if matched_job:
                jid, cur_stat = matched_job
                if STATUS_RANK.get(new_status, 0) > STATUS_RANK.get(cur_stat, 0):
                    if update_job_status(conn, jid, status=new_status, event_date=dt):
                        updated_count += 1
            elif new_status in ("applied", "interview"):
                norm_subj = re.sub(r"^(?:re|fwd|fw)\s*:\s*", "", subj.lower()).strip()
                norm_subj = re.sub(r"[^a-z0-9]+", " ", norm_subj).strip()
                company_guess = frm.split("<")[0].strip().strip('"') or "External"
                uid = "gmail:" + hashlib.md5(f"{company_guess.lower()}|{norm_subj[:80]}".encode()).hexdigest()[:12]
                existing = conn.execute("SELECT id, status FROM jobs WHERE external_id=?", (uid,)).fetchone()
                if existing:
                    ex_id, ex_stat = existing
                    if STATUS_RANK.get(new_status, 0) > STATUS_RANK.get(ex_stat, 0):
                        if update_job_status(conn, ex_id, status=new_status, event_date=dt):
                            updated_count += 1
                else:
                    conn.execute(
                        """INSERT INTO jobs (external_id, source, company, title, location, url, score, best_resume, role_category, rationale, status, scanned_date, applied_date, last_updated)
                           VALUES (?, 'Gmail Sync', ?, ?, 'Remote / Local', '', NULL, 'Gmail Sync', 'Platform & SRE', ?, ?, ?, ?, ?)""",
                        (uid, company_guess[:60], subj[:100], f"Auto-detected from {frm}", new_status, dt, dt, dt),
                    )
                    conn.commit()
                    logged_new += 1

        mail.logout()
        summary = f"[+] Gmail sync complete in {fmt_eta(time.time() - t_sync)}: {updated_count} updated, {logged_new} new logged."
        print(summary, flush=True)
        return summary
    except Exception as exc:
        err = f"[!] Gmail sync failed: {exc}"
        print(err, flush=True)
        return err




def cleanup_existing_db(conn):
    gmail_user = (GMAIL_USER or os.getenv("GMAIL_USER", "")).lower().strip()
    removed_self = 0
    if gmail_user:
        cur = conn.execute(
            "DELETE FROM jobs WHERE source='Gmail Sync' AND lower(rationale) LIKE ?",
            (f"%{gmail_user}%",),
        )
        removed_self += cur.rowcount
    candidate_name = load_profile()["name"].lower().strip()
    if candidate_name:
        cur2 = conn.execute(
            "DELETE FROM jobs WHERE source='Gmail Sync' AND lower(company)=?",
            (candidate_name,),
        )
        removed_self += cur2.rowcount

    # Deduplicate Gmail Sync rows sharing normalized subject
    gmail_rows = conn.execute(
        "SELECT id, company, title, status FROM jobs WHERE source='Gmail Sync' ORDER BY id ASC"
    ).fetchall()
    seen_gmail = {}
    removed_dupes = 0
    for jid, comp, title, st in gmail_rows:
        norm_subj = re.sub(r"^(?:re|fwd|fw)\s*:\s*", "", (title or "").lower()).strip()
        norm_subj = re.sub(r"[^a-z0-9]+", " ", norm_subj).strip()
        key = norm_subj[:70]
        if key in seen_gmail:
            keep_id, keep_st = seen_gmail[key]
            if STATUS_RANK.get(st, 0) > STATUS_RANK.get(keep_st, 0):
                conn.execute("UPDATE jobs SET status=? WHERE id=?", (st, keep_id))
                seen_gmail[key] = (keep_id, st)
            conn.execute("DELETE FROM jobs WHERE id=?", (jid,))
            removed_dupes += 1
        else:
            seen_gmail[key] = (jid, st)

    # Clear fake 8.0 scores on Gmail Sync / Imported rows and fix blank role_category
    conn.execute("UPDATE jobs SET score=NULL WHERE (source='Gmail Sync' OR best_resume LIKE 'Imported%') AND score=8.0")
    conn.execute("UPDATE jobs SET role_category='Platform & SRE' WHERE role_category IS NULL OR TRIM(role_category)=''")
    conn.commit()
    print(f"[+] Cleanup complete: removed {removed_self} self-email rows, {removed_dupes} duplicate Gmail thread rows, cleared fake 8.0 scores.", flush=True)


# ---------------------------------------------------------------------------
# Resume Loader & ATS Fetchers (Greenhouse, Lever, Ashby, Workday)
# ---------------------------------------------------------------------------
def _has_word(term: str, text: str) -> bool:
    return re.search(rf"\b{re.escape(term)}\b", text) is not None


def load_master_guardrails() -> str:
    """Extract Agent Guardrails & Targeting Rules from MASTER_RESUME.md if present."""
    if not MASTER_RESUME_PATH.exists():
        return (
            "Hard Rules: Exclude Siemens Teamcenter / PLM Admin roles. "
            "15+ years experience. DeVry = 111/121 credits (not completed degree). "
            "IRS Public Trust = Inactive, eligible through September 2027. "
            "Deep Instinct = Jan-Apr 2026 (Corporate Furlough)."
        )
    text = MASTER_RESUME_PATH.read_text(encoding="utf-8")
    m = re.search(
        r"(##\s+Agent Guardrails.*?)(?=\n##\s+|\Z)",
        text,
        flags=re.S | re.I,
    )
    block = m.group(1).strip() if m else text[:1800].strip()
    return block[:2000]


def load_resumes():
    profile = load_profile()
    profiles = dict(profile["resumes"])
    if RESUMES_DIR.exists() and Document is not None:
        for path in RESUMES_DIR.glob("*.docx"):
            try:
                doc = Document(path)
                text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
                if text:
                    profiles[path.name] = text[:3000]
            except Exception as exc:
                print(f"[!] Could not read {path.name}: {exc}")
    return profiles


def _clean_html(raw: str, limit: int = 500) -> str:
    txt = html_lib.unescape(re.sub(r"<[^>]+>", " ", raw or ""))
    return re.sub(r"\s+", " ", txt).strip()[:limit]


def _norm_company_name(name: str) -> str:
    n = (name or "").strip()
    return n.replace("-", " ").title() if n.islower() else n


def is_allowed_location(location: str) -> bool:
    loc = (location or "").lower().strip()
    if not loc:
        return False
    loc_us_safe = re.sub(r"\bnew\s+mexico\b", "", loc)
    if any(_has_word(bad, loc_us_safe) or bad in loc_us_safe for bad in NON_US_MARKERS if len(bad) > 3):
        if any(_has_word(bad, loc_us_safe) for bad in NON_US_MARKERS):
            return False
    has_ky_oh = any(_has_word(st, loc) for st in ("ky", "kentucky", "oh", "ohio"))
    if _has_word("remote", loc):
        if any(_has_word(st, loc) for st in RESTRICTED_US_STATES) and not has_ky_oh:
            return False
        if _has_word("only", loc) and not (has_ky_oh or _has_word("us", loc) or _has_word("usa", loc) or "united states" in loc):
            return False
        return True
    if any(_has_word(local, loc) for local in LOCAL_CINCY_NKY_UNAMBIGUOUS):
        return True
    if has_ky_oh and any(_has_word(local, loc) for local in LOCAL_CINCY_NKY_QUALIFIED):
        return True
    return False


def matches_filter(title: str, location: str, surge: bool = False) -> bool:
    t = (title or "").lower()
    if any(_has_word(bad, t) for bad in TITLE_EXCLUDE_WORDS):
        return False
    kws = SURGE_KEYWORDS if surge else TITLE_KEYWORDS
    if not any(_has_word(k, t) for k in kws):
        return False
    return is_allowed_location(location)


def fetch_greenhouse(company: str, surge: bool = False):
    url = f"https://boards-api.greenhouse.io/v1/boards/{company}/jobs?content=true"
    out = []
    r = requests.get(url, timeout=10)
    if r.status_code != 200:
        raise RuntimeError(f"HTTP {r.status_code}")
    for j in r.json().get("jobs", []):
        loc = (j.get("location") or {}).get("name", "")
        if matches_filter(j.get("title", ""), loc, surge=surge):
            out.append({
                "external_id": f"gh:{company}:{j['id']}",
                "source": "Greenhouse",
                "company": _norm_company_name(company),
                "title": j["title"],
                "location": loc,
                "url": j["absolute_url"],
                "desc": _clean_html(j.get("content", "")),
                "posted_at": (j.get("updated_at") or "")[:10],
            })
    return out


def fetch_lever(company: str, surge: bool = False):
    url = f"https://api.lever.co/v0/postings/{company}?mode=json"
    out = []
    r = requests.get(url, timeout=10)
    if r.status_code != 200:
        raise RuntimeError(f"HTTP {r.status_code}")
    for j in r.json():
        loc = (j.get("categories") or {}).get("location", "")
        if matches_filter(j.get("text", ""), loc, surge=surge):
            out.append({
                "external_id": f"lever:{company}:{j['id']}",
                "source": "Lever",
                "company": _norm_company_name(company),
                "title": j["text"],
                "location": loc,
                "url": j["hostedUrl"],
                "desc": _clean_html(j.get("descriptionPlain", "")),
                "posted_at": (datetime.datetime.fromtimestamp(j["createdAt"]/1000).strftime("%Y-%m-%d") if j.get("createdAt") else ""),
            })
    return out


def fetch_ashby(company: str, surge: bool = False):
    url = f"https://api.ashbyhq.com/posting-api/job-board/{company}"
    out = []
    r = requests.get(url, timeout=10)
    if r.status_code != 200:
        raise RuntimeError(f"HTTP {r.status_code}")
    for j in r.json().get("jobs", []):
        loc = j.get("location", "")
        if matches_filter(j.get("title", ""), loc, surge=surge):
            out.append({
                "external_id": f"ashby:{company}:{j['id']}",
                "source": "Ashby",
                "company": _norm_company_name(company),
                "title": j["title"],
                "location": loc,
                "url": j["jobUrl"],
                "desc": _clean_html(j.get("descriptionPlain", "")),
                "posted_at": (j.get("publishedAt") or "")[:10],
            })
    return out


def fetch_workday(display_name: str, tenant: str, wd: str, site: str, surge: bool = False):
    api_url = f"https://{tenant}.{wd}.myworkdayjobs.com/wday/cxs/{tenant}/{site}/jobs"
    base_url = f"https://{tenant}.{wd}.myworkdayjobs.com/en-US/{site}"
    headers = {"Accept": "application/json", "Content-Type": "application/json"}
    out = []
    seen_paths = set()
    for term in WORKDAY_SEARCH_TERMS:
        for offset in (0, 20, 40):
            r = requests.post(
                api_url,
                json={"appliedFacets": {}, "limit": 20, "offset": offset, "searchText": term},
                headers=headers,
                timeout=8,
            )
            if r.status_code != 200:
                break
            postings = r.json().get("jobPostings", [])
            for j in postings:
                ext_path = j.get("externalPath", "")
                if not ext_path or ext_path in seen_paths:
                    continue
                seen_paths.add(ext_path)
                title = j.get("title", "")
                loc = j.get("locationsText", "")
                if matches_filter(title, loc, surge=surge):
                    out.append({
                        "external_id": f"wd:{tenant}:{ext_path}",
                        "source": "Workday",
                        "company": display_name,
                        "title": title,
                        "location": loc,
                        "url": f"{base_url}{ext_path}",
                        "desc": "",
                    })
            if len(postings) < 20:
                break
    return out


def fetch_smartrecruiters(company: str, surge: bool = False):
    url = f"https://api.smartrecruiters.com/v1/companies/{company}/postings?limit=50"
    out = []
    r = requests.get(url, timeout=8)
    if r.status_code != 200:
        raise RuntimeError(f"HTTP {r.status_code}")
    for j in r.json().get("content", []):
        loc_obj = j.get("location") or {}
        loc = ", ".join(filter(None, [loc_obj.get("city"), loc_obj.get("region"), loc_obj.get("country")]))
        if loc_obj.get("remote"):
            loc = f"Remote - {loc}" if loc else "Remote"
        title = j.get("name", "")
        jid = j.get("id", "")
        if jid and matches_filter(title, loc, surge=surge):
            out.append({
                "external_id": f"sr:{company}:{jid}",
                "source": "SmartRecruiters",
                "company": (j.get("company") or {}).get("name") or company,
                "title": title,
                "location": loc,
                "url": f"https://jobs.smartrecruiters.com/{company}/{jid}",
                "desc": "",
            })
    return out


def fetch_remotive(surge: bool = False):
    out = []
    for cat in ("devops", "software-dev", "customer-support"):
        r = requests.get(f"https://remotive.com/api/remote-jobs?category={cat}&limit=50", timeout=8)
        if r.status_code != 200:
            continue
        for j in r.json().get("jobs", []):
            loc = j.get("candidate_required_location", "") or ""
            loc_low = loc.lower()
            if not any(ok in loc_low for ok in ("usa", "united states", "us only", "north america", "worldwide", "anywhere")):
                continue
            title = j.get("title", "")
            if matches_filter(title, f"Remote - {loc}", surge=surge):
                out.append({
                    "external_id": f"remotive:{j['id']}",
                    "source": "Remotive",
                    "company": j.get("company_name", "Unknown"),
                    "title": title,
                    "location": f"Remote ({loc})",
                    "url": j.get("url", ""),
                    "desc": _clean_html(j.get("description", "")),
                    "posted_at": (j.get("publication_date") or "")[:10],
                })
    return out


def fetch_jobicy(surge: bool = False):
    out = []
    r = requests.get("https://jobicy.com/api/v2/remote-jobs?count=50&geo=usa", timeout=8)
    if r.status_code != 200:
        raise RuntimeError(f"HTTP {r.status_code}")
    for j in r.json().get("jobs", []):
        title = j.get("jobTitle", "")
        loc = f"Remote - {j.get('jobGeo', 'USA')}"
        if matches_filter(title, loc, surge=surge):
            out.append({
                "external_id": f"jobicy:{j['id']}",
                "source": "Jobicy",
                "company": j.get("companyName", "Unknown"),
                "title": title,
                "location": loc,
                "url": j.get("url", ""),
                "desc": _clean_html(j.get("jobDescription", "")),
                "posted_at": (j.get("pubDate") or "")[:10],
            })
    return out


_ATS_URL_RE = re.compile(
    r"https?://(?:boards\.greenhouse\.io|job-boards\.greenhouse\.io|jobs\.ashbyhq\.com|jobs\.lever\.co|[a-z0-9-]+\.wd\d+\.myworkdayjobs\.com|jobs\.smartrecruiters\.com)/[^\"'<>\s]+"
)


def _resolve_free_apply_url(company: str, title: str, wwr_url: str, cache: dict) -> tuple[str, str]:
    headers = {"User-Agent": "Mozilla/5.0 (JobScanner/1.0)"}
    try:
        r = requests.get(wwr_url, headers=headers, timeout=5)
        if r.status_code == 200:
            m = _ATS_URL_RE.search(r.text)
            if m:
                return m.group(0), "WWR -> Direct ATS"
    except Exception:
        pass

    slug_compact = re.sub(r"[^a-z0-9]", "", company.lower())
    slug_dash = re.sub(r"[^a-z0-9]+", "-", company.lower()).strip("-")
    title_words = {w for w in re.findall(r"[a-z0-9]+", title.lower()) if len(w) > 2}

    def _title_match(cand_title: str) -> bool:
        if not title_words:
            return False
        cand_words = set(re.findall(r"[a-z0-9]+", (cand_title or "").lower()))
        return len(title_words & cand_words) / len(title_words) >= 0.6

    for slug in dict.fromkeys([s for s in (slug_compact, slug_dash) if s]):
        if slug not in cache:
            board_jobs = []
            for api_url in (
                f"https://boards-api.greenhouse.io/v1/boards/{slug}/jobs",
                f"https://api.ashbyhq.com/posting-api/job-board/{slug}",
                f"https://api.lever.co/v0/postings/{slug}?mode=json",
            ):
                try:
                    resp = requests.get(api_url, timeout=4)
                    if resp.status_code != 200:
                        continue
                    data = resp.json()
                    items = data.get("jobs", []) if isinstance(data, dict) else (data if isinstance(data, list) else [])
                    for item in items:
                        t = item.get("title") or item.get("text") or ""
                        u = item.get("absolute_url") or item.get("jobUrl") or item.get("hostedUrl") or ""
                        if t and u:
                            board_jobs.append((t, u))
                    if board_jobs:
                        break
                except Exception:
                    pass
            cache[slug] = board_jobs
        for cand_t, cand_u in cache[slug]:
            if _title_match(cand_t):
                return cand_u, "WWR -> Direct ATS"

    q = quote(f"{company} {title} apply")
    return f"https://www.google.com/search?q={q}", "WWR -> Free Search"


def upgrade_paywalled_wwr_urls(conn):
    rows = conn.execute(
        "SELECT id, company, title, url FROM jobs WHERE url LIKE '%weworkremotely.com%'"
    ).fetchall()
    if not rows:
        return
    cache = {}
    for jid, comp, title, url in rows:
        free_url, src_label = _resolve_free_apply_url(comp or "", title or "", url or "", cache)
        conn.execute("UPDATE jobs SET url=?, source=? WHERE id=?", (free_url, src_label, jid))
    conn.commit()
    print(f"[+] Replaced {len(rows)} WeWorkRemotely paywalled link(s) with free direct/search URLs.", flush=True)


def fetch_weworkremotely(conn=None, surge: bool = False):
    out = []
    feeds = [
        "https://weworkremotely.com/categories/remote-devops-sysadmin-jobs.rss",
        "https://weworkremotely.com/categories/remote-customer-support-jobs.rss",
        "https://weworkremotely.com/categories/remote-programming-jobs.rss",
    ]
    headers = {"User-Agent": "Mozilla/5.0 (JobScanner/1.0)"}
    ats_cache = {}
    for feed in feeds:
        r = requests.get(feed, headers=headers, timeout=8)
        if r.status_code != 200:
            continue
        root = ET.fromstring(r.content)
        for item in root.findall("./channel/item"):
            raw_title = (item.findtext("title") or "").strip()
            link = (item.findtext("link") or "").strip()
            region = (item.findtext("region") or "Remote").strip()
            if ":" in raw_title:
                company, title = [x.strip() for x in raw_title.split(":", 1)]
            else:
                company, title = "WWR Company", raw_title
            loc = f"Remote - {region}"
            if link and matches_filter(title, loc, surge=surge):
                uid = hashlib.md5(link.encode()).hexdigest()[:12]
                ext_id = f"wwr:{uid}"
                if conn is not None and conn.execute("SELECT 1 FROM jobs WHERE external_id=?", (ext_id,)).fetchone():
                    continue
                free_url, src_label = _resolve_free_apply_url(company, title, link, ats_cache)
                out.append({
                    "external_id": ext_id,
                    "source": src_label,
                    "company": company,
                    "title": title,
                    "location": loc,
                    "url": free_url,
                    "desc": _clean_html(item.findtext("description") or ""),
                })
    return out


def fetch_remoteok(surge: bool = False):
    out = []
    headers = {"User-Agent": "Mozilla/5.0 (JobScanner/1.0)"}
    r = requests.get("https://remoteok.com/api", headers=headers, timeout=8)
    if r.status_code != 200:
        raise RuntimeError(f"HTTP {r.status_code}")
    for j in r.json():
        if not isinstance(j, dict) or not j.get("position"):
            continue
        title = j.get("position", "")
        loc = j.get("location", "") or "Remote"
        if "remote" not in loc.lower():
            loc = f"Remote - {loc}"
        url = j.get("url", "")
        if url and matches_filter(title, loc, surge=surge):
            out.append({
                "external_id": f"rok:{j.get('id', hashlib.md5(url.encode()).hexdigest()[:12])}",
                "source": "RemoteOK",
                "company": j.get("company", "Unknown"),
                "title": title,
                "location": loc,
                "url": url,
                "desc": _clean_html(j.get("description", "")),
            })
    return out


def fetch_himalayas(surge: bool = False):
    out = []
    headers = {"User-Agent": "Mozilla/5.0 (JobScanner/1.0)"}
    r = requests.get("https://himalayas.app/jobs/api?limit=50", headers=headers, timeout=8)
    if r.status_code != 200:
        raise RuntimeError(f"HTTP {r.status_code}")
    for j in r.json().get("jobs", []):
        title = j.get("title", "")
        locs = j.get("locationRestrictions") or ["United States"]
        loc_str = ", ".join(locs) if isinstance(locs, list) else str(locs)
        loc = f"Remote - {loc_str}"
        url = j.get("applicationLink") or j.get("guid") or ""
        if url and matches_filter(title, loc):
            uid = hashlib.md5(url.encode()).hexdigest()[:12]
            out.append({
                "external_id": f"him:{uid}",
                "source": "Himalayas",
                "company": j.get("companyName", "Unknown"),
                "title": title,
                "location": loc,
                "url": url,
                "desc": _clean_html(j.get("description", "")),
            })
    return out


def fetch_themuse(surge: bool = False):
    out = []
    for page in (1, 2):
        r = requests.get(
            "https://www.themuse.com/api/public/jobs",
            params={"category": ["IT", "Software Engineering"], "location": "Flexible / Remote", "page": page},
            timeout=8,
        )
        if r.status_code != 200:
            continue
        for j in r.json().get("results", []):
            title = j.get("name", "")
            locs = [l.get("name", "") for l in (j.get("locations") or [])]
            loc = ", ".join(filter(None, locs)) or "Remote"
            url = (j.get("refs") or {}).get("landing_page", "")
            if url and matches_filter(title, loc, surge=surge):
                out.append({
                    "external_id": f"muse:{j['id']}",
                    "source": "TheMuse",
                    "company": (j.get("company") or {}).get("name", "Unknown"),
                    "title": title,
                    "location": loc,
                    "url": url,
                    "desc": _clean_html(j.get("contents", "")),
                })
    return out


# ---------------------------------------------------------------------------
# AI Batch Scoring (Ollama or Gemini)
# ---------------------------------------------------------------------------

def _call_llm(prompt: str) -> str:
    if LLM_BACKEND == "lmstudio":
        r = requests.post(
            LMSTUDIO_URL,
            json={
                "model": LMSTUDIO_MODEL,
                "messages": [{"role": "user", "content": prompt}],
                "temperature": 0,
            },
            timeout=240,
        )
        r.raise_for_status()
        return r.json()["choices"][0]["message"]["content"]
    if LLM_BACKEND == "gemini":
        # Instead of calling an API, we write the prompt to a file for the Agent to process.
        with open("/tmp/agent_score_request.json", "a") as f:
            f.write(json.dumps({"prompt": prompt}) + "\n")
        return "{}" # Return empty JSON so script continues
    if genai is not None and os.getenv("GEMINI_API_KEY"):
        client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
        resp = client.models.generate_content(
            model=GEMINI_MODEL,
            contents=prompt,
            config=types.GenerateContentConfig(response_mime_type="application/json"),
        )
        return resp.text or ""
    r = requests.post(
        OLLAMA_URL,
        json={
            "model": OLLAMA_MODEL,
            "prompt": prompt,
            "stream": False,
            "format": "json",
            "keep_alive": "5m",
            "options": {"temperature": 0, "num_ctx": 8192},
        },
        timeout=240,
    )
    r.raise_for_status()
    return r.json().get("response", "{}")

def score_batch(batch: list, resumes: dict, surge: bool = False) -> list:
    profile = load_profile()
    guardrails = load_master_guardrails()
    resume_block = "\n\n".join(f"[{name}]\n{txt[:550]}" for name, txt in resumes.items())
    jobs_block = "\n".join(
        f"{i}: {j['company']} | {j['title']} | {j['location']} | {j.get('desc', '')[:300]}"
        for i, j in enumerate(batch)
    )
    if surge:
        rubric = (
            f"Score each job 0-10 for FAST-HIRE / SURGE BRIDGE viability for candidate ({profile['summary']}). "
            "Do NOT penalize for being overqualified; prioritize quick-turnaround IT Support, Helpdesk, Deskside, "
            "Field Tech, NOC, or Technical Support roles paying >= $22/hr ($45K+/yr) when listed. "
            'Set "role_category" to "Surge / Quick-Hire".'
        )
    else:
        rubric = (
            f"Score each job 0-10 for candidate ({profile['summary']}). "
            '"role_category": one of ["Platform & SRE", "Security & SOC", "Deskside & Endpoint", "Workload & NOC"].'
        )
    prompt = f"""{rubric}

Guardrails from MASTER_RESUME.md (ALWAYS ENFORCE; score excluded roles 0-1):
{guardrails}

Return ONLY a JSON object {{"results": [...]}} with one item per job index 0..{len(batch)-1}:
  "idx": integer,
  "score": number 0-10,
  "best_resume": exact filename from Resumes,
  "role_category": string,
  "rationale": 1 short sentence noting fit, pay/speed if relevant, and any gap.

Resumes:
{resume_block}

Jobs:
{jobs_block}
"""
    default_resume = next(iter(resumes))
    try:
        raw = _call_llm(prompt)
        clean = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw.strip())
        parsed = json.loads(clean)
        items = parsed.get("results", parsed) if isinstance(parsed, dict) else parsed
        if not isinstance(items, list):
            raise ValueError("LLM response is not a list")
        by_idx = {}
        for pos, item in enumerate(items):
            if not isinstance(item, dict):
                continue
            try:
                idx = int(item.get("idx", pos))
            except (TypeError, ValueError):
                idx = pos
            if 0 <= idx < len(batch):
                by_idx[idx] = item
        normalized = []
        for i in range(len(batch)):
            res = by_idx.get(i)
            if res is None:
                continue
            try:
                sc = max(0.0, min(10.0, float(res.get("score", 0))))
            except (TypeError, ValueError):
                continue
            br = res.get("best_resume", "")
            br = br if br in resumes else default_resume
            rc = res.get("role_category", "")
            rc = "Surge / Quick-Hire" if surge else (rc if rc in VALID_ROLES else "Platform & SRE")
            normalized.append((i, {
                "score": sc,
                "best_resume": br,
                "role_category": rc,
                "rationale": str(res.get("rationale", ""))[:240],
            }))
        return normalized
    except Exception as exc:
        print(f"    [!] Batch scoring error ({exc}) â€” skipping batch so next scan retries", flush=True)
    return []


def fmt_eta(seconds: float) -> str:
    s = max(0, int(round(seconds)))
    m, s = divmod(s, 60)
    return f"{m}m {s:02d}s" if m else f"{s}s"


# ---------------------------------------------------------------------------
# Dashboard Generator (Static + Interactive Server Mode)
# ---------------------------------------------------------------------------
def _js(x) -> str:
    return json.dumps(x).replace("<", "\\u003c")


def _safe_url(u: str) -> str:
    u = (u or "").strip()
    return u if u.startswith(("http://", "https://")) else ""


def render_dashboard_html(conn, interactive: bool = False, banner: str = "", csrf_token: str = "") -> str:
    today = datetime.date.today().isoformat()
    candidate_name = load_profile()["name"]
    cur = conn.cursor()

    total_scanned = cur.execute("SELECT COUNT(*) FROM jobs").fetchone()[0]
    matched = cur.execute("SELECT COUNT(*) FROM jobs WHERE score IS NOT NULL AND score >= ? AND status != 'dismissed'", (MIN_DISPLAY_SCORE,)).fetchone()[0]
    applied = cur.execute("SELECT COUNT(*) FROM jobs WHERE status NOT IN ('scanned','dismissed')").fetchone()[0]
    replies = cur.execute("SELECT COUNT(*) FROM jobs WHERE status IN ('replied','recruiter_call','interview','offer','rejected')").fetchone()[0]
    recruiter_calls = cur.execute("SELECT COUNT(*) FROM jobs WHERE status IN ('recruiter_call','interview','offer')").fetchone()[0]
    interviews = cur.execute("SELECT COUNT(*) FROM jobs WHERE status IN ('interview','offer')").fetchone()[0]
    followups = cur.execute("SELECT COUNT(*) FROM events WHERE event_type = 'followup'").fetchone()[0]

    reply_pct = round((replies / applied * 100) if applied else 0, 1)

    cat_rows = cur.execute(
        "SELECT COALESCE(NULLIF(TRIM(role_category), ''), 'Other'), COUNT(*) FROM jobs WHERE status NOT IN ('scanned','dismissed') GROUP BY COALESCE(NULLIF(TRIM(role_category), ''), 'Other') ORDER BY COUNT(*) DESC"
    ).fetchall()
    cat_labels = [r[0] for r in cat_rows] or ["Platform & SRE", "Security & SOC", "Deskside & Endpoint", "Workload & NOC"]
    cat_counts = [r[1] for r in cat_rows] or [0, 0, 0, 0, 0]

    daily_apps = dict(cur.execute("SELECT applied_date, COUNT(*) FROM jobs WHERE applied_date IS NOT NULL AND status != 'dismissed' GROUP BY applied_date").fetchall())
    daily_fups = dict(cur.execute("SELECT event_date, COUNT(*) FROM events WHERE event_type='followup' GROUP BY event_date").fetchall())
    all_dates = sorted(set(daily_apps) | set(daily_fups))[-30:] or [today]
    apps_series = [daily_apps.get(d, 0) for d in all_dates]
    fups_series = [daily_fups.get(d, 0) for d in all_dates]

    candidates = cur.execute(
        """SELECT id, score, title, company, location, best_resume, status, url, role_category, rationale, posted_at
           FROM jobs
           WHERE status != 'dismissed' AND ((score IS NOT NULL AND score >= ?) OR status != 'scanned')
           ORDER BY COALESCE(score, -1) DESC, id DESC""",
        (MIN_DISPLAY_SCORE,),
    ).fetchall()
    top_jobs = [r for r in candidates if r[6] != "scanned" or is_allowed_location(r[4])][:500]

    def action_cell(jid: int) -> str:
        if not interactive:
            return ""
        return (
            f"<td class='actions'>"
            f"<a class='btn' href='/action?id={jid}&status=applied&t={csrf_token}'>Applied</a>"
            f"<a class='btn' href='/action?id={jid}&status=replied&t={csrf_token}'>Replied</a>"
            f"<a class='btn' href='/action?id={jid}&status=recruiter_call&t={csrf_token}'>Recruiter</a>"
            f"<a class='btn' href='/action?id={jid}&status=interview&t={csrf_token}'>Interview</a>"
            f"<a class='btn fup' href='/action?id={jid}&followup=1&t={csrf_token}'>+Follow-up</a>"
            f"<a class='btn dis' href='/action?id={jid}&status=dismissed&t={csrf_token}'>Dismiss</a>"
            f"</td>"
        )

    rows_html = "\n".join(
        f"<tr data-track='{html_lib.escape(r[8] or '')}' data-status='{html_lib.escape(r[6])}'>"
        f"<td>{r[0]}</td><td><b>{r[1] if r[1] is not None else 'â€”'}</b></td><td>"
        + (f"<a href='{html_lib.escape(_safe_url(r[7]))}' target='_blank' rel='noopener noreferrer'>{html_lib.escape(r[2])}</a>" if _safe_url(r[7]) else html_lib.escape(r[2]))
        + (f" <span class='badge' style='background:#134e4a;color:#99f6e4;margin-left:6px;'>Posted {html_lib.escape(r[10])}</span>" if len(r) > 10 and r[10] else "")
        + f"<div class='rat'>{html_lib.escape(r[9] or '')}</div></td>"
        + f"<td>{html_lib.escape(r[3])}</td><td>{html_lib.escape(r[4])}</td><td>{html_lib.escape(r[5])}</td>"
        + f"<td><span class='badge'>{html_lib.escape(r[6])}</span></td>{action_cell(r[0])}</tr>"
        for r in top_jobs
    )

    top_bar = ""
    if interactive:
        top_bar = (
            "<div style='float:right; display:flex; gap:8px;'>"
            "<a class='btn sync' href='/export-ky'>Export Weekly KY Log</a>"
            f"<a class='btn sync' href='/sync?t={csrf_token}'>Sync Gmail Now</a>"
            "</div>"
        )
    banner_html = f"<div class='banner'>{html_lib.escape(banner)}</div>" if banner else ""
    action_th = "<th>Quick Update</th>" if interactive else ""

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>{html_lib.escape(candidate_name)} â€” Job Search Telemetry ({today})</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.6/dist/chart.umd.min.js" crossorigin="anonymous"></script>
<style>
  body {{ background:#0d1520; color:#f0f4f8; font-family:system-ui,-apple-system,sans-serif; margin:0; padding:24px; line-height:1.5; }}
  .wrap {{ max-width:1440px; margin:0 auto; }}
  .eyebrow {{ color:#94a3b8; font-size:12px; letter-spacing:1.2px; text-transform:uppercase; }}
  h1 {{ margin:6px 0 6px; font-size:30px; }}
  .sub {{ color:#cbd5e1; margin-bottom:24px; font-size:14px; }}
  .banner {{ background:#132a2e; border:1px solid #14b8a6; color:#99f6e4; padding:10px 14px; border-radius:8px; margin-bottom:18px; font-size:14px; }}
  .kpis {{ display:grid; grid-template-columns:repeat(6,1fr); gap:14px; border-top:1px solid #223042; border-bottom:1px solid #223042; padding:18px 0; margin-bottom:28px; }}
  .kpi .num {{ font-size:32px; font-weight:700; color:#fff; }}
  .kpi .num.accent {{ color:#14b8a6; }}
  .kpi .lbl {{ font-size:13px; color:#a8b3c2; margin-top:4px; }}
  .grid {{ display:grid; grid-template-columns:1fr 1.4fr; gap:24px; margin-bottom:28px; }}
  .card {{ background:#111c2b; border:1px solid #223042; border-radius:10px; padding:20px; overflow-x:auto; }}
  h3 {{ margin:0 0 14px; font-size:17px; color:#f8fafc; }}
  .filters {{ display:flex; gap:10px; margin-bottom:16px; flex-wrap:wrap; }}
  .filters input, .filters select {{ background:#0d1520; color:#f0f4f8; border:1px solid #334861; border-radius:6px; padding:8px 12px; font-size:14px; }}
  .filters input {{ flex:1; min-width:220px; }}
  table {{ width:100%; border-collapse:collapse; font-size:14px; }}
  th, td {{ text-align:left; padding:14px 10px; border-bottom:1px solid #1f2d3d; vertical-align:top; }}
  th {{ color:#cbd5e1; font-weight:600; font-size:13px; text-transform:uppercase; letter-spacing:0.4px; }}
  td:nth-child(3) {{ min-width:280px; max-width:440px; }}
  td:nth-child(6) {{ max-width:210px; word-break:break-word; color:#cbd5e1; font-size:13px; }}
  a {{ color:#7dd3fc; text-decoration:none; font-weight:600; font-size:15px; }}
  a:hover {{ text-decoration:underline; }}
  .rat {{ color:#cbd5e1; font-size:13px; line-height:1.45; margin-top:6px; }}
  .badge {{ background:#1f2d3d; color:#e2e8f0; padding:4px 10px; border-radius:12px; font-size:12px; font-weight:500; white-space:nowrap; }}
  .actions {{ display:flex; flex-wrap:wrap; gap:5px; min-width:190px; max-width:220px; }}
  .btn {{ display:inline-block; background:#1c2b3a; color:#e2e8f0; padding:5px 9px; border-radius:6px; font-size:12px; font-weight:500; border:1px solid #334861; }}
  .btn:hover {{ background:#14b8a6; color:#0d1520; border-color:#14b8a6; text-decoration:none; }}
  .btn.fup {{ border-color:#7e22ce; color:#e9d5ff; }}
  .btn.dis {{ border-color:#991b1b; color:#fecaca; }}
  .btn.dis:hover {{ background:#ef4444; color:#fff; border-color:#ef4444; }}
  .btn.sync {{ background:#14b8a6; color:#0d1520; font-weight:600; padding:8px 14px; font-size:13px; border:none; }}
</style>
</head>
<body>
<div class="wrap">
  {top_bar}
  <div class="eyebrow">JOB SEARCH LOG Â· UPDATED {today}</div>
  <h1>{total_scanned} postings scanned, {matched} matches (â‰¥ {MIN_DISPLAY_SCORE:g}), {applied} applications</h1>
  <div class="sub">Filtered for Remote (U.S.) &amp; Cincinnati / Northern Kentucky Â· Score â‰¥ {MIN_DISPLAY_SCORE:g}/10</div>
  {banner_html}
  <div class="kpis">
    <div class="kpi"><div class="num">{total_scanned}</div><div class="lbl">postings scanned</div></div>
    <div class="kpi"><div class="num">{matched}</div><div class="lbl">score â‰¥ {MIN_DISPLAY_SCORE:g} matches</div></div>
    <div class="kpi"><div class="num">{applied}</div><div class="lbl">applications sent</div></div>
    <div class="kpi"><div class="num">{replies}</div><div class="lbl">replies ({reply_pct}%), {interviews} interviews</div></div>
    <div class="kpi"><div class="num accent">{recruiter_calls}</div><div class="lbl">recruiter conversations</div></div>
    <div class="kpi"><div class="num">{followups}</div><div class="lbl">follow-ups sent</div></div>
  </div>
  <div class="grid">
    <div class="card"><h3>Where I applied (by track)</h3><canvas id="catChart"></canvas></div>
    <div class="card"><h3>Applications and follow-ups per day (last 30 active days)</h3><canvas id="dailyChart"></canvas></div>
  </div>
  <div class="card">
    <h3>Qualifying Jobs (Score â‰¥ {MIN_DISPLAY_SCORE:g} Â· Remote U.S. or Cincinnati / NKY)</h3>
    <div class="filters">
      <input id="q" type="text" placeholder="Search company, role, location, resume, or rationale..." oninput="filterRows()">
      <select id="trackFilter" onchange="filterRows()">
        <option value="">All Tracks</option>
        <option>Platform &amp; SRE</option>
        <option>Security &amp; SOC</option>
        <option>Deskside &amp; Endpoint</option>
        <option>Workload &amp; NOC</option>
        <option>Surge / Quick-Hire</option>
      </select>
      <select id="statusFilter" onchange="filterRows()">
        <option value="">All Statuses</option>
        <option value="scanned">Not Applied (scanned)</option>
        <option value="applied">Applied</option>
        <option value="replied">Replied</option>
        <option value="recruiter_call">Recruiter Call</option>
        <option value="interview">Interview</option>
        <option value="rejected">Rejected</option>
      </select>
    </div>
    <table id="jobsTable"><thead><tr><th>ID</th><th>Score</th><th>Role &amp; Rationale</th><th>Company</th><th>Location</th><th>Best Resume</th><th>Status</th>{action_th}</tr></thead>
    <tbody>{rows_html}</tbody></table>
  </div>
</div>
<script>
function filterRows() {{
  const q = document.getElementById('q').value.toLowerCase();
  const trk = document.getElementById('trackFilter').value;
  const st = document.getElementById('statusFilter').value;
  document.querySelectorAll('#jobsTable tbody tr').forEach(tr => {{
    const txt = tr.innerText.toLowerCase();
    const okQ = !q || txt.includes(q);
    const okT = !trk || tr.dataset.track === trk;
    const okS = !st || tr.dataset.status === st;
    tr.style.display = (okQ && okT && okS) ? '' : 'none';
  }});
}}
new Chart(document.getElementById('catChart'), {{
  type: 'bar',
  data: {{ labels: {_js(cat_labels)}, datasets: [{{ data: {_js(cat_counts)}, backgroundColor: '#14b8a6' }}] }},
  options: {{ indexAxis: 'y', plugins: {{ legend: {{ display: false }} }}, scales: {{ x: {{ ticks: {{ color:'#8b949e' }} }}, y: {{ ticks: {{ color:'#e6edf3' }} }} }} }}
}});
new Chart(document.getElementById('dailyChart'), {{
  type: 'bar',
  data: {{
    labels: {_js(all_dates)},
    datasets: [
      {{ label: 'Applications', data: {_js(apps_series)}, backgroundColor: '#14b8a6' }},
      {{ label: 'Follow-ups', data: {_js(fups_series)}, backgroundColor: '#a855f7' }}
    ]
  }},
  options: {{ scales: {{ x: {{ stacked: true, ticks: {{ color:'#8b949e' }} }}, y: {{ stacked: true, ticks: {{ color:'#8b949e' }} }} }}, plugins: {{ legend: {{ labels: {{ color:'#e6edf3' }} }} }} }}
}});
</script>
</body></html>"""


def build_dashboard(conn):
    DASHBOARD_PATH.write_text(render_dashboard_html(conn, interactive=False), encoding="utf-8")
    print(f"[+] Dashboard written to {DASHBOARD_PATH.resolve()}", flush=True)


def serve_dashboard(conn):
    state = {"banner": ""}
    csrf_token = secrets.token_urlsafe(16)
    allowed_hosts = {f"127.0.0.1:{SERVE_PORT}", f"localhost:{SERVE_PORT}"}

    class Handler(BaseHTTPRequestHandler):
        def do_GET(self):
            if self.headers.get("Host") not in allowed_hosts:
                self.send_error(403)
                return
            parsed = urlparse(self.path)
            qs = parse_qs(parsed.query)
            if parsed.path == "/action":
                if qs.get("t", [""])[0] != csrf_token:
                    self.send_error(403)
                    return
                try:
                    jid = int(qs.get("id", [0])[0])
                except (TypeError, ValueError):
                    self.send_error(400)
                    return
                st = qs.get("status", [None])[0]
                if st is not None and st not in STATUS_RANK:
                    self.send_error(400)
                    return
                fup = qs.get("followup", ["0"])[0] == "1"
                if jid > 0:
                    update_job_status(conn, jid, status=st, followup=fup)
                    build_dashboard(conn)
                    state["banner"] = f"Updated job #{jid} ({st or 'follow-up logged'})."
                self.send_response(302)
                self.send_header("Location", "/")
                self.end_headers()
                return
            if parsed.path == "/sync":
                if qs.get("t", [""])[0] != csrf_token:
                    self.send_error(403)
                    return
                state["banner"] = sync_gmail(conn)
                build_dashboard(conn)
                self.send_response(302)
                self.send_header("Location", "/")
                self.end_headers()
                return
            if parsed.path == "/export-ky":
                csv_data = build_ky_export_csv(conn).encode("utf-8")
                fname = f"ky_weekly_export_{datetime.date.today().isoformat()}.csv"
                self.send_response(200)
                self.send_header("Content-Type", "text/csv; charset=utf-8")
                self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
                self.send_header("Content-Length", str(len(csv_data)))
                self.end_headers()
                self.wfile.write(csv_data)
                return

            body = render_dashboard_html(conn, interactive=True, banner=state["banner"], csrf_token=csrf_token).encode("utf-8")
            state["banner"] = ""
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, format, *args):
            pass

    url = f"http://127.0.0.1:{SERVE_PORT}"
    print(f"[+] Serving interactive dashboard at {url} (Press Ctrl+C to stop)...", flush=True)
    webbrowser.open(url)
    httpd = ThreadingHTTPServer(("127.0.0.1", SERVE_PORT), Handler)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n[+] Dashboard server stopped.", flush=True)
    finally:
        httpd.server_close()


# ---------------------------------------------------------------------------
# CLI Entrypoint
# ---------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--scan", action="store_true", help="Poll ATS boards (including Workday) and score new jobs")
    parser.add_argument("--surge", action="store_true", help="Scan & score fast-hire / bridge IT support roles (Helpdesk, Deskside, Field Tech)")
    parser.add_argument("--import", dest="import_csv", type=str, help="Import historical CSV into job_tracker.db")
    parser.add_argument("--export-ky", action="store_true", help="Export this week's KY Unemployment Log CSV")
    parser.add_argument("--cleanup", action="store_true", help="Deduplicate Gmail sync rows and clear fake scores in DB")
    parser.add_argument("--fix-wwr", action="store_true", help="Replace any stored WeWorkRemotely URLs with free links")
    parser.add_argument("--sync-gmail", action="store_true", help="Sync application/interview/reply status from Gmail")
    parser.add_argument("--serve", action="store_true", help="Launch interactive local dashboard server")
    parser.add_argument("--dashboard", action="store_true", help="Regenerate static HTML dashboard")
    parser.add_argument("--update", type=int, help="Job ID to update")
    parser.add_argument("--status", choices=["scanned", "applied", "replied", "recruiter_call", "interview", "offer", "rejected", "dismissed"])
    parser.add_argument("--followup", action="store_true", help="Log a follow-up event for --update job ID")
    args = parser.parse_args()

    conn = init_db()
    today = datetime.date.today().isoformat()

    if args.cleanup:
        cleanup_existing_db(conn)
        build_dashboard(conn)

    if args.fix_wwr:
        upgrade_paywalled_wwr_urls(conn)
        build_dashboard(conn)

    if args.import_csv:
        import_history_csv(conn, Path(args.import_csv))
        build_dashboard(conn)

    if args.export_ky:
        out_path = Path(f"ky_weekly_export_{today}.csv")
        out_path.write_text(build_ky_export_csv(conn), encoding="utf-8")
        print(f"[+] Exported weekly KY log to {out_path.resolve()}", flush=True)

    if args.sync_gmail:
        sync_gmail(conn)
        build_dashboard(conn)

    if args.scan or args.surge:
        upgrade_paywalled_wwr_urls(conn)
        resumes = load_resumes()
        raw_jobs = []
        print("[*] Polling 11 job sources...", flush=True)

        def _run_fetcher(label, fn):
            try:
                res = fn()
                raw_jobs.extend(res)
                return len(res)
            except Exception as exc:
                print(f"    [!] {label} error: {exc}", flush=True)
                return 0

        gh_n = sum(_run_fetcher(f"Greenhouse/{c}", lambda c=c: fetch_greenhouse(c, surge=args.surge)) for c in GREENHOUSE_COMPANIES)
        lv_n = sum(_run_fetcher(f"Lever/{c}", lambda c=c: fetch_lever(c, surge=args.surge)) for c in LEVER_COMPANIES)
        ab_n = sum(_run_fetcher(f"Ashby/{c}", lambda c=c: fetch_ashby(c, surge=args.surge)) for c in ASHBY_COMPANIES)
        wd_n = sum(_run_fetcher(f"Workday/{n}", lambda n=n, t=t, w=w, s=s: fetch_workday(n, t, w, s, surge=args.surge)) for n, t, w, s in WORKDAY_SITES)
        sr_n = sum(_run_fetcher(f"SmartRecruiters/{c}", lambda c=c: fetch_smartrecruiters(c, surge=args.surge)) for c in SMARTRECRUITERS_COMPANIES)
        rem_n = _run_fetcher("Remotive", lambda: fetch_remotive(surge=args.surge))
        job_n = _run_fetcher("Jobicy", lambda: fetch_jobicy(surge=args.surge))
        wwr_n = _run_fetcher("WWR->Direct", lambda: fetch_weworkremotely(conn, surge=args.surge))
        rok_n = _run_fetcher("RemoteOK", lambda: fetch_remoteok(surge=args.surge))
        him_n = _run_fetcher("Himalayas", lambda: fetch_himalayas(surge=args.surge))
        muse_n = _run_fetcher("TheMuse", lambda: fetch_themuse(surge=args.surge))
        print(
            f"[*] Source counts: GH={gh_n}, Lever={lv_n}, Ashby={ab_n}, WD={wd_n}, SR={sr_n}, "
            f"Remotive={rem_n}, Jobicy={job_n}, WWR={wwr_n}, RemoteOK={rok_n}, Himalayas={him_n}, TheMuse={muse_n}",
            flush=True,
        )

        def _norm_key(comp, title):
            return (
                re.sub(r"[^a-z0-9]+", "", (comp or "").lower()),
                re.sub(r"[^a-z0-9]+", "", (title or "").lower()),
            )

        def _norm_url(u):
            pu = urlparse((u or "").strip())
            return f"{pu.netloc.lower()}{pu.path.rstrip('/').lower()}" if pu.netloc else ""

        existing_keys = set()
        existing_urls = set()
        for ec, et, eu in conn.execute("SELECT company, title, url FROM jobs").fetchall():
            existing_keys.add(_norm_key(ec, et))
            nu = _norm_url(eu)
            if nu and "google.com" not in nu:
                existing_urls.add(nu)

        seen_ext = set()
        new_jobs = []
        for j in raw_jobs:
            eid = j["external_id"]
            nk = _norm_key(j["company"], j["title"])
            nu = _norm_url(j["url"])
            if eid in seen_ext or nk in existing_keys or (nu and nu in existing_urls):
                continue
            seen_ext.add(eid)
            existing_keys.add(nk)
            if nu and "google.com" not in nu:
                existing_urls.add(nu)
            if not conn.execute("SELECT 1 FROM jobs WHERE external_id=?", (eid,)).fetchone():
                new_jobs.append(j)
        model_name = GEMINI_MODEL if LLM_BACKEND == "gemini" else OLLAMA_MODEL
        total = len(new_jobs)
        print(f"[*] Found {len(raw_jobs)} filtered postings ({total} new). Batch-scoring ({BATCH_SIZE}/call) via {LLM_BACKEND} ({model_name})...", flush=True)

        t_start = time.time()
        done = 0
        for start in range(0, total, BATCH_SIZE):
            batch = new_jobs[start:start + BATCH_SIZE]
            scored = score_batch(batch, resumes, surge=args.surge)
            for idx, res in scored:
                job = batch[idx]
                conn.execute(
                    """INSERT OR IGNORE INTO jobs (external_id, source, company, title, location, url, score, best_resume, role_category, rationale, status, scanned_date, last_updated, posted_at)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'scanned', ?, ?, ?)""",
                    (
                        job["external_id"], job["source"], job["company"], job["title"],
                        job["location"], job["url"], res["score"],
                        res["best_resume"], res["role_category"],
                        res["rationale"], today, today, job.get("posted_at", ""),
                    ),
                )
            conn.commit()
            done += len(batch)
            elapsed = time.time() - t_start
            eta = (elapsed / done) * (total - done) if done else 0
            print(f"[{done}/{total}] ({int(done / total * 100)}%) | Elapsed: {fmt_eta(elapsed)} | ETA: {fmt_eta(eta)}", flush=True)

        print(f"[+] Added {total} newly scored jobs in {fmt_eta(time.time() - t_start)}.", flush=True)
        build_dashboard(conn)

    if args.update is not None:
        update_job_status(conn, args.update, status=args.status, followup=args.followup)
        print(f"[+] Updated job ID {args.update}.", flush=True)
        build_dashboard(conn)

    if args.serve:
        serve_dashboard(conn)
    elif args.dashboard or not (args.scan or args.update is not None or args.import_csv or args.sync_gmail or args.export_ky or args.cleanup or args.fix_wwr or args.surge):
        build_dashboard(conn)


if __name__ == "__main__":
    main()