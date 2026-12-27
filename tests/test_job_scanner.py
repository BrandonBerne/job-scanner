from unittest.mock import patch
import sqlite3
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import job_scanner_dashboard as j


class TestJobScanner(unittest.TestCase):
    def setUp(self):
        self.conn = sqlite3.connect(":memory:")
        self.conn.execute("""
            CREATE TABLE jobs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                external_id TEXT UNIQUE, source TEXT, company TEXT, title TEXT,
                location TEXT, url TEXT, score REAL, best_resume TEXT,
                role_category TEXT, rationale TEXT, status TEXT DEFAULT 'scanned',
                scanned_date TEXT, applied_date TEXT, last_updated TEXT,
            posted_at TEXT
            )
        """)
        self.conn.execute("""
            CREATE TABLE events (
                id INTEGER PRIMARY KEY AUTOINCREMENT, job_id INTEGER,
                event_type TEXT, event_date TEXT, notes TEXT
            )
        """)

    def test_location_filter(self):
        self.assertTrue(j.is_allowed_location("Remote - United States"))
        self.assertTrue(j.is_allowed_location("Remote - Milwaukee, WI"))
        self.assertTrue(j.is_allowed_location("Remote - New Mexico"))
        self.assertTrue(j.is_allowed_location("Bellevue, KY"))
        self.assertTrue(j.is_allowed_location("Cincinnati, OH"))
        self.assertFalse(j.is_allowed_location("Remote - Colombia"))
        self.assertFalse(j.is_allowed_location("Remote - Anywhere in the World"))
        self.assertFalse(j.is_allowed_location("Remote (California, Washington, and Oregon Only)"))
        self.assertFalse(j.is_allowed_location("Remote - US: Select locations"))
        self.assertFalse(j.is_allowed_location("Bellevue, WA"))

    def test_title_filter_exclusions(self):
        self.assertTrue(j.matches_filter("Site Reliability Engineer", "Remote - US"))
        self.assertTrue(j.matches_filter("Technical Support Engineer", "Remote - US"))
        self.assertFalse(j.matches_filter("Sales Specialist - Data & AI Security", "Remote - US"))
        self.assertFalse(j.matches_filter("Senior Director, Site Reliability Engineering", "Remote - US"))
        self.assertFalse(j.matches_filter("Senior Design Systems Engineer", "Remote - US"))
        self.assertFalse(j.matches_filter("Retail Support Specialist", "Remote - US"))
        self.assertFalse(j.matches_filter("Principal Security GRC Manager, Legal Assurance", "Remote - US"))

    def test_no_status_downgrade(self):
        self.conn.execute(
            "INSERT INTO jobs (external_id, company, title, location, score, status) VALUES ('1', 'Acme', 'SRE', 'Remote', 9.0, 'interview')"
        )
        changed = j.update_job_status(self.conn, 1, status="applied")
        self.assertFalse(changed)
        self.assertEqual(self.conn.execute("SELECT status FROM jobs WHERE id=1").fetchone()[0], "interview")

    def test_cleanup_dedupes_gmail_and_clears_fake_scores(self):
        self.conn.execute(
            "INSERT INTO jobs (external_id, source, company, title, score, role_category, status) VALUES ('g1', 'Gmail Sync', 'Shristi', 'Interview Prep :: Ford :: 332365', 8.0, '', 'interview')"
        )
        self.conn.execute(
            "INSERT INTO jobs (external_id, source, company, title, score, role_category, status) VALUES ('g2', 'Gmail Sync', 'Shristi', 'RE: Interview Prep :: Ford :: 332365', 8.0, '', 'interview')"
        )
        self.conn.execute(
            "INSERT INTO jobs (external_id, source, company, title, score, role_category, status) VALUES ('g3', 'Gmail Sync', 'Brandon Berne', 'Re: Interview', 8.0, '', 'interview')"
        )
        with patch.object(j, "load_profile", return_value={"name": "Brandon Berne"}):
            j.cleanup_existing_db(self.conn)
        rows = self.conn.execute("SELECT id, score, role_category FROM jobs").fetchall()
        self.assertEqual(len(rows), 1)
        self.assertIsNone(rows[0][1])
        self.assertEqual(rows[0][2], "Platform & SRE")



    def test_surge_mode_filter(self):
        self.assertTrue(j.matches_filter("IT Helpdesk Technician", "Remote - US", surge=True))
        self.assertTrue(j.matches_filter("Field Service Technician", "Cincinnati, OH", surge=True))
        self.assertFalse(j.matches_filter("Sales Specialist", "Remote - US", surge=True))
        html = j.render_dashboard_html(self.conn)
        self.assertIn("Surge / Quick-Hire", html)

if __name__ == "__main__":
    unittest.main()
