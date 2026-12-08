"""Unit & integration tests for @svkm.ac.in auth, one-time approval, IST audit logs, and tool comments."""

import os
import sys
import tempfile
import unittest
from datetime import datetime, timedelta, timezone

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from Modules.Auth import auth, db  # noqa: E402


class TestAuthAuditAndComments(unittest.TestCase):
    def setUp(self):
        self._tmp_dir = tempfile.TemporaryDirectory()
        self._db_path = os.path.join(self._tmp_dir.name, "test_suite.db")
        db._TEST_BACKEND_OVERRIDE = db._SQLiteBackend(self._db_path)
        db.ensure_admin_user()

    def tearDown(self):
        try:
            db._TEST_BACKEND_OVERRIDE._conn.close()
        except Exception:
            pass
        db._TEST_BACKEND_OVERRIDE = None
        self._tmp_dir.cleanup()

    def test_svkm_email_validation(self):
        ok, norm = db.normalize_and_validate_svkm_email("  Ajay.Shelar@SVKM.AC.IN ")
        self.assertTrue(ok)
        self.assertEqual(norm, "ajay.shelar@svkm.ac.in")

        for bad in [
            "",
            "user@gmail.com",
            "user@svkm.ac.in.evil.com",
            "svkm.ac.in",
            "no-at-sign",
            "bad space@svkm.ac.in",
        ]:
            ok_bad, _ = db.normalize_and_validate_svkm_email(bad)
            self.assertFalse(ok_bad, f"Expected rejection for {bad!r}")

    def test_password_hashing_and_verification(self):
        hashed = db.hash_password("MySecurePass@2026")
        self.assertTrue(hashed.startswith("pbkdf2_sha256$"))
        self.assertTrue(db.verify_password_hash("MySecurePass@2026", hashed))
        self.assertFalse(db.verify_password_hash("WrongPass", hashed))
        self.assertFalse(db.verify_password_hash("", hashed))

    def test_admin_auto_bootstrap(self):
        admin_email = db.get_admin_email()
        self.assertEqual(admin_email, "ajay.shelar@svkm.ac.in")
        admin = db.get_user(admin_email)
        self.assertIsNotNone(admin)
        self.assertEqual(admin["role"], "admin")
        self.assertEqual(admin["status"], "approved")

        # Primary admin cannot be revoked
        ok, _ = db.update_user_status(admin_email, "revoked", admin_email)
        self.assertFalse(ok)

    def test_single_time_approval_and_subsequent_logins(self):
        # 1. Request access
        ok, msg = db.create_user_request("faculty.member@svkm.ac.in", "FacultyPass123")
        self.assertTrue(ok, msg)
        self.assertEqual(db.get_pending_user_count(), 1)

        # 2. Cannot sign in while pending
        ok_login, msg_login, _ = auth.authenticate_user("faculty.member@svkm.ac.in", "FacultyPass123")
        self.assertFalse(ok_login)
        self.assertIn("approval", msg_login.lower())

        # 3. Admin approves once
        ok_app, _ = db.update_user_status(
            "faculty.member@svkm.ac.in", "approved", "ajay.shelar@svkm.ac.in"
        )
        self.assertTrue(ok_app)
        self.assertEqual(db.get_pending_user_count(), 0)

        # 4. Subsequent logins work repeatedly without needing approval again
        for _ in range(3):
            ok_s, _, u = auth.authenticate_user("faculty.member@svkm.ac.in", "FacultyPass123")
            self.assertTrue(ok_s)
            self.assertEqual(u["status"], "approved")

        # 5. Admin revokes -> login blocked
        ok_rev, _ = db.update_user_status(
            "faculty.member@svkm.ac.in", "revoked", "ajay.shelar@svkm.ac.in"
        )
        self.assertTrue(ok_rev)
        ok_blocked, _, _ = auth.authenticate_user("faculty.member@svkm.ac.in", "FacultyPass123")
        self.assertFalse(ok_blocked)

        logs = db.list_login_logs(limit=20)
        events = [l["event_type"] for l in logs]
        self.assertIn("blocked_pending", events)
        self.assertIn("blocked_revoked", events)

    def test_ist_formatting(self):
        date_s, time_s = db.format_ist("2026-12-08T06:30:00+00:00")
        self.assertEqual(date_s, "08-Dec-2026")
        self.assertEqual(time_s, "12:00:00 PM IST")

    def test_tool_usage_logging(self):
        log_id = db.record_tool_entry(
            session_id="sess-123",
            user_email="user1@svkm.ac.in",
            tool_name="Gracing Checker",
        )
        self.assertTrue(log_id)
        db.touch_tool_activity(log_id)
        rows = db.list_tool_usage_logs(limit=10)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["tool_name"], "Gracing Checker")
        self.assertEqual(rows[0]["user_email"], "user1@svkm.ac.in")

    def test_per_tool_comments_lifecycle(self):
        ok1, _ = db.add_tool_comment(
            tool_name="Merge Files",
            user_email="user1@svkm.ac.in",
            comment_text="Empty Excel sheet throws error.",
            comment_type="Issue / Bug",
        )
        self.assertTrue(ok1)

        ok2, _ = db.add_tool_comment(
            tool_name="Gracing Checker",
            user_email="user2@svkm.ac.in",
            comment_text="Works well for Sem III.",
            comment_type="General",
        )
        self.assertTrue(ok2)

        merge_comments = db.list_tool_comments(tool_name="Merge Files")
        self.assertEqual(len(merge_comments), 1)
        self.assertEqual(merge_comments[0]["status"], "open")

        open_c, total_c = db.get_tool_comment_counts("Merge Files")
        self.assertEqual((open_c, total_c), (1, 1))

        db.update_tool_comment_status(merge_comments[0]["id"], "resolved", "Fixed in latest release")
        open_c2, total_c2 = db.get_tool_comment_counts("Merge Files")
        self.assertEqual((open_c2, total_c2), (0, 1))
        updated = db.list_tool_comments(tool_name="Merge Files")[0]
        self.assertEqual(updated["admin_note"], "Fixed in latest release")
        self.assertIsNotNone(updated["resolved_at"])

    def test_login_log_retention_and_purge(self):
        # Default is 180 days
        self.assertEqual(db.get_login_log_retention_days(), 180)

        now = datetime.now(timezone.utc)
        old_iso = (now - timedelta(days=185)).isoformat(timespec="seconds")
        edge_iso = (now - timedelta(days=179)).isoformat(timespec="seconds")
        recent_iso = (now - timedelta(days=5)).isoformat(timespec="seconds")

        backend = db.get_backend()
        backend.add_login_log({"user_email": "a@svkm.ac.in", "event_type": "login_success", "logged_at": old_iso})
        backend.add_login_log({"user_email": "b@svkm.ac.in", "event_type": "login_success", "logged_at": edge_iso})
        backend.add_login_log({"user_email": "c@svkm.ac.in", "event_type": "login_success", "logged_at": recent_iso})

        # list_login_logs filters to 180 days automatically
        visible = db.list_login_logs(limit=50)
        self.assertEqual({r["user_email"] for r in visible}, {"b@svkm.ac.in", "c@svkm.ac.in"})

        # Purge removes old record
        deleted = db.purge_old_login_logs()
        self.assertEqual(deleted, 1)
        all_remaining = db.list_login_logs(limit=50, retention_days=0)
        self.assertEqual({r["user_email"] for r in all_remaining}, {"b@svkm.ac.in", "c@svkm.ac.in"})

        # Admin changes retention to 30 days and purges again
        ok, _ = db.set_login_log_retention_days(30)
        self.assertTrue(ok)
        self.assertEqual(db.get_login_log_retention_days(), 30)
        deleted_30 = db.purge_old_login_logs()
        self.assertEqual(deleted_30, 1)
        self.assertEqual(len(db.list_login_logs(limit=50)), 1)

        # Manual delete all
        deleted_all = db.delete_all_login_logs()
        self.assertEqual(deleted_all, 1)
        self.assertEqual(len(db.list_login_logs(limit=50)), 0)

    def test_tool_usage_actions_and_clear(self):
        log_id = db.record_tool_entry(
            session_id="sess-999",
            user_email="user1@svkm.ac.in",
            tool_name="Merge Files",
            actions="file_upload",
        )
        db.touch_tool_activity(log_id, actions="file_upload, download")
        rows = db.list_tool_usage_logs(limit=10)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["actions"], "file_upload, download")

        cleared = db.delete_all_tool_usage_logs()
        self.assertEqual(cleared, 1)
        self.assertEqual(len(db.list_tool_usage_logs(limit=10)), 0)


if __name__ == "__main__":
    unittest.main()
