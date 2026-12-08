"""
==================================================
PERSISTENT STORAGE & AUDIT LAYER - SVKM EXAM SUITE
==================================================
Supports Firebase Cloud Firestore (Free Spark Plan) for Streamlit Community
Cloud persistence, with an automatic local SQLite fallback when [firebase]
secrets are not configured.
"""

from __future__ import annotations

import hashlib
import hmac
import json
import os
import re
import sqlite3
import threading
from datetime import datetime, timedelta, timezone
from typing import Any, Dict, List, Optional, Tuple

import streamlit as st

DEFAULT_ADMIN_EMAIL = "ajay.shelar@svkm.ac.in"
SVKM_EMAIL_RE = re.compile(r"^[a-z0-9._%+-]+@svkm\.ac\.in$")
IST_TZ = timezone(timedelta(hours=5, minutes=30))
PBKDF2_ITERATIONS = 260_000
DEFAULT_LOGIN_LOG_RETENTION_DAYS = 180
MIN_RETENTION_DAYS = 1
MAX_RETENTION_DAYS = 3650

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
DEFAULT_SQLITE_PATH = os.path.join(PROJECT_ROOT, "data", "exam_suite.db")

_TEST_BACKEND_OVERRIDE: Any = None


# --------------------
# Time & Email Helpers
# --------------------
def utc_now_iso() -> str:
    """Returns current UTC timestamp in ISO-8601 format."""
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def format_ist(iso_utc: Optional[str]) -> Tuple[str, str]:
    """Converts a UTC ISO timestamp string to IST (date_str, time_str)."""
    if not iso_utc:
        return "-", "-"
    try:
        dt = datetime.fromisoformat(str(iso_utc).replace("Z", "+00:00"))
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        ist_dt = dt.astimezone(IST_TZ)
        return ist_dt.strftime("%d-%b-%Y"), ist_dt.strftime("%I:%M:%S %p IST")
    except Exception:
        return str(iso_utc), "-"


def format_ist_full(iso_utc: Optional[str]) -> str:
    """Returns combined IST date and time string."""
    d, t = format_ist(iso_utc)
    if d == "-":
        return "-"
    return f"{d} {t}"


def normalize_and_validate_svkm_email(raw_email: str) -> Tuple[bool, str]:
    """Validates that an email is a valid @svkm.ac.in address and returns normalized lowercase email."""
    email = (raw_email or "").strip().lower()
    if not SVKM_EMAIL_RE.match(email):
        return False, "Only official @svkm.ac.in email IDs (e.g. name@svkm.ac.in) are allowed."
    return True, email


def derive_name_from_email(email: str) -> str:
    """Derives a clean display label from an @svkm.ac.in email prefix."""
    local_part = (email or "").split("@")[0]
    parts = [p for p in re.split(r"[._-]+", local_part) if p]
    if not parts:
        return email
    return " ".join(p.capitalize() for p in parts)


# --------------------
# Password Hashing
# --------------------
def hash_password(password: str) -> str:
    """Hashes a password using PBKDF2-HMAC-SHA256 with a random 16-byte salt."""
    salt = os.urandom(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, PBKDF2_ITERATIONS)
    return f"pbkdf2_sha256${PBKDF2_ITERATIONS}${salt.hex()}${dk.hex()}"


def verify_password_hash(password: str, stored_hash: str) -> bool:
    """Verifies a plaintext password against a stored PBKDF2 hash in constant time."""
    if not password or not stored_hash:
        return False
    try:
        algo, iter_str, salt_hex, hash_hex = stored_hash.split("$", 3)
        if algo != "pbkdf2_sha256":
            return False
        iterations = int(iter_str)
        salt = bytes.fromhex(salt_hex)
        expected = bytes.fromhex(hash_hex)
        computed = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, iterations)
        return hmac.compare_digest(computed, expected)
    except Exception:
        return False


# --------------------
# Secrets Helpers
# --------------------
def _safe_get_secret_section(section: str) -> Optional[Dict[str, Any]]:
    """Safely reads a section from st.secrets without raising if secrets.toml is absent."""
    try:
        if section in st.secrets:
            return dict(st.secrets[section])
    except Exception:
        return None
    return None


def get_admin_email() -> str:
    """Returns configured primary admin @svkm.ac.in email."""
    auth_sec = _safe_get_secret_section("auth")
    if auth_sec and auth_sec.get("admin_email"):
        ok, norm = normalize_and_validate_svkm_email(str(auth_sec["admin_email"]))
        if ok:
            return norm
    return DEFAULT_ADMIN_EMAIL


def _get_admin_bootstrap_password() -> str:
    """Returns initial admin password from st.secrets for first-time admin bootstrap."""
    auth_sec = _safe_get_secret_section("auth")
    if auth_sec:
        if auth_sec.get("admin_password"):
            return str(auth_sec["admin_password"]).strip()
        if auth_sec.get("password"):
            return str(auth_sec["password"]).strip()
    return "Exam@111"


def get_firebase_credentials_dict() -> Optional[Dict[str, Any]]:
    """Parses Firebase service account credentials from st.secrets['firebase'] if present."""
    fb_sec = _safe_get_secret_section("firebase")
    if not fb_sec:
        return None

    if fb_sec.get("service_account_json"):
        raw_json = str(fb_sec["service_account_json"]).strip()
        creds = json.loads(raw_json, strict=False)
    else:
        creds = {k: v for k, v in fb_sec.items()}

    if not creds.get("project_id") or not creds.get("private_key") or not creds.get("client_email"):
        return None

    creds["private_key"] = str(creds["private_key"]).replace("\\n", "\n")
    return creds


# --------------------
# Storage Backends
# --------------------
class _FirestoreBackend:
    """Firebase Cloud Firestore persistence backend."""

    is_cloud = True
    backend_name = "Firebase Cloud Firestore"

    def __init__(self, creds_dict: Dict[str, Any]):
        import firebase_admin
        from firebase_admin import credentials, firestore

        if not firebase_admin._apps:
            cred = credentials.Certificate(creds_dict)
            firebase_admin.initialize_app(cred)

        self._firestore = firestore
        self._db = firestore.client()

    @staticmethod
    def _field_filter(field: str, op: str, value: Any):
        try:
            from google.cloud.firestore_v1.base_query import FieldFilter
            return FieldFilter(field, op, value)
        except Exception:
            return None

    def get_user(self, email: str) -> Optional[Dict[str, Any]]:
        doc = self._db.collection("users").document(email).get()
        if not doc.exists:
            return None
        data = doc.to_dict() or {}
        data.setdefault("email", doc.id)
        return data

    def upsert_user(self, user: Dict[str, Any]) -> None:
        self._db.collection("users").document(user["email"]).set(user)

    def update_user_fields(self, email: str, fields: Dict[str, Any]) -> None:
        self._db.collection("users").document(email).update(fields)

    def list_users(self) -> List[Dict[str, Any]]:
        docs = self._db.collection("users").stream()
        rows = []
        for doc in docs:
            d = doc.to_dict() or {}
            d.setdefault("email", doc.id)
            rows.append(d)
        rows.sort(key=lambda r: r.get("created_at", ""), reverse=True)
        return rows

    def add_login_log(self, entry: Dict[str, Any]) -> str:
        _, doc_ref = self._db.collection("login_logs").add(entry)
        return str(doc_ref.id)

    def list_login_logs(
        self, limit: int = 500, min_logged_at: Optional[str] = None
    ) -> List[Dict[str, Any]]:
        col = self._db.collection("login_logs")
        if min_logged_at:
            flt = self._field_filter("logged_at", ">=", min_logged_at)
            query = (
                col.where(filter=flt) if flt is not None else col.where("logged_at", ">=", min_logged_at)
            ).order_by("logged_at", direction=self._firestore.Query.DESCENDING).limit(limit)
        else:
            query = col.order_by("logged_at", direction=self._firestore.Query.DESCENDING).limit(limit)
        rows = []
        for doc in query.stream():
            d = doc.to_dict() or {}
            d["id"] = doc.id
            rows.append(d)
        return rows

    def _delete_query_in_batches(self, query_factory, batch_size: int = 400) -> int:
        total_deleted = 0
        while True:
            docs = list(query_factory(batch_size).stream())
            if not docs:
                break
            batch = self._db.batch()
            for doc in docs:
                batch.delete(doc.reference)
            batch.commit()
            total_deleted += len(docs)
            if len(docs) < batch_size:
                break
        return total_deleted

    def delete_login_logs_before(self, cutoff_iso: str) -> int:
        col = self._db.collection("login_logs")

        def _q(bs: int):
            flt = self._field_filter("logged_at", "<", cutoff_iso)
            base = col.where(filter=flt) if flt is not None else col.where("logged_at", "<", cutoff_iso)
            return base.limit(bs)

        return self._delete_query_in_batches(_q)

    def delete_all_login_logs(self) -> int:
        col = self._db.collection("login_logs")
        return self._delete_query_in_batches(lambda bs: col.limit(bs))

    def delete_all_tool_usage_logs(self) -> int:
        col = self._db.collection("tool_usage_logs")
        return self._delete_query_in_batches(lambda bs: col.limit(bs))

    def get_setting(self, key: str) -> Optional[Dict[str, Any]]:
        doc = self._db.collection("app_settings").document(key).get()
        return (doc.to_dict() or {}) if doc.exists else None

    def set_setting(self, key: str, data: Dict[str, Any]) -> None:
        self._db.collection("app_settings").document(key).set(data, merge=True)

    def add_tool_usage_log(self, entry: Dict[str, Any]) -> str:
        _, doc_ref = self._db.collection("tool_usage_logs").add(entry)
        return str(doc_ref.id)

    def update_tool_usage_activity(
        self, log_id: str, last_active_at: str, actions: Optional[str] = None
    ) -> None:
        fields: Dict[str, Any] = {"last_active_at": last_active_at}
        if actions is not None:
            fields["actions"] = actions
        self._db.collection("tool_usage_logs").document(str(log_id)).update(fields)

    def list_tool_usage_logs(self, limit: int = 500) -> List[Dict[str, Any]]:
        query = (
            self._db.collection("tool_usage_logs")
            .order_by("entered_at", direction=self._firestore.Query.DESCENDING)
            .limit(limit)
        )
        rows = []
        for doc in query.stream():
            d = doc.to_dict() or {}
            d["id"] = doc.id
            rows.append(d)
        return rows

    def add_tool_comment(self, entry: Dict[str, Any]) -> str:
        _, doc_ref = self._db.collection("tool_comments").add(entry)
        return str(doc_ref.id)

    def list_tool_comments(
        self, tool_name: Optional[str] = None, limit: int = 500
    ) -> List[Dict[str, Any]]:
        col = self._db.collection("tool_comments")
        if tool_name:
            flt = self._field_filter("tool_name", "==", tool_name)
            query = col.where(filter=flt) if flt is not None else col.where("tool_name", "==", tool_name)
            docs = query.stream()
        else:
            docs = (
                col.order_by("created_at", direction=self._firestore.Query.DESCENDING)
                .limit(limit)
                .stream()
            )
        rows = []
        for doc in docs:
            d = doc.to_dict() or {}
            d["id"] = doc.id
            rows.append(d)
        rows.sort(key=lambda r: r.get("created_at", ""), reverse=True)
        return rows[:limit]

    def update_tool_comment(self, comment_id: str, fields: Dict[str, Any]) -> None:
        self._db.collection("tool_comments").document(str(comment_id)).update(fields)


class _SQLiteBackend:
    """Local SQLite persistence fallback when [firebase] secrets are omitted."""

    is_cloud = False
    backend_name = "Local SQLite (Fallback)"

    def __init__(self, db_path: str):
        os.makedirs(os.path.dirname(db_path), exist_ok=True)
        self._lock = threading.Lock()
        self._conn = sqlite3.connect(db_path, check_same_thread=False)
        self._conn.row_factory = sqlite3.Row
        with self._lock:
            self._conn.execute("PRAGMA journal_mode=WAL;")
            self._conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS users (
                    email TEXT PRIMARY KEY,
                    full_name TEXT NOT NULL,
                    department TEXT NOT NULL DEFAULT '',
                    password_hash TEXT NOT NULL,
                    role TEXT NOT NULL DEFAULT 'user',
                    status TEXT NOT NULL DEFAULT 'pending',
                    created_at TEXT NOT NULL,
                    approved_by TEXT,
                    approved_at TEXT,
                    last_login_at TEXT
                );

                CREATE TABLE IF NOT EXISTS login_logs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    user_email TEXT NOT NULL,
                    user_name TEXT NOT NULL DEFAULT '',
                    event_type TEXT NOT NULL,
                    logged_at TEXT NOT NULL,
                    session_id TEXT NOT NULL DEFAULT '',
                    details TEXT NOT NULL DEFAULT ''
                );

                CREATE TABLE IF NOT EXISTS tool_usage_logs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    session_id TEXT NOT NULL,
                    user_email TEXT NOT NULL,
                    user_name TEXT NOT NULL DEFAULT '',
                    tool_name TEXT NOT NULL,
                    actions TEXT NOT NULL DEFAULT '',
                    entered_at TEXT NOT NULL,
                    last_active_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS app_settings (
                    key TEXT PRIMARY KEY,
                    value_json TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS tool_comments (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    tool_name TEXT NOT NULL,
                    user_email TEXT NOT NULL,
                    user_name TEXT NOT NULL DEFAULT '',
                    comment_type TEXT NOT NULL DEFAULT 'Issue / Bug',
                    comment_text TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT 'open',
                    admin_note TEXT NOT NULL DEFAULT '',
                    created_at TEXT NOT NULL,
                    resolved_at TEXT
                );
                """
            )
            self._conn.commit()
            cols = {
                r["name"]
                for r in self._conn.execute("PRAGMA table_info(tool_usage_logs)").fetchall()
            }
            if "actions" not in cols:
                self._conn.execute(
                    "ALTER TABLE tool_usage_logs ADD COLUMN actions TEXT NOT NULL DEFAULT ''"
                )
                self._conn.commit()

    def get_user(self, email: str) -> Optional[Dict[str, Any]]:
        with self._lock:
            row = self._conn.execute("SELECT * FROM users WHERE email = ?", (email,)).fetchone()
            return dict(row) if row else None

    def upsert_user(self, user: Dict[str, Any]) -> None:
        with self._lock:
            self._conn.execute(
                """
                INSERT INTO users (
                    email, full_name, department, password_hash, role, status,
                    created_at, approved_by, approved_at, last_login_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(email) DO UPDATE SET
                    full_name=excluded.full_name,
                    department=excluded.department,
                    password_hash=excluded.password_hash,
                    role=excluded.role,
                    status=excluded.status,
                    approved_by=excluded.approved_by,
                    approved_at=excluded.approved_at,
                    last_login_at=excluded.last_login_at
                """,
                (
                    user["email"],
                    user.get("full_name", derive_name_from_email(user["email"])),
                    user.get("department", ""),
                    user["password_hash"],
                    user.get("role", "user"),
                    user.get("status", "pending"),
                    user.get("created_at", utc_now_iso()),
                    user.get("approved_by"),
                    user.get("approved_at"),
                    user.get("last_login_at"),
                ),
            )
            self._conn.commit()

    def update_user_fields(self, email: str, fields: Dict[str, Any]) -> None:
        if not fields:
            return
        cols = ", ".join(f"{k} = ?" for k in fields.keys())
        vals = list(fields.values()) + [email]
        with self._lock:
            self._conn.execute(f"UPDATE users SET {cols} WHERE email = ?", vals)
            self._conn.commit()

    def list_users(self) -> List[Dict[str, Any]]:
        with self._lock:
            rows = self._conn.execute("SELECT * FROM users ORDER BY created_at DESC").fetchall()
            return [dict(r) for r in rows]

    def add_login_log(self, entry: Dict[str, Any]) -> str:
        with self._lock:
            cur = self._conn.execute(
                """
                INSERT INTO login_logs (user_email, user_name, event_type, logged_at, session_id, details)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    entry["user_email"],
                    entry.get("user_name", ""),
                    entry["event_type"],
                    entry["logged_at"],
                    entry.get("session_id", ""),
                    entry.get("details", ""),
                ),
            )
            self._conn.commit()
            return str(cur.lastrowid)

    def list_login_logs(
        self, limit: int = 500, min_logged_at: Optional[str] = None
    ) -> List[Dict[str, Any]]:
        with self._lock:
            if min_logged_at:
                rows = self._conn.execute(
                    "SELECT * FROM login_logs WHERE logged_at >= ? ORDER BY logged_at DESC, id DESC LIMIT ?",
                    (min_logged_at, limit),
                ).fetchall()
            else:
                rows = self._conn.execute(
                    "SELECT * FROM login_logs ORDER BY logged_at DESC, id DESC LIMIT ?", (limit,)
                ).fetchall()
            out = []
            for r in rows:
                d = dict(r)
                d["id"] = str(d["id"])
                out.append(d)
            return out

    def delete_login_logs_before(self, cutoff_iso: str) -> int:
        with self._lock:
            cur = self._conn.execute("DELETE FROM login_logs WHERE logged_at < ?", (cutoff_iso,))
            self._conn.commit()
            return int(cur.rowcount or 0)

    def delete_all_login_logs(self) -> int:
        with self._lock:
            cur = self._conn.execute("DELETE FROM login_logs")
            self._conn.commit()
            return int(cur.rowcount or 0)

    def delete_all_tool_usage_logs(self) -> int:
        with self._lock:
            cur = self._conn.execute("DELETE FROM tool_usage_logs")
            self._conn.commit()
            return int(cur.rowcount or 0)

    def get_setting(self, key: str) -> Optional[Dict[str, Any]]:
        with self._lock:
            row = self._conn.execute(
                "SELECT value_json FROM app_settings WHERE key = ?", (key,)
            ).fetchone()
            if not row:
                return None
            return json.loads(row["value_json"])

    def set_setting(self, key: str, data: Dict[str, Any]) -> None:
        with self._lock:
            existing = self._conn.execute(
                "SELECT value_json FROM app_settings WHERE key = ?", (key,)
            ).fetchone()
            merged = json.loads(existing["value_json"]) if existing else {}
            merged.update(data)
            self._conn.execute(
                """
                INSERT INTO app_settings (key, value_json) VALUES (?, ?)
                ON CONFLICT(key) DO UPDATE SET value_json = excluded.value_json
                """,
                (key, json.dumps(merged)),
            )
            self._conn.commit()

    def add_tool_usage_log(self, entry: Dict[str, Any]) -> str:
        with self._lock:
            cur = self._conn.execute(
                """
                INSERT INTO tool_usage_logs (session_id, user_email, user_name, tool_name, actions, entered_at, last_active_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    entry["session_id"],
                    entry["user_email"],
                    entry.get("user_name", ""),
                    entry["tool_name"],
                    entry.get("actions", ""),
                    entry["entered_at"],
                    entry["last_active_at"],
                ),
            )
            self._conn.commit()
            return str(cur.lastrowid)

    def update_tool_usage_activity(
        self, log_id: str, last_active_at: str, actions: Optional[str] = None
    ) -> None:
        with self._lock:
            if actions is not None:
                self._conn.execute(
                    "UPDATE tool_usage_logs SET last_active_at = ?, actions = ? WHERE id = ?",
                    (last_active_at, actions, int(log_id)),
                )
            else:
                self._conn.execute(
                    "UPDATE tool_usage_logs SET last_active_at = ? WHERE id = ?",
                    (last_active_at, int(log_id)),
                )
            self._conn.commit()

    def list_tool_usage_logs(self, limit: int = 500) -> List[Dict[str, Any]]:
        with self._lock:
            rows = self._conn.execute(
                "SELECT * FROM tool_usage_logs ORDER BY entered_at DESC, id DESC LIMIT ?", (limit,)
            ).fetchall()
            out = []
            for r in rows:
                d = dict(r)
                d["id"] = str(d["id"])
                out.append(d)
            return out

    def add_tool_comment(self, entry: Dict[str, Any]) -> str:
        with self._lock:
            cur = self._conn.execute(
                """
                INSERT INTO tool_comments (
                    tool_name, user_email, user_name, comment_type, comment_text,
                    status, admin_note, created_at, resolved_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    entry["tool_name"],
                    entry["user_email"],
                    entry.get("user_name", ""),
                    entry.get("comment_type", "Issue / Bug"),
                    entry["comment_text"],
                    entry.get("status", "open"),
                    entry.get("admin_note", ""),
                    entry["created_at"],
                    entry.get("resolved_at"),
                ),
            )
            self._conn.commit()
            return str(cur.lastrowid)

    def list_tool_comments(
        self, tool_name: Optional[str] = None, limit: int = 500
    ) -> List[Dict[str, Any]]:
        with self._lock:
            if tool_name:
                rows = self._conn.execute(
                    "SELECT * FROM tool_comments WHERE tool_name = ? ORDER BY created_at DESC, id DESC LIMIT ?",
                    (tool_name, limit),
                ).fetchall()
            else:
                rows = self._conn.execute(
                    "SELECT * FROM tool_comments ORDER BY created_at DESC, id DESC LIMIT ?",
                    (limit,),
                ).fetchall()
            out = []
            for r in rows:
                d = dict(r)
                d["id"] = str(d["id"])
                out.append(d)
            return out

    def update_tool_comment(self, comment_id: str, fields: Dict[str, Any]) -> None:
        if not fields:
            return
        cols = ", ".join(f"{k} = ?" for k in fields.keys())
        vals = list(fields.values()) + [int(comment_id)]
        with self._lock:
            self._conn.execute(f"UPDATE tool_comments SET {cols} WHERE id = ?", vals)
            self._conn.commit()


@st.cache_resource(show_spinner=False)
def _init_cached_backend():
    """Initializes and caches the persistence backend (Firestore or local SQLite)."""
    fb_creds = get_firebase_credentials_dict()
    if fb_creds is not None:
        return _FirestoreBackend(fb_creds)
    db_path = os.environ.get("EXAM_SUITE_DB_PATH") or DEFAULT_SQLITE_PATH
    return _SQLiteBackend(db_path)


def get_backend():
    """Returns the active storage backend (supports test override)."""
    if _TEST_BACKEND_OVERRIDE is not None:
        return _TEST_BACKEND_OVERRIDE
    return _init_cached_backend()


def is_cloud_persistent() -> bool:
    """Returns True when backed by Firebase Cloud Firestore."""
    return bool(getattr(get_backend(), "is_cloud", False))


def get_backend_name() -> str:
    """Returns human-readable storage backend name."""
    return str(getattr(get_backend(), "backend_name", "Unknown"))


def ensure_admin_user() -> None:
    """Ensures the primary admin @svkm.ac.in account exists and has admin/approved privileges."""
    backend = get_backend()
    admin_email = get_admin_email()
    existing = backend.get_user(admin_email)
    now = utc_now_iso()

    if existing is None:
        admin_pw = _get_admin_bootstrap_password()
        backend.upsert_user(
            {
                "email": admin_email,
                "full_name": derive_name_from_email(admin_email),
                "department": "CED Admin",
                "password_hash": hash_password(admin_pw),
                "role": "admin",
                "status": "approved",
                "created_at": now,
                "approved_by": "system",
                "approved_at": now,
                "last_login_at": None,
            }
        )
    else:
        updates: Dict[str, Any] = {}
        if existing.get("role") != "admin":
            updates["role"] = "admin"
        if existing.get("status") != "approved":
            updates["status"] = "approved"
        if updates:
            backend.update_user_fields(admin_email, updates)


@st.cache_resource(show_spinner=False)
def _bootstrap_once_cached(admin_email: str) -> bool:
    ensure_admin_user()
    return True


def init_db() -> None:
    """Initializes storage backend and ensures primary admin exists once per process."""
    if _TEST_BACKEND_OVERRIDE is not None:
        ensure_admin_user()
        return
    _bootstrap_once_cached(get_admin_email())


# --------------------
# Cache Invalidation
# --------------------
@st.cache_data(ttl=30, show_spinner=False)
def _cached_pending_user_count() -> int:
    users = get_backend().list_users()
    return sum(1 for u in users if u.get("status") == "pending")


@st.cache_data(ttl=30, show_spinner=False)
def _cached_tool_comments(tool_name: str) -> List[Dict[str, Any]]:
    return get_backend().list_tool_comments(tool_name=tool_name, limit=200)


@st.cache_data(ttl=60, show_spinner=False)
def _cached_retention_days() -> int:
    setting = get_backend().get_setting("retention") or {}
    raw = setting.get("login_log_retention_days", DEFAULT_LOGIN_LOG_RETENTION_DAYS)
    try:
        val = int(raw)
    except Exception:
        val = DEFAULT_LOGIN_LOG_RETENTION_DAYS
    return max(MIN_RETENTION_DAYS, min(MAX_RETENTION_DAYS, val))


def _clear_read_caches() -> None:
    try:
        _cached_pending_user_count.clear()
        _cached_tool_comments.clear()
        _cached_retention_days.clear()
    except Exception:
        pass


# --------------------
# Public User API
# --------------------
def get_user(email: str) -> Optional[Dict[str, Any]]:
    ok, norm = normalize_and_validate_svkm_email(email)
    if not ok:
        return None
    return get_backend().get_user(norm)


def list_users() -> List[Dict[str, Any]]:
    return get_backend().list_users()


def get_pending_user_count() -> int:
    if _TEST_BACKEND_OVERRIDE is not None:
        return sum(1 for u in get_backend().list_users() if u.get("status") == "pending")
    return _cached_pending_user_count()


def create_user_request(raw_email: str, password: str) -> Tuple[bool, str]:
    """Creates a pending @svkm.ac.in access request awaiting one-time admin approval."""
    ok, email_or_err = normalize_and_validate_svkm_email(raw_email)
    if not ok:
        return False, email_or_err
    if not password or len(password) < 8:
        return False, "Password must be at least 8 characters long."

    backend = get_backend()
    existing = backend.get_user(email_or_err)
    if existing is not None:
        status = existing.get("status", "pending")
        if status == "pending":
            return False, "An access request for this @svkm.ac.in ID is already pending admin approval."
        if status == "approved":
            return False, "This @svkm.ac.in ID is already approved. Please use the Sign In tab."
        return False, f"This @svkm.ac.in ID currently has status '{status}'. Contact {get_admin_email()}."

    now = utc_now_iso()
    backend.upsert_user(
        {
            "email": email_or_err,
            "full_name": derive_name_from_email(email_or_err),
            "department": "",
            "password_hash": hash_password(password),
            "role": "user",
            "status": "pending",
            "created_at": now,
            "approved_by": None,
            "approved_at": None,
            "last_login_at": None,
        }
    )
    _clear_read_caches()
    return True, (
        f"Access request submitted for {email_or_err}. "
        f"Once approved once by Admin ({get_admin_email()}), you can sign in anytime with your email and password."
    )


def preapprove_user(raw_email: str, password: str, admin_email: str) -> Tuple[bool, str]:
    """Allows Admin to directly register and approve an @svkm.ac.in user."""
    ok, email_or_err = normalize_and_validate_svkm_email(raw_email)
    if not ok:
        return False, email_or_err
    if not password or len(password) < 8:
        return False, "Initial password must be at least 8 characters long."

    backend = get_backend()
    if backend.get_user(email_or_err) is not None:
        return False, "User already exists. Manage their status or password in the Users table."

    now = utc_now_iso()
    backend.upsert_user(
        {
            "email": email_or_err,
            "full_name": derive_name_from_email(email_or_err),
            "department": "",
            "password_hash": hash_password(password),
            "role": "user",
            "status": "approved",
            "created_at": now,
            "approved_by": admin_email,
            "approved_at": now,
            "last_login_at": None,
        }
    )
    _clear_read_caches()
    return True, f"User {email_or_err} created and approved."


def update_user_status(target_email: str, new_status: str, actor_email: str) -> Tuple[bool, str]:
    """Approves, rejects, or revokes a user's access (cannot revoke primary admin)."""
    ok, norm = normalize_and_validate_svkm_email(target_email)
    if not ok:
        return False, norm
    if norm == get_admin_email() and new_status != "approved":
        return False, "Cannot revoke or reject the primary Admin account."
    if new_status not in {"approved", "rejected", "revoked", "pending"}:
        return False, "Invalid status."

    backend = get_backend()
    if backend.get_user(norm) is None:
        return False, "User not found."

    fields: Dict[str, Any] = {"status": new_status}
    if new_status == "approved":
        fields["approved_by"] = actor_email
        fields["approved_at"] = utc_now_iso()
    backend.update_user_fields(norm, fields)
    _clear_read_caches()
    return True, f"Updated {norm} status to '{new_status}'."


def update_user_password(target_email: str, new_password: str) -> Tuple[bool, str]:
    """Updates a user's password hash."""
    ok, norm = normalize_and_validate_svkm_email(target_email)
    if not ok:
        return False, norm
    if not new_password or len(new_password) < 8:
        return False, "New password must be at least 8 characters long."
    backend = get_backend()
    if backend.get_user(norm) is None:
        return False, "User not found."
    backend.update_user_fields(norm, {"password_hash": hash_password(new_password)})
    return True, "Password updated successfully."


def verify_user_password(email: str, password: str) -> bool:
    """Verifies plaintext password for an existing user."""
    user = get_user(email)
    if not user:
        return False
    return verify_password_hash(password, user.get("password_hash", ""))


def touch_last_login(email: str) -> None:
    """Updates last_login_at timestamp for a user."""
    ok, norm = normalize_and_validate_svkm_email(email)
    if ok:
        get_backend().update_user_fields(norm, {"last_login_at": utc_now_iso()})


# --------------------
# Audit & Usage API
# --------------------
def record_login_event(
    user_email: str,
    event_type: str,
    user_name: str = "",
    session_id: str = "",
    details: str = "",
) -> str:
    """Records a login, failed login, blocked attempt, or logout event."""
    return get_backend().add_login_log(
        {
            "user_email": (user_email or "").strip().lower(),
            "user_name": user_name or derive_name_from_email(user_email),
            "event_type": event_type,
            "logged_at": utc_now_iso(),
            "session_id": session_id,
            "details": details,
        }
    )


def get_login_log_retention_days() -> int:
    """Returns configured number of days to retain Login & Session Logs (default 180)."""
    if _TEST_BACKEND_OVERRIDE is not None:
        setting = get_backend().get_setting("retention") or {}
        try:
            val = int(setting.get("login_log_retention_days", DEFAULT_LOGIN_LOG_RETENTION_DAYS))
        except Exception:
            val = DEFAULT_LOGIN_LOG_RETENTION_DAYS
        return max(MIN_RETENTION_DAYS, min(MAX_RETENTION_DAYS, val))
    return _cached_retention_days()


def set_login_log_retention_days(days: int) -> Tuple[bool, str]:
    """Updates the number of days to retain Login & Session Logs."""
    try:
        days_int = int(days)
    except Exception:
        return False, "Retention days must be a whole number."
    if days_int < MIN_RETENTION_DAYS or days_int > MAX_RETENTION_DAYS:
        return False, f"Retention days must be between {MIN_RETENTION_DAYS} and {MAX_RETENTION_DAYS}."
    get_backend().set_setting("retention", {"login_log_retention_days": days_int})
    _clear_read_caches()
    return True, f"Login & Session Log retention updated to {days_int} days."


def _cutoff_utc_iso(days: int) -> str:
    return (datetime.now(timezone.utc) - timedelta(days=days)).isoformat(timespec="seconds")


def purge_old_login_logs(retention_days: Optional[int] = None) -> int:
    """Deletes login_logs older than `retention_days` (defaults to configured retention)."""
    days = get_login_log_retention_days() if retention_days is None else int(retention_days)
    cutoff = _cutoff_utc_iso(days)
    deleted = get_backend().delete_login_logs_before(cutoff)
    get_backend().set_setting("retention", {"last_auto_purge_at": utc_now_iso()})
    return deleted


def delete_all_login_logs() -> int:
    """Deletes all records in login_logs."""
    deleted = get_backend().delete_all_login_logs()
    get_backend().set_setting("retention", {"last_auto_purge_at": utc_now_iso()})
    return deleted


def delete_all_tool_usage_logs() -> int:
    """Deletes all records in tool_usage_logs."""
    return get_backend().delete_all_tool_usage_logs()


def maybe_auto_purge_login_logs() -> int:
    """Runs automatic old login log cleanup at most once every 24 hours."""
    try:
        setting = get_backend().get_setting("retention") or {}
        last_run = setting.get("last_auto_purge_at")
        if last_run:
            last_dt = datetime.fromisoformat(str(last_run).replace("Z", "+00:00"))
            if last_dt.tzinfo is None:
                last_dt = last_dt.replace(tzinfo=timezone.utc)
            if datetime.now(timezone.utc) - last_dt < timedelta(hours=24):
                return 0
        return purge_old_login_logs()
    except Exception:
        return 0


def list_login_logs(limit: int = 500, retention_days: Optional[int] = None) -> List[Dict[str, Any]]:
    days = get_login_log_retention_days() if retention_days is None else retention_days
    min_iso = _cutoff_utc_iso(int(days)) if days and int(days) > 0 else None
    return get_backend().list_login_logs(limit=limit, min_logged_at=min_iso)


def record_tool_entry(
    session_id: str,
    user_email: str,
    tool_name: str,
    user_name: str = "",
    actions: str = "",
) -> str:
    """Logs a tool usage record when a user actually interacts with a tool."""
    now = utc_now_iso()
    return get_backend().add_tool_usage_log(
        {
            "session_id": session_id,
            "user_email": (user_email or "").strip().lower(),
            "user_name": user_name or derive_name_from_email(user_email),
            "tool_name": tool_name,
            "actions": actions,
            "entered_at": now,
            "last_active_at": now,
        }
    )


def touch_tool_activity(log_id: str, actions: Optional[str] = None) -> None:
    """Updates last_active_at (and optional action summary) for an active tool session log."""
    if not log_id:
        return
    get_backend().update_tool_usage_activity(str(log_id), utc_now_iso(), actions=actions)


def list_tool_usage_logs(limit: int = 500) -> List[Dict[str, Any]]:
    return get_backend().list_tool_usage_logs(limit=limit)


# --------------------
# Tool Comments API
# --------------------
def add_tool_comment(
    tool_name: str,
    user_email: str,
    comment_text: str,
    comment_type: str = "Issue / Bug",
    user_name: str = "",
) -> Tuple[bool, str]:
    """Saves a user issue report or comment for a specific tool."""
    cleaned = (comment_text or "").strip()
    if not cleaned:
        return False, "Please enter a comment before submitting."
    if len(cleaned) > 2000:
        return False, "Comment must be 2000 characters or fewer."

    get_backend().add_tool_comment(
        {
            "tool_name": tool_name,
            "user_email": (user_email or "").strip().lower(),
            "user_name": user_name or derive_name_from_email(user_email),
            "comment_type": comment_type or "Issue / Bug",
            "comment_text": cleaned,
            "status": "open",
            "admin_note": "",
            "created_at": utc_now_iso(),
            "resolved_at": None,
        }
    )
    _clear_read_caches()
    return True, "Comment submitted. Thank you for reporting!"


def list_tool_comments(tool_name: Optional[str] = None, limit: int = 500) -> List[Dict[str, Any]]:
    if tool_name and _TEST_BACKEND_OVERRIDE is None:
        return _cached_tool_comments(tool_name)[:limit]
    return get_backend().list_tool_comments(tool_name=tool_name, limit=limit)


def get_tool_comment_counts(tool_name: str) -> Tuple[int, int]:
    """Returns (open_count, total_count) for comments on a given tool."""
    comments = list_tool_comments(tool_name=tool_name, limit=200)
    open_count = sum(1 for c in comments if c.get("status", "open") != "resolved")
    return open_count, len(comments)


def update_tool_comment_status(
    comment_id: str, new_status: str, admin_note: str = ""
) -> Tuple[bool, str]:
    """Updates comment resolution status and admin response note."""
    if new_status not in {"open", "in_progress", "resolved"}:
        return False, "Invalid comment status."
    fields: Dict[str, Any] = {
        "status": new_status,
        "admin_note": (admin_note or "").strip(),
        "resolved_at": utc_now_iso() if new_status == "resolved" else None,
    }
    get_backend().update_tool_comment(str(comment_id), fields)
    _clear_read_caches()
    return True, "Comment updated."
