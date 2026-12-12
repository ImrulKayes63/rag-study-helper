"""
SQLite database for RAG Study Helper.

Stores user accounts, each user's document library, saved chat history and
quiz results. SQLite is built into Python, so there is no database server to
install: everything is kept in one file, study_helper.db, next to app.py.
"""

import hashlib
import hmac
import json
import os
import re
import secrets
import sqlite3
from contextlib import contextmanager
from datetime import datetime, timezone

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "study_helper.db")
FILES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "user_files")
PBKDF2_ITERATIONS = 200_000


def _now():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


@contextmanager
def connect():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    try:
        yield conn
        conn.commit()
    finally:
        conn.close()


def init_db():
    """Create the tables if they do not exist yet."""
    with connect() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS users (
                id            INTEGER PRIMARY KEY AUTOINCREMENT,
                username      TEXT NOT NULL UNIQUE COLLATE NOCASE,
                full_name     TEXT,
                email         TEXT,
                password_hash TEXT NOT NULL,
                salt          TEXT NOT NULL,
                created_at    TEXT NOT NULL,
                last_login    TEXT
            );

            CREATE TABLE IF NOT EXISTS documents (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id     INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
                name        TEXT NOT NULL,
                file_hash   TEXT,
                file_path   TEXT,
                size_bytes  INTEGER DEFAULT 0,
                chunk_count INTEGER DEFAULT 0,
                uploaded_at TEXT NOT NULL,
                UNIQUE (user_id, name)
            );

            CREATE TABLE IF NOT EXISTS chat_messages (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id    INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
                doc_set    TEXT NOT NULL,
                role       TEXT NOT NULL CHECK (role IN ('user', 'assistant')),
                content    TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS quiz_results (
                id             INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id        INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
                documents      TEXT NOT NULL,
                topic          TEXT,
                question_type  TEXT,
                difficulty     TEXT,
                score          INTEGER NOT NULL,
                total          INTEGER NOT NULL,
                timed_out      INTEGER DEFAULT 0,
                created_at     TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_chat_user_set ON chat_messages(user_id, doc_set);
            CREATE INDEX IF NOT EXISTS idx_quiz_user ON quiz_results(user_id);
            """
        )
    os.makedirs(FILES_DIR, exist_ok=True)


# ---------------------------------------------------------
# Accounts
# ---------------------------------------------------------

USERNAME_RE = re.compile(r"^[A-Za-z0-9_.-]{3,30}$")


def _hash_password(password, salt_hex):
    digest = hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), bytes.fromhex(salt_hex), PBKDF2_ITERATIONS
    )
    return digest.hex()


def count_users():
    with connect() as conn:
        return conn.execute("SELECT COUNT(*) FROM users").fetchone()[0]


def create_user(username, password, full_name="", email=""):
    """Create an account. Returns (user_dict, None) or (None, error_message)."""
    username = (username or "").strip()
    if not USERNAME_RE.match(username):
        return None, "Username must be 3-30 characters: letters, numbers, _ . or -"
    if len(password or "") < 8:
        return None, "Password must be at least 8 characters."
    email = (email or "").strip()
    if email and "@" not in email:
        return None, "Please enter a valid email address."

    salt = secrets.token_hex(16)
    try:
        with connect() as conn:
            cur = conn.execute(
                "INSERT INTO users (username, full_name, email, password_hash, salt, created_at) "
                "VALUES (?, ?, ?, ?, ?, ?)",
                (username, (full_name or "").strip(), email, _hash_password(password, salt), salt, _now()),
            )
            user_id = cur.lastrowid
    except sqlite3.IntegrityError:
        return None, "That username is already taken."
    return get_user(user_id), None


def authenticate(username, password):
    """Return the user dict if the username and password match, else None."""
    with connect() as conn:
        row = conn.execute(
            "SELECT * FROM users WHERE username = ?", ((username or "").strip(),)
        ).fetchone()
        if row is None:
            # Spend the same time as a real check so usernames can't be probed by timing.
            _hash_password(password or "", secrets.token_hex(16))
            return None
        if not hmac.compare_digest(_hash_password(password or "", row["salt"]), row["password_hash"]):
            return None
        conn.execute("UPDATE users SET last_login = ? WHERE id = ?", (_now(), row["id"]))
    return get_user(row["id"])


def get_user(user_id):
    with connect() as conn:
        row = conn.execute(
            "SELECT id, username, full_name, email, created_at, last_login FROM users WHERE id = ?",
            (user_id,),
        ).fetchone()
    return dict(row) if row else None


def change_password(user_id, old_password, new_password):
    with connect() as conn:
        row = conn.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
        if row is None or not hmac.compare_digest(
            _hash_password(old_password or "", row["salt"]), row["password_hash"]
        ):
            return "Current password is incorrect."
        if len(new_password or "") < 8:
            return "New password must be at least 8 characters."
        salt = secrets.token_hex(16)
        conn.execute(
            "UPDATE users SET password_hash = ?, salt = ? WHERE id = ?",
            (_hash_password(new_password, salt), salt, user_id),
        )
    return None


# ---------------------------------------------------------
# Document library and file storage
# ---------------------------------------------------------

def _safe_filename(name):
    return re.sub(r"[^A-Za-z0-9._ -]", "_", name)[:150] or "document"


def save_document(user_id, name, file_bytes, file_hash, chunk_count):
    """Store the uploaded file on disk and record it in the user's library."""
    user_dir = os.path.join(FILES_DIR, str(user_id))
    os.makedirs(user_dir, exist_ok=True)
    file_path = os.path.join(user_dir, _safe_filename(name))
    with open(file_path, "wb") as f:
        f.write(file_bytes)
    with connect() as conn:
        conn.execute(
            """
            INSERT INTO documents (user_id, name, file_hash, file_path, size_bytes, chunk_count, uploaded_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(user_id, name) DO UPDATE SET
                file_hash = excluded.file_hash,
                file_path = excluded.file_path,
                size_bytes = excluded.size_bytes,
                chunk_count = excluded.chunk_count,
                uploaded_at = excluded.uploaded_at
            """,
            (user_id, name, file_hash, file_path, len(file_bytes), chunk_count, _now()),
        )


def record_existing_document(user_id, name, file_hash, chunk_count):
    """Add a document that is already in the vector store (no file on disk)."""
    with connect() as conn:
        conn.execute(
            "INSERT OR IGNORE INTO documents (user_id, name, file_hash, chunk_count, uploaded_at) "
            "VALUES (?, ?, ?, ?, ?)",
            (user_id, name, file_hash, chunk_count, _now()),
        )


def list_documents(user_id):
    with connect() as conn:
        rows = conn.execute(
            "SELECT * FROM documents WHERE user_id = ? ORDER BY name COLLATE NOCASE", (user_id,)
        ).fetchall()
    return [dict(r) for r in rows]


def find_documents_by_hash(user_id, file_hash):
    with connect() as conn:
        rows = conn.execute(
            "SELECT name FROM documents WHERE user_id = ? AND file_hash = ?", (user_id, file_hash)
        ).fetchall()
    return sorted(r["name"] for r in rows)


def delete_document(user_id, name):
    with connect() as conn:
        row = conn.execute(
            "SELECT file_path FROM documents WHERE user_id = ? AND name = ?", (user_id, name)
        ).fetchone()
        conn.execute("DELETE FROM documents WHERE user_id = ? AND name = ?", (user_id, name))
    if row and row["file_path"] and os.path.isfile(row["file_path"]):
        try:
            os.remove(row["file_path"])
        except OSError:
            pass


def storage_used(user_id):
    with connect() as conn:
        return conn.execute(
            "SELECT COALESCE(SUM(size_bytes), 0) FROM documents WHERE user_id = ?", (user_id,)
        ).fetchone()[0]


# ---------------------------------------------------------
# Chat history
# ---------------------------------------------------------

def doc_set_key(document_names):
    """A stable key for a set of selected documents."""
    return json.dumps(sorted(document_names), ensure_ascii=False)


def add_chat_message(user_id, doc_set, role, content):
    with connect() as conn:
        conn.execute(
            "INSERT INTO chat_messages (user_id, doc_set, role, content, created_at) VALUES (?, ?, ?, ?, ?)",
            (user_id, doc_set, role, content, _now()),
        )


def load_chat(user_id, doc_set, limit=200):
    with connect() as conn:
        rows = conn.execute(
            "SELECT role, content FROM ("
            "  SELECT id, role, content FROM chat_messages WHERE user_id = ? AND doc_set = ?"
            "  ORDER BY id DESC LIMIT ?"
            ") ORDER BY id",
            (user_id, doc_set, limit),
        ).fetchall()
    return [{"role": r["role"], "content": r["content"]} for r in rows]


def clear_chat(user_id, doc_set):
    with connect() as conn:
        conn.execute("DELETE FROM chat_messages WHERE user_id = ? AND doc_set = ?", (user_id, doc_set))


def count_questions_asked(user_id):
    with connect() as conn:
        return conn.execute(
            "SELECT COUNT(*) FROM chat_messages WHERE user_id = ? AND role = 'user'", (user_id,)
        ).fetchone()[0]


# ---------------------------------------------------------
# Quiz results
# ---------------------------------------------------------

def save_quiz_result(user_id, documents, topic, question_type, difficulty, score, total, timed_out=False):
    with connect() as conn:
        conn.execute(
            "INSERT INTO quiz_results (user_id, documents, topic, question_type, difficulty, score, total, timed_out, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (user_id, json.dumps(sorted(documents), ensure_ascii=False), topic or "", question_type,
             difficulty, score, total, int(bool(timed_out)), _now()),
        )


def quiz_history(user_id, limit=20):
    with connect() as conn:
        rows = conn.execute(
            "SELECT * FROM quiz_results WHERE user_id = ? ORDER BY id DESC LIMIT ?", (user_id, limit)
        ).fetchall()
    return [dict(r) for r in rows]


def quiz_summary(user_id):
    with connect() as conn:
        row = conn.execute(
            "SELECT COUNT(*) AS quizzes, COALESCE(SUM(score), 0) AS correct, COALESCE(SUM(total), 0) AS total "
            "FROM quiz_results WHERE user_id = ?",
            (user_id,),
        ).fetchone()
    return dict(row)
