"""
Database layer for RAG Study Helper (StudyAI).

One module, two engines:
- Local:  SQLite, one file (study_helper.db) next to app.py. Nothing to install.
- Online: PostgreSQL (for example a free Neon database), used when a
          DATABASE_URL is configured.

It stores user accounts, login sessions, each user's document library, the
indexed text chunks with their embeddings (used for search), saved chat
history, quiz results, per-question answers (for weak-topic tracking) and
flashcards.
"""

import hashlib
import hmac
import json
import os
import random
import re
import secrets
import sqlite3
import threading
from contextlib import contextmanager
from datetime import datetime, timedelta, timezone

import numpy as np

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "study_helper.db")
FILES_DIR = os.path.join(BASE_DIR, "user_files")
PBKDF2_ITERATIONS = 200_000
SCHEMA_VERSION = 3  # raise when tables change, so a running app sets them up again
SESSION_DAYS = 30
EMBEDDING_DTYPE = np.float32

_database_url = None
_pool = None
_pool_lock = threading.Lock()

try:  # psycopg is only needed for the online (PostgreSQL) mode.
    import psycopg
    from psycopg.rows import dict_row
    from psycopg_pool import ConnectionPool
    _INTEGRITY_ERRORS = (sqlite3.IntegrityError, psycopg.IntegrityError)
except ImportError:  # pragma: no cover - local installs without psycopg
    psycopg = None
    _INTEGRITY_ERRORS = (sqlite3.IntegrityError,)


# ---------------------------------------------------------
# Connection handling
# ---------------------------------------------------------

def configure(database_url=None):
    """Choose the engine. A postgres:// URL selects PostgreSQL, else SQLite."""
    global _database_url
    url = (database_url or "").strip()
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://"):]
    _database_url = url if url.startswith("postgresql://") else None


def is_postgres():
    return _database_url is not None


def engine_name():
    return "PostgreSQL (cloud)" if is_postgres() else "SQLite (this computer)"


def _get_pool():
    global _pool
    if _pool is None:
        with _pool_lock:
            if _pool is None:
                if psycopg is None:
                    raise RuntimeError(
                        "DATABASE_URL is set but psycopg is not installed. "
                        "Run: pip install \"psycopg[binary]\" psycopg_pool"
                    )
                _pool = ConnectionPool(
                    _database_url,
                    min_size=1,
                    max_size=5,
                    kwargs={"row_factory": dict_row, "prepare_threshold": None},
                    check=ConnectionPool.check_connection,
                    open=True,
                )
    return _pool


class _Conn:
    """A tiny wrapper so the same SQL (with ? placeholders) runs on both engines."""

    def __init__(self, raw, pg):
        self.raw = raw
        self.pg = pg

    def _sql(self, sql):
        if self.pg:
            return sql.replace("%", "%%").replace("?", "%s")
        return sql

    def execute(self, sql, params=()):
        return self.raw.execute(self._sql(sql), params)

    def executemany(self, sql, seq):
        if self.pg:
            with self.raw.cursor() as cur:
                cur.executemany(self._sql(sql), seq)
        else:
            self.raw.executemany(sql, seq)

    def one(self, sql, params=()):
        row = self.execute(sql, params).fetchone()
        return dict(row) if row is not None else None

    def all(self, sql, params=()):
        return [dict(r) for r in self.execute(sql, params).fetchall()]


@contextmanager
def connect():
    if is_postgres():
        with _get_pool().connection() as raw:  # commits on success, rolls back on error
            yield _Conn(raw, True)
    else:
        raw = sqlite3.connect(DB_PATH, timeout=30)
        raw.row_factory = sqlite3.Row
        raw.execute("PRAGMA foreign_keys = ON")
        try:
            yield _Conn(raw, False)
            raw.commit()
        except Exception:
            raw.rollback()
            raise
        finally:
            raw.close()


def _now():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _placeholders(items):
    return ", ".join("?" for _ in items)


# ---------------------------------------------------------
# Schema
# ---------------------------------------------------------

_SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
    id            {ID},
    username      TEXT NOT NULL,
    full_name     TEXT,
    email         TEXT,
    password_hash TEXT NOT NULL,
    salt          TEXT NOT NULL,
    created_at    TEXT NOT NULL,
    last_login    TEXT
);
CREATE UNIQUE INDEX IF NOT EXISTS idx_users_username ON users (lower(username));

CREATE TABLE IF NOT EXISTS sessions (
    token_hash  TEXT PRIMARY KEY,
    user_id     INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    created_at  TEXT NOT NULL,
    expires_at  TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS documents (
    id          {ID},
    user_id     INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    name        TEXT NOT NULL,
    file_hash   TEXT,
    file_path   TEXT,
    size_bytes  INTEGER DEFAULT 0,
    chunk_count INTEGER DEFAULT 0,
    uploaded_at TEXT NOT NULL,
    UNIQUE (user_id, name)
);

CREATE TABLE IF NOT EXISTS chunks (
    id           TEXT PRIMARY KEY,
    user_id      INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    source       TEXT NOT NULL,
    location     TEXT,
    chunk_number INTEGER,
    content      TEXT NOT NULL,
    embedding    {BLOB} NOT NULL,
    file_hash    TEXT
);
CREATE INDEX IF NOT EXISTS idx_chunks_user_source ON chunks (user_id, source);

CREATE TABLE IF NOT EXISTS conversations (
    id          {ID},
    user_id     INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    title       TEXT NOT NULL,
    created_at  TEXT NOT NULL,
    updated_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_conversations_user ON conversations (user_id, updated_at);

CREATE TABLE IF NOT EXISTS chat_messages (
    id         {ID},
    user_id    INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    doc_set    TEXT NOT NULL,
    role       TEXT NOT NULL CHECK (role IN ('user', 'assistant')),
    content    TEXT NOT NULL,
    created_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_chat_user_set ON chat_messages (user_id, doc_set);

CREATE TABLE IF NOT EXISTS quiz_results (
    id             {ID},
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
CREATE INDEX IF NOT EXISTS idx_quiz_user ON quiz_results (user_id);

CREATE TABLE IF NOT EXISTS quiz_answers (
    id          {ID},
    user_id     INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    documents   TEXT NOT NULL,
    topic       TEXT NOT NULL,
    question    TEXT,
    correct     INTEGER NOT NULL,
    created_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_answers_user ON quiz_answers (user_id);

CREATE TABLE IF NOT EXISTS flashcards (
    id          {ID},
    user_id     INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    documents   TEXT NOT NULL,
    front       TEXT NOT NULL,
    back        TEXT NOT NULL,
    location    TEXT,
    box         INTEGER NOT NULL DEFAULT 1,
    due_at      TEXT NOT NULL,
    reviews     INTEGER NOT NULL DEFAULT 0,
    created_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_cards_user ON flashcards (user_id);

CREATE TABLE IF NOT EXISTS summaries (
    id          {ID},
    user_id     INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    source      TEXT NOT NULL,
    title       TEXT NOT NULL,
    length      TEXT,
    content     TEXT NOT NULL,
    created_at  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_summaries_user ON summaries (user_id);

CREATE TABLE IF NOT EXISTS app_settings (
    key   TEXT PRIMARY KEY,
    value TEXT
);
"""


def init_db():
    """Create the tables if they do not exist yet."""
    if is_postgres():
        schema = _SCHEMA.format(ID="SERIAL PRIMARY KEY", BLOB="BYTEA")
    else:
        schema = _SCHEMA.format(ID="INTEGER PRIMARY KEY AUTOINCREMENT", BLOB="BLOB")
    statements = [s.strip() for s in schema.split(";") if s.strip()]
    with connect() as conn:
        for statement in statements:
            conn.execute(statement)
        _add_conversation_column(conn)
    _move_old_chats_into_conversations()
    if not is_postgres():
        os.makedirs(FILES_DIR, exist_ok=True)


def _add_conversation_column(conn):
    """Older databases saved one chat per set of files; chats now belong to a conversation."""
    if conn.pg:
        conn.execute("ALTER TABLE chat_messages ADD COLUMN IF NOT EXISTS conversation_id INTEGER")
    else:
        columns = [r["name"] for r in conn.all("PRAGMA table_info(chat_messages)")]
        if "conversation_id" not in columns:
            conn.execute("ALTER TABLE chat_messages ADD COLUMN conversation_id INTEGER")
    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_chat_conversation ON chat_messages (conversation_id, id)"
    )


def _move_old_chats_into_conversations():
    """Turn each user's old per-file-set history into a saved chat (runs once per old set)."""
    with connect() as conn:
        groups = conn.all(
            "SELECT user_id, doc_set, MIN(id) AS first_id, MAX(created_at) AS last_at "
            "FROM chat_messages WHERE conversation_id IS NULL GROUP BY user_id, doc_set"
        )
        for g in groups:
            first_question = conn.one(
                "SELECT content FROM chat_messages WHERE user_id = ? AND doc_set = ? "
                "AND conversation_id IS NULL AND role = 'user' ORDER BY id LIMIT 1",
                (g["user_id"], g["doc_set"]),
            )
            title = chat_title(first_question["content"]) if first_question else "Earlier chat"
            first = conn.one("SELECT created_at FROM chat_messages WHERE id = ?", (g["first_id"],))
            row = conn.one(
                "INSERT INTO conversations (user_id, title, created_at, updated_at) "
                "VALUES (?, ?, ?, ?) RETURNING id",
                (g["user_id"], title, first["created_at"] if first else _now(), g["last_at"] or _now()),
            )
            conn.execute(
                "UPDATE chat_messages SET conversation_id = ? "
                "WHERE user_id = ? AND doc_set = ? AND conversation_id IS NULL",
                (row["id"], g["user_id"], g["doc_set"]),
            )


def get_setting(key):
    with connect() as conn:
        row = conn.one("SELECT value FROM app_settings WHERE key = ?", (key,))
    return row["value"] if row else None


def set_setting(key, value):
    with connect() as conn:
        conn.execute(
            "INSERT INTO app_settings (key, value) VALUES (?, ?) "
            "ON CONFLICT (key) DO UPDATE SET value = excluded.value",
            (key, value),
        )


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
        return conn.one("SELECT COUNT(*) AS n FROM users")["n"]


def first_user_id():
    with connect() as conn:
        row = conn.one("SELECT MIN(id) AS id FROM users")
    return row["id"] if row else None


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
            if conn.one("SELECT id FROM users WHERE lower(username) = lower(?)", (username,)):
                return None, "That username is already taken."
            row = conn.one(
                "INSERT INTO users (username, full_name, email, password_hash, salt, created_at) "
                "VALUES (?, ?, ?, ?, ?, ?) RETURNING id",
                (username, (full_name or "").strip(), email, _hash_password(password, salt), salt, _now()),
            )
    except _INTEGRITY_ERRORS:
        return None, "That username is already taken."
    return get_user(row["id"]), None


def authenticate(username, password):
    """Return the user dict if the username and password match, else None."""
    with connect() as conn:
        row = conn.one(
            "SELECT * FROM users WHERE lower(username) = lower(?)", ((username or "").strip(),)
        )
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
        return conn.one(
            "SELECT id, username, full_name, email, created_at, last_login FROM users WHERE id = ?",
            (user_id,),
        )


def change_password(user_id, old_password, new_password):
    with connect() as conn:
        row = conn.one("SELECT * FROM users WHERE id = ?", (user_id,))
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
# Login sessions (keep users signed in after a page refresh)
# Only a SHA-256 hash of each token is stored, so a copy of the
# database cannot be used to log in.
# ---------------------------------------------------------

def _token_hash(token):
    return hashlib.sha256((token or "").encode("utf-8")).hexdigest()


def create_session(user_id):
    token = secrets.token_urlsafe(32)
    now = datetime.now(timezone.utc)
    with connect() as conn:
        conn.execute("DELETE FROM sessions WHERE expires_at < ?", (now.isoformat(timespec="seconds"),))
        conn.execute(
            "INSERT INTO sessions (token_hash, user_id, created_at, expires_at) VALUES (?, ?, ?, ?)",
            (_token_hash(token), user_id, now.isoformat(timespec="seconds"),
             (now + timedelta(days=SESSION_DAYS)).isoformat(timespec="seconds")),
        )
    return token


def user_for_session(token):
    if not token or len(token) > 200:
        return None
    with connect() as conn:
        row = conn.one(
            "SELECT user_id FROM sessions WHERE token_hash = ? AND expires_at > ?",
            (_token_hash(token), _now()),
        )
    return get_user(row["user_id"]) if row else None


def delete_session(token):
    if token:
        with connect() as conn:
            conn.execute("DELETE FROM sessions WHERE token_hash = ?", (_token_hash(token),))


# ---------------------------------------------------------
# Document library and file storage
# Original files are kept on disk only in local mode; online, only the
# extracted text chunks are stored (they are all the app needs).
# ---------------------------------------------------------

def _safe_filename(name):
    return re.sub(r"[^A-Za-z0-9._ -]", "_", name)[:150] or "document"


def save_document(user_id, name, file_bytes, file_hash, chunk_count):
    """Record an indexed document in the user's library."""
    file_path = None
    if not is_postgres():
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
            ON CONFLICT (user_id, name) DO UPDATE SET
                file_hash = excluded.file_hash,
                file_path = excluded.file_path,
                size_bytes = excluded.size_bytes,
                chunk_count = excluded.chunk_count,
                uploaded_at = excluded.uploaded_at
            """,
            (user_id, name, file_hash, file_path, len(file_bytes), chunk_count, _now()),
        )


def record_existing_document(user_id, name, file_hash, chunk_count):
    """Add a document that is already indexed (no file on disk)."""
    with connect() as conn:
        conn.execute(
            "INSERT INTO documents (user_id, name, file_hash, chunk_count, uploaded_at) "
            "VALUES (?, ?, ?, ?, ?) ON CONFLICT (user_id, name) DO NOTHING",
            (user_id, name, file_hash, chunk_count, _now()),
        )


def list_documents(user_id):
    with connect() as conn:
        return conn.all(
            "SELECT * FROM documents WHERE user_id = ? ORDER BY lower(name)", (user_id,)
        )


def find_documents_by_hash(user_id, file_hash):
    with connect() as conn:
        rows = conn.all(
            "SELECT name FROM documents WHERE user_id = ? AND file_hash = ?", (user_id, file_hash)
        )
    return sorted(r["name"] for r in rows)


def delete_document(user_id, name):
    with connect() as conn:
        row = conn.one(
            "SELECT file_path FROM documents WHERE user_id = ? AND name = ?", (user_id, name)
        )
        conn.execute("DELETE FROM chunks WHERE user_id = ? AND source = ?", (user_id, name))
        conn.execute("DELETE FROM documents WHERE user_id = ? AND name = ?", (user_id, name))
    _invalidate(user_id)
    if row and row["file_path"] and os.path.isfile(row["file_path"]):
        try:
            os.remove(row["file_path"])
        except OSError:
            pass


def storage_used(user_id):
    with connect() as conn:
        return conn.one(
            "SELECT COALESCE(SUM(size_bytes), 0) AS n FROM documents WHERE user_id = ?", (user_id,)
        )["n"]


# ---------------------------------------------------------
# Text chunks and search
# Each chunk keeps its embedding (384 numbers) as bytes. A user's chunks
# are loaded into memory once and searched with NumPy, so the same code
# works on SQLite and PostgreSQL without any database extension.
# ---------------------------------------------------------

_cache = {}
_cache_lock = threading.Lock()


def _invalidate(user_id):
    with _cache_lock:
        _cache.pop(user_id, None)


def chunk_id(user_id, source, file_hash, location, chunk_number):
    name_key = hashlib.sha1(source.encode("utf-8")).hexdigest()[:10]
    return f"u{user_id}_{name_key}_{file_hash[:12]}_{location.replace(' ', '_')}_{chunk_number}"


def replace_chunks(user_id, source, rows, batch_size=200):
    """Replace all chunks of one document.

    rows: list of dicts with id, location, chunk_number, content, embedding (np array), file_hash.
    """
    with connect() as conn:
        conn.execute("DELETE FROM chunks WHERE user_id = ? AND source = ?", (user_id, source))
        sql = (
            "INSERT INTO chunks (id, user_id, source, location, chunk_number, content, embedding, file_hash) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?) ON CONFLICT (id) DO NOTHING"
        )
        for start in range(0, len(rows), batch_size):
            conn.executemany(sql, [
                (r["id"], user_id, source, r["location"], r["chunk_number"], r["content"],
                 np.asarray(r["embedding"], dtype=EMBEDDING_DTYPE).tobytes(), r.get("file_hash"))
                for r in rows[start:start + batch_size]
            ])
    _invalidate(user_id)


def _load_user_chunks(user_id):
    with connect() as conn:
        count = conn.one("SELECT COUNT(*) AS n FROM chunks WHERE user_id = ?", (user_id,))["n"]
    with _cache_lock:
        cached = _cache.get(user_id)
        if cached is not None and cached["count"] == count:
            return cached
    with connect() as conn:
        rows = conn.all(
            "SELECT id, source, location, chunk_number, content, embedding FROM chunks "
            "WHERE user_id = ? ORDER BY source, id",
            (user_id,),
        )
    if rows:
        matrix = np.vstack([np.frombuffer(bytes(r["embedding"]), dtype=EMBEDDING_DTYPE) for r in rows])
        norms = np.linalg.norm(matrix, axis=1, keepdims=True)
        matrix = matrix / np.where(norms == 0, 1, norms)
    else:
        matrix = np.zeros((0, 384), dtype=EMBEDDING_DTYPE)
    data = {
        "count": count,
        "ids": [r["id"] for r in rows],
        "source": np.array([r["source"] for r in rows], dtype=object),
        "location": [r["location"] for r in rows],
        "content": [r["content"] for r in rows],
        "lower": [r["content"].lower() for r in rows],
        "matrix": matrix,
    }
    with _cache_lock:
        _cache[user_id] = data
    return data


def _source_mask(data, sources):
    if not data["ids"]:
        return np.zeros(0, dtype=bool)
    return np.isin(data["source"], list(sources))


def _item(data, i):
    return data["ids"][i], data["content"][i], {"source": data["source"][i], "location": data["location"][i]}


def count_chunks(user_id, sources):
    data = _load_user_chunks(user_id)
    return int(_source_mask(data, sources).sum())


def semantic_search(user_id, sources, query_vector, k):
    """Return the k chunks most similar in meaning to the query, best first."""
    data = _load_user_chunks(user_id)
    mask = _source_mask(data, sources)
    if not mask.any():
        return []
    q = np.asarray(query_vector, dtype=EMBEDDING_DTYPE)
    q = q / (np.linalg.norm(q) or 1)
    idx = np.flatnonzero(mask)
    scores = data["matrix"][idx] @ q
    top = idx[np.argsort(-scores)[:k]]
    return [_item(data, i) for i in top]


def keyword_search(user_id, sources, word, limit):
    """Chunks that contain the word (case-insensitive)."""
    data = _load_user_chunks(user_id)
    mask = _source_mask(data, sources)
    word = word.lower()
    hits = []
    for i in np.flatnonzero(mask):
        if word in data["lower"][i]:
            hits.append(_item(data, i))
            if len(hits) >= limit:
                break
    return hits


def sample_chunks(user_id, sources, k):
    data = _load_user_chunks(user_id)
    idx = list(np.flatnonzero(_source_mask(data, sources)))
    return [_item(data, i) for i in random.sample(idx, min(k, len(idx)))]


def has_any_chunks():
    with connect() as conn:
        return conn.one("SELECT COUNT(*) AS n FROM chunks")["n"] > 0


def import_chunks(rows, batch_size=500):
    """Bulk-insert chunks from the old ChromaDB store (one-time migration).

    rows: list of tuples (id, user_id, source, location, chunk_number, content, embedding_bytes, file_hash)
    """
    with connect() as conn:
        for start in range(0, len(rows), batch_size):
            conn.executemany(
                "INSERT INTO chunks (id, user_id, source, location, chunk_number, content, embedding, file_hash) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?) ON CONFLICT (id) DO NOTHING",
                rows[start:start + batch_size],
            )
    with _cache_lock:
        _cache.clear()


# ---------------------------------------------------------
# Chats (a list of saved conversations per user, like a chat app)
# ---------------------------------------------------------

def doc_set_key(document_names):
    """A stable key for a set of selected documents."""
    return json.dumps(sorted(document_names), ensure_ascii=False)


def chat_title(text, limit=48):
    """A short title from the first question: whole words, at most `limit` characters."""
    text = " ".join((text or "").split())
    if len(text) <= limit:
        return text or "New chat"
    cut = text[:limit].rsplit(" ", 1)[0] or text[:limit]
    return cut.rstrip(" ,.;:?!") + "…"


def create_conversation(user_id, title="New chat"):
    now = _now()
    with connect() as conn:
        row = conn.one(
            "INSERT INTO conversations (user_id, title, created_at, updated_at) "
            "VALUES (?, ?, ?, ?) RETURNING id",
            (user_id, chat_title(title), now, now),
        )
    return row["id"]


def get_conversation(user_id, conversation_id):
    try:
        conversation_id = int(conversation_id)
    except (TypeError, ValueError):
        return None
    with connect() as conn:
        return conn.one(
            "SELECT * FROM conversations WHERE id = ? AND user_id = ?", (conversation_id, user_id)
        )


def list_conversations(user_id, limit=100):
    """The user's chats, most recently used first."""
    with connect() as conn:
        return conn.all(
            "SELECT id, title, updated_at FROM conversations WHERE user_id = ? "
            "ORDER BY updated_at DESC, id DESC LIMIT ?",
            (user_id, limit),
        )


def rename_conversation(user_id, conversation_id, title):
    title = " ".join((title or "").split())[:80]
    if not title:
        return
    with connect() as conn:
        conn.execute(
            "UPDATE conversations SET title = ? WHERE id = ? AND user_id = ?",
            (title, conversation_id, user_id),
        )


def delete_conversation(user_id, conversation_id):
    with connect() as conn:
        conn.execute(
            "DELETE FROM chat_messages WHERE conversation_id = ? AND user_id = ?",
            (conversation_id, user_id),
        )
        conn.execute(
            "DELETE FROM conversations WHERE id = ? AND user_id = ?", (conversation_id, user_id)
        )


def add_chat_message(user_id, conversation_id, role, content, documents=()):
    now = _now()
    with connect() as conn:
        conn.execute(
            "INSERT INTO chat_messages (user_id, conversation_id, doc_set, role, content, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?)",
            (user_id, conversation_id, doc_set_key(documents), role, content, now),
        )
        conn.execute(
            "UPDATE conversations SET updated_at = ? WHERE id = ? AND user_id = ?",
            (now, conversation_id, user_id),
        )


def load_chat(user_id, conversation_id, limit=200):
    if not conversation_id:
        return []
    with connect() as conn:
        rows = conn.all(
            "SELECT role, content FROM ("
            "  SELECT id, role, content FROM chat_messages WHERE user_id = ? AND conversation_id = ?"
            "  ORDER BY id DESC LIMIT ?"
            ") AS recent ORDER BY id",
            (user_id, conversation_id, limit),
        )
    return [{"role": r["role"], "content": r["content"]} for r in rows]


def count_questions_asked(user_id):
    with connect() as conn:
        return conn.one(
            "SELECT COUNT(*) AS n FROM chat_messages WHERE user_id = ? AND role = 'user'", (user_id,)
        )["n"]


# ---------------------------------------------------------
# Quiz results and weak-topic tracking
# ---------------------------------------------------------

def save_quiz_result(user_id, documents, topic, question_type, difficulty, score, total,
                     timed_out=False, answers=None):
    """Save a finished quiz. answers: list of (topic, question_text, correct_bool)."""
    docs_json = json.dumps(sorted(documents), ensure_ascii=False)
    now = _now()
    with connect() as conn:
        conn.execute(
            "INSERT INTO quiz_results (user_id, documents, topic, question_type, difficulty, score, total, timed_out, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (user_id, docs_json, topic or "", question_type, difficulty, score, total,
             int(bool(timed_out)), now),
        )
        if answers:
            conn.executemany(
                "INSERT INTO quiz_answers (user_id, documents, topic, question, correct, created_at) "
                "VALUES (?, ?, ?, ?, ?, ?)",
                [(user_id, docs_json, (t or "General").strip()[:80], (q or "")[:500], int(bool(c)), now)
                 for t, q, c in answers],
            )


def quiz_history(user_id, limit=20):
    with connect() as conn:
        return conn.all(
            "SELECT * FROM quiz_results WHERE user_id = ? ORDER BY id DESC LIMIT ?", (user_id, limit)
        )


def quiz_summary(user_id):
    with connect() as conn:
        return conn.one(
            "SELECT COUNT(*) AS quizzes, COALESCE(SUM(score), 0) AS correct, COALESCE(SUM(total), 0) AS total "
            "FROM quiz_results WHERE user_id = ?",
            (user_id,),
        )


def topic_stats(user_id):
    """Accuracy per topic, weakest first. Only topics answered at least twice."""
    with connect() as conn:
        rows = conn.all(
            "SELECT MIN(topic) AS topic, COUNT(*) AS attempts, SUM(correct) AS correct "
            "FROM quiz_answers WHERE user_id = ? GROUP BY lower(topic)",
            (user_id,),
        )
    stats = []
    for r in rows:
        attempts = int(r["attempts"] or 0)
        correct = int(r["correct"] or 0)
        if attempts >= 2:
            stats.append({"topic": r["topic"], "attempts": attempts, "correct": correct,
                          "accuracy": correct / attempts})
    stats.sort(key=lambda s: (s["accuracy"], -s["attempts"]))
    return stats


def known_topics(user_id, limit=30):
    with connect() as conn:
        rows = conn.all(
            "SELECT MIN(topic) AS topic, COUNT(*) AS n FROM quiz_answers WHERE user_id = ? "
            "GROUP BY lower(topic) ORDER BY n DESC LIMIT ?",
            (user_id, limit),
        )
    return [r["topic"] for r in rows]


# ---------------------------------------------------------
# Summaries
# ---------------------------------------------------------

def _location_number(location):
    match = re.search(r"(\d+)\s*$", location or "")
    return int(match.group(1)) if match else 0


def document_sections(user_id, source):
    """A document's text in reading order: [(location, number, text)], one entry per page or slide."""
    with connect() as conn:
        rows = conn.all(
            "SELECT location, chunk_number, content FROM chunks WHERE user_id = ? AND source = ?",
            (user_id, source),
        )
    pages = {}
    for r in rows:
        pages.setdefault(r["location"] or "", []).append((r["chunk_number"] or 0, r["content"]))
    ordered = sorted(pages.items(), key=lambda item: (_location_number(item[0]), item[0]))
    return [(loc, _location_number(loc), "\n".join(t for _, t in sorted(parts))) for loc, parts in ordered]


def save_summary(user_id, source, title, length, content):
    with connect() as conn:
        row = conn.one(
            "INSERT INTO summaries (user_id, source, title, length, content, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?) RETURNING id",
            (user_id, source, title, length, content, _now()),
        )
    return row["id"]


def list_summaries(user_id, sources):
    wanted = list(sources)
    if not wanted:
        return []
    with connect() as conn:
        return conn.all(
            f"SELECT * FROM summaries WHERE user_id = ? AND source IN ({_placeholders(wanted)}) "
            "ORDER BY id DESC",
            (user_id, *wanted),
        )


def delete_summary(user_id, summary_id):
    with connect() as conn:
        conn.execute("DELETE FROM summaries WHERE id = ? AND user_id = ?", (summary_id, user_id))


# ---------------------------------------------------------
# Flashcards with simple spaced repetition (Leitner boxes)
# Box 1 = review again soon ... box 5 = well known.
# ---------------------------------------------------------

BOX_INTERVAL_DAYS = {1: 0, 2: 1, 3: 3, 4: 7, 5: 14}


def add_flashcards(user_id, documents, cards):
    """cards: list of (front, back, location)."""
    docs_json = json.dumps(sorted(documents), ensure_ascii=False)
    now = _now()
    with connect() as conn:
        conn.executemany(
            "INSERT INTO flashcards (user_id, documents, front, back, location, box, due_at, reviews, created_at) "
            "VALUES (?, ?, ?, ?, ?, 1, ?, 0, ?)",
            [(user_id, docs_json, f.strip(), b.strip(), (loc or "").strip(), now, now) for f, b, loc in cards],
        )


def _cards_for_documents(rows, documents):
    wanted = set(documents)
    picked = []
    for r in rows:
        try:
            card_docs = set(json.loads(r["documents"]))
        except (TypeError, ValueError):
            card_docs = set()
        if card_docs & wanted:
            picked.append(r)
    return picked


def list_flashcards(user_id, documents):
    with connect() as conn:
        rows = conn.all("SELECT * FROM flashcards WHERE user_id = ? ORDER BY id", (user_id,))
    return _cards_for_documents(rows, documents)


def due_flashcards(user_id, documents):
    now = _now()
    return sorted(
        [c for c in list_flashcards(user_id, documents) if c["due_at"] <= now],
        key=lambda c: (c["due_at"], c["id"]),
    )


def review_flashcard(user_id, card_id, knew_it):
    with connect() as conn:
        card = conn.one("SELECT box FROM flashcards WHERE id = ? AND user_id = ?", (card_id, user_id))
        if not card:
            return
        if knew_it:
            box = min(5, int(card["box"]) + 1)
            due = datetime.now(timezone.utc) + timedelta(days=BOX_INTERVAL_DAYS[box])
        else:
            box = 1
            due = datetime.now(timezone.utc) + timedelta(minutes=10)
        conn.execute(
            "UPDATE flashcards SET box = ?, due_at = ?, reviews = reviews + 1 WHERE id = ? AND user_id = ?",
            (box, due.isoformat(timespec="seconds"), card_id, user_id),
        )


def reset_flashcards_due(user_id, card_ids):
    if not card_ids:
        return
    with connect() as conn:
        conn.execute(
            f"UPDATE flashcards SET due_at = ? WHERE user_id = ? AND id IN ({_placeholders(card_ids)})",
            (_now(), user_id, *card_ids),
        )


def delete_flashcard(user_id, card_id):
    with connect() as conn:
        conn.execute("DELETE FROM flashcards WHERE id = ? AND user_id = ?", (card_id, user_id))
