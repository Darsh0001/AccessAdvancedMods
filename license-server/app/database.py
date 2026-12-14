# M03: AAM License Server - database
import sqlite3

from config import DB_PATH


# M03-F001: get_conn
def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


# M03-S001: init_db - idempotent
def init_db():
    with get_conn() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS clients (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id    TEXT    NOT NULL UNIQUE,
                tier         INTEGER NOT NULL DEFAULT 1,
                expires      TEXT    NOT NULL,
                is_active    INTEGER NOT NULL DEFAULT 1,
                note         TEXT,
                token_hash   TEXT,
                created_at   TEXT    DEFAULT (datetime('now')),
                last_seen    TEXT
            )""")
        cols = {r["name"] for r in conn.execute("PRAGMA table_info(clients)")}
        for col in ("token_hash", "created_at", "last_seen"):
            if col not in cols:
                conn.execute(f"ALTER TABLE clients ADD COLUMN {col} TEXT")
        conn.commit()


# M03-F002: get_client
def get_client(client_id: str):
    with get_conn() as conn:
        return conn.execute("SELECT * FROM clients WHERE client_id = ?", (client_id,)).fetchone()


# M03-S002: touch_client
def touch_client(client_id: str):
    with get_conn() as conn:
        conn.execute("UPDATE clients SET last_seen = datetime('now') WHERE client_id = ?", (client_id,))
        conn.commit()
