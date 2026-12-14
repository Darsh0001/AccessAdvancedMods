-- clients.db snapshot taken 2026-12-14 (nightly backups go to Google Drive)
-- Restore: sqlite3 /opt/stacks/aam-license/data/clients.db < clients.sql
PRAGMA foreign_keys=OFF;
BEGIN TRANSACTION;
CREATE TABLE clients (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id    TEXT    NOT NULL UNIQUE,
                tier         INTEGER NOT NULL DEFAULT 1,
                expires      TEXT    NOT NULL,
                is_active    INTEGER NOT NULL DEFAULT 1,
                note         TEXT,
                token_hash   TEXT,
                created_at   TEXT    DEFAULT (datetime('now')),
                last_seen    TEXT
            );
INSERT INTO clients VALUES(1,'TESTCO',4,'2030-01-01',1,'Test client','645035bac740d812aa3d47c4bfe82057e5c4509203b4ee94827390a9780307d7','2026-09-25 18:34:56','2026-09-30 18:36:42');
PRAGMA writable_schema=ON;
CREATE TABLE IF NOT EXISTS sqlite_sequence(name,seq);
DELETE FROM sqlite_sequence;
INSERT INTO sqlite_sequence VALUES('clients',1);
PRAGMA writable_schema=OFF;
COMMIT;
