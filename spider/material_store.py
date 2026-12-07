"""SQLite storage for the material collector."""

import json
import sqlite3
from datetime import datetime, timezone


COUNTS = {'liked_count': '点赞', 'comment_count': '评论', 'collected_count': '收藏'}

SCHEMA = """
PRAGMA foreign_keys = ON;
CREATE TABLE IF NOT EXISTS bloggers (
    user_id TEXT NOT NULL PRIMARY KEY,
    profile_url TEXT NOT NULL,
    nickname TEXT,
    follow_status TEXT,
    bio TEXT,
    backfill_status TEXT NOT NULL DEFAULT 'pending'
        CHECK (backfill_status IN ('pending', 'failed', 'done')),
    last_backfill_at TEXT,
    backfilled_at TEXT,
    last_daily_success_at TEXT,
    last_error TEXT
);
CREATE TABLE IF NOT EXISTS notes (
    note_id TEXT NOT NULL PRIMARY KEY,
    user_id TEXT NOT NULL REFERENCES bloggers(user_id),
    nickname TEXT,
    note_url TEXT NOT NULL,
    request_url TEXT NOT NULL,
    title TEXT,
    description TEXT,
    content TEXT,
    note_type TEXT,
    published_at TEXT,
    liked_count INTEGER,
    comment_count INTEGER,
    collected_count INTEGER,
    note_snapshot_json TEXT NOT NULL,
    first_selected_at TEXT NOT NULL,
    last_selected_at TEXT NOT NULL,
    download_status TEXT NOT NULL DEFAULT 'pending'
        CHECK (download_status IN ('pending', 'failed', 'done')),
    media_path TEXT,
    downloaded_at TEXT,
    download_error TEXT
);
CREATE INDEX IF NOT EXISTS notes_user_published ON notes(user_id, published_at);
CREATE INDEX IF NOT EXISTS notes_download_status ON notes(download_status);
CREATE TABLE IF NOT EXISTS hot_covers (
    note_id TEXT NOT NULL PRIMARY KEY REFERENCES notes(note_id),
    filename TEXT NOT NULL COLLATE NOCASE UNIQUE
);
"""


def utc_now():
    return datetime.now(timezone.utc).isoformat(timespec='seconds')


def prepare_database(db: sqlite3.Connection):
    db.row_factory = sqlite3.Row
    columns = {row['name'] for row in db.execute('PRAGMA table_info(notes)')}
    missing = sorted({'nickname', 'content'} - columns)
    if columns and missing:
        raise RuntimeError(f'现有 notes 表缺少 {", ".join(missing)}，请先执行素材库迁移 SQL')
    db.executescript(SCHEMA)


def sync_bloggers(db, bloggers):
    with db:
        db.executemany("""
            INSERT INTO bloggers (user_id, profile_url, nickname, follow_status, bio)
            VALUES (:user_id, :profile_url, :nickname, :follow_status, :bio)
            ON CONFLICT(user_id) DO UPDATE SET profile_url = excluded.profile_url,
                nickname = excluded.nickname, follow_status = excluded.follow_status,
                bio = excluded.bio
        """, bloggers)


def record_scan(db, user_id, backfill, error):
    now = utc_now()
    with db:
        if backfill:
            db.execute("""
                UPDATE bloggers SET backfill_status = ?, last_backfill_at = ?,
                    backfilled_at = CASE WHEN ? IS NULL THEN ? ELSE backfilled_at END,
                    last_error = ? WHERE user_id = ?
            """, ('failed' if error else 'done', now, error, now, error, user_id))
        else:
            db.execute("""
                UPDATE bloggers SET
                    last_daily_success_at = CASE WHEN ? IS NULL THEN ? ELSE last_daily_success_at END,
                    last_error = ? WHERE user_id = ?
            """, (error, now, error, user_id))


def save_selected_note(db, note, request_url):
    note_id = note['note_id']
    now = utc_now()
    with db:
        previous = db.execute(
            'SELECT liked_count, comment_count, collected_count FROM notes WHERE note_id = ?', (note_id,),
        ).fetchone()
        db.execute("""
            INSERT INTO notes (
                note_id, user_id, nickname, note_url, request_url, title, description, note_type, published_at,
                liked_count, comment_count, collected_count, note_snapshot_json,
                first_selected_at, last_selected_at
            ) VALUES (
                :note_id, :user_id, :nickname, :note_url, :request_url, :title, :desc, :note_type, :upload_time,
                :liked_count, :comment_count, :collected_count, :snapshot, :now, :now
            ) ON CONFLICT(note_id) DO UPDATE SET
                nickname = COALESCE(notes.nickname, excluded.nickname),
                request_url = excluded.request_url, title = excluded.title, description = excluded.description,
                note_type = excluded.note_type, published_at = excluded.published_at,
                liked_count = COALESCE(excluded.liked_count, notes.liked_count),
                comment_count = COALESCE(excluded.comment_count, notes.comment_count),
                collected_count = COALESCE(excluded.collected_count, notes.collected_count),
                note_snapshot_json = excluded.note_snapshot_json, last_selected_at = excluded.last_selected_at
        """, {
            **note, 'nickname': note.get('nickname') or None, 'request_url': request_url,
            'snapshot': json.dumps(note, ensure_ascii=False), 'now': now,
        })
    return previous
