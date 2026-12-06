from datetime import datetime, timedelta, timezone
from pathlib import Path
import sqlite3
from typing import Optional

from mailcompanion.config import DB_PATH, ensure_app_dirs
from mailcompanion.models import EmailMessage
from mailcompanion.outlook.client import parse_iso_bound


class MailDatabase:
    def __init__(self, db_path: Path = DB_PATH) -> None:
        if db_path == DB_PATH:
            ensure_app_dirs()
        self.db_path = db_path
        self._init_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_schema(self) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS messages (
                    id TEXT PRIMARY KEY,
                    subject TEXT NOT NULL,
                    sender_name TEXT,
                    sender_email TEXT,
                    received_at TEXT,
                    body_preview TEXT,
                    body_text TEXT,
                    web_link TEXT,
                    cached_at TEXT DEFAULT CURRENT_TIMESTAMP
                )
                """
            )

    def upsert_messages(self, messages: list[EmailMessage]) -> None:
        if not messages:
            return
        with self._connect() as conn:
            conn.executemany(
                """
                INSERT INTO messages (
                    id, subject, sender_name, sender_email, received_at,
                    body_preview, body_text, web_link
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(id) DO UPDATE SET
                    subject = excluded.subject,
                    sender_name = excluded.sender_name,
                    sender_email = excluded.sender_email,
                    received_at = excluded.received_at,
                    body_preview = excluded.body_preview,
                    body_text = COALESCE(excluded.body_text, messages.body_text),
                    web_link = COALESCE(excluded.web_link, messages.web_link),
                    cached_at = CURRENT_TIMESTAMP
                """,
                [
                    (
                        m.id,
                        m.subject,
                        m.sender_name,
                        m.sender_email,
                        m.received_at,
                        m.body_preview,
                        m.body_text,
                        m.web_link,
                    )
                    for m in messages
                ],
            )

    def get_message(self, message_id: str) -> EmailMessage | None:
        with self._connect() as conn:
            row = conn.execute("SELECT * FROM messages WHERE id = ?", (message_id,)).fetchone()
            if not row:
                return None
            return self._row_to_model(row)

    def search_cached(
        self,
        keyword: str = "",
        subject: Optional[str] = None,
        from_address: Optional[str] = None,
        past_days: Optional[int] = None,
        date_from: Optional[str] = None,
        date_to: Optional[str] = None,
        limit: int = 50,
    ) -> list[EmailMessage]:
        clauses: list[str] = []
        params: list[str] = []

        if keyword.strip():
            like = f"%{keyword.strip()}%"
            clauses.append(
                "(subject LIKE ? OR sender_email LIKE ? OR sender_name LIKE ? OR body_preview LIKE ?)"
            )
            params.extend([like, like, like, like])

        if subject and subject.strip():
            clauses.append("subject LIKE ?")
            params.append(f"%{subject.strip()}%")

        if from_address and from_address.strip():
            like_from = f"%{from_address.strip()}%"
            clauses.append("(sender_email LIKE ? OR sender_name LIKE ?)")
            params.extend([like_from, like_from])

        where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        sql = f"SELECT * FROM messages {where_sql} ORDER BY received_at DESC"

        start_dt: Optional[datetime] = None
        end_dt: Optional[datetime] = None
        if past_days is not None:
            start_dt = datetime.now(timezone.utc) - timedelta(days=past_days)
        if date_from:
            start_dt = parse_iso_bound(date_from, end_of_day=False)
        if date_to:
            end_dt = parse_iso_bound(date_to, end_of_day=True)

        with self._connect() as conn:
            rows = conn.execute(sql, params).fetchall()

        results: list[EmailMessage] = []
        for row in rows:
            msg = self._row_to_model(row)
            if (start_dt or end_dt) and msg.received_at:
                try:
                    msg_dt = parse_iso_bound(msg.received_at)
                    if start_dt and msg_dt < start_dt:
                        continue
                    if end_dt and msg_dt > end_dt:
                        continue
                except ValueError:
                    pass
            results.append(msg)
            if len(results) >= limit:
                break

        return results

    @staticmethod
    def _row_to_model(row: sqlite3.Row) -> EmailMessage:
        return EmailMessage(
            id=row["id"],
            subject=row["subject"],
            sender_name=row["sender_name"] or "",
            sender_email=row["sender_email"] or "",
            received_at=row["received_at"] or "",
            body_preview=row["body_preview"] or "",
            body_text=row["body_text"],
            web_link=row["web_link"],
        )
