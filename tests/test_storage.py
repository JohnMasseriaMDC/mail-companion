from datetime import datetime, timedelta, timezone
from pathlib import Path
from mailcompanion.models import EmailMessage
from mailcompanion.storage.database import MailDatabase
from mailcompanion.storage.exporter import export_messages_to_csv


def test_sqlite_upsert_and_filtered_offline_search(tmp_path: Path):
    db = MailDatabase(db_path=tmp_path / "test.db")
    now = datetime.now(timezone.utc)
    recent_iso = (now - timedelta(days=3)).strftime("%Y-%m-%dT%H:%M:%SZ")
    old_iso = (now - timedelta(days=45)).strftime("%Y-%m-%dT%H:%M:%SZ")

    msgs = [
        EmailMessage(
            id="1",
            subject="COP 1047C Syllabus Update",
            sender_name="Sandy Mujica",
            sender_email="smujica@mdc.edu",
            received_at=recent_iso,
            body_preview="Welcome to Python.",
        ),
        EmailMessage(
            id="2",
            subject="COP 1047C Archive",
            sender_name="Sandy Mujica",
            sender_email="smujica@mdc.edu",
            received_at=old_iso,
            body_preview="Old term.",
        ),
    ]
    db.upsert_messages(msgs)

    cached = db.search_cached(subject="Syllabus", from_address="mdc.edu", past_days=10)
    assert len(cached) == 1
    assert cached[0].id == "1"


def test_csv_export(tmp_path: Path):
    out_file = tmp_path / "canvas.csv"
    msgs = [
        EmailMessage(
            id="1",
            subject="Assignment 1",
            sender_name="Canvas",
            sender_email="notifications@instructure.com",
            received_at="2026-09-05T09:00:00Z",
            body_preview="Graded",
        )
    ]
    export_messages_to_csv(msgs, out_file)
    content = out_file.read_text(encoding="utf-8")
    assert "notifications@instructure.com" in content
    assert "Assignment 1" in content
