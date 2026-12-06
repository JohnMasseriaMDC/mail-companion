import csv
from pathlib import Path
from mailcompanion.models import EmailMessage


def export_messages_to_csv(messages: list[EmailMessage], output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [
        "id",
        "received_at",
        "sender_name",
        "sender_email",
        "subject",
        "body_preview",
        "web_link",
    ]
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for msg in messages:
            writer.writerow(
                {
                    "id": msg.id,
                    "received_at": msg.received_at,
                    "sender_name": msg.sender_name,
                    "sender_email": msg.sender_email,
                    "subject": msg.subject,
                    "body_preview": msg.body_preview,
                    "web_link": msg.web_link or "",
                }
            )
    return output_path
