from datetime import datetime
from typing import Optional
from pydantic import BaseModel


class EmailMessage(BaseModel):
    id: str
    subject: str = "(No Subject)"
    sender_name: str = ""
    sender_email: str = ""
    received_at: str = ""
    body_preview: str = ""
    body_text: Optional[str] = None
    web_link: Optional[str] = None

    @property
    def received_date_short(self) -> str:
        if not self.received_at:
            return ""
        try:
            dt = datetime.fromisoformat(self.received_at.replace("Z", "+00:00"))
            return dt.strftime("%Y-%m-%d %H:%M")
        except ValueError:
            return self.received_at[:16]
