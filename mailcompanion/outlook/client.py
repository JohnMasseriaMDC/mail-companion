from datetime import datetime, timedelta, timezone
from typing import Any, Callable, Optional
from bs4 import BeautifulSoup
import httpx

from mailcompanion.auth.browser_token import TokenBundle
from mailcompanion.models import EmailMessage


def html_to_plain_text(html_content: str) -> str:
    if not html_content:
        return ""
    soup = BeautifulSoup(html_content, "html.parser")
    for tag in soup(["script", "style"]):
        tag.decompose()
    lines = [line.strip() for line in soup.get_text(separator="\n").splitlines()]
    return "\n".join(line for line in lines if line)


def parse_iso_bound(value: str, end_of_day: bool = False) -> datetime:
    """Parse YYYY-MM-DD or full ISO-8601 string into a timezone-aware UTC datetime."""
    clean = value.strip()
    if len(clean) == 10:
        dt = datetime.fromisoformat(clean)
        if end_of_day:
            dt = dt.replace(hour=23, minute=59, second=59, microsecond=999999)
        return dt.replace(tzinfo=timezone.utc)
    dt = datetime.fromisoformat(clean.replace("Z", "+00:00"))
    return dt if dt.tzinfo else dt.replace(tzinfo=timezone.utc)


class OutlookClient:
    """
    Queries Outlook mailbox messages using the Bearer token captured from Outlook Web.
    Supports both Microsoft Graph v1.0 and Outlook REST v2.0, with automatic 401 refresh
    and @odata.nextLink pagination.
    """

    def __init__(
        self,
        tokens: TokenBundle,
        http_client: httpx.Client | None = None,
        refresh_callback: Optional[Callable[[], TokenBundle]] = None,
    ) -> None:
        self._apply_tokens(tokens)
        self._external_client = http_client
        self._refresh_callback = refresh_callback

    def _apply_tokens(self, tokens: TokenBundle) -> None:
        if tokens.graph_token:
            host = ".".join(("graph", "microsoft", "com"))
            self.base_url = f"https://{host}/v1.0"
            self.token = tokens.graph_token
            self.is_graph = True
        elif tokens.outlook_token:
            host = ".".join(("outlook", "office", "com"))
            self.base_url = f"https://{host}/api/v2.0"
            self.token = tokens.outlook_token
            self.is_graph = False
        else:
            raise ValueError("TokenBundle does not contain an active Outlook or Graph token.")

        self.headers = {
            "Authorization": f"Bearer {self.token}",
            "Accept": "application/json",
            "ConsistencyLevel": "eventual",
        }

    def _get(
        self,
        path_or_url: str,
        params: Optional[dict[str, Any]] = None,
        retry_on_401: bool = True,
    ) -> dict[str, Any]:
        url = (
            path_or_url
            if path_or_url.startswith(("http://", "https://"))
            else f"{self.base_url}{path_or_url}"
        )
        if self._external_client is not None:
            resp = self._external_client.get(url, headers=self.headers, params=params)
        else:
            with httpx.Client(timeout=25.0) as client:
                resp = client.get(url, headers=self.headers, params=params)

        if resp.status_code == 401 and retry_on_401 and self._refresh_callback is not None:
            new_tokens = self._refresh_callback()
            self._apply_tokens(new_tokens)
            return self._get(path_or_url, params=params, retry_on_401=False)

        resp.raise_for_status()
        return resp.json()

    def search_messages(
        self,
        query: str = "",
        limit: int = 25,
        subject: Optional[str] = None,
        from_address: Optional[str] = None,
        past_days: Optional[int] = None,
        date_from: Optional[str] = None,
        date_to: Optional[str] = None,
        max_pages: int = 20,
    ) -> list[EmailMessage]:
        """
        Search Outlook messages supporting:
        - Free-text / KQL query (`query`)
        - Full or partial case-insensitive `subject` match
        - Full or partial case-insensitive `from_address` (matches sender email or display name)
        - Relative `past_days` (e.g. 7 for last 7 days)
        - Explicit `date_from` and/or `date_to` (YYYY-MM-DD or ISO-8601)
        - Automatic `@odata.nextLink` pagination up to `max_pages`
        """
        select_fields = (
            "id,subject,from,receivedDateTime,bodyPreview,webLink"
            if self.is_graph
            else "Id,Subject,From,ReceivedDateTime,BodyPreview,WebLink"
        )

        start_dt: Optional[datetime] = None
        end_dt: Optional[datetime] = None
        if past_days is not None:
            start_dt = datetime.now(timezone.utc) - timedelta(days=past_days)
        if date_from:
            start_dt = parse_iso_bound(date_from, end_of_day=False)
        if date_to:
            end_dt = parse_iso_bound(date_to, end_of_day=True)

        kql_parts: list[str] = []
        if query.strip():
            kql_parts.append(query.strip().strip('"'))
        if subject and subject.strip():
            kql_parts.append(f"subject:{subject.strip()}")
        if from_address and from_address.strip():
            kql_parts.append(f"from:{from_address.strip()}")

        has_client_filters = bool(subject or from_address or start_dt or end_dt)
        fetch_limit = min(max(limit * 4, 50), 250) if has_client_filters else min(limit, 250)

        params: Optional[dict[str, Any]] = {
            "$top": fetch_limit,
            "$select": select_fields,
        }

        if kql_parts:
            params["$search"] = f'"{" ".join(kql_parts)}"'
        else:
            date_field = "receivedDateTime" if self.is_graph else "ReceivedDateTime"
            params["$orderby"] = f"{date_field} desc"
            filter_clauses: list[str] = []
            if start_dt:
                filter_clauses.append(f"{date_field} ge {start_dt.strftime('%Y-%m-%dT%H:%M:%SZ')}")
            if end_dt:
                filter_clauses.append(f"{date_field} le {end_dt.strftime('%Y-%m-%dT%H:%M:%SZ')}")
            if filter_clauses:
                params["$filter"] = " and ".join(filter_clauses)

        subj_needle = subject.strip().lower() if subject else ""
        from_needle = from_address.strip().lower() if from_address else ""

        filtered: list[EmailMessage] = []
        next_target: Optional[str] = "/me/messages"
        pages_fetched = 0

        while next_target and len(filtered) < limit and pages_fetched < max_pages:
            data = self._get(next_target, params=params)
            pages_fetched += 1

            # Subsequent @odata.nextLink URLs already carry $skiptoken and query options
            params = None
            next_target = data.get("@odata.nextLink") or data.get("@odata.nextlink")

            for item in data.get("value", []):
                msg = self._normalize_message(item)
                if subj_needle and subj_needle not in msg.subject.lower():
                    continue
                if from_needle:
                    sender_blob = f"{msg.sender_name} {msg.sender_email}".lower()
                    if from_needle not in sender_blob:
                        continue
                if (start_dt or end_dt) and msg.received_at:
                    try:
                        msg_dt = parse_iso_bound(msg.received_at)
                        if start_dt and msg_dt < start_dt:
                            continue
                        if end_dt and msg_dt > end_dt:
                            continue
                    except ValueError:
                        pass
                filtered.append(msg)
                if len(filtered) >= limit:
                    break

        return filtered

    def get_message(self, message_id: str) -> EmailMessage:
        select_fields = (
            "id,subject,from,receivedDateTime,bodyPreview,body,webLink"
            if self.is_graph
            else "Id,Subject,From,ReceivedDateTime,BodyPreview,Body,WebLink"
        )
        data = self._get(f"/me/messages/{message_id}", params={"$select": select_fields})
        return self._normalize_message(data)

    @staticmethod
    def _normalize_message(raw: dict[str, Any]) -> EmailMessage:
        msg_id = raw.get("id") or raw.get("Id") or ""
        subject = raw.get("subject") or raw.get("Subject") or "(No Subject)"
        received_at = raw.get("receivedDateTime") or raw.get("ReceivedDateTime") or ""
        preview = raw.get("bodyPreview") or raw.get("BodyPreview") or ""
        web_link = raw.get("webLink") or raw.get("WebLink")

        sender_obj = raw.get("from") or raw.get("From") or {}
        email_addr = sender_obj.get("emailAddress") or sender_obj.get("EmailAddress") or {}
        sender_name = email_addr.get("name") or email_addr.get("Name") or ""
        sender_email = email_addr.get("address") or email_addr.get("Address") or ""

        body_obj = raw.get("body") or raw.get("Body") or {}
        body_content = body_obj.get("content") or body_obj.get("Content") or ""
        body_type = (body_obj.get("contentType") or body_obj.get("ContentType") or "text").lower()

        body_text = html_to_plain_text(body_content) if body_type == "html" else body_content

        return EmailMessage(
            id=msg_id,
            subject=subject,
            sender_name=sender_name,
            sender_email=sender_email,
            received_at=received_at,
            body_preview=preview,
            body_text=body_text or None,
            web_link=web_link,
        )
