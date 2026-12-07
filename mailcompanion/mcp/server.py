from typing import Optional
from mcp.server.mcpserver import MCPServer

from mailcompanion.auth.browser_token import TokenManager
from mailcompanion.outlook.client import OutlookClient
from mailcompanion.outlook.summarizer import summarize_messages
from mailcompanion.storage.database import MailDatabase

mcp = MCPServer(
    "Mail Companion",
    instructions=(
        "Search, read, and summarize the user's personal or school Outlook mailbox. "
        "Supports free-text queries, partial/full subject and sender matching, "
        "relative past_days windows, and explicit YYYY-MM-DD date ranges."
    ),
)

_token_manager = TokenManager()
_db = MailDatabase()


def _get_client() -> OutlookClient:
    tokens = _token_manager.get_tokens(interactive=False)
    return OutlookClient(
        tokens,
        refresh_callback=lambda: _token_manager.get_tokens(force_refresh=True),
    )


@mcp.tool()
def search_emails(
    query: str = "",
    subject: Optional[str] = None,
    from_address: Optional[str] = None,
    past_days: Optional[int] = None,
    date_from: Optional[str] = None,
    date_to: Optional[str] = None,
    limit: int = 20,
    offline: bool = False,
) -> list[dict]:
    """
    Search Outlook emails with flexible filters.

    Args:
        query: Optional keyword or KQL search phrase (e.g., "CIOL" or "grade posted").
        subject: Full or partial case-insensitive substring to match in the email subject.
        from_address: Full or partial case-insensitive substring to match in sender email or display name (e.g., "instructure.com" or "Sandy").
        past_days: Only return emails received within the last N days (e.g., 7 for past week).
        date_from: Inclusive start date in YYYY-MM-DD or ISO-8601 format (e.g., "2026-09-01").
        date_to: Inclusive end date in YYYY-MM-DD or ISO-8601 format (e.g., "2026-09-30").
        limit: Maximum number of matching emails to return (default 20).
        offline: If True, search only the local SQLite cache instead of live Outlook.
    """
    if offline:
        messages = _db.search_cached(
            keyword=query,
            subject=subject,
            from_address=from_address,
            past_days=past_days,
            date_from=date_from,
            date_to=date_to,
            limit=limit,
        )
    else:
        client = _get_client()
        messages = client.search_messages(
            query=query,
            limit=limit,
            subject=subject,
            from_address=from_address,
            past_days=past_days,
            date_from=date_from,
            date_to=date_to,
        )
        _db.upsert_messages(messages)

    return [
        {
            "id": m.id,
            "received_at": m.received_at,
            "sender_name": m.sender_name,
            "sender_email": m.sender_email,
            "subject": m.subject,
            "body_preview": m.body_preview,
        }
        for m in messages
    ]


@mcp.tool()
def read_email(message_id: str) -> dict:
    """
    Fetch the full plain-text body and metadata of a specific Outlook email by ID.
    """
    client = _get_client()
    msg = client.get_message(message_id)
    _db.upsert_messages([msg])
    return msg.model_dump()


@mcp.tool()
def summarize_emails(
    query: str = "",
    subject: Optional[str] = None,
    from_address: Optional[str] = None,
    past_days: Optional[int] = None,
    date_from: Optional[str] = None,
    date_to: Optional[str] = None,
    instruction: str = "Summarize the key points, action items, and deadlines.",
    limit: int = 10,
) -> dict:
    """
    Search matching Outlook emails, read their full content, and generate an AI summary.
    """
    client = _get_client()
    matches = client.search_messages(
        query=query,
        limit=limit,
        subject=subject,
        from_address=from_address,
        past_days=past_days,
        date_from=date_from,
        date_to=date_to,
    )
    full_messages = [client.get_message(m.id) for m in matches]
    _db.upsert_messages(full_messages)
    summary = summarize_messages(full_messages, instruction=instruction)
    return {
        "matched_count": len(full_messages),
        "summary": summary,
    }


def main() -> None:
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
