from pathlib import Path
from typing import Optional
from rich.console import Console
from rich.panel import Panel
from rich.table import Table
import typer
import uvicorn

from mailcompanion.auth.browser_token import TokenManager, TokenCaptureError
from mailcompanion.outlook.client import OutlookClient
from mailcompanion.outlook.summarizer import summarize_messages
from mailcompanion.storage.database import MailDatabase
from mailcompanion.storage.exporter import export_messages_to_csv

app = typer.Typer(
    name="mailcompanion",
    help="Search, read, summarize, and export Outlook email via Outlook Web session tokens.",
    no_args_is_help=True,
)
console = Console()


def _build_client() -> OutlookClient:
    tm = TokenManager()
    tokens = tm.get_tokens(interactive=False)
    return OutlookClient(tokens, refresh_callback=lambda: tm.get_tokens(force_refresh=True))


@app.command()
def login(
    timeout: int = typer.Option(300, "--timeout", "-t", help="Sign-in timeout in seconds"),
) -> None:
    """Open Outlook on the web to sign in and cache your browser session."""
    tm = TokenManager()
    console.print(f"[cyan]Opening browser for Outlook Web sign-in (timeout: {timeout}s)...[/cyan]")
    try:
        tokens = tm.get_tokens(force_refresh=True, interactive=True, timeout_ms=timeout * 1000)
        audience = "Microsoft Graph" if tokens.graph_token else "Outlook REST"
        console.print(f"[green]Signed in successfully![/green] Active API token: [bold]{audience}[/bold]")
    except TokenCaptureError as exc:
        console.print(f"[red]Login failed:[/red] {exc}")
        raise typer.Exit(code=1)


@app.command()
def logout() -> None:
    """Clear the persistent browser profile, Keychain token, and cached session cookies."""
    tm = TokenManager()
    tm.clear_session()
    console.print("[yellow]Session cleared. Run `mailcompanion login` to sign in again.[/yellow]")


@app.command()
def search(
    query: str = typer.Argument("", help='Optional free-text/KQL query, e.g. "CIOL"'),
    subject: Optional[str] = typer.Option(None, "--subject", "-s", help="Full or partial subject match"),
    from_address: Optional[str] = typer.Option(None, "--from", "-f", help="Full or partial sender address/name match"),
    past_days: Optional[int] = typer.Option(None, "--days", "-d", help="Only messages from the past N days"),
    date_from: Optional[str] = typer.Option(None, "--after", help="Start date (YYYY-MM-DD)"),
    date_to: Optional[str] = typer.Option(None, "--before", help="End date (YYYY-MM-DD)"),
    limit: int = typer.Option(20, "--limit", "-n", help="Maximum number of emails to return"),
    offline: bool = typer.Option(False, "--offline", help="Search local SQLite cache instead of live Outlook"),
) -> None:
    """Search Outlook messages with optional subject, sender, and date range filters."""
    db = MailDatabase()

    if offline:
        messages = db.search_cached(
            keyword=query,
            subject=subject,
            from_address=from_address,
            past_days=past_days,
            date_from=date_from,
            date_to=date_to,
            limit=limit,
        )
    else:
        client = _build_client()
        messages = client.search_messages(
            query=query,
            limit=limit,
            subject=subject,
            from_address=from_address,
            past_days=past_days,
            date_from=date_from,
            date_to=date_to,
        )
        db.upsert_messages(messages)

    if not messages:
        console.print("[yellow]No matching emails found.[/yellow]")
        return

    table = Table(title=f"Outlook Search Results ({len(messages)})", show_lines=True)
    table.add_column("Date", style="cyan", no_wrap=True)
    table.add_column("From", style="green")
    table.add_column("Subject", style="bold white")
    table.add_column("ID", style="dim")

    for msg in messages:
        sender = f"{msg.sender_name} <{msg.sender_email}>".strip()
        table.add_row(msg.received_date_short, sender, msg.subject, msg.id[:16] + "...")

    console.print(table)


@app.command()
def read(
    message_id: str = typer.Argument(..., help="Full message ID from Outlook"),
) -> None:
    """Fetch and display the full plain-text body of a specific email."""
    db = MailDatabase()
    client = _build_client()

    msg = client.get_message(message_id)
    db.upsert_messages([msg])

    header = (
        f"[bold]Subject:[/bold] {msg.subject}\n"
        f"[bold]From:[/bold] {msg.sender_name} <{msg.sender_email}>\n"
        f"[bold]Date:[/bold] {msg.received_date_short}"
    )
    console.print(Panel(header, title="Message Details", border_style="cyan"))
    console.print(msg.body_text or msg.body_preview or "(Empty body)")


@app.command()
def summarize(
    query: str = typer.Argument("", help='Optional search query to summarize, e.g. "CIOL"'),
    subject: Optional[str] = typer.Option(None, "--subject", "-s", help="Full or partial subject match"),
    from_address: Optional[str] = typer.Option(None, "--from", "-f", help="Full or partial sender address/name match"),
    past_days: Optional[int] = typer.Option(None, "--days", "-d", help="Only messages from the past N days"),
    date_from: Optional[str] = typer.Option(None, "--after", help="Start date (YYYY-MM-DD)"),
    date_to: Optional[str] = typer.Option(None, "--before", help="End date (YYYY-MM-DD)"),
    instruction: str = typer.Option(
        "Summarize the key points, deadlines, and action items.",
        "--prompt",
        "-p",
        help="Custom summarization instruction",
    ),
    limit: int = typer.Option(10, "--limit", "-n", help="Max number of matching emails to analyze"),
) -> None:
    """Search matching emails, fetch full text, and summarize them using your configured LLM."""
    db = MailDatabase()
    client = _build_client()

    with console.status("[cyan]Searching matching emails...[/cyan]"):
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
        db.upsert_messages(full_messages)

    if not full_messages:
        console.print("[yellow]No matching emails found to summarize.[/yellow]")
        return

    with console.status(f"[cyan]Summarizing {len(full_messages)} emails...[/cyan]"):
        summary_text = summarize_messages(full_messages, instruction=instruction)

    console.print(Panel(summary_text, title=f"Summary ({len(full_messages)} emails)", border_style="green"))


@app.command()
def export(
    output: Path = typer.Argument(Path("export.csv"), help="Destination CSV file path"),
    query: str = typer.Option("", "--query", "-q", help="Optional search query"),
    subject: Optional[str] = typer.Option(None, "--subject", "-s", help="Full or partial subject match"),
    from_address: Optional[str] = typer.Option(None, "--from", "-f", help="Full or partial sender match"),
    past_days: Optional[int] = typer.Option(None, "--days", "-d", help="Only messages from the past N days"),
    date_from: Optional[str] = typer.Option(None, "--after", help="Start date (YYYY-MM-DD)"),
    date_to: Optional[str] = typer.Option(None, "--before", help="End date (YYYY-MM-DD)"),
    limit: int = typer.Option(100, "--limit", "-n", help="Maximum rows to export"),
) -> None:
    """Export search results or cached messages to a CSV file."""
    db = MailDatabase()
    has_live_filters = any([query.strip(), subject, from_address, past_days is not None, date_from, date_to])

    if has_live_filters:
        client = _build_client()
        messages = client.search_messages(
            query=query,
            limit=limit,
            subject=subject,
            from_address=from_address,
            past_days=past_days,
            date_from=date_from,
            date_to=date_to,
        )
        db.upsert_messages(messages)
    else:
        messages = db.search_cached("", limit=limit)

    if not messages:
        console.print("[yellow]No messages available to export.[/yellow]")
        return

    saved_path = export_messages_to_csv(messages, output)
    console.print(f"[green]Exported {len(messages)} emails to[/green] [bold]{saved_path}[/bold]")


@app.command()
def serve(
    host: str = typer.Option("127.0.0.1", "--host"),
    port: int = typer.Option(8000, "--port"),
) -> None:
    """Start the FastAPI REST server and Web UI."""
    uvicorn.run("mailcompanion.api.app:app", host=host, port=port, reload=False)


if __name__ == "__main__":
    app()
