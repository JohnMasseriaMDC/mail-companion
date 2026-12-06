# Mail Companion (v0.6.0)

A personal AI-searchable Outlook mailbox companion inspired by Scott Hanselman's `OpenCalendarCompanion` zero-registration token capture architecture.

## Features
- **Zero-Registration Auth (`auth/`)**: Reuses your Outlook Web sign-in via a persistent browser profile (`~/.mailcompanion/browser_profile`) and caches short-lived Bearer tokens in your OS Keychain (`keyring`) for instant CLI execution.
- **Automatic `401` Recovery (`outlook/`)**: Automatically refreshes expired tokens and retries failed requests seamlessly.
- **Flexible Search (`outlook/`, `storage/`, `cli/`)**: Search by free-text/KQL, full or partial `subject`, full or partial `from_address` (email or display name), relative `past_days`, or explicit `date_from` / `date_to` ranges—both online and offline via SQLite.
- **Summarization & CSV Export**: Summarize matching emails using Ollama or any OpenAI-compatible endpoint, or export results to CSV.
- **MCP Server (`mcp/`)**: Exposes `search_emails`, `read_email`, and `summarize_emails` over `stdio` for Claude Desktop and other MCP-compatible AI assistants.
- **REST API & Web UI (`api/`)**: FastAPI server and dark-mode single-page interface at `http://127.0.0.1:8000`.

## Quickstart
```bash
unzip -o mail-companion.zip -d ~/Projects/
cd ~/Projects/mail-companion
source .venv/bin/activate
pip install -e ".[dev]"
pytest
mailcompanion login
```
