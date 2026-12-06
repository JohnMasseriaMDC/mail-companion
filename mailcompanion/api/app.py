from typing import Optional
from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import HTMLResponse, Response
from pydantic import BaseModel

from mailcompanion.auth.browser_token import TokenManager, TokenCaptureError
from mailcompanion.models import EmailMessage
from mailcompanion.outlook.client import OutlookClient
from mailcompanion.outlook.summarizer import summarize_messages
from mailcompanion.storage.database import MailDatabase

app = FastAPI(title="Mail Companion API", version="0.6.0")

token_manager = TokenManager()
db = MailDatabase()


class SummarizeRequest(BaseModel):
    query: str = ""
    subject: Optional[str] = None
    from_address: Optional[str] = None
    past_days: Optional[int] = None
    date_from: Optional[str] = None
    date_to: Optional[str] = None
    instruction: str = "Summarize the key points, deadlines, and action items."
    limit: int = 10


def get_client() -> OutlookClient:
    try:
        tokens = token_manager.get_tokens(interactive=False)
        return OutlookClient(
            tokens,
            refresh_callback=lambda: token_manager.get_tokens(force_refresh=True),
        )
    except TokenCaptureError as exc:
        raise HTTPException(status_code=401, detail=str(exc)) from exc


@app.get("/", response_class=HTMLResponse)
def web_ui() -> str:
    return """
    <!doctype html>
    <html lang="en">
    <head>
      <meta charset="utf-8" />
      <title>Mail Companion</title>
      <style>
        body { font-family: system-ui, sans-serif; max-width: 960px; margin: 2rem auto; padding: 0 1rem; background: #0f172a; color: #f8fafc; }
        h1 { color: #38bdf8; }
        .row { display: flex; flex-wrap: wrap; gap: 0.5rem; margin-bottom: 0.75rem; }
        input { flex: 1; min-width: 160px; padding: 0.6rem; border-radius: 6px; border: 1px solid #334155; background: #1e293b; color: #fff; }
        button { padding: 0.6rem 1.1rem; border-radius: 6px; border: none; background: #0284c7; color: #fff; cursor: pointer; font-weight: 600; }
        button:hover { background: #0369a1; }
        .card { background: #1e293b; border: 1px solid #334155; border-radius: 8px; padding: 1rem; margin-bottom: 0.75rem; }
        .meta { font-size: 0.85rem; color: #94a3b8; margin-bottom: 0.35rem; }
        pre { white-space: pre-wrap; background: #1e293b; padding: 1rem; border-radius: 8px; border: 1px solid #38bdf8; }
      </style>
    </head>
    <body>
      <h1>Mail Companion</h1>
      <div class="row">
        <input id="q" placeholder="Keyword (e.g. CIOL)" />
        <input id="subject" placeholder="Subject contains..." />
        <input id="from_addr" placeholder="From contains..." />
      </div>
      <div class="row">
        <input id="days" type="number" placeholder="Past X days (e.g. 7)" />
        <input id="date_from" type="date" title="From date" />
        <input id="date_to" type="date" title="To date" />
        <button onclick="runSearch()">Search</button>
        <button onclick="runSummarize()">Summarize</button>
      </div>
      <div id="summary"></div>
      <div id="results"></div>
      <script>
        function buildPayload() {
          const payload = {};
          const q = document.getElementById('q').value.trim();
          const subject = document.getElementById('subject').value.trim();
          const from_address = document.getElementById('from_addr').value.trim();
          const days = document.getElementById('days').value.trim();
          const date_from = document.getElementById('date_from').value.trim();
          const date_to = document.getElementById('date_to').value.trim();
          if (q) payload.q = q;
          if (subject) payload.subject = subject;
          if (from_address) payload.from_address = from_address;
          if (days) payload.past_days = parseInt(days, 10);
          if (date_from) payload.date_from = date_from;
          if (date_to) payload.date_to = date_to;
          return payload;
        }
        async function runSearch() {
          const params = new URLSearchParams(buildPayload());
          document.getElementById('results').innerHTML = '<p>Searching Outlook...</p>';
          const res = await fetch(`/search?${params.toString()}`);
          const data = await res.json();
          if (!res.ok) {
            document.getElementById('results').innerHTML = `<p style="color:#f87171">${data.detail}</p>`;
            return;
          }
          document.getElementById('results').innerHTML = data.map(m => `
            <div class="card">
              <div class="meta">${m.received_at} • ${m.sender_name} &lt;${m.sender_email}&gt;</div>
              <strong>${m.subject}</strong>
              <p>${m.body_preview}</p>
            </div>
          `).join('');
        }
        async function runSummarize() {
          const p = buildPayload();
          p.query = p.q || "";
          delete p.q;
          document.getElementById('summary').innerHTML = '<p>Generating summary...</p>';
          const res = await fetch('/summarize', {
            method: 'POST',
            headers: {'Content-Type': 'application/json'},
            body: JSON.stringify(p)
          });
          const data = await res.json();
          document.getElementById('summary').innerHTML = res.ok
            ? `<pre>${data.summary}</pre>`
            : `<p style="color:#f87171">${data.detail}</p>`;
        }
      </script>
    </body>
    </html>
    """


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.get("/search", response_model=list[EmailMessage])
def search(
    q: str = Query("", description="Free-text or KQL search query"),
    subject: Optional[str] = Query(None, description="Full or partial subject match"),
    from_address: Optional[str] = Query(None, description="Full or partial sender match"),
    past_days: Optional[int] = Query(None, ge=1, description="Only emails from past N days"),
    date_from: Optional[str] = Query(None, description="Start date (YYYY-MM-DD)"),
    date_to: Optional[str] = Query(None, description="End date (YYYY-MM-DD)"),
    limit: int = Query(25, ge=1, le=100),
    offline: bool = Query(False, description="Search local SQLite cache only"),
) -> list[EmailMessage]:
    if offline:
        return db.search_cached(
            keyword=q,
            subject=subject,
            from_address=from_address,
            past_days=past_days,
            date_from=date_from,
            date_to=date_to,
            limit=limit,
        )

    client = get_client()
    messages = client.search_messages(
        query=q,
        limit=limit,
        subject=subject,
        from_address=from_address,
        past_days=past_days,
        date_from=date_from,
        date_to=date_to,
    )
    db.upsert_messages(messages)
    return messages


@app.get("/messages/{message_id}", response_model=EmailMessage)
def get_message(message_id: str) -> EmailMessage:
    client = get_client()
    msg = client.get_message(message_id)
    db.upsert_messages([msg])
    return msg


@app.post("/summarize")
def summarize(req: SummarizeRequest) -> dict[str, str]:
    client = get_client()
    matches = client.search_messages(
        query=req.query,
        limit=req.limit,
        subject=req.subject,
        from_address=req.from_address,
        past_days=req.past_days,
        date_from=req.date_from,
        date_to=req.date_to,
    )
    full_messages = [client.get_message(m.id) for m in matches]
    db.upsert_messages(full_messages)
    summary = summarize_messages(full_messages, instruction=req.instruction)
    return {"query": req.query, "count": str(len(full_messages)), "summary": summary}


@app.get("/export")
def export_csv(
    q: str = Query("", description="Query to export"),
    subject: Optional[str] = Query(None),
    from_address: Optional[str] = Query(None),
    past_days: Optional[int] = Query(None),
    date_from: Optional[str] = Query(None),
    date_to: Optional[str] = Query(None),
) -> Response:
    client = get_client()
    messages = client.search_messages(
        query=q,
        limit=100,
        subject=subject,
        from_address=from_address,
        past_days=past_days,
        date_from=date_from,
        date_to=date_to,
    )
    db.upsert_messages(messages)

    lines = ["id,received_at,sender_name,sender_email,subject"]
    for m in messages:
        safe_subj = m.subject.replace('"', '""')
        safe_name = m.sender_name.replace('"', '""')
        lines.append(f'"{m.id}","{m.received_at}","{safe_name}","{m.sender_email}","{safe_subj}"')

    return Response(
        content="\n".join(lines),
        media_type="text/csv",
        headers={"Content-Disposition": 'attachment; filename="mailcompanion_export.csv"'},
    )
