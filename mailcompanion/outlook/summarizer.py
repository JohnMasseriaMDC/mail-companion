import httpx
from mailcompanion.config import LLM_BASE_URL, LLM_MODEL, LLM_API_KEY
from mailcompanion.models import EmailMessage


def summarize_messages(
    messages: list[EmailMessage],
    instruction: str = "Summarize the key points, action items, and deadlines.",
) -> str:
    if not messages:
        return "No matching messages found to summarize."

    compiled_blocks = []
    for idx, msg in enumerate(messages, start=1):
        content = (msg.body_text or msg.body_preview or "").strip()
        content = content[:2500]
        compiled_blocks.append(
            f"--- Email {idx} ---\n"
            f"From: {msg.sender_name} <{msg.sender_email}>\n"
            f"Date: {msg.received_date_short}\n"
            f"Subject: {msg.subject}\n"
            f"Content:\n{content}\n"
        )

    prompt = (
        f"User Request: {instruction}\n\n"
        "Based strictly on the emails below, provide a concise, structured summary "
        "highlighting important dates, action items, and sender details.\n\n"
        + "\n".join(compiled_blocks)
    )

    payload = {
        "model": LLM_MODEL,
        "messages": [
            {"role": "system", "content": "You are a helpful personal email assistant."},
            {"role": "user", "content": prompt},
        ],
        "temperature": 0.2,
    }

    headers = {"Authorization": f"Bearer {LLM_API_KEY}"}
    with httpx.Client(timeout=60.0) as client:
        resp = client.post(f"{LLM_BASE_URL}/chat/completions", json=payload, headers=headers)
        resp.raise_for_status()
        data = resp.json()
        return data["choices"][0]["message"]["content"].strip()
