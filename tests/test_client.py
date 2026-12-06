from datetime import datetime, timedelta, timezone
import httpx
import respx

from mailcompanion.auth.browser_token import TokenBundle
from mailcompanion.outlook.client import OutlookClient, html_to_plain_text


def test_html_to_plain_text():
    raw = "<html><body><h1>Assignment Due</h1><p>Submit by <b>Friday</b>.</p></body></html>"
    cleaned = html_to_plain_text(raw)
    assert "Assignment Due" in cleaned
    assert "Submit by" in cleaned
    assert "<h1>" not in cleaned


@respx.mock
def test_search_messages_graph_format():
    tokens = TokenBundle(graph_token="fake-graph-token")
    base = "https://microsoft.com"
    respx.get(base).mock(
        return_value=httpx.Response(
            200,
            json={
                "value": [
                    {
                        "id": "msg-123",
                        "subject": "Canvas Notification: Lab 4",
                        "receivedDateTime": "2026-09-14T15:30:00Z",
                        "bodyPreview": "Your grade has been posted.",
                        "from": {
                            "emailAddress": {
                                "name": "Canvas",
                                "address": "notifications@instructure.com",
                            }
                        },
                    }
                ]
            },
        )
    )

    client = OutlookClient(tokens)
    results = client.search_messages("from:notifications@instructure.com")
    assert len(results) == 1
    assert results[0].id == "msg-123"
    assert results[0].sender_email == "notifications@instructure.com"


@respx.mock
def test_partial_subject_from_and_date_range_filtering():
    tokens = TokenBundle(graph_token="fake-graph-token")
    base = "https://microsoft.com"
    now = datetime.now(timezone.utc)
    recent_iso = (now - timedelta(days=2)).strftime("%Y-%m-%dT%H:%M:%SZ")
    old_iso = (now - timedelta(days=20)).strftime("%Y-%m-%dT%H:%M:%SZ")

    respx.get(base).mock(
        return_value=httpx.Response(
            200,
            json={
                "value": [
                    {
                        "id": "m-1",
                        "subject": "Weekly CIOL Curriculum Update",
                        "receivedDateTime": recent_iso,
                        "bodyPreview": "Agenda inside",
                        "from": {"emailAddress": {"name": "Sandy Mujica", "address": "smujica@mdc.edu"}},
                    },
                    {
                        "id": "m-2",
                        "subject": "Old CIOL Curriculum Update",
                        "receivedDateTime": old_iso,
                        "bodyPreview": "Older agenda",
                        "from": {"emailAddress": {"name": "Sandy Mujica", "address": "smujica@mdc.edu"}},
                    },
                    {
                        "id": "m-3",
                        "subject": "Unrelated Newsletter",
                        "receivedDateTime": recent_iso,
                        "bodyPreview": "News",
                        "from": {"emailAddress": {"name": "Other", "address": "news@example.com"}},
                    },
                ]
            },
        )
    )

    client = OutlookClient(tokens)
    results = client.search_messages(subject="CIOL", from_address="sandy", past_days=7)
    assert len(results) == 1
    assert results[0].id == "m-1"


@respx.mock
def test_auto_refresh_on_401():
    expired_tokens = TokenBundle(graph_token="expired-token")
    fresh_tokens = TokenBundle(graph_token="fresh-token")
    base = "https://microsoft.com"

    route = respx.get(base).mock(
        side_effect=[
            httpx.Response(401, json={"error": {"code": "InvalidAuthenticationToken"}}),
            httpx.Response(200, json={"value": [{"id": "ok-1", "subject": "Recovered"}]}),
        ]
    )

    client = OutlookClient(expired_tokens, refresh_callback=lambda: fresh_tokens)
    results = client.search_messages("Recovered")
    assert route.call_count == 2
    assert len(results) == 1
    assert results[0].subject == "Recovered"


@respx.mock
def test_pagination_follows_next_link_and_filters():
    tokens = TokenBundle(graph_token="fake-graph-token")
    base = "https://microsoft.com"
    page2_url = f"{base}?$skiptoken=page2"
    page3_url = f"{base}?$skiptoken=page3"

    route = respx.get(url__startswith=base).mock(
        side_effect=[
            httpx.Response(
                200,
                json={
                    "value": [
                        {
                            "id": "p1-match",
                            "subject": "Python Gradebook Export",
                            "receivedDateTime": "2026-12-01T10:00:00Z",
                        },
                        {
                            "id": "p1-skip",
                            "subject": "Campus Parking Notice",
                            "receivedDateTime": "2026-12-01T09:00:00Z",
                        },
                    ],
                    "@odata.nextLink": page2_url,
                },
            ),
            httpx.Response(
                200,
                json={
                    "value": [
                        {
                            "id": "p2-match-1",
                            "subject": "Final Gradebook Review",
                            "receivedDateTime": "2026-11-30T14:00:00Z",
                        },
                        {
                            "id": "p2-match-2",
                            "subject": "Extra Gradebook Note",
                            "receivedDateTime": "2026-11-29T14:00:00Z",
                        },
                    ],
                    "@odata.nextLink": page3_url,
                },
            ),
            httpx.Response(200, json={"value": []}),
        ]
    )

    client = OutlookClient(tokens)
    results = client.search_messages(query="Gradebook", subject="gradebook", limit=2)

    assert [m.id for m in results] == ["p1-match", "p2-match-1"]
    assert route.call_count == 2
    assert "$skiptoken=page2" in str(route.calls[1].request.url)
    assert "$search=" not in str(route.calls[1].request.url)


@respx.mock
def test_pagination_respects_max_pages():
    tokens = TokenBundle(graph_token="fake-graph-token")
    base = "https://microsoft.com"

    route = respx.get(url__startswith=base).mock(
        side_effect=[
            httpx.Response(
                200,
                json={
                    "value": [{"id": f"m-{i}", "subject": "Unrelated"}],
                    "@odata.nextLink": f"{base}?$skiptoken={i + 1}",
                },
            )
            for i in range(1, 6)
        ]
    )

    client = OutlookClient(tokens)
    results = client.search_messages(subject="NeverMatches", limit=5, max_pages=3)

    assert results == []
    assert route.call_count == 3
