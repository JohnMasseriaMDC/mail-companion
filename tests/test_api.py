from fastapi.testclient import TestClient
from mailcompanion.api.app import app

client = TestClient(app)


def test_health_endpoint():
    resp = client.get("/health")
    assert resp.status_code == 200
    assert resp.json() == {"status": "ok"}


def test_web_ui_renders():
    resp = client.get("/")
    assert resp.status_code == 200
    assert "Mail Companion" in resp.text
