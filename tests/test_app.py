from __future__ import annotations

from pathlib import Path

from fastapi.testclient import TestClient

from app.main import app

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"

client = TestClient(app, base_url="https://testserver")


def _sample_pair():
    return {
        "file_a": ("before.xlsx", (SAMPLES / "before.xlsx").read_bytes(),
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        "file_b": ("after.xlsx", (SAMPLES / "after.xlsx").read_bytes(),
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
    }


def test_health():
    response = client.get("/api/health")
    assert response.status_code == 200
    payload = response.json()
    assert payload["ok"] is True
    assert payload["tool"] == "yoraito-excel-addin"


def test_pages_and_assets():
    for path in ("/", "/taskpane.html", "/commands.html", "/privacy", "/support"):
        response = client.get(path)
        assert response.status_code == 200, path
        assert "text/html" in response.headers["content-type"]
    assert client.get("/style.css").status_code == 200
    assert client.get("/app.js").status_code == 200
    assert client.get("/commands.js").status_code == 200
    assert client.get("/assets/icon-32.png").status_code == 200


def test_manifest_uses_https_public_url():
    response = client.get("/manifest.xml")
    assert response.status_code == 200
    assert "application/xml" in response.headers["content-type"]
    body = response.text
    assert "https://testserver/taskpane.html" in body
    assert "http://testserver" not in body
    assert "1845e1d7-cd13-4dcb-9515-733fdc9dedc1" in body


def test_sample_diff():
    response = client.post("/api/diff", files=_sample_pair(), data={"max_changes": "200"})
    assert response.status_code == 200, response.text
    payload = response.json()
    assert payload["summary"]["total_changes"] == 11
    assert payload["summary"]["cells_changed"] == 8
    assert payload["summary"]["checks_failed"] == 1
    assert payload["change_total"] == 8
    assert payload["files"]["a"]["saved_values"] == "complete"
    assert payload["files"]["b"]["saved_values"] == "complete"
    assert payload["checks"][0]["code"] == "ref_to_blank"
    assert "P&L" in payload["structure"][0]["sheet"]


def test_diff_caps_changes():
    response = client.post("/api/diff", files=_sample_pair(), data={"max_changes": "2"})
    assert response.status_code == 200
    payload = response.json()
    assert len(payload["changes"]) == 2
    assert payload["truncated"] is True


def test_export_html_and_json():
    html = client.post("/api/export/html", files=_sample_pair())
    assert html.status_code == 200
    assert "text/html" in html.headers["content-type"]
    assert b"Model Diff Report" in html.content

    payload = client.post("/api/export/json", files=_sample_pair())
    assert payload.status_code == 200
    assert payload.json()["summary"]["total_changes"] == 11
    assert "impact chains are omitted" in " ".join(payload.json()["warnings"]).lower()


def test_export_xlsx():
    response = client.post("/api/export/xlsx", files=_sample_pair())
    assert response.status_code == 200
    assert "spreadsheetml" in response.headers["content-type"]
    assert response.content[:2] == b"PK"


def test_rejects_legacy_xls():
    files = {
        "file_a": ("old.xls", b"not really an xls", "application/vnd.ms-excel"),
        "file_b": ("after.xlsx", (SAMPLES / "after.xlsx").read_bytes(),
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
    }
    response = client.post("/api/diff", files=files)
    assert response.status_code == 400
    assert "save it as .xlsx" in response.json()["detail"]


def test_cross_origin_write_is_rejected():
    response = client.post(
        "/api/diff",
        files=_sample_pair(),
        headers={"Origin": "https://evil.example"},
    )
    assert response.status_code == 403


def test_same_origin_write_is_allowed():
    response = client.post(
        "/api/diff",
        files=_sample_pair(),
        headers={"Origin": "https://testserver"},
    )
    assert response.status_code == 200
