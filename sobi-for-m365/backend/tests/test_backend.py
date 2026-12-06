from __future__ import annotations

import zipfile
import io
from fastapi.testclient import TestClient

from app.main import app

client = TestClient(app)


def test_health_and_bootstrap_loads_real_cbre_workspace():
    r = client.get("/api/health")
    assert r.status_code == 200
    assert r.json()["status"] == "ok"

    b = client.get("/api/workspace/bootstrap")
    assert b.status_code == 200
    data = b.json()
    assert data["excel"]["isRealWorkspaceFile"] is True
    assert "Executive_Dashboard" in data["excel"]["allSheetNames"]
    assert "Assumptions_Scenarios" in data["excel"]["allSheetNames"]
    assert data["excel"]["formulaCount"] > 50
    assert len(data["powerpoint"]["decks"]["steerco"]["slides"]) >= 3
    assert len(data["powerpoint"]["decks"]["cbre_eap"]["slides"]) == 11
    assert len(data["word"]["sections"]) == 4
    assert len(data["outlook"]["emails"]) == 4


def test_cross_app_4_step_workflow_and_action_approval():
    sess = client.post("/api/sessions", json={"title": "Test Cross-App Workflow"}).json()
    sid = sess["id"]

    # 1. Outlook triage
    r1 = client.post(
        f"/api/sessions/{sid}/chat",
        json={"prompt": "Triage my unread inbox and draft a reply", "host_app": "outlook"},
    )
    assert r1.status_code == 200
    m1 = r1.json()["assistant_message"]
    assert m1["host_app"] == "outlook"
    assert any(a["action_type"] == "outlook_draft_reply" and a["payload"]["draftOnly"] is True for a in m1["actions"])

    # 2. Excel +25 bps Exit Cap Stress Test
    r2 = client.post(
        f"/api/sessions/{sid}/chat",
        json={"prompt": "Run a +25 bps Exit Cap Rate sensitivity without breaking formulas", "host_app": "excel"},
    )
    assert r2.status_code == 200
    m2 = r2.json()["assistant_message"]
    assert len(m2["actions"]) >= 1
    excel_act = m2["actions"][0]
    assert excel_act["action_type"] == "excel_update_cells"
    assert "14.52%" in m2["content"]

    # Approve/Apply Excel edit
    ap = client.post(
        f"/api/sessions/{sid}/actions/{excel_act['id']}/status",
        json={"status": "applied"},
    )
    assert ap.status_code == 200
    assert abs(ap.json()["shared_metrics"]["exit_cap_rate"] - 0.065) < 1e-5

    # 3. Word redline carries Excel metrics forward
    r3 = client.post(
        f"/api/sessions/{sid}/chat",
        json={"prompt": "Update the Word IC Memo with Tracked Changes and reply to comments", "host_app": "word"},
    )
    assert r3.status_code == 200
    m3 = r3.json()["assistant_message"]
    assert any(a["action_type"] == "word_tracked_edit" and a["payload"]["trackChanges"] is True for a in m3["actions"])
    assert "14.52%" in m3["content"]

    # 4. PowerPoint SteerCo slide update
    r4 = client.post(
        f"/api/sessions/{sid}/chat",
        json={"prompt": "Refresh Slide 2 of the SteerCo deck with the updated sensitivity", "host_app": "powerpoint"},
    )
    assert r4.status_code == 200
    m4 = r4.json()["assistant_message"]
    assert any(a["action_type"] == "powerpoint_update_slide" for a in m4["actions"])
    assert "6.50%" in m4["content"]

    # Verify full unified session preserves all 8 messages across all 4 apps
    full = client.get(f"/api/sessions/{sid}").json()
    assert len(full["messages"]) == 8
    apps_seen = {m["host_app"] for m in full["messages"]}
    assert apps_seen == {"outlook", "excel", "word", "powerpoint"}


def test_skills_connectors_upload_manifests_and_openxml_exports():
    skills = client.get("/api/skills").json()
    assert len(skills) >= 5
    names = {s["name"] for s in skills}
    assert "cre-underwriting-audit" in names
    assert "cre-ic-memo-redline" in names

    conns = client.get("/api/connectors").json()
    assert len(conns) >= 4

    # Upload document into Outlook and verify visible in session
    up = client.post(
        "/api/sessions/default-deal-session/upload",
        data={"host_app": "outlook"},
        files={"file": ("tenant_term_sheet.txt", b"Meridian Cloud Suite 1800 renewal at $49.00/RSF NNN", "text/plain")},
    )
    assert up.status_code == 200
    assert "Meridian Cloud" in up.json()["extracted_text"]

    # Manifests downloadable
    for mf in ("unified-manifest.json", "manifest-excel-word-ppt.xml", "manifest-outlook.xml"):
        mr = client.get(f"/api/manifests/{mf}")
        assert mr.status_code == 200
        assert len(mr.content) > 200

    # Real OpenXML binary exports (.xlsx, .docx, .pptx)
    for fmt, data in [
        ("xlsx", {}),
        ("docx", {"fileName": "Test_IC_Memo.docx", "sections": [{"number": "1.", "heading": "Summary", "text": "Verified."}]}),
        ("pptx", {"slides": [{"eyebrow": "01", "headline": "Verified Slide", "subtitle": "Test", "bullets": ["Point 1"], "speakerNotes": "Notes"}]}),
    ]:
        er = client.post(f"/api/export/{fmt}", json={"session_id": "default-deal-session", "title": "QA_Test", "data": data})
        assert er.status_code == 200
        with zipfile.ZipFile(io.BytesIO(er.content)) as z:
            assert "[Content_Types].xml" in z.namelist()
