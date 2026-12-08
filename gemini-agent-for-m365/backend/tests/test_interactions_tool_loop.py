"""StreamAssist edge-case regression tests & Zero-Vertex-AI architectural guard.

Verifies:
1. Codebase-wide architectural invariant: zero Vertex AI calls, endpoints, SDK flags, or provider modes
   exist anywhere in backend/app, frontend/src, manifests, or .env.example.
2. AssistAccumulator deduplicates final SUCCEEDED recap chunks, emits invokedSkills / invocationTools
   status pills, and surfaces connectorAuthErrors without leaking internal thoughts.
3. get_gemini_agent_status resolves Discovery Engine StreamAssist endpoints (global and regional)
   without ever calling Vertex AI.
4. Legacy/unknown provider settings stored in SQLite automatically normalize to gemini_enterprise.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from app import config, db, gemini_agent_engine as engine, gemini_enterprise as ge


def test_zero_vertex_ai_references_across_application_codebase() -> None:
    """Ensure the add-in never calls or configures Vertex AI anywhere in app code, manifests, or .env.example."""
    root = config.BASE_DIR
    targets = [
        *(root / "backend" / "app").rglob("*.py"),
        *(root / "frontend" / "src").rglob("*.ts"),
        *(root / "frontend" / "src").rglob("*.tsx"),
        *(root / "manifests").glob("*.xml"),
        *(root / "manifests").glob("*.json"),
        root / ".env.example",
    ]
    forbidden = (
        "aiplatform" + ".googleapis.com",
        "vertexai" + "=True",
        '"vertex' + '_ai"',
        "'vertex" + "_ai'",
        "cloud.google.com/" + "vertex-ai",
    )
    offenders: list[str] = []
    for path in targets:
        if not path.is_file():
            continue
        text = path.read_text(encoding="utf-8")
        for token in forbidden:
            if token in text:
                offenders.append(f"{path.relative_to(root)} contains {token!r}")
    assert offenders == [], f"Forbidden Vertex AI references found: {offenders}"


def test_accumulator_deduplicates_succeeded_recap_and_emits_tools_and_connector_auth() -> None:
    events: list[dict[str, Any]] = []
    acc = ge.AssistAccumulator(events.append)
    chunks = [
        {
            "answer": {
                "state": "IN_PROGRESS",
                "replies": [{"groundedContent": {"content": {"text": "secret reasoning", "thought": True}}}],
                "invokedSkills": [{"displayName": "Lease Rollover Analyzer"}],
            }
        },
        {
            "answer": {
                "state": "IN_PROGRESS",
                "replies": [{"groundedContent": {"content": {"text": "Net Effective Rent is "}}}],
                "invocationTools": [{"name": "sharepoint_search"}],
            }
        },
        {
            "answer": {
                "state": "IN_PROGRESS",
                "replies": [{"groundedContent": {"content": {"text": "$48.50/RSF."}}}],
                "connectorAuthErrors": [{"connector": "sharepoint", "authUrl": "https://console.cloud.google.com/..."}],
            }
        },
        {
            # Final SUCCEEDED chunk echoes full text — must NOT duplicate the answer
            "answer": {
                "state": "SUCCEEDED",
                "replies": [{"groundedContent": {"content": {"text": "Net Effective Rent is $48.50/RSF."}}}],
            },
            "sessionInfo": {"session": "projects/p/locations/global/collections/default_collection/engines/e/sessions/99"},
        },
    ]
    for c in chunks:
        acc.add(c)

    assert acc.text == "Net Effective Rent is $48.50/RSF."
    assert "secret reasoning" not in acc.text
    assert acc.tools == ["Lease Rollover Analyzer", "sharepoint_search"]
    assert len(acc.auth_errors) == 1
    assert any(ev.get("stage") == "tool_call" and "Lease Rollover Analyzer" in ev.get("tool", "") for ev in events)
    assert any("Connector OAuth consent" in str(ev.get("detail", "")) for ev in events if ev.get("stage") == "status")


@pytest.mark.anyio
async def test_gemini_agent_status_reports_stream_assist_endpoint_for_global_and_regional() -> None:
    st_global = await engine.get_gemini_agent_status(
        {
            "provider": "gemini_agent",
            "gcp_project": "firm-gcp-proj",
            "gcp_project_number": "123456789012",
            "discovery_engine_id": "m365-engine",
            "discovery_location": "global",
            "gemini_agent_id": "cre-agent",
        }
    )
    assert st_global["connected"] is True
    assert st_global["stream_assist_endpoint"] == (
        "https://discoveryengine.googleapis.com/v1/projects/firm-gcp-proj/locations/global/"
        "collections/default_collection/engines/m365-engine/assistants/default_assistant:streamAssist"
    )
    assert st_global["project_number"] == "123456789012"
    assert st_global["agent_id"] == "cre-agent"

    st_eu = await engine.get_gemini_agent_status(
        {
            "provider": "gemini_enterprise",
            "gcp_project": "firm-gcp-proj",
            "discovery_engine_id": "m365-engine",
            "discovery_location": "eu",
            "gemini_enterprise_agent_id": "eu-agent",
        }
    )
    assert st_eu["connected"] is True
    assert st_eu["stream_assist_endpoint"].startswith("https://eu-discoveryengine.googleapis.com/v1/")


def test_legacy_provider_setting_normalizes_to_gemini_enterprise() -> None:
    legacy_name = "vertex" + "_ai"
    saved = db.save_settings({**db.get_settings(), "provider": legacy_name})
    assert saved["provider"] == "gemini_enterprise"
    assert db.get_settings()["provider"] == "gemini_enterprise"
