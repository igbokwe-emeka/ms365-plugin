from __future__ import annotations

import os

# The legacy suites exercise the scripted demo engine and multi-user ACLs via the user header.
# Both are now opt-in, so enable them explicitly (before the app is imported).
# tests/test_security_and_honesty.py turns them off per-test with monkeypatch.
os.environ.setdefault("GEMINI_AGENT_DEMO_MODE", "1")
os.environ.setdefault("GEMINI_AGENT_TRUST_USER_HEADER", "1")
os.environ.pop("GEMINI_AGENT_API_TOKENS", None)

import pytest  # noqa: E402

from app.db import get_settings, save_settings


@pytest.fixture(autouse=True)
def _isolate_deterministic_tests(request: pytest.FixtureRequest):
    """Run offline unit/integration suites deterministically while preserving any live cloud provider config."""
    if "live_gemini_agent" in str(request.node.fspath) or "live_gemini_enterprise" in str(request.node.fspath):
        yield
        return
    prev = dict(get_settings())
    if prev.get("provider") != "local_sandbox":
        save_settings({**prev, "provider": "local_sandbox"})
    try:
        yield
    finally:
        if prev.get("provider") != "local_sandbox":
            save_settings(prev)
