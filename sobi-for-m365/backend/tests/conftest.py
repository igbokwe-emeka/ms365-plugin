from __future__ import annotations

import pytest

from app.db import get_settings, save_settings


@pytest.fixture(autouse=True)
def _isolate_deterministic_tests(request: pytest.FixtureRequest):
    """Run offline unit/integration suites deterministically while preserving any live cloud provider config."""
    if "live_gemini_agent" in str(request.node.fspath) or "live_gemini_enterprise" in str(request.node.fspath):
        yield
        return
    prev = dict(get_settings())
    if prev.get("provider") != "sobi_demo":
        save_settings({**prev, "provider": "sobi_demo"})
    try:
        yield
    finally:
        if prev.get("provider") != "sobi_demo":
            save_settings(prev)
