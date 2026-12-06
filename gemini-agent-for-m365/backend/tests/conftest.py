from __future__ import annotations

import os
import tempfile
from pathlib import Path

# Isolate tests from the real developer SQLite database and exports directory
_TEST_TMP_DIR = Path(tempfile.mkdtemp(prefix="gemini_agent_pytest_"))
os.environ.setdefault("GEMINI_AGENT_DEMO_MODE", "1")
os.environ.setdefault("GEMINI_AGENT_TRUST_USER_HEADER", "1")
os.environ.pop("GEMINI_AGENT_API_TOKENS", None)

import pytest  # noqa: E402

import app.config as app_config  # noqa: E402
import app.db as app_db  # noqa: E402
import app.sandbox_bridge as app_sandbox  # noqa: E402

app_config.DB_PATH = _TEST_TMP_DIR / "test_gemini_agent.db"
app_config.EXPORTS_DIR = _TEST_TMP_DIR / "exports"
app_config.EXPORTS_DIR.mkdir(parents=True, exist_ok=True)
app_db.DB_PATH = app_config.DB_PATH
app_sandbox.EXPORTS_DIR = app_config.EXPORTS_DIR
app_db.init_db()


@pytest.fixture(autouse=True)
def _isolate_deterministic_tests(request: pytest.FixtureRequest):
    """Run offline unit/integration suites deterministically while preserving any live cloud provider config."""
    if "live_gemini_agent" in str(request.node.fspath) or "live_gemini_enterprise" in str(request.node.fspath):
        yield
        return
    prev = dict(app_db.get_settings())
    if prev.get("provider") != "local_sandbox":
        app_db.save_settings({**prev, "provider": "local_sandbox"})
    try:
        yield
    finally:
        if prev.get("provider") != "local_sandbox":
            app_db.save_settings(prev)
