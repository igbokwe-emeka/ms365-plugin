from __future__ import annotations

import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent.parent  # sobi-for-m365/
WORKSPACE_ROOT = Path(os.environ.get("SOBI_WORKSPACE_ROOT", str(BASE_DIR.parent))).resolve()
SKILLS_DIR = BASE_DIR / "skills"
MANIFESTS_DIR = BASE_DIR / "manifests"
DATA_DIR = BASE_DIR / "backend" / "data"
DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / "sobi_m365.db"
EXPORTS_DIR = DATA_DIR / "exports"
EXPORTS_DIR.mkdir(parents=True, exist_ok=True)

SOBI_SANDBOX_CLI = Path(
    os.environ.get(
        "SOBI_SANDBOX_CLI",
        str(Path.home() / ".gemini" / "config" / "skills" / "sobi-harness" / "scripts" / "sobi_sandbox_cli.py"),
    )
)

DEFAULT_SETTINGS = {
    "provider": os.environ.get("SOBI_PROVIDER", "gemini_agent"),
    "model": os.environ.get("SOBI_MODEL", "gemini-3.8-flash"),
    "gemini_api_key": os.environ.get("GEMINI_API_KEY", ""),
    "gcp_project": os.environ.get("GOOGLE_CLOUD_PROJECT", "igbokwe-gemini"),
    "gcp_location": os.environ.get("GOOGLE_CLOUD_LOCATION", "global"),
    "sobi_agent_id": os.environ.get("SOBI_AGENT_ID", "sobi-14297733229723831393"),
    "discovery_engine_id": os.environ.get("DISCOVERY_ENGINE_ID", ""),
    "discovery_location": os.environ.get("DISCOVERY_LOCATION", "global"),
    "zero_data_retention": True,
    "require_human_approval": True,
    "execution_mode": "step_by_step",
}
