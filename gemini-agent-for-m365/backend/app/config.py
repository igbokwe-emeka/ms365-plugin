from __future__ import annotations

import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent.parent  # gemini-agent-for-m365/


def _load_dotenv_file(env_path: Path) -> None:
    """Lightweight stdlib .env loader (does not override existing environment variables)."""
    if not env_path.is_file():
        return
    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, val = line.partition("=")
        key = key.strip()
        val = val.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = val


_load_dotenv_file(BASE_DIR / ".env")

_ws_env = os.environ.get("GEMINI_AGENT_WORKSPACE_ROOT", "").strip()
WORKSPACE_ROOT = Path(_ws_env).resolve() if _ws_env else BASE_DIR.parent.resolve()
SKILLS_DIR = BASE_DIR / "skills"
MANIFESTS_DIR = BASE_DIR / "manifests"
DATA_DIR = BASE_DIR / "backend" / "data"
DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / "gemini_agent_m365.db"
EXPORTS_DIR = DATA_DIR / "exports"
EXPORTS_DIR.mkdir(parents=True, exist_ok=True)

_sandbox_cli_env = os.environ.get("GEMINI_AGENT_SANDBOX_CLI", "").strip()
GEMINI_AGENT_SANDBOX_CLI = (
    Path(_sandbox_cli_env)
    if _sandbox_cli_env
    else Path.home() / ".gemini" / "config" / "skills" / "gemini-agent-harness" / "scripts" / "gemini_agent_sandbox_cli.py"
)

MAX_UPLOAD_BYTES = int(os.environ.get("GEMINI_AGENT_MAX_UPLOAD_BYTES", str(25 * 1024 * 1024)))

_DEFAULT_CORS = "http://localhost:5173,http://127.0.0.1:5173,https://localhost:3000,https://127.0.0.1:3000"
# Default to the local dev origins, not "*". Set "*" explicitly only if you understand the exposure.
_cors_env = os.environ.get("GEMINI_AGENT_CORS_ORIGINS", _DEFAULT_CORS).strip() or _DEFAULT_CORS
CORS_ORIGINS: list[str] = (
    ["*"] if _cors_env == "*" else [o.strip() for o in _cors_env.split(",") if o.strip()]
)


def _env_flag(name: str) -> bool:
    return os.environ.get(name, "").strip().lower() in ("1", "true", "yes", "on")


def demo_mode_enabled() -> bool:
    """Demo mode enables the scripted One Midtown Plaza engine, fixture connectors and seeded deal metrics.

    Read at call time (not import time) so tests and operators can toggle it without a restart of the module.
    Off by default: production never serves scripted answers.
    """
    return _env_flag("GEMINI_AGENT_DEMO_MODE")


_VALID_PROVIDERS = {"gemini_enterprise", "gemini_agent", "gemini_api", "local_sandbox"}


def _infer_default_provider() -> str:
    explicit = os.environ.get("GEMINI_AGENT_PROVIDER", "").strip()
    if explicit:
        return explicit if explicit in _VALID_PROVIDERS else "gemini_enterprise"
    if os.environ.get("GOOGLE_CLOUD_PROJECT", "").strip() and os.environ.get("DISCOVERY_ENGINE_ID", "").strip():
        return "gemini_enterprise"
    if os.environ.get("GOOGLE_CLOUD_PROJECT", "").strip():
        return "gemini_agent"
    if os.environ.get("GEMINI_API_KEY", "").strip():
        return "gemini_api"
    return "local_sandbox"


DEFAULT_SETTINGS = {
    "provider": _infer_default_provider(),
    "model": os.environ.get("GEMINI_AGENT_MODEL", "gemini-3.1-pro-preview"),
    "gemini_api_key": os.environ.get("GEMINI_API_KEY", ""),
    "gcp_project": os.environ.get("GOOGLE_CLOUD_PROJECT", ""),
    "gcp_project_number": os.environ.get("GOOGLE_CLOUD_PROJECT_NUMBER", ""),
    "gcp_location": os.environ.get("GOOGLE_CLOUD_LOCATION", "global"),
    "gemini_agent_id": os.environ.get("GEMINI_AGENT_ID", ""),
    "discovery_engine_id": os.environ.get("DISCOVERY_ENGINE_ID", ""),
    "discovery_location": os.environ.get("DISCOVERY_LOCATION", "") or os.environ.get("GOOGLE_CLOUD_LOCATION", "global"),
    # Gemini Enterprise agent that StreamAssist routes to via agentsSpec; empty = default assistant.
    "gemini_enterprise_agent_id": os.environ.get("GEMINI_ENTERPRISE_AGENT_ID", "") or os.environ.get("GEMINI_AGENT_ID", ""),
    "zero_data_retention": _env_flag("GEMINI_AGENT_ZERO_DATA_RETENTION"),
    "require_human_approval": True,
    "execution_mode": "step_by_step",
}
