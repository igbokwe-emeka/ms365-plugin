from __future__ import annotations

from typing import Any

from .config import GEMINI_AGENT_SANDBOX_CLI, WORKSPACE_ROOT, demo_mode_enabled
from .db import get_connector_overrides, save_connector_overrides
from .models import ConnectorState

# Connectors with no real client behind them: their grounding is fixture text.
_FIXTURE_ONLY_CONNECTORS = {"m365_graph_mcp", "bigquery_cre_mcp", "notebooklm_enterprise"}


def list_connectors() -> list[ConnectorState]:
    overrides = get_connector_overrides()
    xlsm_exists = (WORKSPACE_ROOT / "CBRE_Institutional_CRE_Underwriting_Model.xlsm").exists()
    pptx_exists = (WORKSPACE_ROOT / "CBRE_Claude_to_GeminiAgent_Capability_Mapping.pptx").exists()
    sandbox_exists = GEMINI_AGENT_SANDBOX_CLI.exists()

    defaults: list[dict[str, Any]] = [
        {
            "id": "workspace_mount",
            "name": "Workspace File Mount",
            "category": "Local / OneDrive Files",
            "description": "Live mount of workspace deliverables (CBRE Underwriting Model .xlsm & EAP Deck .pptx).",
            "default_enabled": True,
            "status": "connected" if (xlsm_exists or pptx_exists) else "ready",
            "details": f"{WORKSPACE_ROOT.name}: "
            + ", ".join(
                f
                for f, ok in [
                    ("Underwriting_Model.xlsm", xlsm_exists),
                    ("Capability_Mapping.pptx", pptx_exists),
                ]
                if ok
            ),
        },
        {
            "id": "gemini_agent_sandbox",
            "name": "GeminiAgent Sandbox & QA Compiler",
            "category": "GeminiAgent Execution Engine",
            "description": "Deterministic Python/OpenXML compiler & closed-loop formula/layout verifier (gemini_agent_sandbox_cli.py).",
            "default_enabled": True,
            "status": "connected" if sandbox_exists else "ready",
            "details": "gemini_agent_sandbox_cli.py mounted (0-error QA active)" if sandbox_exists else "Built-in OpenXML engine active",
        },
        {
            "id": "m365_graph_mcp",
            "name": "Microsoft 365 Graph & MCP",
            "category": "Microsoft 365",
            "description": "Federated ACL-enforced access to Outlook Mail, Calendar Free/Busy, SharePoint, and Teams threads.",
            "default_enabled": True,
            "status": "connected",
            "details": "Mail, Calendar Free/Busy & SharePoint ACLs synced",
        },
        {
            "id": "bigquery_cre_mcp",
            "name": "BigQuery / CRE Comps MCP",
            "category": "Enterprise Data & BI",
            "description": "Austin CBD Class-A market rent comps, SOFR debt spreads, and historical cap rate benchmarks.",
            "default_enabled": True,
            "status": "connected",
            "details": "austin_cbd_class_a_comps (Q4 2026 live spread: SOFR + 215 bps)",
        },
        {
            "id": "notebooklm_enterprise",
            "name": "NotebookLM Enterprise / Dataroom",
            "category": "Google Cloud Grounding",
            "description": "Citation-grounded tenant leases, legal redlines, and CBRE EAP governance documentation.",
            "default_enabled": False,
            "status": "ready",
            "details": "Zero-data-retention enterprise grounding ready",
        },
    ]

    demo = demo_mode_enabled()
    result: list[ConnectorState] = []
    for item in defaults:
        if item["id"] in _FIXTURE_ONLY_CONNECTORS and not demo:
            # No client exists for these services yet. Report that honestly instead of "connected",
            # and keep them out of grounding so the model never cites fixture text as retrieved data.
            item = {
                **item,
                "default_enabled": False,
                "status": "needs_config",
                "details": "Not implemented: demo fixture only (set GEMINI_AGENT_DEMO_MODE=1 to preview).",
            }
        enabled = overrides.get(item["id"], item["default_enabled"])
        if item["id"] in _FIXTURE_ONLY_CONNECTORS and not demo:
            enabled = False
        result.append(
            ConnectorState(
                id=item["id"],
                name=item["name"],
                category=item["category"],
                description=item["description"],
                enabled=enabled,
                status=item["status"],
                details=item["details"],
            )
        )
    return result


def toggle_connector(connector_id: str, enabled: bool) -> list[ConnectorState]:
    overrides = get_connector_overrides()
    overrides[connector_id] = enabled
    save_connector_overrides(overrides)
    return list_connectors()


def get_connector_grounding_notes(enabled_ids: list[str] | None = None) -> list[str]:
    """Return connector grounding text for the prompt.

    Every note below is a hard-coded fixture, not data retrieved from a live system, so notes are
    only emitted in demo mode. Real connectors must return retrieved content with its source.
    """
    if not demo_mode_enabled():
        return []
    connectors = list_connectors()
    active = [c for c in connectors if (c.id in enabled_ids if enabled_ids else c.enabled)]
    notes: list[str] = []
    for c in active:
        if c.id == "bigquery_cre_mcp":
            notes.append(
                "[BigQuery-CRE-MCP :: austin_cbd_comps] Austin CBD Class-A Trophy average exit cap: 6.15%-6.50%; "
                "5-Yr Senior SOFR spread: +215 bps (all-in ~6.10%); Class-A asking rent: $46.50-$51.00/RSF NNN."
            )
        elif c.id == "m365_graph_mcp":
            notes.append(
                "[M365-Graph-MCP :: SharePoint/IC_DealRoom] Latest IC Governance Policy requires Min Hold DSCR >= 1.30x, "
                "Max Senior LTV <= 65.0%, and +25/+50 bps Exit Cap downside table on Slide 3."
            )
        elif c.id == "notebooklm_enterprise":
            notes.append(
                "[NotebookLM-Enterprise :: Lease_Abstracts] Anchor tenant Meridian Cloud Technologies (28,500 RSF, AA-) "
                "has 1x5-yr renewal option at 95% FMV; Vanguard & Sterling LLP (34,000 RSF, A+) expires Yr 6."
            )
        elif c.id == "workspace_mount":
            notes.append(
                f"[Workspace-Mount :: {c.details}] Real openpyxl workbook & python-pptx slide library mounted."
            )
    return notes
