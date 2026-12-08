from __future__ import annotations

from typing import Any, Literal
from pydantic import BaseModel, Field

HostApp = Literal["excel", "powerpoint", "word", "outlook"]
ProviderMode = Literal["gemini_agent", "local_sandbox", "gemini_api", "vertex_ai", "gemini_enterprise"]
ActionStatus = Literal["pending", "applied", "reverted", "dismissed"]
ExecutionMode = Literal["step_by_step", "automatic"]
SharingScope = Literal["private", "team_acl"]


class Citation(BaseModel):
    label: str
    app: HostApp | Literal["document", "connector"]
    ref: str  # e.g., "'Assumptions_Scenarios'!C19", "Slide 3", "Section 2.1", "Email #1"
    snippet: str = ""


class CellReadProvenance(BaseModel):
    workbook: str = ""
    sheet: str = ""
    ref: str
    purpose: str = ""
    snippet: str = ""


class ProposedAction(BaseModel):
    id: str
    app: HostApp
    action_type: Literal[
        "excel_update_cells",
        "excel_write_formulas",
        "excel_audit_formulas",
        "excel_cross_workbook_sync",
        "excel_create_chart",
        "excel_create_pivot",
        "excel_format_range",
        "excel_manage_sheets",
        "word_tracked_edit",
        "word_comment_reply",
        "word_insert_table",
        "powerpoint_update_slide",
        "powerpoint_add_slide",
        "powerpoint_insert_table",
        "powerpoint_manage_slides",
        "powerpoint_set_notes",
        "outlook_draft_reply",
        "outlook_schedule_meeting",
        "cross_app_sync",
    ]
    title: str
    summary: str
    review_badge: str  # e.g. "Highlighted Cell Diffs", "Native Tracked Changes", "Draft Only — Never Auto-Sent"
    status: ActionStatus = "pending"
    auto_applicable: bool = False
    payload: dict[str, Any] = Field(default_factory=dict)


class HarnessStep(BaseModel):
    stage: str
    label: str
    status: Literal["done", "running", "skipped"] = "done"
    detail: str


class QACheck(BaseModel):
    dimension: str
    status: Literal["PASS", "WARN", "INFO"] = "PASS"
    telemetry: str


class OfficeContextSnapshot(BaseModel):
    host_app: HostApp
    workbook_id: str = "default"
    file_name: str = ""
    active_view: str = ""  # active sheet name, slide number, section, or email subject
    selection: str = ""
    summary: str = ""
    data: dict[str, Any] = Field(default_factory=dict)


class GeminiAgentMessage(BaseModel):
    id: str
    session_id: str
    role: Literal["user", "assistant", "system"]
    host_app: HostApp
    content: str
    skill_used: str | None = None
    provider_used: str | None = None
    execution_mode: ExecutionMode = "step_by_step"
    created_at: str
    citations: list[Citation] = Field(default_factory=list)
    cells_read: list[CellReadProvenance] = Field(default_factory=list)
    actions: list[ProposedAction] = Field(default_factory=list)
    harness_trace: list[HarnessStep] = Field(default_factory=list)
    qa_certificate: list[QACheck] = Field(default_factory=list)


class UploadedDocument(BaseModel):
    id: str
    session_id: str
    filename: str
    content_type: str
    size_bytes: int
    uploaded_from: HostApp
    extracted_text: str
    summary: str
    created_at: str


class ChatRequest(BaseModel):
    prompt: str
    host_app: HostApp
    skill_name: str | None = None
    execution_mode: ExecutionMode = "step_by_step"
    context: OfficeContextSnapshot | None = None
    active_connectors: list[str] = Field(default_factory=list)
    # IANA time zone of the user's device (e.g. "America/Chicago"), forwarded to Gemini Enterprise userMetadata.
    time_zone: str | None = Field(default=None, max_length=64)


class ChatResponse(BaseModel):
    user_message: GeminiAgentMessage
    assistant_message: GeminiAgentMessage
    shared_metrics: dict[str, Any] = Field(default_factory=dict)


class ActionStatusUpdate(BaseModel):
    status: ActionStatus
    applied_details: dict[str, Any] = Field(default_factory=dict)


class SharingUpdateRequest(BaseModel):
    sharing_scope: SharingScope = "private"
    shared_with_users: list[str] = Field(default_factory=list)


class ModelMemoryCreateRequest(BaseModel):
    workbook_fingerprint: str
    model_name: str = ""
    period_label: str = ""
    summary: str
    key_metrics: dict[str, Any] = Field(default_factory=dict)
    sharing_scope: SharingScope = "private"
    shared_with_users: list[str] = Field(default_factory=list)


class SkillDefinition(BaseModel):
    name: str
    title: str
    category: str
    apps: list[HostApp]
    slash_command: str
    description: str
    instructions: str
    is_custom: bool = False


class CreateSkillRequest(BaseModel):
    name: str
    title: str
    category: str = "Team Custom Skill"
    apps: list[HostApp] = Field(default_factory=lambda: ["excel", "powerpoint", "word", "outlook"])
    description: str
    instructions: str


class ConnectorState(BaseModel):
    id: str
    name: str
    category: str
    description: str
    enabled: bool
    status: Literal["connected", "ready", "needs_config"]
    details: str


class ProviderSettings(BaseModel):
    provider: ProviderMode = "local_sandbox"
    model: str = "gemini-2.5-pro"
    gemini_api_key: str = ""
    gcp_project: str = ""
    gcp_location: str = "global"
    gemini_agent_id: str = ""
    discovery_engine_id: str = ""
    discovery_location: str = "global"
    gemini_enterprise_agent_id: str = ""
    zero_data_retention: bool = True
    require_human_approval: bool = True
    execution_mode: ExecutionMode = "step_by_step"


class ExportArtifactRequest(BaseModel):
    session_id: str
    title: str = "GeminiAgent_M365_Deliverable"
    data: dict[str, Any] = Field(default_factory=dict)


class AdminPolicy(BaseModel):
    allow_uploads: bool = True
    allow_automatic_mode: bool = True
    allow_skill_authoring: bool = True
    allow_cross_app: bool = True
    allow_feedback: bool = True
    retention_days: int = Field(default=30, ge=1, le=3650)
    # Audit evidence is kept longer than user content and on its own clock.
    audit_retention_days: int = Field(default=365, ge=30, le=3650)
    disabled_features: list[str] = Field(default_factory=list)


class FeedbackRequest(BaseModel):
    message_id: str
    rating: Literal["up", "down"]
    comment: str = ""
