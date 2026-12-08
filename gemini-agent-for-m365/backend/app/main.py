from __future__ import annotations

import asyncio
import io
import json
import logging
import os
import re
import uuid
import zipfile
import xml.etree.ElementTree as ET
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any

from fastapi import Depends, FastAPI, File, Form, HTTPException, Request, UploadFile, WebSocket, WebSocketDisconnect, status
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse, StreamingResponse

from .config import CORS_ORIGINS, MANIFESTS_DIR, MAX_UPLOAD_BYTES
from .connectors import list_connectors, toggle_connector
from .db import (
    add_audit_event,
    can_user_access_session,
    clear_session_messages,
    create_session,
    delete_session_documents,
    ensure_session,
    get_admin_policy,
    get_context_snapshots,
    get_session_meta,
    get_settings,
    get_shared_metrics,
    get_usage_analytics,
    init_db,
    is_reserved_session_id,
    is_session_owner,
    ADMIN_AUDIT_SESSION,
    list_audit_events,
    list_documents,
    list_messages,
    list_model_memory,
    list_sessions,
    list_workbook_contexts,
    purge_with_current_policy,
    save_admin_policy,
    save_document,
    save_message,
    save_model_memory,
    save_settings,
    update_action_status,
    update_session_sharing,
    update_shared_metrics,
    upsert_context_snapshot,
    utc_now,
    zero_data_retention_enabled,
)
from .excel_intelligence import extract_eml_text_and_attachments, inspect_vba_project
from .models import (
    ActionStatusUpdate,
    AdminPolicy,
    ChatRequest,
    ChatResponse,
    CreateSkillRequest,
    DirectChatRequest,
    ExportArtifactRequest,
    FeedbackRequest,
    HostApp,
    ModelMemoryCreateRequest,
    OfficeContextSnapshot,
    ProviderSettings,
    SharingUpdateRequest,
    GeminiAgentMessage,
)
from .sandbox_bridge import export_excel_artifact, export_pptx_artifact, export_word_artifact
from .skills_registry import create_skill, delete_skill, list_skills, update_skill
from .gemini_agent_engine import get_gemini_agent_status, run_gemini_agent_turn
from .config import demo_mode_enabled
from .office_tools import TOOL_HOSTS
from .security import (
    Principal,
    auth_mode,
    enforce_safe_network_bind,
    get_principal,
    log_auth_mode,
    require_admin,
    resolve_principal,
)
from .telemetry import record_otel_event
from .workspace_loader import load_full_bootstrap
from .google_identity import (
    GoogleAuthError,
    build_authorize_url,
    complete_sign_in,
    dialog_result_page,
    get_user_access_token,
    google_oauth_config,
    init_google_identity_tables,
    purge_expired_google_sessions,
    revoke_session,
)

init_db()
init_google_identity_tables()
log_auth_mode()
RETENTION_PURGE_INTERVAL_SECONDS = 24 * 3600
_logger = logging.getLogger("geminiagent.retention")


def _run_retention_purge(trigger: str) -> dict[str, Any] | None:
    try:
        stats = purge_with_current_policy()
        stats["expired_google_sessions"] = purge_expired_google_sessions()
    except Exception:
        _logger.exception("Retention purge (%s) failed", trigger)
        return None
    add_audit_event(ADMIN_AUDIT_SESSION, "outlook", "retention_purge", f"Scheduled retention purge ({trigger})", {"trigger": trigger, **stats})
    return stats


async def _retention_loop() -> None:
    """Purge on startup, then once a day, so retention holds on long-running servers (NFR-PRIV-1)."""
    while True:
        await asyncio.to_thread(_run_retention_purge, "scheduled")
        await asyncio.sleep(RETENTION_PURGE_INTERVAL_SECONDS)


_retention_task: asyncio.Task | None = None


@asynccontextmanager
async def _lifespan(_app: FastAPI) -> AsyncIterator[None]:
    global _retention_task
    enforce_safe_network_bind()
    _retention_task = asyncio.create_task(_retention_loop())
    try:
        yield
    finally:
        _retention_task.cancel()


def _require_session_access(session_id: str, principal: Principal, create: bool = True) -> None:
    """Create the session for the caller if it does not exist yet, then enforce the ACL."""
    if is_reserved_session_id(session_id):
        raise HTTPException(status_code=403, detail="Reserved session id.")
    if create:
        ensure_session(session_id, owner_user_id=principal.user_id)
    if not can_user_access_session(session_id, principal.user_id):
        raise HTTPException(status_code=403, detail="Private session access denied.")

app = FastAPI(
    title="GeminiAgent for Microsoft 365 — Cross-App Orchestration API",
    version="1.0.0",
    description="Unified GeminiAgent backend powering Excel, PowerPoint, Word, and Outlook Add-ins with stateful cross-app memory and reviewable edits.",
    lifespan=_lifespan,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=CORS_ORIGINS,
    allow_credentials=CORS_ORIGINS != ["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


class SessionHub:
    """Broadcasts live cross-app context, messages, and applied edits, and dispatches live Office.js tool RPCs."""

    def __init__(self) -> None:
        self.rooms: dict[str, set[WebSocket]] = {}
        # Live Office task panes that can execute tools, per session, in connection order (latest last).
        self.live_panes: dict[str, list[tuple[WebSocket, str]]] = {}
        # request_id -> (future, socket the request was sent to). Only that socket may answer.
        self.pending_tool_calls: dict[str, tuple[asyncio.Future[dict[str, Any]], WebSocket]] = {}

    async def connect(self, session_id: str, ws: WebSocket, host_app: str | None = None, live: bool = False) -> None:
        await ws.accept()
        self.rooms.setdefault(session_id, set()).add(ws)
        if live and host_app:
            self.live_panes.setdefault(session_id, []).append((ws, host_app))

    def disconnect(self, session_id: str, ws: WebSocket) -> None:
        if session_id in self.rooms:
            self.rooms[session_id].discard(ws)
        if session_id in self.live_panes:
            self.live_panes[session_id] = [(s, h) for s, h in self.live_panes[session_id] if s is not ws]
        for req_id, (fut, target) in list(self.pending_tool_calls.items()):
            if target is ws:
                self.pending_tool_calls.pop(req_id, None)
                if not fut.done():
                    fut.set_result({"ok": False, "error": "Task pane disconnected before answering."})

    async def broadcast(self, session_id: str, event: dict[str, Any]) -> None:
        dead: list[WebSocket] = []
        for ws in list(self.rooms.get(session_id, set())):
            try:
                await ws.send_json(event)
            except Exception:
                dead.append(ws)
        for ws in dead:
            self.disconnect(session_id, ws)

    def resolve_tool_response(self, request_id: str, payload: dict[str, Any], from_ws: WebSocket) -> bool:
        entry = self.pending_tool_calls.get(request_id)
        if entry is None or entry[1] is not from_ws:
            # Unknown id, or a different client trying to answer: ignore (prevents spoofed tool results).
            return False
        self.pending_tool_calls.pop(request_id, None)
        fut = entry[0]
        if not fut.done():
            fut.set_result(payload)
        return True

    def _pane_for_host(self, session_id: str, host_app: str) -> WebSocket | None:
        for ws, host in reversed(self.live_panes.get(session_id, [])):
            if host == host_app:
                return ws
        return None

    async def call_client_tool(
        self,
        session_id: str,
        tool_name: str,
        args: dict[str, Any],
        timeout: float = 15.0,
    ) -> dict[str, Any] | None:
        """Run a read-only Office.js tool in the live task pane of the tool's host app.

        Returns None when no live pane for that host is connected, so the caller can decide how
        to degrade (it must not pretend a read happened).
        """
        host_app = TOOL_HOSTS.get(tool_name)
        target = self._pane_for_host(session_id, host_app) if host_app else None
        if target is None:
            return None
        req_id = f"tool-{uuid.uuid4().hex}"
        loop = asyncio.get_running_loop()
        fut: asyncio.Future[dict[str, Any]] = loop.create_future()
        self.pending_tool_calls[req_id] = (fut, target)
        try:
            await target.send_json(
                {"type": "tool_request", "request_id": req_id, "tool": tool_name, "args": args}
            )
            return await asyncio.wait_for(fut, timeout=timeout)
        except Exception:
            self.pending_tool_calls.pop(req_id, None)
            return None


hub = SessionHub()


MAX_EXTRACTED_TEXT_CHARS = 250_000
MAX_ZIP_UNCOMPRESSED_BYTES = 100 * 1024 * 1024
MAX_ZIP_ENTRIES = 5_000


def _validate_zip_archive(raw: bytes) -> None:
    """Guard OpenXML (.xlsx/.xlsm/.docx/.pptx) archives against zip-bomb decompression attacks (NFT-SEC-12)."""
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        infos = z.infolist()
        if len(infos) > MAX_ZIP_ENTRIES:
            raise HTTPException(status_code=413, detail=f"Archive contains too many entries ({len(infos)} > {MAX_ZIP_ENTRIES}).")
        total_uncompressed = sum(max(0, zi.file_size) for zi in infos)
        if total_uncompressed > MAX_ZIP_UNCOMPRESSED_BYTES:
            raise HTTPException(
                status_code=413,
                detail=f"Archive uncompressed size ({total_uncompressed:,} bytes) exceeds 100 MiB safety limit.",
            )


def _extract_uploaded_text(filename: str, raw: bytes) -> str:
    lower = filename.lower()
    if lower.endswith((".docx", ".xlsx", ".xlsm", ".pptx")):
        try:
            _validate_zip_archive(raw)
        except HTTPException:
            raise
        except zipfile.BadZipFile:
            raise HTTPException(status_code=400, detail=f"Uploaded file '{filename}' is not a valid OpenXML archive.")

    if lower.endswith(".eml"):
        try:
            eml = extract_eml_text_and_attachments(raw)
            att_list = ", ".join(a["filename"] for a in eml["attachments"]) or "None"
            return (
                f"Email Subject: {eml['subject']}\nFrom: {eml['from']}\nDate: {eml['date']}\n"
                f"Attachments: {att_list}\n\n{eml['body']}"
            )[:MAX_EXTRACTED_TEXT_CHARS]
        except Exception:
            pass
    if lower.endswith((".txt", ".md", ".csv", ".json", ".xml", ".sql", ".py")):
        return raw.decode("utf-8", errors="replace")[:MAX_EXTRACTED_TEXT_CHARS]
    if lower.endswith(".docx"):
        try:
            with zipfile.ZipFile(io.BytesIO(raw)) as z:
                root = ET.fromstring(z.read("word/document.xml"))
                paras: list[str] = []
                for p in root.iter():
                    if p.tag.endswith("}p"):
                        p_txt = "".join(t.text for t in p.iter() if t.tag.endswith("}t") and t.text).strip()
                        if p_txt:
                            paras.append(p_txt)
                return "\n\n".join(paras)[:MAX_EXTRACTED_TEXT_CHARS]
        except Exception:
            pass
    if lower.endswith((".xlsx", ".xlsm")):
        lines: list[str] = []
        try:
            import openpyxl

            wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True, read_only=True)
            lines.append(f"Workbook Sheets ({len(wb.sheetnames)}): {', '.join(wb.sheetnames)}")
            for sname in wb.sheetnames[:40]:
                ws = wb[sname]
                lines.append(f"\n[{sname}]")
                for row in ws.iter_rows(max_row=80, max_col=16, values_only=True):
                    vals = [str(v) for v in row if v is not None]
                    if vals:
                        lines.append(" | ".join(vals[:12]))
            wb.close()
        except Exception:
            pass
        if lower.endswith(".xlsm"):
            try:
                import tempfile

                with tempfile.NamedTemporaryFile(suffix=".xlsm") as tmp_xlsm:
                    tmp_xlsm.write(raw)
                    tmp_xlsm.flush()
                    vba_info = inspect_vba_project(Path(tmp_xlsm.name))
                    if vba_info.get("has_vba_binary") or vba_info.get("procedures"):
                        lines.append(
                            f"\n[Static VBA Inspection — macro_executed=False, {vba_info.get('vba_binary_bytes', 0)} bytes]"
                        )
                        if vba_info.get("modules"):
                            lines.append(f"Modules: {', '.join(vba_info['modules'])}")
                        if vba_info.get("procedures"):
                            lines.append(f"Procedures: {', '.join(vba_info['procedures'])}")
                        for note in vba_info.get("doc_notes", [])[:20]:
                            lines.append(str(note))
            except Exception:
                pass
        if lines:
            return "\n".join(lines)[:MAX_EXTRACTED_TEXT_CHARS]
    if lower.endswith(".pptx"):
        try:
            with zipfile.ZipFile(io.BytesIO(raw)) as z:
                texts = []
                slide_files = sorted(
                    [n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
                    key=lambda n: int(re.search(r"slide(\d+)\.xml", n).group(1)) if re.search(r"slide(\d+)\.xml", n) else 0,
                )
                for idx_s, name in enumerate(slide_files, start=1):
                    root = ET.fromstring(z.read(name))
                    s_txt = " ".join(el.text for el in root.iter() if el.tag.endswith("}t") and el.text)
                    texts.append(f"[Slide {idx_s}] {s_txt}")
                return "\n".join(texts)[:MAX_EXTRACTED_TEXT_CHARS]
        except Exception:
            pass
    if lower.endswith(".pdf"):
        try:
            from pypdf import PdfReader

            reader = PdfReader(io.BytesIO(raw))
            pages = [page.extract_text() or "" for page in reader.pages[:150]]
            pdf_text = "\n\n".join(p.strip() for p in pages if p.strip())
            if pdf_text:
                return pdf_text[:MAX_EXTRACTED_TEXT_CHARS]
        except Exception:
            pass
        import re as _re

        literal_runs = _re.findall(r"\(([^()\\]{2,})\)\s*Tj", raw.decode("latin-1", errors="ignore"))
        if literal_runs:
            return "\n".join(literal_runs)[:MAX_EXTRACTED_TEXT_CHARS]
        return f"Uploaded PDF document: {filename} ({len(raw):,} bytes) — no extractable text layer."
    return f"Uploaded binary document: {filename} ({len(raw):,} bytes)"


@app.get("/api/health")
def health() -> dict[str, Any]:
    s = get_settings()
    return {
        "status": "ok",
        "service": "GeminiAgent for Microsoft 365",
        "provider": s.get("provider", "local_sandbox"),
        "model": s.get("model", "gemini-3.1-pro-preview"),
        "demo_mode": demo_mode_enabled(),
        "auth_mode": auth_mode(),
        "timestamp": utc_now(),
    }


# ---------------------------------------------------------------------------
# Google Identity sign-in (Office Dialog API → Google OAuth → app session token)
# ---------------------------------------------------------------------------
@app.get("/api/auth/config")
def api_auth_config() -> dict[str, Any]:
    """Public: tells the task pane whether it must show 'Sign in with Google' before anything else."""
    mode = auth_mode()
    return {"auth_mode": mode, "google_sign_in": mode == "google_oauth"}


@app.get("/api/auth/google/start")
def api_google_start() -> Any:
    cfg = google_oauth_config()
    if cfg is None:
        return HTMLResponse(dialog_result_page({"authenticated": False, "error": "Google sign-in is not configured on the server."}), status_code=404)
    return RedirectResponse(build_authorize_url(cfg), status_code=302)


@app.get("/auth/start")
def auth_start_alias() -> Any:
    """Spec-compatible ``/auth/start`` OAuth entrypoint for Office.context.ui.displayDialogAsync."""
    cfg = google_oauth_config()
    if cfg is None:
        return HTMLResponse(dialog_result_page({"authenticated": False, "error": "Google sign-in is not configured on the server."}), status_code=404)
    explicit_redirect = os.environ.get("GEMINI_AGENT_GOOGLE_REDIRECT_URI", "").strip()
    redirect_uri = explicit_redirect or f"{cfg.public_base_url}/auth/callback"
    return RedirectResponse(build_authorize_url(cfg, redirect_uri=redirect_uri), status_code=302)


@app.get("/api/auth/google/callback")
@app.get("/auth/callback")
async def api_google_callback(code: str = "", state: str = "", error: str = "") -> HTMLResponse:
    cfg = google_oauth_config()
    headers = {"Cache-Control": "no-store", "Referrer-Policy": "no-referrer"}
    if cfg is None:
        return HTMLResponse(dialog_result_page({"authenticated": False, "error": "Google sign-in is not configured."}), status_code=404, headers=headers)
    if error or not code or not state:
        msg = "Sign-in was cancelled." if error == "access_denied" else f"Google did not return a sign-in code ({error or 'missing code'})."
        return HTMLResponse(dialog_result_page({"authenticated": False, "error": msg}), status_code=400, headers=headers)
    try:
        session_token, email = await complete_sign_in(cfg, code, state)
    except GoogleAuthError as exc:
        return HTMLResponse(dialog_result_page({"authenticated": False, "error": str(exc)}), status_code=400, headers=headers)
    add_audit_event(ADMIN_AUDIT_SESSION, "excel", "google_sign_in", f"User '{email}' signed in with Google", {"user_id": email})
    return HTMLResponse(
        dialog_result_page({"authenticated": True, "sessionToken": session_token, "email": email}),
        headers=headers,
    )


@app.get("/api/auth/me")
def api_auth_me(principal: Principal = Depends(get_principal)) -> dict[str, Any]:
    return {"user_id": principal.user_id, "is_admin": principal.is_admin, "auth_mode": auth_mode()}


@app.post("/api/auth/logout")
async def api_auth_logout(principal: Principal = Depends(get_principal)) -> dict[str, Any]:
    if principal.credential_ref:
        await revoke_session(principal.credential_ref)
        add_audit_event(ADMIN_AUDIT_SESSION, "excel", "google_sign_out", f"User '{principal.user_id}' signed out", {"user_id": principal.user_id})
    return {"ok": True}


def _user_token_provider(principal: Principal) -> Any:
    """Async callable giving this user's Google access token (Google Identity mode), else None."""
    ref = principal.credential_ref
    if not ref:
        return None

    async def _provider() -> str:
        return await get_user_access_token(ref)

    return _provider


@app.get("/api/gemini-agent/status")
async def gemini_agent_status(_: Principal = Depends(get_principal)) -> dict[str, Any]:
    """Verify live connection to GeminiAgent in the configured Google Cloud project."""
    return await get_gemini_agent_status(get_settings())


@app.get("/api/workspace/bootstrap")
def workspace_bootstrap(_: Principal = Depends(get_principal)) -> dict[str, Any]:
    """Returns real workspace XLSM + PPTX + synchronized Word IC Memo & Outlook Inbox state."""
    return load_full_bootstrap()


@app.get("/api/settings")
def api_get_settings(_: Principal = Depends(get_principal)) -> dict[str, Any]:
    return _masked_settings()


def _masked_settings() -> dict[str, Any]:
    s = dict(get_settings())
    # Mask API key when returning to client while preserving configured indicator
    raw_key = s.get("gemini_api_key", "")
    s["gemini_api_key_configured"] = bool(raw_key)
    if raw_key:
        s["gemini_api_key"] = f"••••••••{raw_key[-4:]}" if len(raw_key) > 12 else "••••••••"
    s["demo_mode"] = demo_mode_enabled()
    s["auth_mode"] = auth_mode()
    return s


@app.put("/api/settings")
def api_put_settings(payload: ProviderSettings, principal: Principal = Depends(require_admin)) -> dict[str, Any]:
    existing = get_settings()
    data = payload.model_dump()
    # Keep existing secret if masked value echoed back
    if "••••" in data.get("gemini_api_key", ""):
        data["gemini_api_key"] = existing.get("gemini_api_key", "")
    saved = save_settings(data)
    add_audit_event(
        ADMIN_AUDIT_SESSION,
        "outlook",
        "settings_updated",
        f"User '{principal.user_id}' switched GeminiAgent backend provider to {saved['provider']} ({saved['model']})",
        {"provider": saved["provider"], "zero_data_retention": saved.get("zero_data_retention", True)},
    )
    return _masked_settings()


@app.get("/api/sessions")
def api_list_sessions(principal: Principal = Depends(get_principal)) -> list[dict[str, Any]]:
    return list_sessions(user_id=principal.user_id)


@app.post("/api/sessions")
def api_create_session(
    body: dict[str, str],
    principal: Principal = Depends(get_principal),
) -> dict[str, Any]:
    title = (body.get("title") or "New Cross-App Session").strip()
    fingerprint = (body.get("workbook_fingerprint") or "").strip()
    return create_session(title, owner_user_id=principal.user_id, workbook_fingerprint=fingerprint)


@app.get("/api/sessions/{session_id}")
def api_get_session(
    session_id: str,
    principal: Principal = Depends(get_principal),
) -> dict[str, Any]:
    _require_session_access(session_id, principal)
    meta = get_session_meta(session_id) or {}
    return {
        "session_id": session_id,
        "owner_user_id": meta.get("owner_user_id", "local-user"),
        "sharing_scope": meta.get("sharing_scope", "private"),
        "shared_with_users": meta.get("shared_with_users", []),
        "workbook_fingerprint": meta.get("workbook_fingerprint", ""),
        "messages": list_messages(session_id),
        "shared_metrics": get_shared_metrics(session_id),
        "contexts": get_context_snapshots(session_id),
        "workbooks": list_workbook_contexts(session_id),
        "documents": list_documents(session_id),
    }


@app.put("/api/sessions/{session_id}/sharing")
async def api_update_session_sharing(
    session_id: str,
    body: SharingUpdateRequest,
    principal: Principal = Depends(get_principal),
) -> dict[str, Any]:
    try:
        updated = update_session_sharing(session_id, principal.user_id, body.sharing_scope, body.shared_with_users)
    except KeyError:
        raise HTTPException(status_code=404, detail="Session not found")
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc))
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc))

    add_audit_event(
        session_id,
        "excel",
        "sharing_updated",
        f"Owner '{principal.user_id}' set context sharing to '{body.sharing_scope}' ({len(updated.get('shared_with_users', []))} collaborator(s))",
        {"sharing_scope": body.sharing_scope, "shared_with_users": updated.get("shared_with_users", [])},
    )
    await hub.broadcast(session_id, {"type": "sharing_updated", "sharing_scope": body.sharing_scope, "shared_with_users": updated.get("shared_with_users", [])})
    return updated


@app.get("/api/sessions/{session_id}/workbooks")
def api_list_workbooks(
    session_id: str,
    principal: Principal = Depends(get_principal),
) -> list[dict[str, Any]]:
    _require_session_access(session_id, principal)
    return list_workbook_contexts(session_id)


@app.post("/api/sessions/{session_id}/context")
async def api_push_context(
    session_id: str,
    snapshot: OfficeContextSnapshot,
    principal: Principal = Depends(get_principal),
) -> dict[str, Any]:
    _require_session_access(session_id, principal)
    snap_dict = snapshot.model_dump()
    upsert_context_snapshot(session_id, snap_dict)
    workbooks = list_workbook_contexts(session_id) if snapshot.host_app == "excel" else []
    await hub.broadcast(
        session_id,
        {
            "type": "context_updated",
            "host_app": snapshot.host_app,
            "snapshot": snap_dict,
            "workbooks": workbooks,
        },
    )
    return {"ok": True, "host_app": snapshot.host_app, "workbook_count": len(workbooks)}


def _policy_allows(policy: dict[str, Any], flag_key: str, slug: str) -> bool:
    disabled = {str(x).strip().lower() for x in (policy.get("disabled_features") or [])}
    return bool(policy.get(flag_key, True)) and slug.lower() not in disabled


@app.post("/api/sessions/{session_id}/chat", response_model=ChatResponse)
async def api_chat(
    session_id: str,
    req: ChatRequest,
    principal: Principal = Depends(get_principal),
) -> ChatResponse:
    _require_session_access(session_id, principal)
    policy = get_admin_policy()
    effective_mode = req.execution_mode
    if effective_mode == "automatic" and not _policy_allows(policy, "allow_automatic_mode", "automatic_mode"):
        effective_mode = "step_by_step"
    if req.context:
        upsert_context_snapshot(session_id, req.context.model_dump())

    user_msg = GeminiAgentMessage(
        id=f"usr-{uuid.uuid4().hex[:10]}",
        session_id=session_id,
        role="user",
        host_app=req.host_app,
        content=req.prompt,
        skill_used=req.skill_name,
        execution_mode=effective_mode,
        created_at=utc_now(),
    )
    save_message(user_msg.model_dump())

    assistant_msg, shared_metrics = await run_gemini_agent_turn(
        session_id=session_id,
        prompt=req.prompt,
        host_app=req.host_app,
        skill_name=req.skill_name,
        context=req.context,
        active_connectors=req.active_connectors,
        execution_mode=effective_mode,
        live_tool_caller=hub.call_client_tool,
        user_id=principal.user_id,
        user_access_token=_user_token_provider(principal),
        time_zone=req.time_zone,
    )
    save_message(assistant_msg.model_dump())
    audit_meta = {
        "user_id": principal.user_id,
        "provider": assistant_msg.provider_used,
        "execution_mode": effective_mode,
        "cells_read_count": len(assistant_msg.cells_read),
        "actions_proposed": len(assistant_msg.actions),
    }
    add_audit_event(
        session_id,
        req.host_app,
        "chat_turn",
        f"[{req.host_app.upper()} · {effective_mode}] {req.prompt[:110]}",
        audit_meta,
    )
    record_otel_event("gemini_agent.chat_turn", {"session_id": session_id, "host_app": req.host_app, **audit_meta})

    await hub.broadcast(
        session_id,
        {
            "type": "new_messages",
            "user_message": user_msg.model_dump(),
            "assistant_message": assistant_msg.model_dump(),
            "shared_metrics": shared_metrics,
        },
    )
    return ChatResponse(
        user_message=user_msg,
        assistant_message=assistant_msg,
        shared_metrics=shared_metrics,
    )


@app.post("/api/sessions/{session_id}/chat/stream")
async def api_chat_stream(
    session_id: str,
    req: ChatRequest,
    request: Request,
    principal: Principal = Depends(get_principal),
) -> StreamingResponse:
    """SSE streaming chat endpoint emitting live tool-step progress and cleanly cancelling without orphaned messages."""
    _require_session_access(session_id, principal)
    policy = get_admin_policy()
    effective_mode = req.execution_mode
    if effective_mode == "automatic" and not _policy_allows(policy, "allow_automatic_mode", "automatic_mode"):
        effective_mode = "step_by_step"
    if req.context:
        upsert_context_snapshot(session_id, req.context.model_dump())

    user_msg = GeminiAgentMessage(
        id=f"usr-{uuid.uuid4().hex[:10]}",
        session_id=session_id,
        role="user",
        host_app=req.host_app,
        content=req.prompt,
        skill_used=req.skill_name,
        execution_mode=effective_mode,
        created_at=utc_now(),
    )

    async def event_stream():
        def _sse(event: str, data: dict[str, Any]) -> str:
            return f"event: {event}\ndata: {json.dumps(data, default=str)}\n\n"

        progress_queue: asyncio.Queue[dict[str, Any]] = asyncio.Queue()

        def _on_progress(ev: dict[str, Any]) -> None:
            try:
                progress_queue.put_nowait(ev)
            except Exception:
                pass

        yield _sse("status", {"stage": "started", "user_message": user_msg.model_dump()})
        turn_task = asyncio.create_task(
            run_gemini_agent_turn(
                session_id=session_id,
                prompt=req.prompt,
                host_app=req.host_app,
                skill_name=req.skill_name,
                context=req.context,
                active_connectors=req.active_connectors,
                execution_mode=effective_mode,
                live_tool_caller=hub.call_client_tool,
                on_progress=_on_progress,
                user_id=principal.user_id,
                user_access_token=_user_token_provider(principal),
                time_zone=req.time_zone,
            )
        )
        streamed_live = False

        def _progress_sse(ev: dict[str, Any]) -> str:
            nonlocal streamed_live
            stage = ev.get("stage")
            if stage == "delta":
                streamed_live = True
                return _sse("delta", {"text": ev.get("text", "")})
            if stage == "status":
                return _sse("status", {"stage": "thinking", "detail": ev.get("detail", "")})
            return _sse("tool_call", ev)

        try:
            while not turn_task.done():
                if await request.is_disconnected():
                    turn_task.cancel()
                    return
                # Wake on the next progress event (streamed text arrives without polling delay) or the turn ending;
                # send a heartbeat at most once a second while waiting.
                getter = asyncio.ensure_future(progress_queue.get())
                done, _ = await asyncio.wait({getter, turn_task}, timeout=1.0, return_when=asyncio.FIRST_COMPLETED)
                if getter in done:
                    yield _progress_sse(getter.result())
                    while not progress_queue.empty():
                        yield _progress_sse(progress_queue.get_nowait())
                else:
                    getter.cancel()
                    if not done:
                        yield _sse("status", {"stage": "thinking"})
            while not progress_queue.empty():
                yield _progress_sse(progress_queue.get_nowait())
            assistant_msg, shared_metrics = await turn_task
        except asyncio.CancelledError:
            return
        except Exception as exc:
            yield _sse("error", {"detail": f"{type(exc).__name__}: {exc}"})
            return

        # Persist user + assistant messages atomically after completion so Stop never leaves an orphaned prompt
        save_message(user_msg.model_dump())
        save_message(assistant_msg.model_dump())
        audit_meta = {
            "user_id": principal.user_id,
            "provider": assistant_msg.provider_used,
            "execution_mode": effective_mode,
            "cells_read_count": len(assistant_msg.cells_read),
            "actions_proposed": len(assistant_msg.actions),
        }
        add_audit_event(
            session_id,
            req.host_app,
            "chat_turn",
            f"[{req.host_app.upper()} · {effective_mode}] {req.prompt[:110]}",
            audit_meta,
        )
        record_otel_event("gemini_agent.chat_turn", {"session_id": session_id, "host_app": req.host_app, **audit_meta})

        # Providers that stream (Gemini Enterprise) already sent their text as it arrived; others are chunked here.
        text = "" if streamed_live else (assistant_msg.content or "")
        chunk_size = 180
        for i in range(0, len(text), chunk_size):
            if await request.is_disconnected():
                return
            yield _sse("delta", {"text": text[i : i + chunk_size]})

        await hub.broadcast(
            session_id,
            {
                "type": "new_messages",
                "user_message": user_msg.model_dump(),
                "assistant_message": assistant_msg.model_dump(),
                "shared_metrics": shared_metrics,
            },
        )
        yield _sse(
            "done",
            {
                "user_message": user_msg.model_dump(),
                "assistant_message": assistant_msg.model_dump(),
                "shared_metrics": shared_metrics,
            },
        )

    return StreamingResponse(event_stream(), media_type="text/event-stream")


@app.post("/api/chat")
async def api_direct_chat_stream(
    body: DirectChatRequest,
    request: Request,
    principal: Principal = Depends(get_principal),
) -> StreamingResponse:
    """Thin BFF SSE chat endpoint (``POST /api/chat``) accepting ``{ query, session, excelContext }``."""
    prompt_text = (body.query or body.prompt).strip()
    if not prompt_text:
        raise HTTPException(status_code=422, detail="Missing 'query' or 'prompt' text.")

    raw_session = (body.session_id or body.session or "").strip()
    # If caller passed a Discovery Engine resource name (.../sessions/- or .../sessions/123), map to an add-in session id
    if not raw_session or raw_session.endswith("/sessions/-"):
        session_id = f"assist-{uuid.uuid4().hex}"
    elif "/sessions/" in raw_session:
        tail = raw_session.rsplit("/sessions/", 1)[-1]
        session_id = re.sub(r"[^A-Za-z0-9_.-]", "-", f"assist-{tail}")[:80]
    else:
        session_id = raw_session

    ctx = body.context
    if ctx is None and isinstance(body.excelContext, dict) and body.excelContext:
        ec = body.excelContext
        sheet = str(ec.get("sheet") or "")
        addr = str(ec.get("address") or "")
        vals = ec.get("values") if isinstance(ec.get("values"), list) else []
        forms = ec.get("formulas") if isinstance(ec.get("formulas"), list) else []
        ctx = OfficeContextSnapshot(
            host_app="excel",
            file_name=str(ec.get("fileName") or ec.get("file_name") or "Active Workbook"),
            active_view=sheet,
            selection=addr,
            summary=f"Selected {addr} on {sheet}" if sheet else f"Selected {addr}",
            data={
                "activeSheet": sheet,
                "selectionGrid": {
                    "address": addr,
                    "rowCount": len(vals),
                    "columnCount": len(vals[0]) if vals and isinstance(vals[0], list) else 0,
                    "values": vals,
                    "formulas": forms,
                },
            },
        )

    chat_req = ChatRequest(
        prompt=prompt_text,
        host_app=body.host_app,
        skill_name=body.skill_name,
        execution_mode=body.execution_mode,
        context=ctx,
        active_connectors=body.active_connectors,
        time_zone=body.time_zone,
    )
    return await api_chat_stream(session_id=session_id, req=chat_req, request=request, principal=principal)


@app.delete("/api/sessions/{session_id}/messages")
async def api_clear_messages(
    session_id: str,
    principal: Principal = Depends(get_principal),
) -> dict[str, Any]:
    # Collaborators on a shared session may read it, but only the owner (or an admin, e.g. for an
    # erasure request) may erase its history. Never auto-create a session on a delete.
    if is_reserved_session_id(session_id) or get_session_meta(session_id) is None:
        raise HTTPException(status_code=404 if not is_reserved_session_id(session_id) else 403, detail="Session not found.")
    if not (principal.is_admin or is_session_owner(session_id, principal.user_id)):
        raise HTTPException(status_code=403, detail="Only the session owner or an admin can clear its history.")
    deleted = clear_session_messages(session_id)
    add_audit_event(
        session_id,
        "excel",
        "history_cleared",
        f"User '{principal.user_id}' cleared {deleted} message(s) in session",
        {"user_id": principal.user_id, "deleted": deleted},
    )
    await hub.broadcast(session_id, {"type": "history_cleared"})
    return {"ok": True, "deleted": deleted}


@app.post("/api/sessions/{session_id}/feedback")
def api_submit_feedback(
    session_id: str,
    body: FeedbackRequest,
    principal: Principal = Depends(get_principal),
) -> dict[str, Any]:
    _require_session_access(session_id, principal)
    if not _policy_allows(get_admin_policy(), "allow_feedback", "feedback"):
        raise HTTPException(status_code=403, detail="Feedback is disabled by administrator policy.")
    ev = add_audit_event(
        session_id,
        "excel",
        f"feedback_{body.rating}",
        f"User '{principal.user_id}' rated message {body.message_id}: {body.rating}",
        {"user_id": principal.user_id, "message_id": body.message_id, "rating": body.rating, "comment": body.comment[:400]},
    )
    record_otel_event("gemini_agent.feedback", {"session_id": session_id, "rating": body.rating, "message_id": body.message_id})
    return {"ok": True, "id": ev["id"]}


@app.post("/api/sessions/{session_id}/actions/{action_id}/status")
async def api_update_action_status(
    session_id: str,
    action_id: str,
    body: ActionStatusUpdate,
    principal: Principal = Depends(get_principal),
) -> dict[str, Any]:
    _require_session_access(session_id, principal, create=False)
    updated = update_action_status(session_id, action_id, body.status)
    if not updated:
        if zero_data_retention_enabled():
            updated = {
                "id": action_id,
                "status": body.status,
                "app": "excel",
                "title": action_id,
                "action_type": "zdr_ephemeral_action",
                "payload": {},
            }
        else:
            raise HTTPException(status_code=404, detail="Action not found")

    metrics = get_shared_metrics(session_id)
    if body.status == "applied":
        mu = updated.get("payload", {}).get("metricsUpdate")
        if isinstance(mu, dict) and mu:
            metrics = update_shared_metrics(session_id, mu)

    add_audit_event(
        session_id,
        updated.get("app", "excel"),
        f"action_{body.status}",
        f"User '{principal.user_id}' {body.status.upper()} '{updated.get('title', action_id)}' in {updated.get('app', '').upper()}",
        {"user_id": principal.user_id, "action_id": action_id, "action_type": updated.get("action_type"), "applied_details": body.applied_details},
    )
    record_otel_event(
        f"gemini_agent.action_{body.status}",
        {"session_id": session_id, "action_id": action_id, "action_type": str(updated.get("action_type", "")), "user_id": principal.user_id},
    )
    await hub.broadcast(
        session_id,
        {
            "type": "action_status",
            "action_id": action_id,
            "status": body.status,
            "shared_metrics": metrics,
        },
    )
    return {"ok": True, "action": updated, "shared_metrics": metrics}


@app.post("/api/sessions/{session_id}/upload")
async def api_upload_document(
    session_id: str,
    host_app: HostApp = Form("excel"),
    file: UploadFile = File(...),
    principal: Principal = Depends(get_principal),
) -> dict[str, Any]:
    _require_session_access(session_id, principal)
    if not _policy_allows(get_admin_policy(), "allow_uploads", "uploads"):
        raise HTTPException(status_code=403, detail="File uploads are disabled by administrator policy.")
    raw = await file.read()
    if len(raw) > MAX_UPLOAD_BYTES:
        raise HTTPException(
            status_code=413,
            detail=f"File exceeds maximum allowed size of {MAX_UPLOAD_BYTES // (1024 * 1024)} MB.",
        )
    filename = Path(file.filename or "attached_document.txt").name
    extracted = _extract_uploaded_text(filename, raw)
    preview_lines = [ln.strip() for ln in extracted.splitlines() if ln.strip()]
    summary = " ".join(preview_lines[:3])[:220] or f"Attached {filename} ({len(raw):,} bytes)"

    doc = {
        "id": f"doc-{uuid.uuid4().hex[:8]}",
        "session_id": session_id,
        "filename": filename,
        "content_type": file.content_type or "application/octet-stream",
        "size_bytes": len(raw),
        "uploaded_from": host_app,
        "extracted_text": extracted,
        "summary": summary,
        "created_at": utc_now(),
    }
    save_document(doc)
    add_audit_event(
        session_id,
        host_app,
        "document_uploaded",
        f"Dropped '{filename}' ({len(raw):,} B) into {host_app.upper()} sidebar — shared across all 4 apps",
    )
    await hub.broadcast(session_id, {"type": "document_uploaded", "document": doc})
    return doc


@app.delete("/api/sessions/{session_id}/documents")
async def api_delete_all_documents(
    session_id: str,
    principal: Principal = Depends(get_principal),
) -> dict[str, Any]:
    if is_reserved_session_id(session_id) or get_session_meta(session_id) is None:
        raise HTTPException(status_code=403 if is_reserved_session_id(session_id) else 404, detail="Session not found.")
    if not (principal.is_admin or is_session_owner(session_id, principal.user_id)):
        raise HTTPException(status_code=403, detail="Only the session owner or an admin can delete uploaded documents.")
    deleted = delete_session_documents(session_id)
    add_audit_event(
        session_id,
        "excel",
        "documents_deleted",
        f"User '{principal.user_id}' deleted {deleted} uploaded document(s)",
        {"user_id": principal.user_id, "deleted_count": deleted},
    )
    await hub.broadcast(session_id, {"type": "documents_cleared"})
    return {"ok": True, "session_id": session_id, "deleted_count": deleted}


@app.delete("/api/sessions/{session_id}/documents/{doc_id}")
async def api_delete_single_document(
    session_id: str,
    doc_id: str,
    principal: Principal = Depends(get_principal),
) -> dict[str, Any]:
    if is_reserved_session_id(session_id) or get_session_meta(session_id) is None:
        raise HTTPException(status_code=403 if is_reserved_session_id(session_id) else 404, detail="Session not found.")
    if not (principal.is_admin or is_session_owner(session_id, principal.user_id)):
        raise HTTPException(status_code=403, detail="Only the session owner or an admin can delete uploaded documents.")
    deleted = delete_session_documents(session_id, doc_id=doc_id)
    if deleted == 0:
        raise HTTPException(status_code=404, detail="Document not found.")
    add_audit_event(
        session_id,
        "excel",
        "document_deleted",
        f"User '{principal.user_id}' deleted uploaded document '{doc_id}'",
        {"user_id": principal.user_id, "doc_id": doc_id},
    )
    return {"ok": True, "session_id": session_id, "deleted": doc_id}


@app.post("/api/models/memory")
def api_save_model_memory(
    req: ModelMemoryCreateRequest,
    principal: Principal = Depends(get_principal),
) -> dict[str, Any]:
    if "*" in (req.shared_with_users or []):
        raise HTTPException(status_code=422, detail="Wildcard sharing ('*') is not allowed.")
    mem = save_model_memory(
        workbook_fingerprint=req.workbook_fingerprint,
        owner_user_id=principal.user_id,
        model_name=req.model_name,
        period_label=req.period_label,
        summary=req.summary,
        key_metrics=req.key_metrics,
        sharing_scope=req.sharing_scope,
        shared_with_users=req.shared_with_users,
    )
    add_audit_event(
        ADMIN_AUDIT_SESSION,
        "excel",
        "model_memory_saved",
        f"Saved recurring model memory for '{req.model_name or req.workbook_fingerprint}' ({req.period_label})",
        {"owner_user_id": principal.user_id, "sharing_scope": req.sharing_scope},
    )
    return mem


@app.get("/api/models/{fingerprint}/memory")
def api_get_model_memory(
    fingerprint: str,
    principal: Principal = Depends(get_principal),
) -> list[dict[str, Any]]:
    return list_model_memory(fingerprint, user_id=principal.user_id)


@app.get("/api/skills")
def api_list_skills(host_app: str | None = None, principal: Principal = Depends(get_principal)) -> list[dict[str, Any]]:
    return [s.model_dump() for s in list_skills(host_app, user_id=principal.user_id)]


@app.post("/api/skills")
def api_create_skill(req: CreateSkillRequest, principal: Principal = Depends(get_principal)) -> dict[str, Any]:
    if not _policy_allows(get_admin_policy(), "allow_skill_authoring", "skill_authoring"):
        raise HTTPException(status_code=403, detail="Skill authoring is disabled by administrator policy.")
    if req.scope == "org" and not principal.is_admin:
        raise HTTPException(
            status_code=403,
            detail="Admin rights required to create organization-wide skills; set scope='personal' to save a personal skill.",
        )
    try:
        created = create_skill(req, owner_user_id=principal.user_id)
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc))
    add_audit_event(
        ADMIN_AUDIT_SESSION,
        req.apps[0] if req.apps else "excel",
        "skill_created",
        f"User '{principal.user_id}' saved {created.scope} SKILL.md '{created.slash_command}' across {', '.join(created.apps)}",
        {"user_id": principal.user_id, "scope": created.scope},
    )
    return created.model_dump()


@app.get("/api/admin/policy")
def api_get_admin_policy(_: Principal = Depends(get_principal)) -> dict[str, Any]:
    return get_admin_policy()


@app.put("/api/admin/policy")
def api_put_admin_policy(policy: AdminPolicy, principal: Principal = Depends(require_admin)) -> dict[str, Any]:
    raw_json = json.dumps(policy.model_dump())
    if len(raw_json.encode("utf-8")) > 256 * 1024:
        raise HTTPException(status_code=413, detail="Admin policy JSON exceeds 256 KiB limit.")
    saved = save_admin_policy(policy.model_dump())
    add_audit_event(
        ADMIN_AUDIT_SESSION,
        "outlook",
        "admin_policy_updated",
        f"Admin '{principal.user_id}' updated organization policy",
        {"user_id": principal.user_id, "policy": saved},
    )
    return saved


@app.post("/api/admin/retention/purge")
def api_purge_retention(principal: Principal = Depends(require_admin)) -> dict[str, Any]:
    days = int(get_admin_policy().get("retention_days", 30))
    stats = purge_with_current_policy()
    add_audit_event(
        ADMIN_AUDIT_SESSION,
        "outlook",
        "retention_purge",
        f"Admin '{principal.user_id}' purged records older than {days} day(s)",
        {"user_id": principal.user_id, **stats},
    )
    return {"ok": True, "retention_days": days, **stats}


@app.get("/api/admin/analytics")
def api_admin_analytics(days: int = 30, _: Principal = Depends(require_admin)) -> dict[str, Any]:
    return get_usage_analytics(days=days)


@app.put("/api/skills/{skill_name}")
def api_update_skill(skill_name: str, req: CreateSkillRequest, principal: Principal = Depends(get_principal)) -> dict[str, Any]:
    if not _policy_allows(get_admin_policy(), "allow_skill_authoring", "skill_authoring"):
        raise HTTPException(status_code=403, detail="Skill authoring is disabled by administrator policy.")
    if req.scope == "org" and not principal.is_admin:
        raise HTTPException(status_code=403, detail="Admin rights required to update organization-wide skills.")
    try:
        updated = update_skill(skill_name, req, owner_user_id=principal.user_id, is_admin=principal.is_admin)
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc))
    add_audit_event(
        ADMIN_AUDIT_SESSION,
        req.apps[0] if req.apps else "excel",
        "skill_updated",
        f"User '{principal.user_id}' updated {updated.scope} SKILL.md '/{skill_name}'",
        {"user_id": principal.user_id, "skill_name": skill_name, "scope": updated.scope},
    )
    return updated.model_dump()


@app.delete("/api/skills/{skill_name}")
def api_delete_skill(skill_name: str, principal: Principal = Depends(get_principal)) -> dict[str, Any]:
    if not _policy_allows(get_admin_policy(), "allow_skill_authoring", "skill_authoring"):
        raise HTTPException(status_code=403, detail="Skill authoring is disabled by administrator policy.")
    try:
        removed = delete_skill(skill_name, owner_user_id=principal.user_id, is_admin=principal.is_admin)
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc))
    if not removed:
        raise HTTPException(status_code=404, detail="Skill not found")
    add_audit_event(
        ADMIN_AUDIT_SESSION,
        "excel",
        "skill_deleted",
        f"User '{principal.user_id}' deleted SKILL.md '/{skill_name}'",
        {"user_id": principal.user_id, "skill_name": skill_name},
    )
    return {"ok": True, "deleted": skill_name}


@app.get("/api/connectors")
def api_list_connectors(_: Principal = Depends(get_principal)) -> list[dict[str, Any]]:
    return [c.model_dump() for c in list_connectors()]


@app.put("/api/connectors/{connector_id}")
def api_toggle_connector(
    connector_id: str, body: dict[str, bool], _: Principal = Depends(require_admin)
) -> list[dict[str, Any]]:
    enabled = bool(body.get("enabled", True))
    return [c.model_dump() for c in toggle_connector(connector_id, enabled)]


@app.get("/api/audit-log")
def api_audit_log(limit: int = 40, principal: Principal = Depends(get_principal)) -> list[dict[str, Any]]:
    limit = max(1, min(limit, 500))
    if principal.is_admin:
        return list_audit_events(limit=limit)
    # Non-admins only see events from sessions they can access.
    visible = [
        ev for ev in list_audit_events(limit=2000)
        if can_user_access_session(ev.get("session_id", ""), principal.user_id)
    ]
    return visible[:limit]


@app.post("/api/export/{fmt}")
def api_export_artifact(
    fmt: str, req: ExportArtifactRequest, principal: Principal = Depends(get_principal)
) -> FileResponse:
    _require_session_access(req.session_id, principal, create=False)
    fmt = fmt.lower().strip()
    data = dict(req.data)
    data.setdefault("shared_metrics", get_shared_metrics(req.session_id))
    if fmt == "xlsx":
        out_path, qa = export_excel_artifact(req.title, data)
        media = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    elif fmt == "docx":
        out_path, qa = export_word_artifact(req.title, data)
        media = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    elif fmt == "pptx":
        out_path, qa = export_pptx_artifact(req.title, data)
        media = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    else:
        raise HTTPException(status_code=400, detail="Supported formats: xlsx, docx, pptx")

    add_audit_event(
        req.session_id,
        "excel" if fmt == "xlsx" else ("word" if fmt == "docx" else "powerpoint"),
        "artifact_exported",
        f"Compiled & QA-verified {out_path.name} ({qa.get('engine', 'verifier')})",
        qa,
    )
    return FileResponse(path=str(out_path), filename=out_path.name, media_type=media)


@app.get("/api/manifests/{filename}")
def api_download_manifest(filename: str) -> FileResponse:
    allowed = {"unified-manifest.json", "manifest-excel-word-ppt.xml", "manifest-outlook.xml"}
    if filename not in allowed:
        raise HTTPException(status_code=404, detail="Manifest not found")
    target = MANIFESTS_DIR / filename
    if not target.exists():
        raise HTTPException(status_code=404, detail="Manifest file missing on disk")
    media = "application/json" if filename.endswith(".json") else "application/xml"
    return FileResponse(path=str(target), filename=filename, media_type=media)


@app.websocket("/ws/session/{session_id}")
async def ws_session(websocket: WebSocket, session_id: str) -> None:
    # Enforce allowed WebSocket Origin when CORS_ORIGINS is not wildcard (NFT-SEC-06 / CSWSH defense).
    origin = (websocket.headers.get("origin") or "").strip().rstrip("/")
    if origin and CORS_ORIGINS != ["*"]:
        allowed_origins = {o.strip().rstrip("/") for o in CORS_ORIGINS if o.strip()}
        if origin not in allowed_origins:
            await websocket.close(code=status.WS_1008_POLICY_VIOLATION)
            return
    # Browsers cannot set Authorization on a WebSocket, so the token may come as ?token=.
    try:
        # JWT verification may fetch JWKS over the network; keep it off the event loop.
        principal = await asyncio.to_thread(
            resolve_principal,
            websocket.headers.get("authorization"),
            websocket.headers.get("x-geminiagent-user"),
            websocket.query_params.get("token"),
        )
    except HTTPException:
        await websocket.close(code=status.WS_1008_POLICY_VIOLATION)
        return
    if is_reserved_session_id(session_id):
        await websocket.close(code=status.WS_1008_POLICY_VIOLATION)
        return
    ensure_session(session_id, owner_user_id=principal.user_id)
    if not can_user_access_session(session_id, principal.user_id):
        await websocket.close(code=status.WS_1008_POLICY_VIOLATION)
        return
    host_param = (websocket.query_params.get("host") or "").strip().lower()
    host_app = host_param if host_param in ("excel", "word", "powerpoint", "outlook") else None
    is_live = websocket.query_params.get("live") == "1"
    await hub.connect(session_id, websocket, host_app=host_app, live=is_live)
    try:
        while True:
            raw_msg = await websocket.receive_text()
            try:
                parsed = json.loads(raw_msg)
                if isinstance(parsed, dict) and parsed.get("type") == "tool_response" and parsed.get("request_id"):
                    result = parsed.get("result")
                    if not isinstance(result, dict):
                        result = {"ok": False, "error": str(parsed.get("error", "Unknown error"))}
                    hub.resolve_tool_response(str(parsed["request_id"]), result, websocket)
            except Exception:
                pass
    except WebSocketDisconnect:
        pass
    finally:
        hub.disconnect(session_id, websocket)


# Single-port turnkey hosting: serve built React/Vite bundle when frontend/dist exists
_FRONTEND_DIST = Path(__file__).resolve().parent.parent.parent / "frontend" / "dist"
if _FRONTEND_DIST.exists():
    from fastapi.staticfiles import StaticFiles

    app.mount("/", StaticFiles(directory=str(_FRONTEND_DIST), html=True), name="frontend")

