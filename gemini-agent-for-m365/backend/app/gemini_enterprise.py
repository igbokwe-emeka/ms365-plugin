"""Gemini Enterprise (Discovery Engine ``AssistantService.StreamAssist``) client.

The add-in sends each turn to a Gemini Enterprise agent as the signed-in user:

    POST https://{loc-}discoveryengine.googleapis.com/v1/projects/{p}/locations/{loc}/collections/
         default_collection/engines/{engine}/assistants/default_assistant:streamAssist

The response is a JSON array streamed element by element; each element is a ``StreamAssistResponse``.
Reply text is forwarded to the task pane as it arrives, and the final ``sessionInfo.session`` is kept per
(add-in session, user) so the agent keeps its own conversation history across turns.
"""

from __future__ import annotations

import json
import logging
import os
import re
from collections.abc import Awaitable, Callable
from typing import Any

import httpx

from .db import get_assist_session, set_assist_session
from .models import HostApp, OfficeContextSnapshot, SkillDefinition

logger = logging.getLogger(__name__)

ProgressFn = Callable[[dict[str, Any]], None]
TokenProvider = Callable[[], Awaitable[str]]

MAX_QUERY_CHARS = int(os.environ.get("GEMINI_ENTERPRISE_MAX_QUERY_CHARS", "30000"))
MAX_SELECTION_CELLS = 2000
MAX_TABLE_INSERT_CELLS = 400
REQUEST_TIMEOUT = httpx.Timeout(connect=15.0, read=180.0, write=30.0, pool=15.0)
# Tests replace this with an httpx.MockTransport; None = real network.
HTTP_TRANSPORT: httpx.AsyncBaseTransport | None = None

ASSIST_PREAMBLE = (
    "You are answering inside the GeminiAgent add-in for Microsoft {host}. The user's request follows, "
    "with a read-only snapshot of what they have open. Cite cells as 'Sheet'!A1. Do not claim to have changed "
    "the file: the user applies changes themselves. When you propose cell values or a table to insert, give it "
    "as one Markdown table whose first row is the header."
)


class AssistConfigError(Exception):
    pass


# ---------------------------------------------------------------------------
# Request building
# ---------------------------------------------------------------------------
def assist_endpoint(settings: dict[str, Any]) -> tuple[str, str, str, str]:
    """Return ``(url, project, location, engine_id)`` for the configured engine or raise AssistConfigError."""
    project = str(settings.get("gcp_project") or "").strip()
    engine_id = str(settings.get("discovery_engine_id") or "").strip()
    location = str(settings.get("discovery_location") or settings.get("gcp_location") or "global").strip() or "global"
    if not project or not engine_id:
        raise AssistConfigError(
            "Gemini Enterprise is not configured: set the Google Cloud project and the Gemini Enterprise "
            "engine (app) ID in Settings, or GOOGLE_CLOUD_PROJECT and DISCOVERY_ENGINE_ID in .env."
        )
    if (
        not re.fullmatch(r"[A-Za-z0-9_.:-]+", project)
        or not re.fullmatch(r"[a-z0-9-]+", location)
        or not re.fullmatch(r"[A-Za-z0-9_.-]+", engine_id)
    ):
        raise AssistConfigError("Gemini Enterprise project, location, or engine ID contains invalid characters.")
    host = "discoveryengine.googleapis.com" if location == "global" else f"{location}-discoveryengine.googleapis.com"
    url = (
        f"https://{host}/v1/projects/{project}/locations/{location}/collections/default_collection/"
        f"engines/{engine_id}/assistants/default_assistant:streamAssist"
    )
    return url, project, location, engine_id


def _grid_to_tsv(grid: Any, max_cells: int) -> str:
    if not isinstance(grid, list):
        return ""
    lines: list[str] = []
    used = 0
    for row in grid:
        cells = row if isinstance(row, list) else [row]
        if used + len(cells) > max_cells:
            lines.append("… (truncated)")
            break
        used += len(cells)
        lines.append("\t".join("" if c is None else str(c) for c in cells))
    return "\n".join(lines)


def format_office_context(context: OfficeContextSnapshot | None, include_selection: bool = True) -> str:
    """A compact, human-readable snapshot of the open file for the agent's query text."""
    if context is None:
        return ""
    data = context.data or {}
    parts = [f"File: {context.file_name or 'untitled'} | View: {context.active_view or '-'}"]
    if context.summary:
        parts.append(f"Summary: {context.summary[:600]}")
    if context.host_app == "excel":
        if data.get("sheetNames"):
            parts.append("Sheets: " + ", ".join(str(s) for s in data["sheetNames"][:40]))
        grid = data.get("selectionGrid") or {}
        if include_selection and grid.get("values"):
            parts.append(
                f"Selected range {grid.get('address') or context.selection} "
                f"({grid.get('rowCount', '?')}x{grid.get('columnCount', '?')}), values (tab-separated):\n"
                + _grid_to_tsv(grid.get("values"), MAX_SELECTION_CELLS)
            )
            formulas = grid.get("formulas") or []
            if any(isinstance(r, list) and any(str(c).startswith("=") for c in r) for r in formulas):
                parts.append("Formulas in the selection:\n" + _grid_to_tsv(formulas, MAX_SELECTION_CELLS))
        elif context.selection:
            parts.append(f"Selected range: {context.selection}")
    else:
        for key in ("excerpt", "body", "text", "slides"):
            if data.get(key):
                parts.append(f"{key.title()}:\n{json.dumps(data[key], default=str)[:6000]}")
                break
    return "\n".join(parts)


def build_assist_query(
    prompt: str,
    host_app: HostApp,
    context: OfficeContextSnapshot | None,
    skill: SkillDefinition | None = None,
    doc_block: str = "",
    include_preamble: bool = True,
) -> str:
    """Query text for StreamAssist: the user's request plus bounded Office context, capped at MAX_QUERY_CHARS."""
    sections: list[str] = []
    if include_preamble:
        sections.append(ASSIST_PREAMBLE.format(host=host_app.title()))
    if skill:
        sections.append(f"Apply this skill ({skill.slash_command}): {skill.instructions[:4000]}")
    sections.append(f"User request:\n{prompt.strip()}")
    office = format_office_context(context)
    if office:
        sections.append(f"Open {host_app.title()} context (read-only snapshot):\n{office}")
    if doc_block and doc_block != "None":
        sections.append(f"Files the user uploaded in this session:\n{doc_block}")
    text = "\n\n".join(sections)
    if len(text) > MAX_QUERY_CHARS:
        text = text[: MAX_QUERY_CHARS - 40] + "\n… (context truncated)"
    return text


# ---------------------------------------------------------------------------
# Streaming response parsing
# ---------------------------------------------------------------------------
class JsonArrayStream:
    """Incrementally decode a streamed JSON array (``[{...},\\n{...}]``) into its elements."""

    def __init__(self) -> None:
        self._buf = ""
        self._decoder = json.JSONDecoder()

    def feed(self, text: str) -> list[Any]:
        self._buf += text
        out: list[Any] = []
        while True:
            s = self._buf.lstrip()
            while s[:1] in ("[", ",", "]"):
                s = s[1:].lstrip()
            if not s:
                self._buf = ""
                return out
            try:
                obj, end = self._decoder.raw_decode(s)
            except json.JSONDecodeError:
                self._buf = s  # incomplete element: wait for more bytes
                return out
            out.append(obj)
            self._buf = s[end:]

    @property
    def pending(self) -> str:
        return self._buf.strip()


class AssistAccumulator:
    """Collects one turn's StreamAssist chunks: answer text, citations, session name and status."""

    def __init__(self, on_progress: ProgressFn | None = None) -> None:
        self.on_progress = on_progress
        self.text_parts: list[str] = []
        self.citations: list[dict[str, str]] = []
        self._citation_refs: set[str] = set()
        self.session = ""
        self.state = ""
        self.skipped_reasons: list[str] = []
        self.auth_errors: list[str] = []
        self.tools: list[str] = []

    def _emit(self, event: dict[str, Any]) -> None:
        if self.on_progress is not None:
            try:
                self.on_progress(event)
            except Exception:
                pass

    def add(self, chunk: Any) -> None:
        if not isinstance(chunk, dict):
            return
        if chunk.get("error"):
            err = chunk["error"]
            raise httpx.HTTPError(f"StreamAssist error: {err.get('message') if isinstance(err, dict) else err}")
        answer = chunk.get("answer") or {}
        self.state = str(answer.get("state") or self.state)
        for reason in answer.get("assistSkippedReasons") or []:
            self.skipped_reasons.append(str(reason))
        for reply in answer.get("replies") or []:
            grounded = (reply or {}).get("groundedContent") or {}
            content = grounded.get("content") or {}
            text = str(content.get("text") or "")
            if text:
                if content.get("thought"):
                    self._emit({"stage": "status", "detail": "Thinking…"})
                elif self.state == "SUCCEEDED" and self.text_parts and text == "".join(self.text_parts):
                    # Final SUCCEEDED chunk echoed the full text already streamed during IN_PROGRESS
                    pass
                else:
                    self.text_parts.append(text)
                    self._emit({"stage": "delta", "text": text})
            refs = (grounded.get("textGroundingMetadata") or {}).get("references") or []
            for ref in refs:
                self._add_reference(ref)
        session = (chunk.get("sessionInfo") or {}).get("session")
        if session:
            self.session = str(session)
        for key in ("invokedSkills", "invocationTools"):
            for item in chunk.get(key) or answer.get(key) or []:
                if isinstance(item, dict):
                    name = item.get("displayName") or item.get("name") or item.get("skill") or ""
                else:
                    name = str(item)
                if name and name not in self.tools:
                    self.tools.append(str(name))
                    self._emit({"stage": "tool_call", "tool": f"Working… · {name}", "args": {}})
        for container in (chunk, answer):
            for key, val in container.items():
                if "autherror" in key.lower() and val:
                    for err in val if isinstance(val, list) else [val]:
                        msg = json.dumps(err, default=str)[:300] if not isinstance(err, str) else err
                        if msg not in self.auth_errors:
                            self.auth_errors.append(msg)
                            self._emit(
                                {
                                    "stage": "status",
                                    "detail": "Connector OAuth consent needed in Gemini Enterprise",
                                }
                            )

    def _add_reference(self, ref: Any) -> None:
        if not isinstance(ref, dict):
            return
        meta = ref.get("documentMetadata") or {}
        uri = str(meta.get("uri") or meta.get("document") or "")
        title = str(meta.get("title") or uri or "Source")
        key = uri or title
        if key in self._citation_refs:
            return
        self._citation_refs.add(key)
        self.citations.append(
            {"label": title[:200], "app": "connector", "ref": uri[:500] or title[:200], "snippet": str(ref.get("content") or "")[:300]}
        )

    @property
    def text(self) -> str:
        return "".join(self.text_parts).strip()


# ---------------------------------------------------------------------------
# Markdown table → reviewable Excel insert
# ---------------------------------------------------------------------------
_TABLE_ROW = re.compile(r"^\s*\|(.+)\|\s*$")
_SEPARATOR = re.compile(r"^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)*\|?\s*$")


def extract_first_markdown_table(text: str) -> list[list[str]]:
    rows: list[list[str]] = []
    for line in text.splitlines():
        if _SEPARATOR.match(line):
            continue
        m = _TABLE_ROW.match(line)
        if m:
            rows.append([c.strip().strip("*").strip() for c in m.group(1).split("|")])
        elif rows:
            break
    return rows if len(rows) >= 2 else []


def _raw_value(text: str) -> Any:
    s = text.strip()
    if s.startswith("="):
        return s  # never auto-turned into a formula: excel_update_cells writes values only
    pct = s.endswith("%")
    num = s.rstrip("%").replace(",", "").replace("$", "").replace("£", "").replace("€", "").strip()
    neg = num.startswith("(") and num.endswith(")")
    num = num.strip("()")
    try:
        val = float(num)
    except ValueError:
        return s
    val = -val if neg else val
    val = val / 100 if pct else val
    return int(val) if val.is_integer() and not pct else val


def _col_to_num(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def _num_to_col(n: int) -> str:
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def _anchor(context: OfficeContextSnapshot | None) -> tuple[str, int, int] | None:
    if context is None or context.host_app != "excel" or not context.selection:
        return None
    sel = context.selection
    sheet = context.active_view or ""
    if "!" in sel:
        sheet, sel = sel.rsplit("!", 1)
        sheet = sheet.strip("'")
    m = re.match(r"\$?([A-Z]{1,3})\$?(\d+)", sel.upper())
    if not m or not sheet:
        return None
    return sheet, _col_to_num(m.group(1)), int(m.group(2))


def table_insert_action(text: str, context: OfficeContextSnapshot | None) -> dict[str, Any] | None:
    """Turn the first Markdown table in an answer into a reviewable 'insert at selection' Excel action."""
    rows = extract_first_markdown_table(text)
    anchor = _anchor(context)
    if not rows or anchor is None:
        return None
    width = max(len(r) for r in rows)
    if len(rows) * width > MAX_TABLE_INSERT_CELLS:
        return None
    sheet, col0, row0 = anchor
    edits: list[dict[str, Any]] = []
    for ri, row in enumerate(rows):
        for ci in range(width):
            cell = row[ci] if ci < len(row) else ""
            raw = _raw_value(cell)
            if isinstance(raw, str) and raw.startswith("="):
                raw = "'" + raw  # keep formula text literal; formulas go through excel_write_formulas only
            edits.append(
                {
                    "sheet": sheet,
                    "addr": f"{_num_to_col(col0 + ci)}{row0 + ri}",
                    "label": rows[0][ci] if ri and ci < len(rows[0]) else "Header",
                    "newValue": cell,
                    "rawValue": raw,
                }
            )
    end = f"{_num_to_col(col0 + width - 1)}{row0 + len(rows) - 1}"
    start = f"{_num_to_col(col0)}{row0}"
    return {
        "app": "excel",
        "action_type": "excel_update_cells",
        "title": f"Insert table into {sheet}!{start}:{end}",
        "summary": f"Write the {len(rows)}x{width} table from this answer starting at the selected cell. Review before applying.",
        "review_badge": "Insert into selected cells",
        "payload": {"edits": edits, "source": "gemini_enterprise_table"},
    }


_FENCED_FORMULA = re.compile(r"```(?:excel|xlsx|formula)?\s*\n(\s*=[A-Z0-9_.\s(][^\n`]{1,400})\n```", re.IGNORECASE)


def formula_insert_action(text: str, context: OfficeContextSnapshot | None) -> dict[str, Any] | None:
    """Turn a fenced Excel formula in an answer into an explicit 'Insert into selected cells' reviewable action."""
    anchor = _anchor(context)
    if anchor is None:
        return None
    m = _FENCED_FORMULA.search(text or "")
    if not m:
        return None
    formula = m.group(1).strip()
    sheet, col0, row0 = anchor
    target_addr = f"{_num_to_col(col0)}{row0}"
    return {
        "app": "excel",
        "action_type": "excel_write_formulas",
        "title": f"Insert formula into {sheet}!{target_addr}",
        "summary": "Write the proposed Excel formula into the selected cell. Review before applying.",
        "review_badge": "Insert into selected cells",
        "payload": {
            "edits": [
                {
                    "sheet": sheet,
                    "addr": target_addr,
                    "label": "Proposed Formula",
                    "oldValue": "",
                    "newValue": formula,
                }
            ],
            "source": "gemini_enterprise_formula",
        },
    }


# ---------------------------------------------------------------------------
# The call
# ---------------------------------------------------------------------------
def _error_note(resp: httpx.Response) -> str:
    try:
        body = resp.json()
        message = (body[0] if isinstance(body, list) and body else body).get("error", {}).get("message", "")
    except Exception:
        message = resp.text[:400]
    if resp.status_code == 401:
        return "Gemini Enterprise rejected your Google sign-in (401). Sign out and sign in again."
    if resp.status_code == 403:
        return (
            "Gemini Enterprise denied access (403). Your Google account needs a Gemini Enterprise licence and the "
            f"Discovery Engine User role on the project. Details: {message[:300]}"
        )
    if resp.status_code == 404:
        return f"Gemini Enterprise engine or agent not found (404). Check the engine and agent IDs in Settings. Details: {message[:300]}"
    return f"Gemini Enterprise returned HTTP {resp.status_code}: {message[:400]}"


async def call_stream_assist(
    *,
    settings: dict[str, Any],
    session_id: str,
    user_id: str,
    query_text: str,
    get_access_token: TokenProvider,
    time_zone: str | None = None,
    on_progress: ProgressFn | None = None,
    transport: httpx.AsyncBaseTransport | None = None,
) -> tuple[dict[str, Any] | None, str]:
    """Run one StreamAssist turn. Returns ``(result_dict, provider_label)`` or ``(None, error_note)``."""
    try:
        url, project, location, engine_id = assist_endpoint(settings)
    except AssistConfigError as exc:
        return None, str(exc)

    agent_id = str(settings.get("gemini_enterprise_agent_id") or settings.get("gemini_agent_id") or "").strip()
    quota_project = str(settings.get("gcp_project_number") or "").strip() or project
    if not re.fullmatch(r"[A-Za-z0-9_.:-]+", quota_project):
        quota_project = project
    engine_path = f"projects/{project}/locations/{location}/collections/default_collection/engines/{engine_id}"
    previous = get_assist_session(session_id, user_id)
    body: dict[str, Any] = {
        "query": {"text": query_text},
        "session": previous if previous.startswith(engine_path + "/sessions/") else f"{engine_path}/sessions/-",
    }
    if agent_id:
        body["agentsSpec"] = {"agentSpecs": [{"agentId": agent_id}]}
    if time_zone:
        body["userMetadata"] = {"timeZone": time_zone}

    try:
        token = await get_access_token()
    except Exception as exc:
        return None, f"Could not get a Google access token: {exc}"

    headers = {
        "Authorization": f"Bearer {token}",
        "X-Goog-User-Project": quota_project,
        "Content-Type": "application/json",
    }
    acc = AssistAccumulator(on_progress)
    parser = JsonArrayStream()
    try:
        async with httpx.AsyncClient(timeout=REQUEST_TIMEOUT, transport=transport or HTTP_TRANSPORT) as client:
            async with client.stream("POST", url, headers=headers, json=body) as resp:
                if resp.status_code >= 400:
                    await resp.aread()
                    note = _error_note(resp)
                    logger.warning("StreamAssist failed: %s", note)
                    return None, note
                async for piece in resp.aiter_text():
                    for chunk in parser.feed(piece):
                        acc.add(chunk)
    except httpx.HTTPError as exc:
        logger.warning("StreamAssist transport error: %s", exc)
        return None, f"Gemini Enterprise request failed ({type(exc).__name__}): {str(exc)[:300]}"

    if parser.pending:
        logger.warning("StreamAssist ended with an unparsed tail: %s", parser.pending[:200])
    if acc.session:
        set_assist_session(session_id, user_id, acc.session)

    label = f"gemini_enterprise:{engine_id}" + (f"/{agent_id}" if agent_id else "")
    content = acc.text
    if acc.state == "FAILED" and not content:
        return None, "Gemini Enterprise reported the answer as FAILED with no text."
    if not content:
        if acc.auth_errors:
            content = (
                "### Connector sign-in needed\n\nThe agent needs you to authorise a data connector before it can answer. "
                "Open Gemini Enterprise in your browser, authorise the connector, then ask again.\n\n"
                + "\n".join(f"- `{e}`" for e in acc.auth_errors[:5])
            )
        elif acc.skipped_reasons:
            content = "Gemini Enterprise skipped this request: " + ", ".join(acc.skipped_reasons)
        else:
            return None, "Gemini Enterprise returned no answer text."
    elif acc.auth_errors:
        content += "\n\n> Some connectors need you to authorise them in Gemini Enterprise; their data was not used."

    trace = [
        {"stage": "Stage 1", "label": "Gemini Enterprise StreamAssist", "status": "done",
         "detail": f"engine={engine_id}" + (f", agent={agent_id}" if agent_id else "") + f", state={acc.state or 'n/a'}"},
    ]
    if acc.tools:
        trace.append({"stage": "Stage 2", "label": "Agent tools", "status": "done", "detail": ", ".join(acc.tools)[:300]})
    return (
        {
            "content": content,
            "citations": acc.citations,
            "actions": [],
            "harness_trace": trace,
        },
        label,
    )
