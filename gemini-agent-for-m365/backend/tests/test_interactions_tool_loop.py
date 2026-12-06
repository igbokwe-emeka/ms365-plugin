"""Regression tests for the v3 review of the Interactions API tool loop (`_call_gemini_agent`).

Each test drives `_call_gemini_agent` against a fake Interactions endpoint:
3.1 step budget exhausted, 3.2 tools rejected, 3.3 follow-up failure, 3.4 system_instruction resent,
3.5 duplicate text shapes, 3.6 thought text leaking into the answer.
"""

from __future__ import annotations

import copy
from typing import Any, Callable

import httpx
import pytest

from app import gemini_agent_engine as engine
from app.models import OfficeContextSnapshot
from app.office_tools import MAX_TOOL_STEPS, ToolExecutionRecorder

SETTINGS = {"gcp_project": "p", "model": "m"}
FN_CALL = {"type": "function_call", "id": "c1", "name": "read_range", "arguments": {"sheet": "A", "range_address": "B2"}}
ANSWER = '{"content": "B2 is 1.", "citations": [], "actions": []}'


class FakeResp:
    def __init__(self, status_code: int, data: dict[str, Any] | None = None, text: str = "") -> None:
        self.status_code = status_code
        self._data = data or {}
        self.text = text

    def raise_for_status(self) -> None:
        if self.status_code >= 400:
            req = httpx.Request("POST", "https://x")
            raise httpx.HTTPStatusError("err", request=req, response=httpx.Response(self.status_code, request=req))

    def json(self) -> dict[str, Any]:
        return self._data


class Harness:
    def __init__(self, monkeypatch: pytest.MonkeyPatch, responder: Callable[[int, dict[str, Any]], FakeResp],
                 prev_id: str = "") -> None:
        self.requests: list[dict[str, Any]] = []
        self.saved_ids: list[str] = []
        harness = self

        class FakeClient:
            def __init__(self, **_: Any) -> None:
                pass

            async def __aenter__(self) -> "FakeClient":
                return self

            async def __aexit__(self, *_: Any) -> None:
                return None

            async def post(self, url: str, headers: dict[str, str], json: dict[str, Any]) -> FakeResp:  # noqa: A002
                harness.requests.append(copy.deepcopy(json))
                return responder(len(harness.requests), json)

        async def live(_sid: str, tool: str, args: dict[str, Any]) -> dict[str, Any]:
            return {"ok": True, "range_address": "A!B2", "values": [[1]]}

        monkeypatch.setattr(engine, "_get_gcp_access_token", lambda: "tok")
        monkeypatch.setattr(engine, "get_session_interaction_id", lambda _sid: prev_id)
        monkeypatch.setattr(engine, "set_session_interaction_id", lambda _sid, iid: self.saved_ids.append(iid))
        monkeypatch.setattr(httpx, "AsyncClient", FakeClient)
        self.recorder = ToolExecutionRecorder(
            "s", live_caller=live, active_context=OfficeContextSnapshot(host_app="excel"), all_snapshots={}
        )

    async def call(self) -> tuple[dict[str, Any] | None, str]:
        return await engine._call_gemini_agent(SETTINGS, "s", "What is B2?", recorder=self.recorder)


@pytest.mark.anyio
async def test_budget_exhaustion_forces_final_answer_without_tools(monkeypatch: pytest.MonkeyPatch) -> None:
    def responder(n: int, body: dict[str, Any]) -> FakeResp:
        if "tools" not in body:  # final step: no tools offered, model must answer
            return FakeResp(200, {"id": f"i{n}", "outputs": [{"type": "text", "text": ANSWER}]})
        return FakeResp(200, {"id": f"i{n}", "outputs": [FN_CALL]})

    h = Harness(monkeypatch, responder)
    parsed, label = await h.call()
    assert parsed is not None and "B2 is 1." in parsed["content"]
    assert "Tool budget" in parsed["content"]
    assert len(h.requests) == MAX_TOOL_STEPS + 1
    final_inputs = h.requests[-1]["input"]
    assert "tools" not in h.requests[-1]
    assert any(i.get("type") == "text" for i in final_inputs)
    assert h.saved_ids == [f"i{MAX_TOOL_STEPS + 1}"]


@pytest.mark.anyio
async def test_model_still_calling_tools_after_budget_returns_partial_not_error(monkeypatch: pytest.MonkeyPatch) -> None:
    h = Harness(monkeypatch, lambda n, b: FakeResp(200, {"id": f"i{n}", "outputs": [FN_CALL]}))
    parsed, label = await h.call()
    assert parsed is not None
    assert "Answer incomplete" in parsed["content"] and "A!B2" in parsed["content"]
    assert parsed["actions"] == [] and parsed["_ungrounded"] is True
    assert label.endswith("(partial)")
    assert h.saved_ids == []  # no dangling chain persisted


@pytest.mark.anyio
async def test_tools_rejected_keeps_memory_and_flags_ungrounded(monkeypatch: pytest.MonkeyPatch) -> None:
    def responder(n: int, body: dict[str, Any]) -> FakeResp:
        if "tools" in body:
            return FakeResp(400, text='{"error": {"message": "Invalid function declaration"}}')
        return FakeResp(200, {"id": "i2", "outputs": [{"type": "text", "text": ANSWER}]})

    h = Harness(monkeypatch, responder, prev_id="prev-1")
    parsed, label = await h.call()
    assert [("previous_interaction_id" in r, "tools" in r) for r in h.requests] == [(True, True), (True, False)]
    assert parsed is not None and parsed["_ungrounded"] is True
    assert "NOT grounded" in parsed["content"]
    assert label.endswith("(no live tools)")


@pytest.mark.anyio
async def test_expired_interaction_id_starts_new_chain_and_keeps_tools(monkeypatch: pytest.MonkeyPatch) -> None:
    def responder(n: int, body: dict[str, Any]) -> FakeResp:
        if "previous_interaction_id" in body:
            return FakeResp(404, text="Interaction not found")
        return FakeResp(200, {"id": "i2", "outputs": [{"type": "text", "text": ANSWER}]})

    h = Harness(monkeypatch, responder, prev_id="old")
    parsed, _ = await h.call()
    assert [("previous_interaction_id" in r, "tools" in r) for r in h.requests] == [(True, True), (False, True)]
    assert parsed is not None and "_ungrounded" not in parsed
    assert "memory had expired" in parsed["content"]


@pytest.mark.anyio
async def test_followup_failure_returns_partial_and_does_not_persist_dangling_id(monkeypatch: pytest.MonkeyPatch) -> None:
    def responder(n: int, body: dict[str, Any]) -> FakeResp:
        return FakeResp(200, {"id": "i1", "outputs": [FN_CALL]}) if n == 1 else FakeResp(500)

    h = Harness(monkeypatch, responder)
    parsed, label = await h.call()
    assert len(h.requests) == 3  # first call + follow-up + one retry
    assert parsed is not None and "Answer incomplete" in parsed["content"] and "HTTPStatusError" in parsed["content"]
    assert label.endswith("(partial)")
    assert h.saved_ids == []


@pytest.mark.anyio
async def test_followups_resend_system_instruction(monkeypatch: pytest.MonkeyPatch) -> None:
    def responder(n: int, body: dict[str, Any]) -> FakeResp:
        if n == 1:
            return FakeResp(200, {"id": "i1", "outputs": [FN_CALL]})
        return FakeResp(200, {"id": "i2", "outputs": [{"type": "text", "text": ANSWER}]})

    h = Harness(monkeypatch, responder)
    _, label = await h.call()
    assert label == "gemini_agent:p/m"  # no empty "()" suffix when no agent id is set
    assert len(h.requests) == 2
    assert all(r["system_instruction"] == engine.SYSTEM_INSTRUCTIONS for r in h.requests)


def test_text_extraction_uses_one_shape_and_skips_thoughts() -> None:
    both = {
        "steps": [{"type": "model_output", "content": [{"type": "text", "text": ANSWER}]}],
        "outputs": [{"type": "text", "text": ANSWER}],
    }
    assert engine._interactions_text(both) == ANSWER
    thoughts = {"outputs": [{"type": "thought", "text": "secret reasoning "}, {"type": "text", "text": "Answer"}]}
    assert engine._interactions_text(thoughts) == "Answer"
    steps_only = {"steps": [{"type": "model_output", "content": [{"type": "thought", "text": "x"}, {"type": "text", "text": "y"}]}]}
    assert engine._interactions_text(steps_only) == "y"
