from __future__ import annotations

import json
import sqlite3
import uuid
from contextlib import contextmanager
from datetime import datetime, timezone
from typing import Any, Iterator

from .config import DB_PATH, DEFAULT_SETTINGS, demo_mode_enabled


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


@contextmanager
def get_conn() -> Iterator[sqlite3.Connection]:
    conn = sqlite3.connect(str(DB_PATH), check_same_thread=False)
    conn.row_factory = sqlite3.Row
    try:
        yield conn
        conn.commit()
    finally:
        conn.close()


def _ensure_column(conn: sqlite3.Connection, table: str, column: str, col_def: str) -> None:
    cols = {r[1] for r in conn.execute(f"PRAGMA table_info({table})").fetchall()}
    if column not in cols:
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} {col_def}")


def init_db() -> None:
    with get_conn() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS sessions (
                id TEXT PRIMARY KEY,
                title TEXT NOT NULL,
                shared_metrics_json TEXT NOT NULL DEFAULT '{}',
                owner_user_id TEXT NOT NULL DEFAULT 'local-user',
                workbook_fingerprint TEXT NOT NULL DEFAULT '',
                sharing_scope TEXT NOT NULL DEFAULT 'private',
                shared_with_users_json TEXT NOT NULL DEFAULT '[]',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS messages (
                id TEXT PRIMARY KEY,
                session_id TEXT NOT NULL,
                role TEXT NOT NULL,
                host_app TEXT NOT NULL,
                content TEXT NOT NULL,
                skill_used TEXT,
                provider_used TEXT,
                execution_mode TEXT NOT NULL DEFAULT 'step_by_step',
                citations_json TEXT NOT NULL DEFAULT '[]',
                cells_read_json TEXT NOT NULL DEFAULT '[]',
                actions_json TEXT NOT NULL DEFAULT '[]',
                harness_json TEXT NOT NULL DEFAULT '[]',
                qa_json TEXT NOT NULL DEFAULT '[]',
                created_at TEXT NOT NULL,
                FOREIGN KEY(session_id) REFERENCES sessions(id)
            );

            CREATE TABLE IF NOT EXISTS context_snapshots (
                session_id TEXT NOT NULL,
                host_app TEXT NOT NULL,
                file_name TEXT NOT NULL DEFAULT '',
                active_view TEXT NOT NULL DEFAULT '',
                selection TEXT NOT NULL DEFAULT '',
                summary TEXT NOT NULL DEFAULT '',
                data_json TEXT NOT NULL DEFAULT '{}',
                updated_at TEXT NOT NULL,
                PRIMARY KEY (session_id, host_app)
            );

            CREATE TABLE IF NOT EXISTS workbook_contexts (
                session_id TEXT NOT NULL,
                workbook_id TEXT NOT NULL,
                file_name TEXT NOT NULL DEFAULT '',
                active_sheet TEXT NOT NULL DEFAULT '',
                selection TEXT NOT NULL DEFAULT '',
                summary TEXT NOT NULL DEFAULT '',
                data_json TEXT NOT NULL DEFAULT '{}',
                updated_at TEXT NOT NULL,
                PRIMARY KEY (session_id, workbook_id)
            );

            CREATE TABLE IF NOT EXISTS model_memory (
                id TEXT PRIMARY KEY,
                workbook_fingerprint TEXT NOT NULL,
                model_name TEXT NOT NULL DEFAULT '',
                owner_user_id TEXT NOT NULL DEFAULT 'local-user',
                period_label TEXT NOT NULL DEFAULT '',
                summary TEXT NOT NULL,
                key_metrics_json TEXT NOT NULL DEFAULT '{}',
                sharing_scope TEXT NOT NULL DEFAULT 'private',
                shared_with_users_json TEXT NOT NULL DEFAULT '[]',
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS documents (
                id TEXT PRIMARY KEY,
                session_id TEXT NOT NULL,
                filename TEXT NOT NULL,
                content_type TEXT NOT NULL,
                size_bytes INTEGER NOT NULL,
                uploaded_from TEXT NOT NULL,
                extracted_text TEXT NOT NULL,
                summary TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS kv_settings (
                key TEXT PRIMARY KEY,
                value_json TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS assist_sessions (
                session_id TEXT NOT NULL,
                user_id TEXT NOT NULL,
                assist_session TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (session_id, user_id)
            );

            CREATE TABLE IF NOT EXISTS audit_log (
                id TEXT PRIMARY KEY,
                session_id TEXT NOT NULL,
                host_app TEXT NOT NULL,
                event_type TEXT NOT NULL,
                summary TEXT NOT NULL,
                metadata_json TEXT NOT NULL DEFAULT '{}',
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS user_skills (
                owner_user_id TEXT NOT NULL,
                slug TEXT NOT NULL,
                title TEXT NOT NULL,
                category TEXT NOT NULL,
                apps_json TEXT NOT NULL DEFAULT '["excel","powerpoint","word","outlook"]',
                description TEXT NOT NULL DEFAULT '',
                instructions TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (owner_user_id, slug)
            );
            """
        )
        # Idempotent schema migrations for pre-existing local SQLite databases
        _ensure_column(conn, "sessions", "owner_user_id", "TEXT NOT NULL DEFAULT 'local-user'")
        _ensure_column(conn, "sessions", "workbook_fingerprint", "TEXT NOT NULL DEFAULT ''")
        _ensure_column(conn, "sessions", "sharing_scope", "TEXT NOT NULL DEFAULT 'private'")
        _ensure_column(conn, "sessions", "shared_with_users_json", "TEXT NOT NULL DEFAULT '[]'")
        _ensure_column(conn, "sessions", "last_interaction_id", "TEXT NOT NULL DEFAULT ''")
        _ensure_column(conn, "messages", "execution_mode", "TEXT NOT NULL DEFAULT 'step_by_step'")
        _ensure_column(conn, "messages", "cells_read_json", "TEXT NOT NULL DEFAULT '[]'")

    # Ensure default session exists
    ensure_session("default-deal-session", "One Midtown Plaza — Cross-App Deal Room")


def get_session_interaction_id(session_id: str) -> str:
    with get_conn() as conn:
        row = conn.execute("SELECT last_interaction_id FROM sessions WHERE id = ?", (session_id,)).fetchone()
        return str(row["last_interaction_id"] or "") if row else ""


def get_assist_session(session_id: str, user_id: str) -> str:
    """Gemini Enterprise StreamAssist session name for this add-in session and Google user ('' if none)."""
    with get_conn() as conn:
        row = conn.execute(
            "SELECT assist_session FROM assist_sessions WHERE session_id = ? AND user_id = ?", (session_id, user_id)
        ).fetchone()
        return str(row["assist_session"]) if row else ""


def set_assist_session(session_id: str, user_id: str, assist_session: str) -> None:
    if zero_data_retention_enabled():
        return
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO assist_sessions (session_id, user_id, assist_session, updated_at) VALUES (?, ?, ?, ?)
            ON CONFLICT(session_id, user_id) DO UPDATE SET assist_session = excluded.assist_session, updated_at = excluded.updated_at
            """,
            (session_id, user_id, assist_session, utc_now()),
        )


def set_session_interaction_id(session_id: str, interaction_id: str) -> None:
    if zero_data_retention_enabled():
        return
    with get_conn() as conn:
        conn.execute(
            "UPDATE sessions SET last_interaction_id = ?, updated_at = ? WHERE id = ?",
            (interaction_id, utc_now(), session_id),
        )


def ensure_session(
    session_id: str,
    title: str = "New Cross-App Session",
    owner_user_id: str = "local-user",
    workbook_fingerprint: str = "",
) -> dict[str, Any]:
    if session_id.startswith("__"):
        raise ValueError("Reserved session identifier cannot be created as a user session.")
    now = utc_now()
    with get_conn() as conn:
        row = conn.execute("SELECT * FROM sessions WHERE id = ?", (session_id,)).fetchone()
        if row:
            return dict(row)
        # Deal-specific seed metrics are demo fixtures only; real sessions start empty so the
        # model is never fed another asset's numbers as "reconciled metrics".
        initial_metrics = dict(_DEMO_SEED_METRICS) if demo_mode_enabled() else {}
        conn.execute(
            """
            INSERT INTO sessions (
                id, title, shared_metrics_json, owner_user_id, workbook_fingerprint,
                sharing_scope, shared_with_users_json, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, 'private', '[]', ?, ?)
            """,
            (session_id, title, json.dumps(initial_metrics), owner_user_id, workbook_fingerprint, now, now),
        )
        return {
            "id": session_id,
            "title": title,
            "shared_metrics_json": json.dumps(initial_metrics),
            "owner_user_id": owner_user_id,
            "workbook_fingerprint": workbook_fingerprint,
            "sharing_scope": "private",
            "shared_with_users_json": "[]",
            "created_at": now,
            "updated_at": now,
        }


_DEMO_SEED_METRICS: dict[str, Any] = {
            "property_name": "One Midtown Plaza (Class-A Office & Retail)",
            "market": "Austin, TX — Downtown CBD",
            "total_rsf": 285000,
            "active_scenario": "1: Base Case",
            "purchase_price": 162500000,
            "year1_noi": 11133282,
            "going_in_cap_rate": 0.068513,
            "exit_cap_rate": 0.0625,
            "rent_growth": 0.0325,
            "sized_senior_loan": 101562500,
            "mezz_debt": 12187500,
            "min_hold_dscr": 1.661,
            "unlevered_irr": 0.1090,
            "levered_irr": 0.1667,
            "equity_multiple": 2.12,
            "lp_net_irr": 0.1538,
            "in_place_occupancy": 0.9158,
            "vacant_rsf": 24000,
    "last_synced_from": "excel",
}


def get_session_meta(session_id: str) -> dict[str, Any] | None:
    with get_conn() as conn:
        row = conn.execute("SELECT * FROM sessions WHERE id = ?", (session_id,)).fetchone()
        if not row:
            return None
        d = dict(row)
        d["shared_metrics"] = json.loads(d.pop("shared_metrics_json", "{}"))
        d["shared_with_users"] = json.loads(d.pop("shared_with_users_json", "[]"))
        return d


def can_user_access_session(session_id: str, user_id: str) -> bool:
    """Enforces CBRE Req #14/#15: sessions are private to owner by default unless explicitly team-shared."""
    if session_id.startswith("__"):
        # Reserved streams (e.g. the admin audit stream) are never chat sessions; admins read them via admin APIs.
        return False
    meta = get_session_meta(session_id)
    if meta is None:
        # Unknown sessions are never readable; callers create them first via ensure_session.
        return False
    if session_id == "default-deal-session" and user_id == "local-user":
        return True
    if meta.get("owner_user_id", "local-user") == user_id:
        return True
    if meta.get("sharing_scope") == "team_acl":
        allowed = set(meta.get("shared_with_users", []))
        return user_id in allowed or "*" in allowed
    return False


def update_session_sharing(session_id: str, owner_user_id: str, sharing_scope: str, shared_with_users: list[str]) -> dict[str, Any]:
    meta = get_session_meta(session_id)
    if meta is None:
        raise KeyError("Session not found")
    if meta.get("owner_user_id", "local-user") != owner_user_id:
        raise PermissionError("Only the session owner may modify sharing settings.")
    now = utc_now()
    clean_users = sorted({u.strip() for u in shared_with_users if u.strip()}) if sharing_scope == "team_acl" else []
    if "*" in clean_users:
        raise ValueError("Wildcard sharing ('*') is not allowed; list each collaborator explicitly.")
    if sharing_scope == "team_acl" and not clean_users:
        raise ValueError("Team sharing requires at least one named collaborator.")
    with get_conn() as conn:
        conn.execute(
            "UPDATE sessions SET sharing_scope = ?, shared_with_users_json = ?, updated_at = ? WHERE id = ?",
            (sharing_scope, json.dumps(clean_users), now, session_id),
        )
    return get_session_meta(session_id) or {}


def list_sessions(user_id: str = "local-user") -> list[dict[str, Any]]:
    with get_conn() as conn:
        rows = conn.execute("SELECT * FROM sessions ORDER BY updated_at DESC").fetchall()
        out = []
        for r in rows:
            d = dict(r)
            owner = d.get("owner_user_id", "local-user")
            scope = d.get("sharing_scope", "private")
            shared_users = json.loads(d.pop("shared_with_users_json", "[]"))
            if owner != user_id and not (scope == "team_acl" and (user_id in shared_users or "*" in shared_users)):
                continue
            d["shared_metrics"] = json.loads(d.pop("shared_metrics_json", "{}"))
            d["shared_with_users"] = shared_users
            msg_count = conn.execute(
                "SELECT COUNT(*) FROM messages WHERE session_id = ?", (d["id"],)
            ).fetchone()[0]
            d["message_count"] = msg_count
            out.append(d)
        return out


def create_session(title: str, owner_user_id: str = "local-user", workbook_fingerprint: str = "") -> dict[str, Any]:
    sid = f"gemini-agent-{uuid.uuid4().hex}"  # full 128-bit id: session ids gate WebSocket subscriptions
    row = ensure_session(sid, title, owner_user_id=owner_user_id, workbook_fingerprint=workbook_fingerprint)
    return {
        "id": row["id"],
        "title": row["title"],
        "owner_user_id": row["owner_user_id"],
        "workbook_fingerprint": row["workbook_fingerprint"],
        "sharing_scope": row["sharing_scope"],
        "shared_with_users": json.loads(row["shared_with_users_json"]),
        "shared_metrics": json.loads(row["shared_metrics_json"]),
        "created_at": row["created_at"],
        "updated_at": row["updated_at"],
        "message_count": 0,
    }


def get_shared_metrics(session_id: str) -> dict[str, Any]:
    with get_conn() as conn:
        row = conn.execute("SELECT shared_metrics_json FROM sessions WHERE id = ?", (session_id,)).fetchone()
        if not row:
            return {}
        return json.loads(row["shared_metrics_json"])


def update_shared_metrics(session_id: str, updates: dict[str, Any]) -> dict[str, Any]:
    current = get_shared_metrics(session_id)
    current.update(updates)
    now = utc_now()
    with get_conn() as conn:
        conn.execute(
            "UPDATE sessions SET shared_metrics_json = ?, updated_at = ? WHERE id = ?",
            (json.dumps(current), now, session_id),
        )
    return current


def save_message(msg: dict[str, Any]) -> None:
    if zero_data_retention_enabled():
        return
    now = msg.get("created_at") or utc_now()
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO messages (
                id, session_id, role, host_app, content, skill_used, provider_used,
                execution_mode, citations_json, cells_read_json, actions_json, harness_json, qa_json, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                msg["id"],
                msg["session_id"],
                msg["role"],
                msg["host_app"],
                msg["content"],
                msg.get("skill_used"),
                msg.get("provider_used"),
                msg.get("execution_mode", "step_by_step"),
                json.dumps(msg.get("citations", [])),
                json.dumps(msg.get("cells_read", [])),
                json.dumps(msg.get("actions", [])),
                json.dumps(msg.get("harness_trace", [])),
                json.dumps(msg.get("qa_certificate", [])),
                now,
            ),
        )
        conn.execute("UPDATE sessions SET updated_at = ? WHERE id = ?", (now, msg["session_id"]))


def list_messages(session_id: str) -> list[dict[str, Any]]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM messages WHERE session_id = ? ORDER BY created_at ASC, rowid ASC",
            (session_id,),
        ).fetchall()
        out = []
        for r in rows:
            out.append(
                {
                    "id": r["id"],
                    "session_id": r["session_id"],
                    "role": r["role"],
                    "host_app": r["host_app"],
                    "content": r["content"],
                    "skill_used": r["skill_used"],
                    "provider_used": r["provider_used"],
                    "execution_mode": r["execution_mode"] if "execution_mode" in r.keys() else "step_by_step",
                    "citations": json.loads(r["citations_json"]),
                    "cells_read": json.loads(r["cells_read_json"]) if "cells_read_json" in r.keys() else [],
                    "actions": json.loads(r["actions_json"]),
                    "harness_trace": json.loads(r["harness_json"]),
                    "qa_certificate": json.loads(r["qa_json"]),
                    "created_at": r["created_at"],
                }
            )
        return out


def update_action_status(session_id: str, action_id: str, new_status: str) -> dict[str, Any] | None:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT id, actions_json FROM messages WHERE session_id = ? AND role = 'assistant'",
            (session_id,),
        ).fetchall()
        for r in rows:
            actions = json.loads(r["actions_json"])
            changed = False
            found_action = None
            for a in actions:
                if a.get("id") == action_id:
                    a["status"] = new_status
                    changed = True
                    found_action = a
                    break
            if changed:
                conn.execute(
                    "UPDATE messages SET actions_json = ? WHERE id = ?",
                    (json.dumps(actions), r["id"]),
                )
                return found_action
    return None


def upsert_context_snapshot(session_id: str, snapshot: dict[str, Any]) -> None:
    if zero_data_retention_enabled():
        return
    now = utc_now()
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO context_snapshots (
                session_id, host_app, file_name, active_view, selection, summary, data_json, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(session_id, host_app) DO UPDATE SET
                file_name=excluded.file_name,
                active_view=excluded.active_view,
                selection=excluded.selection,
                summary=excluded.summary,
                data_json=excluded.data_json,
                updated_at=excluded.updated_at
            """,
            (
                session_id,
                snapshot["host_app"],
                snapshot.get("file_name", ""),
                snapshot.get("active_view", ""),
                snapshot.get("selection", ""),
                snapshot.get("summary", ""),
                json.dumps(snapshot.get("data", {})),
                now,
            ),
        )
        # Also register multi-workbook Excel context keyed by workbook_id (CBRE Req #3)
        if snapshot.get("host_app") == "excel":
            wb_id = snapshot.get("workbook_id") or snapshot.get("file_name") or "default"
            conn.execute(
                """
                INSERT INTO workbook_contexts (
                    session_id, workbook_id, file_name, active_sheet, selection, summary, data_json, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(session_id, workbook_id) DO UPDATE SET
                    file_name=excluded.file_name,
                    active_sheet=excluded.active_sheet,
                    selection=excluded.selection,
                    summary=excluded.summary,
                    data_json=excluded.data_json,
                    updated_at=excluded.updated_at
                """,
                (
                    session_id,
                    wb_id,
                    snapshot.get("file_name", ""),
                    snapshot.get("active_view", ""),
                    snapshot.get("selection", ""),
                    snapshot.get("summary", ""),
                    json.dumps(snapshot.get("data", {})),
                    now,
                ),
            )


def list_workbook_contexts(session_id: str) -> list[dict[str, Any]]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM workbook_contexts WHERE session_id = ? ORDER BY updated_at DESC",
            (session_id,),
        ).fetchall()
        out = []
        for r in rows:
            out.append(
                {
                    "workbook_id": r["workbook_id"],
                    "file_name": r["file_name"],
                    "active_sheet": r["active_sheet"],
                    "selection": r["selection"],
                    "summary": r["summary"],
                    "data": json.loads(r["data_json"]),
                    "updated_at": r["updated_at"],
                }
            )
        return out


def save_model_memory(
    workbook_fingerprint: str,
    owner_user_id: str,
    model_name: str,
    period_label: str,
    summary: str,
    key_metrics: dict[str, Any],
    sharing_scope: str = "private",
    shared_with_users: list[str] | None = None,
) -> dict[str, Any]:
    now = utc_now()
    mem_id = f"mem-{uuid.uuid4().hex[:10]}"
    clean_shared = sorted({u.strip() for u in (shared_with_users or []) if u.strip()}) if sharing_scope == "team_acl" else []
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO model_memory (
                id, workbook_fingerprint, model_name, owner_user_id, period_label,
                summary, key_metrics_json, sharing_scope, shared_with_users_json, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                mem_id,
                workbook_fingerprint,
                model_name,
                owner_user_id,
                period_label,
                summary,
                json.dumps(key_metrics),
                sharing_scope,
                json.dumps(clean_shared),
                now,
            ),
        )
    return {
        "id": mem_id,
        "workbook_fingerprint": workbook_fingerprint,
        "model_name": model_name,
        "owner_user_id": owner_user_id,
        "period_label": period_label,
        "summary": summary,
        "key_metrics": key_metrics,
        "sharing_scope": sharing_scope,
        "shared_with_users": clean_shared,
        "created_at": now,
    }


def list_model_memory(workbook_fingerprint: str, user_id: str = "local-user") -> list[dict[str, Any]]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM model_memory WHERE workbook_fingerprint = ? ORDER BY created_at DESC, rowid DESC",
            (workbook_fingerprint,),
        ).fetchall()
        out = []
        for r in rows:
            owner = r["owner_user_id"]
            scope = r["sharing_scope"]
            shared_users = json.loads(r["shared_with_users_json"])
            if owner != user_id and not (scope == "team_acl" and (user_id in shared_users or "*" in shared_users)):
                continue
            out.append(
                {
                    "id": r["id"],
                    "workbook_fingerprint": r["workbook_fingerprint"],
                    "model_name": r["model_name"],
                    "owner_user_id": owner,
                    "period_label": r["period_label"],
                    "summary": r["summary"],
                    "key_metrics": json.loads(r["key_metrics_json"]),
                    "sharing_scope": scope,
                    "shared_with_users": shared_users,
                    "created_at": r["created_at"],
                }
            )
        return out


def get_context_snapshots(session_id: str) -> dict[str, dict[str, Any]]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM context_snapshots WHERE session_id = ?", (session_id,)
        ).fetchall()
        res: dict[str, dict[str, Any]] = {}
        for r in rows:
            res[r["host_app"]] = {
                "host_app": r["host_app"],
                "file_name": r["file_name"],
                "active_view": r["active_view"],
                "selection": r["selection"],
                "summary": r["summary"],
                "data": json.loads(r["data_json"]),
                "updated_at": r["updated_at"],
            }
        return res


def save_document(doc: dict[str, Any]) -> None:
    if zero_data_retention_enabled():
        return
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO documents (
                id, session_id, filename, content_type, size_bytes, uploaded_from,
                extracted_text, summary, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                doc["id"],
                doc["session_id"],
                doc["filename"],
                doc["content_type"],
                doc["size_bytes"],
                doc["uploaded_from"],
                doc["extracted_text"],
                doc["summary"],
                doc["created_at"],
            ),
        )


def delete_session_documents(session_id: str, doc_id: str | None = None) -> int:
    with get_conn() as conn:
        if doc_id:
            cur = conn.execute("DELETE FROM documents WHERE session_id = ? AND id = ?", (session_id, doc_id))
        else:
            cur = conn.execute("DELETE FROM documents WHERE session_id = ?", (session_id,))
        return int(cur.rowcount or 0)


def list_documents(session_id: str) -> list[dict[str, Any]]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM documents WHERE session_id = ? ORDER BY created_at DESC",
            (session_id,),
        ).fetchall()
        return [dict(r) for r in rows]


def zero_data_retention_enabled() -> bool:
    return bool(get_settings().get("zero_data_retention", False))


_ALLOWED_PROVIDERS = {"gemini_enterprise", "gemini_agent", "gemini_api", "local_sandbox"}


def get_settings() -> dict[str, Any]:
    merged = dict(DEFAULT_SETTINGS)
    with get_conn() as conn:
        row = conn.execute("SELECT value_json FROM kv_settings WHERE key = 'provider_settings'").fetchone()
        if row:
            merged.update(json.loads(row["value_json"]))
    if merged.get("provider") not in _ALLOWED_PROVIDERS:
        merged["provider"] = "gemini_enterprise"
    return merged


def save_settings(settings: dict[str, Any]) -> dict[str, Any]:
    normalized = dict(settings)
    if normalized.get("provider") not in _ALLOWED_PROVIDERS:
        normalized["provider"] = "gemini_enterprise"
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO kv_settings (key, value_json) VALUES ('provider_settings', ?)
            ON CONFLICT(key) DO UPDATE SET value_json=excluded.value_json
            """,
            (json.dumps(normalized),),
        )
        if normalized.get("zero_data_retention"):
            conn.execute("DELETE FROM messages")
            conn.execute("DELETE FROM context_snapshots")
            conn.execute("DELETE FROM workbook_contexts")
            conn.execute("DELETE FROM documents")
            conn.execute("DELETE FROM assist_sessions")
            conn.execute("UPDATE sessions SET last_interaction_id = ''")
    return normalized


def upsert_user_skill(
    owner_user_id: str,
    slug: str,
    title: str,
    category: str,
    apps: list[str],
    description: str,
    instructions: str,
) -> dict[str, Any]:
    now = utc_now()
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO user_skills (owner_user_id, slug, title, category, apps_json, description, instructions, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(owner_user_id, slug) DO UPDATE SET
                title=excluded.title,
                category=excluded.category,
                apps_json=excluded.apps_json,
                description=excluded.description,
                instructions=excluded.instructions,
                updated_at=excluded.updated_at
            """,
            (owner_user_id, slug, title, category, json.dumps(apps), description, instructions, now),
        )
    return {
        "owner_user_id": owner_user_id,
        "slug": slug,
        "title": title,
        "category": category,
        "apps": apps,
        "description": description,
        "instructions": instructions,
        "updated_at": now,
    }


def list_user_skills(owner_user_id: str) -> list[dict[str, Any]]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM user_skills WHERE owner_user_id = ? ORDER BY slug ASC",
            (owner_user_id,),
        ).fetchall()
        return [
            {
                "owner_user_id": r["owner_user_id"],
                "slug": r["slug"],
                "title": r["title"],
                "category": r["category"],
                "apps": json.loads(r["apps_json"]),
                "description": r["description"],
                "instructions": r["instructions"],
                "updated_at": r["updated_at"],
            }
            for r in rows
        ]


def delete_user_skill(owner_user_id: str, slug: str) -> bool:
    with get_conn() as conn:
        cur = conn.execute("DELETE FROM user_skills WHERE owner_user_id = ? AND slug = ?", (owner_user_id, slug))
        return int(cur.rowcount or 0) > 0


def get_connector_overrides() -> dict[str, bool]:
    with get_conn() as conn:
        row = conn.execute("SELECT value_json FROM kv_settings WHERE key = 'connector_overrides'").fetchone()
        if row:
            return json.loads(row["value_json"])
    return {}


def save_connector_overrides(overrides: dict[str, bool]) -> None:
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO kv_settings (key, value_json) VALUES ('connector_overrides', ?)
            ON CONFLICT(key) DO UPDATE SET value_json=excluded.value_json
            """,
            (json.dumps(overrides),),
        )


def add_audit_event(session_id: str, host_app: str, event_type: str, summary: str, metadata: dict[str, Any] | None = None) -> dict[str, Any]:
    ev = {
        "id": f"aud-{uuid.uuid4().hex[:8]}",
        "session_id": session_id,
        "host_app": host_app,
        "event_type": event_type,
        "summary": summary,
        "metadata": metadata or {},
        "created_at": utc_now(),
    }
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO audit_log (id, session_id, host_app, event_type, summary, metadata_json, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (ev["id"], ev["session_id"], ev["host_app"], ev["event_type"], ev["summary"], json.dumps(ev["metadata"]), ev["created_at"]),
        )
    return ev


def list_audit_events(limit: int = 50) -> list[dict[str, Any]]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM audit_log ORDER BY created_at DESC, rowid DESC LIMIT ?",
            (limit,),
        ).fetchall()
        out = []
        for r in rows:
            d = dict(r)
            d["metadata"] = json.loads(d.pop("metadata_json", "{}"))
            out.append(d)
        return out


def clear_session_messages(session_id: str) -> int:
    """Clear all chat messages and reset server-side interaction chain for a session (FR-CORE-5)."""
    now = utc_now()
    with get_conn() as conn:
        cur = conn.execute("DELETE FROM messages WHERE session_id = ?", (session_id,))
        conn.execute(
            "UPDATE sessions SET last_interaction_id = '', updated_at = ? WHERE id = ?",
            (now, session_id),
        )
        conn.execute("DELETE FROM assist_sessions WHERE session_id = ?", (session_id,))
        return int(cur.rowcount or 0)


DEFAULT_ADMIN_POLICY: dict[str, Any] = {
    "allow_uploads": True,
    "allow_automatic_mode": True,
    "allow_skill_authoring": True,
    "allow_cross_app": True,
    "allow_feedback": True,
    "retention_days": 30,
    "audit_retention_days": 365,
    "disabled_features": [],
}

# Organisation-level audit events (policy changes, purges, skills) live in this reserved stream,
# which only admins can read; it is never a user chat session.
ADMIN_AUDIT_SESSION = "__admin_audit__"


def is_reserved_session_id(session_id: str) -> bool:
    return session_id.startswith("__")


def is_session_owner(session_id: str, user_id: str) -> bool:
    meta = get_session_meta(session_id)
    return bool(meta) and meta.get("owner_user_id") == user_id


def get_admin_policy() -> dict[str, Any]:
    merged = dict(DEFAULT_ADMIN_POLICY)
    with get_conn() as conn:
        row = conn.execute("SELECT value_json FROM kv_settings WHERE key = 'admin_policy'").fetchone()
        if row:
            merged.update(json.loads(row["value_json"]))
    return merged


def save_admin_policy(policy: dict[str, Any]) -> dict[str, Any]:
    merged = {**DEFAULT_ADMIN_POLICY, **policy}
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO kv_settings (key, value_json) VALUES ('admin_policy', ?)
            ON CONFLICT(key) DO UPDATE SET value_json=excluded.value_json
            """,
            (json.dumps(merged),),
        )
    return merged


def _cutoff_iso(days: int) -> str:
    from datetime import timedelta

    return (datetime.now(timezone.utc) - timedelta(days=max(1, int(days)))).isoformat(timespec="seconds")


def purge_expired_records(retention_days: int = 30, audit_retention_days: int = 365) -> dict[str, Any]:
    """Delete user content older than retention_days (NFR-PRIV-1).

    Covers every table that holds user/document content: messages, uploaded documents (extracted text
    is the only stored copy of a file), context snapshots, workbook contexts and model memory.
    Audit entries are evidence, so they follow the separate, longer audit_retention_days.
    """
    cutoff = _cutoff_iso(retention_days)
    audit_cutoff = _cutoff_iso(max(int(audit_retention_days), 30))
    stats: dict[str, Any] = {}
    with get_conn() as conn:
        for key, table, column in (
            ("messages_deleted", "messages", "created_at"),
            ("documents_deleted", "documents", "created_at"),
            ("context_snapshots_deleted", "context_snapshots", "updated_at"),
            ("workbook_contexts_deleted", "workbook_contexts", "updated_at"),
            ("model_memory_deleted", "model_memory", "created_at"),
            ("assist_sessions_deleted", "assist_sessions", "updated_at"),
        ):
            stats[key] = int(conn.execute(f"DELETE FROM {table} WHERE {column} < ?", (cutoff,)).rowcount or 0)
        stats["audit_events_deleted"] = int(
            conn.execute("DELETE FROM audit_log WHERE created_at < ?", (audit_cutoff,)).rowcount or 0
        )
    stats["cutoff_utc"] = cutoff
    stats["audit_cutoff_utc"] = audit_cutoff
    return stats


def purge_with_current_policy() -> dict[str, Any]:
    policy = get_admin_policy()
    return purge_expired_records(
        retention_days=int(policy.get("retention_days", 30)),
        audit_retention_days=int(policy.get("audit_retention_days", 365)),
    )


def get_usage_analytics(days: int = 30) -> dict[str, Any]:
    """Per-user, per-app, per-day usage analytics (FR-ADM-8)."""
    from datetime import timedelta

    cutoff = (datetime.now(timezone.utc) - timedelta(days=max(1, int(days)))).isoformat(timespec="seconds")
    with get_conn() as conn:
        rows = conn.execute(
            """
            SELECT substr(created_at, 1, 10) AS day, host_app, event_type, metadata_json
            FROM audit_log
            WHERE created_at >= ?
            ORDER BY day DESC
            """,
            (cutoff,),
        ).fetchall()
    by_day_app: dict[str, dict[str, int]] = {}
    by_user: dict[str, int] = {}
    totals_by_event: dict[str, int] = {}
    for r in rows:
        day = str(r["day"])
        app = str(r["host_app"])
        ev = str(r["event_type"])
        meta = json.loads(r["metadata_json"] or "{}")
        user = str(meta.get("user_id") or "unknown")
        by_day_app.setdefault(day, {})
        by_day_app[day][app] = by_day_app[day].get(app, 0) + 1
        by_user[user] = by_user.get(user, 0) + 1
        totals_by_event[ev] = totals_by_event.get(ev, 0) + 1
    return {
        "window_days": days,
        "total_events": len(rows),
        "by_day_app": by_day_app,
        "by_user": by_user,
        "by_event_type": totals_by_event,
    }
