"""Request authentication and authorisation.

Three modes, chosen from the environment at request time:

1. **Token mode** (``GEMINI_AGENT_API_TOKENS`` set): every request must carry
   ``Authorization: Bearer <token>``. The token maps to a user id; append ``:admin``
   to grant admin rights. Format: ``token1:alice@firm.com:admin,token2:bob@firm.com``.
   The ``X-GeminiAgent-User`` header is ignored, so identity cannot be spoofed.
2. **Trusted-header mode** (``GEMINI_AGENT_TRUST_USER_HEADER=1``): identity comes from
   ``X-GeminiAgent-User``. Only safe behind an authenticating reverse proxy that sets the
   header itself (or in tests). Admins are listed in ``GEMINI_AGENT_ADMIN_USERS``.
3. **Local single-user mode** (neither set): everyone is ``local-user`` with admin rights.
   Intended for a backend bound to 127.0.0.1 only.

Office SSO (Entra ID token validation) should replace token mode for tenant deployment;
it slots in behind :func:`resolve_principal`.
"""

from __future__ import annotations

import hmac
import logging
import os
from dataclasses import dataclass

from fastapi import Depends, Header, HTTPException

logger = logging.getLogger(__name__)

LOCAL_USER = "local-user"


@dataclass(frozen=True)
class Principal:
    user_id: str
    is_admin: bool


def _token_entries() -> list[tuple[str, Principal]]:
    raw = os.environ.get("GEMINI_AGENT_API_TOKENS", "").strip()
    entries: list[tuple[str, Principal]] = []
    for item in raw.split(","):
        parts = [p.strip() for p in item.strip().split(":")]
        if len(parts) < 2 or not parts[0] or not parts[1]:
            continue
        is_admin = len(parts) >= 3 and parts[2].lower() == "admin"
        entries.append((parts[0], Principal(user_id=parts[1], is_admin=is_admin)))
    return entries


def _trust_user_header() -> bool:
    return os.environ.get("GEMINI_AGENT_TRUST_USER_HEADER", "").strip().lower() in ("1", "true", "yes", "on")


def _admin_users() -> set[str]:
    raw = os.environ.get("GEMINI_AGENT_ADMIN_USERS", LOCAL_USER)
    return {u.strip() for u in raw.split(",") if u.strip()}


def auth_mode() -> str:
    if _token_entries():
        return "token"
    if _trust_user_header():
        return "trusted_header"
    return "local_single_user"


def _match_token(token: str) -> Principal | None:
    matched: Principal | None = None
    for known, principal in _token_entries():
        # Compare against every entry to keep timing independent of position.
        if hmac.compare_digest(known.encode(), token.encode()):
            matched = principal
    return matched


def resolve_principal(authorization: str | None, x_user: str | None, query_token: str | None = None) -> Principal:
    """Resolve the caller. Raises HTTPException(401) when token mode is on and no valid token is given."""
    mode = auth_mode()
    if mode == "token":
        token = ""
        if authorization and authorization.lower().startswith("bearer "):
            token = authorization[7:].strip()
        elif query_token:
            token = query_token.strip()
        principal = _match_token(token) if token else None
        if principal is None:
            raise HTTPException(status_code=401, detail="Missing or invalid bearer token.")
        return principal
    if mode == "trusted_header":
        user = (x_user or LOCAL_USER).strip() or LOCAL_USER
        return Principal(user_id=user, is_admin=user in _admin_users())
    return Principal(user_id=LOCAL_USER, is_admin=True)


def get_principal(
    authorization: str | None = Header(None),
    x_gemini_agent_user: str | None = Header(None, alias="X-GeminiAgent-User"),
) -> Principal:
    return resolve_principal(authorization, x_gemini_agent_user)


def require_admin(principal: Principal = Depends(get_principal)) -> Principal:
    if not principal.is_admin:
        raise HTTPException(status_code=403, detail="Admin rights required.")
    return principal


def log_auth_mode() -> None:
    mode = auth_mode()
    if mode == "local_single_user":
        logger.warning(
            "Auth: local single-user mode (no GEMINI_AGENT_API_TOKENS). "
            "Bind the backend to 127.0.0.1 only; do not expose it on a network."
        )
    elif mode == "trusted_header":
        logger.warning("Auth: trusting X-GeminiAgent-User header. Only safe behind an authenticating proxy.")
    else:
        logger.info("Auth: bearer-token mode (%d token(s) configured).", len(_token_entries()))
