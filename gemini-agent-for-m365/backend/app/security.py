"""Request authentication and authorisation.

Five modes, chosen from the environment at request time:

0. **Google Identity mode** (``GEMINI_AGENT_GOOGLE_CLIENT_ID`` and ``GEMINI_AGENT_GOOGLE_CLIENT_SECRET`` set):
   users sign in with Google in an Office dialog (see ``google_identity.py``). Requests carry the opaque
   app session token as ``Authorization: Bearer <token>``; the backend calls Gemini Enterprise with that
   user's own Google access token. Admins are listed (by e-mail) in ``GEMINI_AGENT_ADMIN_USERS``.
1. **Entra ID SSO mode** (``GEMINI_AGENT_ENTRA_TENANT_ID`` and ``GEMINI_AGENT_ENTRA_CLIENT_ID`` set):
   validates Microsoft Entra ID RS256 Bearer JWTs against the tenant JWKS endpoint
   (verifying signature, expiry, audience, and issuer). ``X-GeminiAgent-User`` is ignored.
2. **Token mode** (``GEMINI_AGENT_API_TOKENS`` set): every request must carry
   ``Authorization: Bearer <token>``. The token maps to a user id; append ``:admin``
   to grant admin rights. Format: ``token1:alice@firm.com:admin,token2:bob@firm.com``.
   The ``X-GeminiAgent-User`` header is ignored, so identity cannot be spoofed.
3. **Trusted-header mode** (``GEMINI_AGENT_TRUST_USER_HEADER=1``): identity comes from
   ``X-GeminiAgent-User``. Only safe behind an authenticating reverse proxy that sets the
   header itself (or in tests). Admins are listed in ``GEMINI_AGENT_ADMIN_USERS``.
4. **Local single-user mode** (none set): everyone is ``local-user`` with admin rights.
   Intended for a backend bound to 127.0.0.1 only.
"""

from __future__ import annotations

import base64
import hmac
import json
import logging
import os
import threading
import time
from dataclasses import dataclass
from typing import Any

from fastapi import Depends, Header, HTTPException

logger = logging.getLogger(__name__)

LOCAL_USER = "local-user"

_JWKS_CACHE: dict[str, tuple[float, dict[str, Any]]] = {}
_JWKS_TTL_SECONDS = 3600
_JWKS_FORCED_REFRESH_MIN_SECONDS = 60
_JWKS_LOCK = threading.Lock()


@dataclass(frozen=True)
class Principal:
    user_id: str
    is_admin: bool
    # Google Identity mode only: hash of the app session token, used to fetch the user's Google access token.
    credential_ref: str | None = None


def _entra_config() -> tuple[str, str]:
    tenant = os.environ.get("GEMINI_AGENT_ENTRA_TENANT_ID", "").strip()
    client_id = os.environ.get("GEMINI_AGENT_ENTRA_CLIENT_ID", "").strip()
    return tenant, client_id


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


def _google_configured() -> bool:
    return bool(
        os.environ.get("GEMINI_AGENT_GOOGLE_CLIENT_ID", "").strip()
        and os.environ.get("GEMINI_AGENT_GOOGLE_CLIENT_SECRET", "").strip()
    )


def auth_mode() -> str:
    if _google_configured():
        return "google_oauth"
    tenant, client_id = _entra_config()
    if tenant and client_id:
        return "entra_sso"
    if _token_entries():
        return "token"
    if _trust_user_header():
        return "trusted_header"
    return "local_single_user"


def _b64url_decode(segment: str) -> bytes:
    pad = "=" * ((4 - len(segment) % 4) % 4)
    return base64.urlsafe_b64decode(segment + pad)


def _fetch_jwks(tenant_id: str, force: bool = False) -> dict[str, Any]:
    """Tenant JWKS with a 1-hour cache. ``force`` refetches early (used on an unknown ``kid`` after key
    rotation) but at most once per ``_JWKS_FORCED_REFRESH_MIN_SECONDS`` so bogus kids cannot hammer Entra.
    Thread-safe via ``_JWKS_LOCK``; call from a worker thread, never directly on the event loop."""
    with _JWKS_LOCK:
        now = time.time()
        cached = _JWKS_CACHE.get(tenant_id)
        if cached and (now - cached[0]) < _JWKS_TTL_SECONDS:
            if not force or (now - cached[0]) < _JWKS_FORCED_REFRESH_MIN_SECONDS:
                return cached[1]
        import httpx

        url = f"https://login.microsoftonline.com/{tenant_id}/discovery/v2.0/keys"
        resp = httpx.get(url, timeout=10.0)
        resp.raise_for_status()
        data = resp.json()
        _JWKS_CACHE[tenant_id] = (time.time(), data)
        return data


def _verify_entra_jwt(token: str, tenant_id: str, client_id: str) -> Principal:
    """Validate an Entra ID RS256 JWT using tenant JWKS and cryptography."""
    parts = token.split(".")
    if len(parts) != 3:
        raise HTTPException(status_code=401, detail="Malformed bearer JWT.")
    try:
        header = json.loads(_b64url_decode(parts[0]))
        claims = json.loads(_b64url_decode(parts[1]))
        signature = _b64url_decode(parts[2])
    except Exception:
        raise HTTPException(status_code=401, detail="Unable to decode bearer JWT.")

    if header.get("alg") != "RS256":
        raise HTTPException(status_code=401, detail="Unsupported JWT algorithm (expected RS256).")

    kid = header.get("kid")
    try:
        jwks = _fetch_jwks(tenant_id)
        jwk = next((k for k in jwks.get("keys", []) if k.get("kid") == kid), None)
        if not jwk:
            # Entra rotated its signing keys since we cached the set: refetch once before rejecting.
            jwks = _fetch_jwks(tenant_id, force=True)
            jwk = next((k for k in jwks.get("keys", []) if k.get("kid") == kid), None)
        if not jwk:
            raise HTTPException(status_code=401, detail="Signing key not found in Entra JWKS.")
        from cryptography.hazmat.primitives import hashes
        from cryptography.hazmat.primitives.asymmetric import padding, rsa

        n = int.from_bytes(_b64url_decode(jwk["n"]), "big")
        e = int.from_bytes(_b64url_decode(jwk["e"]), "big")
        pub_key = rsa.RSAPublicNumbers(e, n).public_key()
        signing_input = f"{parts[0]}.{parts[1]}".encode("ascii")
        pub_key.verify(signature, signing_input, padding.PKCS1v15(), hashes.SHA256())
    except HTTPException:
        raise
    except Exception:
        raise HTTPException(status_code=401, detail="Invalid Entra ID JWT signature.")

    now = time.time()
    exp = claims.get("exp")
    nbf = claims.get("nbf")
    if not isinstance(exp, (int, float)) or now >= exp:
        raise HTTPException(status_code=401, detail="Entra ID JWT has expired.")
    if isinstance(nbf, (int, float)) and now < (nbf - 60):
        raise HTTPException(status_code=401, detail="Entra ID JWT is not yet valid.")

    aud = claims.get("aud")
    valid_auds = {client_id, f"api://{client_id}"}
    aud_values = {aud} if isinstance(aud, str) else ({str(a) for a in aud} if isinstance(aud, list) else set())
    if not (aud_values & valid_auds):
        raise HTTPException(status_code=401, detail="Entra ID JWT audience mismatch.")

    iss = str(claims.get("iss") or "")
    valid_iss = {
        f"https://login.microsoftonline.com/{tenant_id}/v2.0",
        f"https://sts.windows.net/{tenant_id}/",
    }
    if iss not in valid_iss:
        raise HTTPException(status_code=401, detail="Entra ID JWT issuer mismatch.")

    user_id = str(claims.get("preferred_username") or claims.get("upn") or claims.get("oid") or "").strip()
    if not user_id:
        raise HTTPException(status_code=401, detail="Entra ID JWT missing user identity claim.")
    roles = {str(r).lower() for r in (claims.get("roles") or [])}
    is_admin = "admin" in roles or "geminiagent.admin" in roles or user_id in _admin_users()
    return Principal(user_id=user_id, is_admin=is_admin)


def _match_token(token: str) -> Principal | None:
    matched: Principal | None = None
    for known, principal in _token_entries():
        # Compare against every entry to keep timing independent of position.
        if hmac.compare_digest(known.encode(), token.encode()):
            matched = principal
    return matched


def _extract_bearer(authorization: str | None, query_token: str | None) -> str:
    if authorization and authorization.lower().startswith("bearer "):
        return authorization[7:].strip()
    if query_token:
        return query_token.strip()
    return ""


def resolve_principal(authorization: str | None, x_user: str | None, query_token: str | None = None) -> Principal:
    """Resolve the caller. Raises HTTPException(401) when SSO/token mode is on and no valid credential is given."""
    mode = auth_mode()
    if mode == "google_oauth":
        from .google_identity import lookup_session

        token = _extract_bearer(authorization, query_token)
        found = lookup_session(token) if token else None
        if found is None:
            raise HTTPException(status_code=401, detail="Sign in with Google to use GeminiAgent.")
        token_hash, email = found
        admins = {u.lower() for u in _admin_users()}
        return Principal(user_id=email, is_admin=email in admins, credential_ref=token_hash)
    if mode == "entra_sso":
        token = _extract_bearer(authorization, query_token)
        if not token:
            raise HTTPException(status_code=401, detail="Missing Entra ID bearer token.")
        tenant_id, client_id = _entra_config()
        return _verify_entra_jwt(token, tenant_id, client_id)
    if mode == "token":
        token = _extract_bearer(authorization, query_token)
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
    if mode == "google_oauth":
        if _entra_config()[0] or _token_entries():
            logger.warning("Auth: Google Identity is configured, so Entra ID / bearer-token settings are ignored.")
        if not os.environ.get("GEMINI_AGENT_TOKEN_ENC_KEY", "").strip():
            logger.error("Auth: Google Identity mode needs GEMINI_AGENT_TOKEN_ENC_KEY; sign-in will fail until it is set.")
        logger.info("Auth: Google Identity mode (users sign in with Google; Gemini Enterprise is called as the user).")
    elif mode == "entra_sso":
        tenant, client_id = _entra_config()
        logger.info("Auth: Microsoft Entra ID SSO mode (tenant=%s, client=%s).", tenant, client_id)
    elif mode == "local_single_user":
        logger.warning(
            "Auth: local single-user mode (no GEMINI_AGENT_API_TOKENS or Entra SSO). "
            "Bind the backend to 127.0.0.1 only; do not expose it on a network."
        )
    elif mode == "trusted_header":
        logger.warning("Auth: trusting X-GeminiAgent-User header. Only safe behind an authenticating proxy.")
    else:
        logger.info("Auth: bearer-token mode (%d token(s) configured).", len(_token_entries()))


def _detected_bind_host() -> str:
    import sys

    for idx, arg in enumerate(sys.argv):
        if arg == "--host" and idx + 1 < len(sys.argv):
            return sys.argv[idx + 1].strip()
        if arg.startswith("--host="):
            return arg.split("=", 1)[1].strip()
    return (os.environ.get("UVICORN_HOST") or os.environ.get("HOST") or "").strip()


def enforce_safe_network_bind(bind_host: str | None = None) -> None:
    """Refuse to start open in local single-user mode when bound to a non-loopback interface (NFT-SEC-02)."""
    if auth_mode() != "local_single_user":
        return
    if os.environ.get("GEMINI_AGENT_ALLOW_INSECURE_NETWORK_BIND", "").strip().lower() in ("1", "true", "yes"):
        return
    host = (bind_host if bind_host is not None else _detected_bind_host()).strip().lower()
    if host and host not in ("127.0.0.1", "localhost", "::1"):
        raise RuntimeError(
            f"Refusing to bind in unauthenticated local single-user mode to '{host}'. "
            "Configure GEMINI_AGENT_API_TOKENS, Entra ID SSO, or Google Identity, or bind to 127.0.0.1."
        )
