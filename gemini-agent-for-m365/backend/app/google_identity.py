"""Google Identity (OAuth 2.0 authorization code + PKCE) for the task pane.

The backend acts as a thin BFF: the OAuth client secret, refresh tokens and access tokens stay
server-side, encrypted at rest. The task pane only ever holds an opaque app session token, which
it sends as ``Authorization: Bearer <token>``; the database stores only its SHA-256 hash.

Flow (Office Dialog API):
1. Task pane opens ``/api/auth/google/start`` with ``Office.context.ui.displayDialogAsync``.
2. ``start`` stores ``state`` + PKCE verifier and redirects to Google.
3. Google redirects to ``/api/auth/google/callback``; the code is exchanged for tokens, an app
   session is created, and a small page passes the session token to the pane via ``messageParent``.

Environment:
    GEMINI_AGENT_GOOGLE_CLIENT_ID / GEMINI_AGENT_GOOGLE_CLIENT_SECRET   (Web application OAuth client)
    GEMINI_AGENT_PUBLIC_BASE_URL       origin serving the task pane and /api (default https://localhost:3000)
    GEMINI_AGENT_TOKEN_ENC_KEY         Fernet key for refresh/access tokens at rest (required)
    GEMINI_AGENT_GOOGLE_ALLOWED_DOMAINS optional comma list of Workspace domains (``hd`` claim) allowed to sign in
    GEMINI_AGENT_GOOGLE_SESSION_DAYS   app session lifetime (default 14)
"""

from __future__ import annotations

import base64
import hashlib
import json
import logging
import os
import secrets
import time
import urllib.parse
from dataclasses import dataclass
from typing import Any

import httpx

from .db import get_conn, utc_now

logger = logging.getLogger(__name__)

GOOGLE_AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth"
GOOGLE_TOKEN_URL = "https://oauth2.googleapis.com/token"
GOOGLE_REVOKE_URL = "https://oauth2.googleapis.com/revoke"
GOOGLE_ISSUERS = {"https://accounts.google.com", "accounts.google.com"}
ASSIST_SCOPE = "https://www.googleapis.com/auth/discoveryengine.assist.readwrite"
SCOPES = ["openid", "email", "profile", ASSIST_SCOPE]

# Tests replace this with an httpx.MockTransport; None = real network.
HTTP_TRANSPORT: httpx.AsyncBaseTransport | None = None

PENDING_TTL_SECONDS = 600
ACCESS_TOKEN_SKEW_SECONDS = 60


class GoogleAuthError(Exception):
    """Sign-in or token refresh failed; the user has to sign in again."""


@dataclass(frozen=True)
class GoogleOAuthConfig:
    client_id: str
    client_secret: str
    public_base_url: str
    allowed_domains: frozenset[str]
    session_days: int

    @property
    def redirect_uri(self) -> str:
        explicit = os.environ.get("GEMINI_AGENT_GOOGLE_REDIRECT_URI", "").strip()
        return explicit or f"{self.public_base_url}/api/auth/google/callback"


def google_oauth_config() -> GoogleOAuthConfig | None:
    client_id = os.environ.get("GEMINI_AGENT_GOOGLE_CLIENT_ID", "").strip()
    client_secret = os.environ.get("GEMINI_AGENT_GOOGLE_CLIENT_SECRET", "").strip()
    if not client_id or not client_secret:
        return None
    base = os.environ.get("GEMINI_AGENT_PUBLIC_BASE_URL", "https://localhost:3000").strip().rstrip("/")
    domains = frozenset(
        d.strip().lower() for d in os.environ.get("GEMINI_AGENT_GOOGLE_ALLOWED_DOMAINS", "").split(",") if d.strip()
    )
    try:
        days = max(1, int(os.environ.get("GEMINI_AGENT_GOOGLE_SESSION_DAYS", "14")))
    except ValueError:
        days = 14
    return GoogleOAuthConfig(client_id, client_secret, base, domains, days)


# ---------------------------------------------------------------------------
# Encryption at rest
# ---------------------------------------------------------------------------
def _fernet() -> Any:
    from cryptography.fernet import Fernet

    key = os.environ.get("GEMINI_AGENT_TOKEN_ENC_KEY", "").strip()
    if not key:
        raise GoogleAuthError(
            "GEMINI_AGENT_TOKEN_ENC_KEY is not set. Generate one with "
            "`python -c \"from cryptography.fernet import Fernet; print(Fernet.generate_key().decode())\"`."
        )
    return Fernet(key.encode())


def _encrypt(value: str) -> str:
    return _fernet().encrypt(value.encode()).decode() if value else ""


def _decrypt(value: str) -> str:
    return _fernet().decrypt(value.encode()).decode() if value else ""


def _hash_token(token: str) -> str:
    return hashlib.sha256(token.encode()).hexdigest()


def init_google_identity_tables() -> None:
    with get_conn() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS oauth_pending (
                state TEXT PRIMARY KEY,
                code_verifier TEXT NOT NULL,
                redirect_uri TEXT NOT NULL DEFAULT '',
                created_at REAL NOT NULL
            );
            CREATE TABLE IF NOT EXISTS google_sessions (
                token_hash TEXT PRIMARY KEY,
                user_email TEXT NOT NULL,
                refresh_token_enc TEXT NOT NULL DEFAULT '',
                access_token_enc TEXT NOT NULL DEFAULT '',
                access_expires_at REAL NOT NULL DEFAULT 0,
                expires_at REAL NOT NULL,
                created_at TEXT NOT NULL
            );
            """
        )
        cols = {row["name"] for row in conn.execute("PRAGMA table_info(oauth_pending)").fetchall()}
        if "redirect_uri" not in cols:
            conn.execute("ALTER TABLE oauth_pending ADD COLUMN redirect_uri TEXT NOT NULL DEFAULT ''")


# ---------------------------------------------------------------------------
# Authorization request
# ---------------------------------------------------------------------------
def _pkce_pair() -> tuple[str, str]:
    verifier = secrets.token_urlsafe(64)[:96]
    challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()
    return verifier, challenge


def build_authorize_url(cfg: GoogleOAuthConfig, redirect_uri: str | None = None) -> str:
    """Create a one-time ``state`` + PKCE verifier and return the Google consent URL."""
    state = secrets.token_urlsafe(32)
    verifier, challenge = _pkce_pair()
    eff_redirect = (redirect_uri or cfg.redirect_uri).strip()
    now = time.time()
    with get_conn() as conn:
        conn.execute("DELETE FROM oauth_pending WHERE created_at < ?", (now - PENDING_TTL_SECONDS,))
        conn.execute(
            "INSERT INTO oauth_pending (state, code_verifier, redirect_uri, created_at) VALUES (?, ?, ?, ?)",
            (state, verifier, eff_redirect, now),
        )
    params = {
        "client_id": cfg.client_id,
        "redirect_uri": eff_redirect,
        "response_type": "code",
        "scope": " ".join(SCOPES),
        "state": state,
        "code_challenge": challenge,
        "code_challenge_method": "S256",
        "access_type": "offline",
        # Always ask for consent so Google issues a refresh token even on repeat sign-ins.
        "prompt": "consent select_account",
        "include_granted_scopes": "true",
    }
    if len(cfg.allowed_domains) == 1:
        params["hd"] = next(iter(cfg.allowed_domains))
    return f"{GOOGLE_AUTH_URL}?{urllib.parse.urlencode(params)}"


def _pop_pending(state: str) -> tuple[str, str]:
    with get_conn() as conn:
        row = conn.execute(
            "SELECT code_verifier, redirect_uri, created_at FROM oauth_pending WHERE state = ?", (state,)
        ).fetchone()
        conn.execute("DELETE FROM oauth_pending WHERE state = ?", (state,))
    if not row or (time.time() - float(row["created_at"])) > PENDING_TTL_SECONDS:
        raise GoogleAuthError("Sign-in request expired or was already used. Start sign-in again.")
    return str(row["code_verifier"]), str(row["redirect_uri"] or "")


def _b64url_json(segment: str) -> dict[str, Any]:
    pad = "=" * ((4 - len(segment) % 4) % 4)
    return json.loads(base64.urlsafe_b64decode(segment + pad))


def _identity_from_id_token(id_token: str, cfg: GoogleOAuthConfig) -> str:
    """Read the e-mail from an ID token received directly from Google's token endpoint over TLS.

    Per OpenID Connect Core 3.1.3.7 the TLS channel authenticates the issuer here, so the signature
    check is optional; the issuer, audience, expiry, e-mail verification and hosted domain are checked.
    """
    try:
        claims = _b64url_json(id_token.split(".")[1])
    except Exception as exc:
        raise GoogleAuthError("Google returned an unreadable ID token.") from exc
    if claims.get("iss") not in GOOGLE_ISSUERS:
        raise GoogleAuthError("ID token issuer is not Google.")
    aud = claims.get("aud")
    auds = {aud} if isinstance(aud, str) else set(aud or [])
    if cfg.client_id not in auds:
        raise GoogleAuthError("ID token audience does not match this app.")
    if float(claims.get("exp", 0)) <= time.time():
        raise GoogleAuthError("ID token has expired.")
    email = str(claims.get("email") or "").strip().lower()
    if not email or not claims.get("email_verified", False):
        raise GoogleAuthError("Google account has no verified e-mail address.")
    if cfg.allowed_domains:
        hd = str(claims.get("hd") or "").lower()
        if hd not in cfg.allowed_domains:
            raise GoogleAuthError("This Google account's domain is not allowed to use the add-in.")
    return email


async def complete_sign_in(cfg: GoogleOAuthConfig, code: str, state: str) -> tuple[str, str]:
    """Exchange the authorization code; returns ``(app_session_token, user_email)``."""
    verifier, stored_redirect = _pop_pending(state)
    async with httpx.AsyncClient(timeout=20.0, transport=HTTP_TRANSPORT) as client:
        resp = await client.post(
            GOOGLE_TOKEN_URL,
            data={
                "code": code,
                "client_id": cfg.client_id,
                "client_secret": cfg.client_secret,
                "redirect_uri": stored_redirect or cfg.redirect_uri,
                "grant_type": "authorization_code",
                "code_verifier": verifier,
            },
        )
    if resp.status_code != 200:
        logger.warning("Google token exchange failed: %s %s", resp.status_code, resp.text[:500])
        raise GoogleAuthError("Google rejected the sign-in code. Start sign-in again.")
    tokens = resp.json()
    granted = set(str(tokens.get("scope", "")).split())
    if ASSIST_SCOPE not in granted:
        raise GoogleAuthError("Gemini Enterprise access was not granted on the consent screen. Sign in again and allow it.")
    email = _identity_from_id_token(str(tokens.get("id_token", "")), cfg)

    app_token = secrets.token_urlsafe(32)
    now = time.time()
    with get_conn() as conn:
        conn.execute("DELETE FROM google_sessions WHERE expires_at < ?", (now,))
        conn.execute(
            """
            INSERT INTO google_sessions
                (token_hash, user_email, refresh_token_enc, access_token_enc, access_expires_at, expires_at, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                _hash_token(app_token),
                email,
                _encrypt(str(tokens.get("refresh_token", ""))),
                _encrypt(str(tokens.get("access_token", ""))),
                now + float(tokens.get("expires_in", 3600)),
                now + cfg.session_days * 86400,
                utc_now(),
            ),
        )
    return app_token, email


# ---------------------------------------------------------------------------
# Session lookup, refresh and sign-out
# ---------------------------------------------------------------------------
def lookup_session(app_token: str) -> tuple[str, str] | None:
    """Return ``(token_hash, user_email)`` for a live app session token, else ``None``."""
    if not app_token:
        return None
    token_hash = _hash_token(app_token)
    with get_conn() as conn:
        row = conn.execute(
            "SELECT user_email, expires_at FROM google_sessions WHERE token_hash = ?", (token_hash,)
        ).fetchone()
    if not row or float(row["expires_at"]) < time.time():
        return None
    return token_hash, str(row["user_email"])


async def get_user_access_token(token_hash: str) -> str:
    """A valid Google access token for the signed-in user, refreshing it when it is about to expire."""
    cfg = google_oauth_config()
    with get_conn() as conn:
        row = conn.execute(
            "SELECT refresh_token_enc, access_token_enc, access_expires_at, expires_at FROM google_sessions WHERE token_hash = ?",
            (token_hash,),
        ).fetchone()
    if not row or float(row["expires_at"]) < time.time():
        raise GoogleAuthError("Your Google session has ended. Sign in again.")
    if float(row["access_expires_at"]) - ACCESS_TOKEN_SKEW_SECONDS > time.time():
        return _decrypt(str(row["access_token_enc"]))

    refresh_token = _decrypt(str(row["refresh_token_enc"]))
    if not cfg or not refresh_token:
        raise GoogleAuthError("Your Google access has expired and cannot be renewed. Sign in again.")
    async with httpx.AsyncClient(timeout=20.0, transport=HTTP_TRANSPORT) as client:
        resp = await client.post(
            GOOGLE_TOKEN_URL,
            data={
                "client_id": cfg.client_id,
                "client_secret": cfg.client_secret,
                "refresh_token": refresh_token,
                "grant_type": "refresh_token",
            },
        )
    if resp.status_code != 200:
        logger.warning("Google token refresh failed: %s %s", resp.status_code, resp.text[:300])
        await revoke_session(token_hash, revoke_at_google=False)
        raise GoogleAuthError("Google access was revoked or expired. Sign in again.")
    tokens = resp.json()
    access = str(tokens.get("access_token", ""))
    with get_conn() as conn:
        conn.execute(
            "UPDATE google_sessions SET access_token_enc = ?, access_expires_at = ? WHERE token_hash = ?",
            (_encrypt(access), time.time() + float(tokens.get("expires_in", 3600)), token_hash),
        )
    return access


async def revoke_session(token_hash: str, revoke_at_google: bool = True) -> bool:
    with get_conn() as conn:
        row = conn.execute("SELECT refresh_token_enc FROM google_sessions WHERE token_hash = ?", (token_hash,)).fetchone()
        conn.execute("DELETE FROM google_sessions WHERE token_hash = ?", (token_hash,))
    if row and revoke_at_google:
        try:
            refresh = _decrypt(str(row["refresh_token_enc"]))
            if refresh:
                async with httpx.AsyncClient(timeout=10.0, transport=HTTP_TRANSPORT) as client:
                    await client.post(GOOGLE_REVOKE_URL, data={"token": refresh})
        except Exception as exc:  # best effort: the local session is already gone
            logger.info("Google token revoke failed: %s", exc)
    return bool(row)


def purge_expired_google_sessions() -> int:
    now = time.time()
    with get_conn() as conn:
        conn.execute("DELETE FROM oauth_pending WHERE created_at < ?", (now - PENDING_TTL_SECONDS,))
        cur = conn.execute("DELETE FROM google_sessions WHERE expires_at < ?", (now,))
        return int(cur.rowcount or 0)


def dialog_result_page(payload: dict[str, Any]) -> str:
    """HTML for the Office dialog: hand the result to the task pane with messageParent, then close."""
    import html

    data = (
        json.dumps(payload)
        .replace("<", "\\u003c")
        .replace(">", "\\u003e")
        .replace("&", "\\u0026")
        .replace("\u2028", "\\u2028")
        .replace("\u2029", "\\u2029")
    )
    ok = bool(payload.get("authenticated"))
    heading = "Signed in. You can close this window." if ok else "Sign-in failed"
    detail = "" if ok else html.escape(str(payload.get("error", "")))
    return f"""<!doctype html>
<html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>GeminiAgent sign-in</title>
<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>
<style>body{{font-family:-apple-system,Segoe UI,sans-serif;padding:24px;color:#1f1f1f}}</style>
</head><body><h3>{heading}</h3><p>{detail}</p>
<script>
  var result = {data};
  function send() {{
    try {{ Office.context.ui.messageParent(JSON.stringify(result)); return; }} catch (e) {{ /* opened outside Office */ }}
    // Browser simulator: hand the result to the opening window on the same origin only.
    try {{ if (window.opener) {{ window.opener.postMessage(result, window.location.origin); window.close(); }} }} catch (e) {{}}
  }}
  if (window.Office && Office.onReady) {{ Office.onReady(send); }} else {{ send(); }}
</script></body></html>"""
