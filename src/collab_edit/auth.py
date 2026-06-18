"""Token acquisition using MSAL (app-only / client-credentials flow).

The app authenticates as itself (no signed-in user) using either a client
secret or a certificate, and requests an access token for Microsoft Graph
with the ``.default`` scope. App roles (application permissions) such as
``Sites.ReadWrite.All`` and ``Mail.Send`` must be granted admin consent in the
tenant — see docs/04-tenant-setup.md.
"""

from __future__ import annotations

import base64
import binascii
import json
import logging
import threading
import time
from typing import Protocol

import msal

from .config import Settings
from .errors import AuthError

logger = logging.getLogger(__name__)


class TokenProvider(Protocol):
    """Anything that can hand out a bearer token (so tests can substitute one)."""

    def get_token(self) -> str: ...


def token_expiry(token: str) -> int | None:
    """Best-effort: read the ``exp`` (epoch seconds) claim from a JWT.

    Returns ``None`` for anything that doesn't look like a decodable JWT — this
    is only used for a friendly warning, never for control flow.
    """
    try:
        payload_segment = token.strip().split(".")[1]
        # JWT uses base64url without padding; pad to a multiple of 4.
        padded = payload_segment + "=" * (-len(payload_segment) % 4)
        claims = json.loads(base64.urlsafe_b64decode(padded))
        exp = claims.get("exp")
        return int(exp) if exp is not None else None
    except (IndexError, ValueError, binascii.Error, json.JSONDecodeError, TypeError):
        return None


class StaticTokenProvider:
    """Hands out a pre-generated access token (e.g. from Graph Explorer / ``az``).

    Tokens are short-lived (~60–90 min) and are NOT refreshed here. Suitable for
    ``invite`` and an immediate ``cleanup --force``; the deadline-delayed
    ``cleanup-due`` run needs the MSAL secret/certificate flow instead.
    """

    def __init__(self, token: str, *, now: float | None = None) -> None:
        self._token = token.strip()
        if not self._token:
            raise AuthError("Empty access token provided.")
        exp = token_expiry(self._token)
        if exp is not None and exp <= (now if now is not None else time.time()):
            logger.warning(
                "Provided access token appears to be expired (exp=%s). "
                "Graph calls will likely fail with 401 — generate a fresh token.",
                exp,
            )

    def get_token(self) -> str:
        return self._token


class MsalTokenProvider:
    """Acquires and caches Graph tokens via MSAL ConfidentialClientApplication."""

    def __init__(self, settings: Settings, app: msal.ConfidentialClientApplication | None = None):
        self._settings = settings
        self._lock = threading.Lock()
        self._app = app or self._build_app(settings)

    @staticmethod
    def _build_app(settings: Settings) -> msal.ConfidentialClientApplication:
        if settings.uses_certificate:
            assert settings.certificate_path and settings.certificate_thumbprint
            private_key = settings.certificate_path.read_text(encoding="utf-8")
            credential: object = {
                "thumbprint": settings.certificate_thumbprint,
                "private_key": private_key,
            }
        else:
            credential = settings.client_secret

        return msal.ConfidentialClientApplication(
            client_id=settings.client_id,
            authority=settings.authority,
            client_credential=credential,
        )

    def get_token(self) -> str:
        """Return a valid access token, using MSAL's in-memory cache when possible."""
        with self._lock:
            # acquire_for_client checks MSAL's cache first and only calls AAD if needed.
            result = self._app.acquire_token_for_client(scopes=[self._settings.graph_scope])

        if not isinstance(result, dict) or "access_token" not in result:
            err = (result or {}).get("error") if isinstance(result, dict) else None
            desc = (result or {}).get("error_description") if isinstance(result, dict) else None
            raise AuthError(f"Failed to acquire token: {err or 'unknown'} — {desc or ''}".strip())
        return str(result["access_token"])
