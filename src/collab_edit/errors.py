"""Domain-specific exceptions for collab-edit."""

from __future__ import annotations


class CollabEditError(Exception):
    """Base class for all collab-edit errors."""


class ConfigError(CollabEditError):
    """Raised when configuration is missing or invalid."""


class AuthError(CollabEditError):
    """Raised when a token cannot be acquired."""


class GraphError(CollabEditError):
    """Raised when a Microsoft Graph request fails.

    Carries the HTTP status, the Graph error ``code``, and the raw payload so
    callers (and tests) can branch on specific failures.
    """

    def __init__(
        self,
        message: str,
        *,
        status: int | None = None,
        code: str | None = None,
        request_id: str | None = None,
        payload: object | None = None,
    ) -> None:
        super().__init__(message)
        self.status = status
        self.code = code
        self.request_id = request_id
        self.payload = payload

    def __str__(self) -> str:  # pragma: no cover - trivial
        base = super().__str__()
        bits = []
        if self.status is not None:
            bits.append(f"status={self.status}")
        if self.code:
            bits.append(f"code={self.code}")
        if self.request_id:
            bits.append(f"request_id={self.request_id}")
        return f"{base} ({', '.join(bits)})" if bits else base


class NotFoundError(GraphError):
    """Raised when a Graph resource (site, drive, item, permission) is not found."""


class SessionNotFoundError(CollabEditError):
    """Raised when a persisted collaboration session cannot be located."""
