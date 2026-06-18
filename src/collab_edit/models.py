"""Pydantic data models for the collaboration domain."""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Literal

from pydantic import BaseModel, EmailStr, Field


class DriveItemRef(BaseModel):
    """Minimal reference to an uploaded SharePoint file."""

    drive_id: str
    item_id: str
    name: str
    web_url: str
    download_url: str | None = None


class EditLinks(BaseModel):
    """The two ways an invitee can open the document."""

    online_url: str = Field(..., description="Opens in Word for the web (browser)")
    desktop_url: str = Field(..., description="ms-word: protocol link to open the installed Word app")


class GrantedPermission(BaseModel):
    """Result of inviting a single user.

    ``email`` is whatever Graph reports for the grantee (occasionally a UPN or a
    fallback), so it is a plain ``str`` rather than a validated ``EmailStr``.
    """

    email: str
    permission_id: str
    role: Literal["read", "write"]


class Invitee(BaseModel):
    email: EmailStr
    display_name: str | None = None


class CollaborationSession(BaseModel):
    """Persisted state for one collaboration round-trip.

    Stored as JSON so the (later) cleanup run can find what to revoke, download,
    and delete without re-discovering anything.
    """

    session_id: str
    created_at: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))
    deadline: datetime
    item: DriveItemRef
    links: EditLinks
    invitees: list[Invitee] = Field(default_factory=list)
    permissions: list[GrantedPermission] = Field(default_factory=list)
    status: Literal["active", "cleaned_up"] = "active"
    cleaned_up_at: datetime | None = None
    downloaded_path: str | None = None

    def is_past_deadline(self, now: datetime | None = None) -> bool:
        now = now or datetime.now(timezone.utc)
        deadline = self.deadline
        if deadline.tzinfo is None:
            deadline = deadline.replace(tzinfo=timezone.utc)
        return now >= deadline
