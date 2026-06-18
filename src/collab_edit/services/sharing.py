"""Sharing & permission management via Microsoft Graph.

Wraps the driveItem ``invite`` and ``createLink`` actions and permission
deletion. Also builds the two edit-link flavours we email to invitees:

  * **online**  — opens the document in Word for the web (browser).
  * **desktop** — an ``ms-word:`` protocol link that launches the installed
    Word desktop app directly into co-authoring mode.
"""

from __future__ import annotations

import logging
from typing import Iterable

from ..config import Settings
from ..models import DriveItemRef, EditLinks, GrantedPermission, Invitee

logger = logging.getLogger(__name__)


def build_desktop_url(web_url: str) -> str:
    """Build an ``ms-word:ofe|u|<url>`` link that opens Word for editing (ofe = open for edit)."""
    return f"ms-word:ofe|u|{web_url}"


class SharingService:
    def __init__(self, client, settings: Settings) -> None:  # client: GraphClient
        self._client = client
        self._settings = settings

    # -- invite individual users -------------------------------------------
    def invite(
        self,
        item: DriveItemRef,
        invitees: Iterable[Invitee],
        *,
        message: str = "",
    ) -> list[GrantedPermission]:
        recipients = [{"email": str(i.email)} for i in invitees]
        if not recipients:
            return []
        body = {
            "recipients": recipients,
            "requireSignIn": self._settings.require_sign_in,
            "sendInvitation": self._settings.graph_send_invitation,
            "roles": [self._settings.invite_role],
            "message": message,
        }
        result = self._client.post_json(
            f"drives/{item.drive_id}/items/{item.item_id}/invite", body
        )
        granted: list[GrantedPermission] = []
        for perm in result.get("value", []):
            email = _permission_email(perm)
            granted.append(
                GrantedPermission(
                    email=email,
                    permission_id=str(perm["id"]),
                    role=self._settings.invite_role,
                )
            )
        logger.info("Invited %d user(s) to item %s", len(granted), item.item_id)
        return granted

    # -- organization-scoped edit link -------------------------------------
    def create_edit_link(self, item: DriveItemRef) -> str:
        scope = "organization" if self._settings.require_sign_in else "anonymous"
        body = {"type": "edit", "scope": scope}
        result = self._client.post_json(
            f"drives/{item.drive_id}/items/{item.item_id}/createLink", body
        )
        link = result.get("link", {})
        web_url = link.get("webUrl") or item.web_url
        return str(web_url)

    def build_links(self, item: DriveItemRef) -> EditLinks:
        # Both links use the createLink sharing URL (…/:w:/s/…). Prefixing that
        # same URL with ms-word:ofe|u| opens the Word desktop app for editing —
        # the sharing link carries the access grant, so Word can resolve it.
        # (item.web_url is a WOPI/Doc.aspx redirect the ms-word: handler can't open.)
        online = self.create_edit_link(item)
        return EditLinks(online_url=online, desktop_url=build_desktop_url(online))

    # -- revoke --------------------------------------------------------------
    def list_permissions(self, item: DriveItemRef) -> list[dict]:
        return self._client.iter_paged(f"drives/{item.drive_id}/items/{item.item_id}/permissions")

    def revoke(self, item: DriveItemRef, permission_id: str) -> None:
        self._client.delete(
            f"drives/{item.drive_id}/items/{item.item_id}/permissions/{permission_id}"
        )
        logger.info("Revoked permission %s on item %s", permission_id, item.item_id)

    def revoke_all(self, item: DriveItemRef, permission_ids: Iterable[str]) -> list[str]:
        """Revoke each permission; tolerate already-gone ones. Returns IDs revoked."""
        from ..errors import NotFoundError

        revoked: list[str] = []
        for pid in permission_ids:
            try:
                self.revoke(item, pid)
                revoked.append(pid)
            except NotFoundError:
                logger.info("Permission %s already gone; skipping", pid)
        return revoked


def _permission_email(perm: dict) -> str:
    """Pull the invited user's email out of a Graph permission object."""
    identity = (perm.get("grantedToV2") or {}).get("user") or {}
    email = identity.get("email") or identity.get("userPrincipalName")
    if email:
        return str(email)
    # Older shape / fallback
    legacy = (perm.get("grantedTo") or {}).get("user") or {}
    if legacy.get("email"):
        return str(legacy["email"])
    invited = perm.get("invitation", {}).get("email")
    return str(invited or "unknown@unknown")
