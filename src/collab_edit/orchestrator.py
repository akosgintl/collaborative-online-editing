"""High-level workflow orchestration.

Two entry points model the full lifecycle the demo requires:

  * :meth:`start_collaboration` — upload the Word doc, grant edit access to
    invitees, build the online + desktop links, email everyone, persist a
    session record.
  * :meth:`cleanup` — once the deadline passes: revoke everyone's access,
    download a copy, delete the document, and mark the session done.
"""

from __future__ import annotations

import logging
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Sequence

from .config import Settings
from .auth import MsalTokenProvider, StaticTokenProvider, TokenProvider
from .graph_client import GraphClient
from .models import CollaborationSession, Invitee
from .services.mail import MailService
from .services.sharepoint import SharePointService
from .services.sharing import SharingService
from .store import SessionStore

logger = logging.getLogger(__name__)


def _default_token_provider(settings: Settings) -> TokenProvider:
    """Pick the token provider implied by config: static token if present, else MSAL."""
    if settings.uses_static_token:
        assert settings.access_token is not None
        return StaticTokenProvider(settings.access_token)
    return MsalTokenProvider(settings)


class CollaborationOrchestrator:
    def __init__(
        self,
        settings: Settings,
        *,
        sharepoint: SharePointService,
        sharing: SharingService,
        mail: MailService,
        store: SessionStore,
    ) -> None:
        self._settings = settings
        self._sp = sharepoint
        self._sharing = sharing
        self._mail = mail
        self._store = store

    # -- construction --------------------------------------------------------
    @classmethod
    def from_settings(
        cls,
        settings: Settings,
        *,
        token_provider: TokenProvider | None = None,
        graph_client: GraphClient | None = None,
    ) -> "CollaborationOrchestrator":
        tokens = token_provider or _default_token_provider(settings)
        client = graph_client or GraphClient(settings, tokens)
        return cls(
            settings,
            sharepoint=SharePointService(client, settings),
            sharing=SharingService(client, settings),
            mail=MailService(client, settings),
            store=SessionStore(settings.session_dir),
        )

    # -- phase 1: invite -----------------------------------------------------
    def start_collaboration(
        self,
        local_path: Path,
        invitees: Sequence[Invitee],
        deadline: datetime,
        *,
        message: str = "",
        send_email: bool = True,
    ) -> CollaborationSession:
        if not invitees:
            raise ValueError("At least one invitee is required.")
        if deadline.tzinfo is None:
            deadline = deadline.replace(tzinfo=timezone.utc)

        item = self._sp.upload(Path(local_path))
        links = self._sharing.build_links(item)
        granted = self._sharing.invite(item, invitees, message=message)

        session = CollaborationSession(
            session_id=uuid.uuid4().hex[:12],
            deadline=deadline,
            item=item,
            links=links,
            invitees=list(invitees),
            permissions=granted,
        )
        self._store.save(session)

        if send_email:
            deadline_iso = deadline.strftime("%Y-%m-%d %H:%M UTC")
            for invitee in invitees:
                self._mail.send_invitation(
                    invitee=invitee,
                    document_name=item.name,
                    links=links,
                    deadline_iso=deadline_iso,
                )
        logger.info(
            "Started collaboration %s on '%s' for %d invitee(s); deadline %s",
            session.session_id, item.name, len(invitees), deadline.isoformat(),
        )
        return session

    # -- phase 2: cleanup ----------------------------------------------------
    def cleanup(
        self,
        session_id: str,
        *,
        force: bool = False,
        now: datetime | None = None,
    ) -> CollaborationSession:
        session = self._store.load(session_id)
        if session.status == "cleaned_up":
            logger.info("Session %s already cleaned up; nothing to do.", session_id)
            return session
        if not force and not session.is_past_deadline(now):
            logger.info("Session %s not past deadline (%s); skipping.", session_id, session.deadline)
            return session

        # 1) revoke access (explicitly granted permissions, tolerating gone ones)
        self._sharing.revoke_all(session.item, [p.permission_id for p in session.permissions])

        # 2) download a copy
        dest = self._sp.download(session.item, self._settings.download_dir)
        session.downloaded_path = str(dest)

        # 3) delete the document
        self._sp.delete(session.item)

        session.status = "cleaned_up"
        session.cleaned_up_at = now or datetime.now(timezone.utc)
        self._store.save(session)
        logger.info("Cleaned up session %s; archived copy at %s", session_id, dest)
        return session

    def cleanup_due(self, *, now: datetime | None = None) -> list[CollaborationSession]:
        """Run cleanup for every active session whose deadline has passed."""
        results: list[CollaborationSession] = []
        for session in self._store.list_sessions():
            if session.status == "active" and session.is_past_deadline(now):
                results.append(self.cleanup(session.session_id, now=now))
        return results

    # -- read ----------------------------------------------------------------
    def status(self, session_id: str) -> CollaborationSession:
        return self._store.load(session_id)

    def list_sessions(self) -> list[CollaborationSession]:
        return self._store.list_sessions()
