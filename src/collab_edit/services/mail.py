"""Send invitation emails via Microsoft Graph ``sendMail``.

We render an HTML + plain-text email containing BOTH ways to open the document
(Word for the web, and the Word desktop app) and send it from a configured
mailbox using the application's ``Mail.Send`` permission.
"""

from __future__ import annotations

import logging
from importlib import resources

from jinja2 import Environment, select_autoescape

from ..config import Settings
from ..errors import ConfigError
from ..models import EditLinks, Invitee

logger = logging.getLogger(__name__)


def _load_template(name: str) -> str:
    # Anchor on the collab_edit package (which is importable) and navigate to the
    # templates dir, so this works whether or not templates/ is itself a package.
    return (
        resources.files("collab_edit").joinpath("templates").joinpath(name).read_text(encoding="utf-8")
    )


class MailService:
    def __init__(self, client, settings: Settings | None) -> None:  # client: GraphClient | None
        # client and settings may be None when the service is used only to render
        # (e.g. the offline `preview-email` command, which needs no tenant config).
        self._client = client
        self._settings = settings
        self._env = Environment(autoescape=select_autoescape(["html"]))
        self._html_tpl = self._env.from_string(_load_template("invitation.html.j2"))
        self._text_tpl = self._env.from_string(_load_template("invitation.txt.j2"))

    def render(
        self,
        *,
        invitee: Invitee,
        document_name: str,
        links: EditLinks,
        deadline_iso: str,
        body_html: bool = True,
    ) -> str:
        ctx = {
            "invitee_name": invitee.display_name or str(invitee.email),
            "document_name": document_name,
            "online_url": links.online_url,
            "desktop_url": links.desktop_url,
            "deadline": deadline_iso,
        }
        tpl = self._html_tpl if body_html else self._text_tpl
        return tpl.render(**ctx)

    def send_invitation(
        self,
        *,
        invitee: Invitee,
        document_name: str,
        links: EditLinks,
        deadline_iso: str,
        subject: str | None = None,
    ) -> None:
        sender = self._settings.mail_sender if self._settings else None
        if not sender:
            raise ConfigError(
                "COLLAB_MAIL_SENDER must be set to send invitation emails "
                "(use 'me' with a delegated access token to send as yourself)."
            )
        # With a delegated token, sending as the signed-in user is idiomatic via
        # /me/sendMail. We use it when the sender is unset-as-"me".
        endpoint = "me/sendMail" if sender.strip().lower() == "me" else f"users/{sender}/sendMail"
        subject = subject or f"You're invited to edit '{document_name}'"
        html = self.render(
            invitee=invitee,
            document_name=document_name,
            links=links,
            deadline_iso=deadline_iso,
            body_html=True,
        )
        message = {
            "message": {
                "subject": subject,
                "body": {"contentType": "HTML", "content": html},
                "toRecipients": [{"emailAddress": {"address": str(invitee.email)}}],
            },
            "saveToSentItems": True,
        }
        self._client.post_json(endpoint, message)
        logger.info("Sent invitation email to %s", invitee.email)
