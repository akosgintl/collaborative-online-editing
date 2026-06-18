from datetime import datetime, timezone

import pytest

from collab_edit.auth import StaticTokenProvider
from collab_edit.models import Invitee
from collab_edit.orchestrator import CollaborationOrchestrator, _default_token_provider
from collab_edit.services.mail import MailService
from collab_edit.services.sharepoint import SharePointService
from collab_edit.services.sharing import SharingService
from collab_edit.store import SessionStore


@pytest.fixture
def orchestrator(fake_client, settings):
    return CollaborationOrchestrator(
        settings,
        sharepoint=SharePointService(fake_client, settings),
        sharing=SharingService(fake_client, settings),
        mail=MailService(fake_client, settings),
        store=SessionStore(settings.session_dir),
    )


def test_default_token_provider_static(settings):
    settings.access_token = "tok.tok.tok"
    assert isinstance(_default_token_provider(settings), StaticTokenProvider)


def test_default_token_provider_msal(settings, monkeypatch):
    # settings fixture has a secret + tenant/client and no token -> MSAL.
    # Patch MsalTokenProvider so we verify the branch without building a real
    # MSAL app (which would perform network tenant discovery).
    sentinel = object()
    monkeypatch.setattr("collab_edit.orchestrator.MsalTokenProvider", lambda s: sentinel)
    assert settings.access_token is None
    assert _default_token_provider(settings) is sentinel


def test_from_settings_uses_static_provider_when_token_set(settings):
    settings.access_token = "tok.tok.tok"
    orch = CollaborationOrchestrator.from_settings(settings)
    # The wired GraphClient should carry the static provider (no MSAL involved).
    assert isinstance(orch._sp._client._tokens, StaticTokenProvider)


def _wire_invite_routes(fake_client):
    fake_client.route("GET", "sites/contoso.sharepoint.com:/sites/Collab", {"id": "site-1"})
    fake_client.route("GET", "sites/site-1/drives", [{"name": "Documents", "id": "drive-1"}])
    fake_client.route(
        "PUT",
        "root:/Collaboration/Report.docx:/content",
        {
            "id": "item-1",
            "name": "Report.docx",
            "webUrl": "https://contoso.sharepoint.com/sites/Collab/_layouts/15/Doc.aspx?file=Report.docx",
        },
    )
    fake_client.route("POST", "createLink", {"link": {"webUrl": "https://online/edit"}})
    fake_client.route(
        "POST",
        "items/item-1/invite",
        {"value": [{"id": "perm-a", "grantedToV2": {"user": {"email": "alice@contoso.com"}}}]},
    )
    fake_client.route("POST", "sendMail", {})


def test_start_collaboration_full_flow(fake_client, orchestrator, sample_docx, deadline):
    _wire_invite_routes(fake_client)
    session = orchestrator.start_collaboration(
        sample_docx, [Invitee(email="alice@contoso.com", display_name="Alice")], deadline
    )
    assert session.status == "active"
    assert session.item.item_id == "item-1"
    assert session.links.online_url == "https://online/edit"
    assert session.links.desktop_url.startswith("ms-word:ofe|u|")
    assert len(session.permissions) == 1
    # email sent
    assert fake_client.find_calls("POST", "sendMail")
    # persisted
    assert orchestrator.status(session.session_id).session_id == session.session_id


def test_start_collaboration_no_email(fake_client, orchestrator, sample_docx, deadline):
    _wire_invite_routes(fake_client)
    orchestrator.start_collaboration(
        sample_docx, [Invitee(email="alice@contoso.com")], deadline, send_email=False
    )
    assert not fake_client.find_calls("POST", "sendMail")


def test_start_requires_invitees(orchestrator, sample_docx, deadline):
    with pytest.raises(ValueError, match="invitee"):
        orchestrator.start_collaboration(sample_docx, [], deadline)


def test_cleanup_revokes_downloads_deletes(fake_client, orchestrator, sample_docx, deadline):
    _wire_invite_routes(fake_client)
    session = orchestrator.start_collaboration(
        sample_docx, [Invitee(email="alice@contoso.com")], deadline
    )
    # cleanup routes
    fake_client.route("DELETE", "permissions/perm-a", None)
    fake_client.route("DELETE", "items/item-1", None)
    fake_client.download_bytes = b"FINAL"

    after = datetime(2026, 6, 21, tzinfo=timezone.utc)  # past the deadline
    result = orchestrator.cleanup(session.session_id, now=after)

    assert result.status == "cleaned_up"
    assert result.cleaned_up_at is not None
    assert fake_client.find_calls("DELETE", "permissions/perm-a")
    assert fake_client.find_calls("DELETE", "items/item-1")
    # downloaded copy on disk
    assert result.downloaded_path is not None
    from pathlib import Path

    assert Path(result.downloaded_path).read_bytes() == b"FINAL"


def test_cleanup_skips_before_deadline(fake_client, orchestrator, sample_docx, deadline):
    _wire_invite_routes(fake_client)
    session = orchestrator.start_collaboration(
        sample_docx, [Invitee(email="alice@contoso.com")], deadline
    )
    before = datetime(2026, 6, 19, tzinfo=timezone.utc)
    result = orchestrator.cleanup(session.session_id, now=before)
    assert result.status == "active"
    assert not fake_client.find_calls("DELETE", "items/item-1")


def test_cleanup_force_before_deadline(fake_client, orchestrator, sample_docx, deadline):
    _wire_invite_routes(fake_client)
    session = orchestrator.start_collaboration(
        sample_docx, [Invitee(email="alice@contoso.com")], deadline
    )
    fake_client.route("DELETE", "permissions/perm-a", None)
    fake_client.route("DELETE", "items/item-1", None)
    before = datetime(2026, 6, 19, tzinfo=timezone.utc)
    result = orchestrator.cleanup(session.session_id, force=True, now=before)
    assert result.status == "cleaned_up"


def test_cleanup_idempotent(fake_client, orchestrator, sample_docx, deadline):
    _wire_invite_routes(fake_client)
    session = orchestrator.start_collaboration(
        sample_docx, [Invitee(email="alice@contoso.com")], deadline
    )
    fake_client.route("DELETE", "permissions/perm-a", None)
    fake_client.route("DELETE", "items/item-1", None)
    after = datetime(2026, 6, 21, tzinfo=timezone.utc)
    orchestrator.cleanup(session.session_id, now=after)
    n_deletes = len(fake_client.find_calls("DELETE", "items/item-1"))
    # second call is a no-op
    orchestrator.cleanup(session.session_id, now=after)
    assert len(fake_client.find_calls("DELETE", "items/item-1")) == n_deletes


def test_cleanup_due_processes_only_expired(fake_client, orchestrator, sample_docx):
    _wire_invite_routes(fake_client)
    fake_client.route("DELETE", "permissions/perm-a", None)
    fake_client.route("DELETE", "items/item-1", None)
    past = datetime(2020, 1, 1, tzinfo=timezone.utc)
    future = datetime(2099, 1, 1, tzinfo=timezone.utc)
    s_expired = orchestrator.start_collaboration(sample_docx, [Invitee(email="a@contoso.com")], past)
    s_future = orchestrator.start_collaboration(sample_docx, [Invitee(email="b@contoso.com")], future)

    done = orchestrator.cleanup_due(now=datetime(2026, 1, 1, tzinfo=timezone.utc))
    done_ids = {s.session_id for s in done}
    assert s_expired.session_id in done_ids
    assert s_future.session_id not in done_ids
