import pytest

from collab_edit.errors import ConfigError
from collab_edit.models import Invitee
from collab_edit.services.mail import MailService


@pytest.fixture
def mail(fake_client, settings):
    return MailService(fake_client, settings)


def test_render_html_contains_both_links(mail, edit_links):
    html = mail.render(
        invitee=Invitee(email="alice@contoso.com", display_name="Alice"),
        document_name="Report.docx",
        links=edit_links,
        deadline_iso="2026-06-20 17:00 UTC",
        body_html=True,
    )
    assert edit_links.online_url in html
    assert edit_links.desktop_url in html
    assert "Alice" in html
    assert "Report.docx" in html
    assert "2026-06-20 17:00 UTC" in html


def test_render_text(mail, edit_links):
    txt = mail.render(
        invitee=Invitee(email="bob@contoso.com"),
        document_name="Report.docx",
        links=edit_links,
        deadline_iso="soon",
        body_html=False,
    )
    assert "Word for the web" in txt
    assert edit_links.desktop_url in txt
    # plain-text uses the email as the name fallback
    assert "bob@contoso.com" in txt


def test_send_invitation_builds_graph_message(fake_client, mail, edit_links):
    fake_client.route("POST", "users/automation@contoso.com/sendMail", {})
    mail.send_invitation(
        invitee=Invitee(email="alice@contoso.com", display_name="Alice"),
        document_name="Report.docx",
        links=edit_links,
        deadline_iso="2026-06-20 17:00 UTC",
    )
    call = fake_client.find_calls("POST", "sendMail")[0]
    msg = call["json"]["message"]
    assert msg["subject"] == "You're invited to edit 'Report.docx'"
    assert msg["body"]["contentType"] == "HTML"
    assert msg["toRecipients"][0]["emailAddress"]["address"] == "alice@contoso.com"
    assert edit_links.desktop_url in msg["body"]["content"]


def test_send_uses_me_endpoint_for_delegated(fake_client, settings, edit_links):
    settings.mail_sender = "me"
    mail = MailService(fake_client, settings)
    fake_client.route("POST", "me/sendMail", {})
    mail.send_invitation(
        invitee=Invitee(email="a@b.com"),
        document_name="d",
        links=edit_links,
        deadline_iso="x",
    )
    assert fake_client.find_calls("POST", "me/sendMail")
    # must NOT have hit the users/ endpoint
    assert not fake_client.find_calls("POST", "users/")


def test_send_uses_users_endpoint_for_upn(fake_client, settings, edit_links):
    settings.mail_sender = "boss@contoso.com"
    mail = MailService(fake_client, settings)
    fake_client.route("POST", "users/boss@contoso.com/sendMail", {})
    mail.send_invitation(
        invitee=Invitee(email="a@b.com"),
        document_name="d",
        links=edit_links,
        deadline_iso="x",
    )
    assert fake_client.find_calls("POST", "users/boss@contoso.com/sendMail")


def test_send_requires_sender(settings, fake_client, edit_links):
    settings.mail_sender = None
    mail = MailService(fake_client, settings)
    with pytest.raises(ConfigError, match="MAIL_SENDER"):
        mail.send_invitation(
            invitee=Invitee(email="a@b.com"),
            document_name="d",
            links=edit_links,
            deadline_iso="x",
        )


def test_render_only_service_without_client(settings, edit_links):
    mail = MailService(client=None, settings=settings)
    out = mail.render(
        invitee=Invitee(email="a@b.com"),
        document_name="d.docx",
        links=edit_links,
        deadline_iso="x",
        body_html=True,
    )
    assert "d.docx" in out
