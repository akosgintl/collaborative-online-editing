import pytest

from collab_edit.models import Invitee
from collab_edit.services.sharing import SharingService, build_desktop_url


@pytest.fixture
def sharing(fake_client, settings):
    return SharingService(fake_client, settings)


def test_build_desktop_url():
    url = build_desktop_url("https://host/Doc.docx")
    assert url == "ms-word:ofe|u|https://host/Doc.docx"


def test_invite_sends_correct_body(fake_client, sharing, item_ref):
    fake_client.route(
        "POST",
        "items/item-1/invite",
        {
            "value": [
                {
                    "id": "perm-a",
                    "grantedToV2": {"user": {"email": "alice@contoso.com"}},
                },
                {
                    "id": "perm-b",
                    "grantedToV2": {"user": {"email": "bob@contoso.com"}},
                },
            ]
        },
    )
    invitees = [Invitee(email="alice@contoso.com"), Invitee(email="bob@contoso.com")]
    granted = sharing.invite(item_ref, invitees, message="hello")

    assert [g.permission_id for g in granted] == ["perm-a", "perm-b"]
    assert all(g.role == "write" for g in granted)
    body = fake_client.find_calls("POST", "/invite")[0]["json"]
    assert body["roles"] == ["write"]
    assert body["requireSignIn"] is True
    assert body["sendInvitation"] is False
    assert {r["email"] for r in body["recipients"]} == {"alice@contoso.com", "bob@contoso.com"}


def test_invite_empty_is_noop(fake_client, sharing, item_ref):
    assert sharing.invite(item_ref, []) == []
    assert fake_client.calls == []


def test_create_edit_link_organization_scope(fake_client, sharing, item_ref):
    fake_client.route(
        "POST",
        "items/item-1/createLink",
        {"link": {"webUrl": "https://contoso.sharepoint.com/:w:/r/Doc.docx?web=1"}},
    )
    url = sharing.create_edit_link(item_ref)
    assert url.endswith("?web=1")
    body = fake_client.find_calls("POST", "createLink")[0]["json"]
    assert body == {"type": "edit", "scope": "organization"}


def test_create_edit_link_anonymous_when_no_signin(fake_client, settings, item_ref):
    settings.require_sign_in = False
    sharing = SharingService(fake_client, settings)
    fake_client.route("POST", "createLink", {"link": {"webUrl": "https://x/anon"}})
    sharing.create_edit_link(item_ref)
    body = fake_client.find_calls("POST", "createLink")[0]["json"]
    assert body["scope"] == "anonymous"


def test_build_links_desktop_uses_sharing_url(fake_client, sharing, item_ref):
    sharing_url = "https://kriszoft.sharepoint.com/:w:/s/Barre-FileShare2/IQC6XGwCnI2U"
    fake_client.route("POST", "createLink", {"link": {"webUrl": sharing_url}})
    links = sharing.build_links(item_ref)
    # both links derive from the same createLink sharing URL
    assert links.online_url == sharing_url
    assert links.desktop_url == f"ms-word:ofe|u|{sharing_url}"
    # never the Doc.aspx WOPI redirect that the ms-word: handler can't open
    assert "Doc.aspx" not in links.desktop_url


def test_revoke_all_tolerates_missing(fake_client, sharing, item_ref):
    from collab_edit.errors import NotFoundError

    def handler(path, **_):
        if "perm-gone" in path:
            raise NotFoundError("gone", status=404)
        return None

    fake_client.route("DELETE", "permissions/", handler)
    revoked = sharing.revoke_all(item_ref, ["perm-a", "perm-gone", "perm-b"])
    assert revoked == ["perm-a", "perm-b"]


def test_permission_email_fallbacks():
    from collab_edit.services.sharing import _permission_email

    assert _permission_email({"grantedToV2": {"user": {"email": "x@y.com"}}}) == "x@y.com"
    assert (
        _permission_email({"grantedToV2": {"user": {"userPrincipalName": "u@y.com"}}}) == "u@y.com"
    )
    assert _permission_email({"invitation": {"email": "i@y.com"}}) == "i@y.com"
    assert _permission_email({}) == "unknown@unknown"
