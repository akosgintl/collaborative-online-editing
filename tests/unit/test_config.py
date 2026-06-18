import pytest

from collab_edit.config import Settings, load_settings
from collab_edit.errors import ConfigError


def _base(**over):
    kw = dict(
        tenant_id="t",
        client_id="c",
        sharepoint_host="contoso.sharepoint.com",
        mail_sender="a@contoso.com",
    )
    kw.update(over)
    return kw


def test_requires_some_credential():
    with pytest.raises(ConfigError, match="No credentials"):
        Settings(**_base())


def test_rejects_both_credentials(tmp_path):
    cert = tmp_path / "c.pem"
    cert.write_text("key")
    with pytest.raises(ConfigError, match="not both"):
        Settings(
            **_base(
                client_secret="s",
                certificate_path=cert,
                certificate_thumbprint="AB",
            )
        )


def test_authority_and_cert_flag(tmp_path):
    cert = tmp_path / "c.pem"
    cert.write_text("key")
    s = Settings(**_base(certificate_path=cert, certificate_thumbprint="AB"))
    assert s.authority == "https://login.microsoftonline.com/t"
    assert s.uses_certificate is True


def test_secret_flow_not_certificate():
    s = Settings(**_base(client_secret="s"))
    assert s.uses_certificate is False


@pytest.mark.parametrize(
    "path,expected",
    [("/sites/Collab", "sites/Collab"), ("/", ""), ("sites/X/", "sites/X")],
)
def test_normalized_site_path(path, expected):
    s = Settings(**_base(client_secret="s", site_path=path))
    assert s.normalized_site_path() == expected


def test_access_token_only_is_valid(monkeypatch):
    # No tenant/client/secret needed in static-token mode.
    monkeypatch.delenv("COLLAB_TENANT_ID", raising=False)
    monkeypatch.delenv("COLLAB_CLIENT_ID", raising=False)
    s = Settings(access_token="tok.tok.tok", sharepoint_host="contoso.sharepoint.com")
    assert s.uses_static_token is True
    assert s.tenant_id is None and s.client_id is None


def test_access_token_coexists_with_other_creds():
    s = Settings(
        access_token="tok",
        client_secret="s",
        tenant_id="t",
        client_id="c",
        sharepoint_host="contoso.sharepoint.com",
    )
    assert s.uses_static_token is True


def test_msal_requires_tenant_and_client(monkeypatch):
    monkeypatch.delenv("COLLAB_TENANT_ID", raising=False)
    monkeypatch.delenv("COLLAB_CLIENT_ID", raising=False)
    with pytest.raises(ConfigError, match="MSAL auth requires"):
        Settings(client_secret="s", sharepoint_host="contoso.sharepoint.com")


def test_load_settings_wraps_validation_error(monkeypatch):
    # Missing required tenant_id surfaces as ConfigError, not pydantic error.
    monkeypatch.delenv("COLLAB_TENANT_ID", raising=False)
    with pytest.raises(ConfigError):
        load_settings(client_secret="s", sharepoint_host="h", client_id="c")
