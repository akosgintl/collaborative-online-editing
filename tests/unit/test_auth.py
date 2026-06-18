import base64
import json
import logging

import pytest

from collab_edit.auth import MsalTokenProvider, StaticTokenProvider, token_expiry
from collab_edit.errors import AuthError


def _jwt_with_exp(exp: int | None) -> str:
    header = base64.urlsafe_b64encode(b'{"alg":"none"}').rstrip(b"=").decode()
    claims = {} if exp is None else {"exp": exp}
    payload = base64.urlsafe_b64encode(json.dumps(claims).encode()).rstrip(b"=").decode()
    return f"{header}.{payload}.signature"


class FakeApp:
    def __init__(self, result):
        self._result = result
        self.scopes_seen = []

    def acquire_token_for_client(self, scopes):
        self.scopes_seen.append(scopes)
        return self._result


def test_get_token_success(settings):
    app = FakeApp({"access_token": "abc123", "expires_in": 3600})
    provider = MsalTokenProvider(settings, app=app)
    assert provider.get_token() == "abc123"
    assert app.scopes_seen == [["https://graph.microsoft.com/.default"]]


def test_get_token_failure_raises(settings):
    app = FakeApp({"error": "invalid_client", "error_description": "bad secret"})
    provider = MsalTokenProvider(settings, app=app)
    with pytest.raises(AuthError, match="invalid_client"):
        provider.get_token()


def test_get_token_unexpected_shape(settings):
    provider = MsalTokenProvider(settings, app=FakeApp(None))
    with pytest.raises(AuthError):
        provider.get_token()


# --- StaticTokenProvider ---------------------------------------------------
def test_static_token_returns_stripped_token():
    assert StaticTokenProvider("  abc.def.ghi  ").get_token() == "abc.def.ghi"


def test_static_token_empty_raises():
    with pytest.raises(AuthError, match="Empty"):
        StaticTokenProvider("   ")


def test_static_token_expired_logs_warning(caplog):
    token = _jwt_with_exp(100)
    with caplog.at_level(logging.WARNING):
        StaticTokenProvider(token, now=200)  # now after exp
    assert "expired" in caplog.text.lower()


def test_static_token_valid_no_warning(caplog):
    token = _jwt_with_exp(10_000)
    with caplog.at_level(logging.WARNING):
        StaticTokenProvider(token, now=1)
    assert "expired" not in caplog.text.lower()


# --- token_expiry ----------------------------------------------------------
def test_token_expiry_reads_exp():
    assert token_expiry(_jwt_with_exp(1717171717)) == 1717171717


def test_token_expiry_no_exp_claim():
    assert token_expiry(_jwt_with_exp(None)) is None


@pytest.mark.parametrize("bad", ["", "not-a-jwt", "a.b", "x.@@@.z"])
def test_token_expiry_malformed_returns_none(bad):
    assert token_expiry(bad) is None
