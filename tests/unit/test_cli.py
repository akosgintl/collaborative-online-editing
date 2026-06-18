from datetime import datetime, timezone

import pytest
from typer.testing import CliRunner

import collab_edit.cli as cli
from collab_edit.cli import app, parse_deadline, parse_invitee
from collab_edit.models import (
    CollaborationSession,
    DriveItemRef,
    EditLinks,
    GrantedPermission,
    Invitee,
)

runner = CliRunner()


# -- pure parsers ---------------------------------------------------------- #
def test_parse_deadline_relative():
    now = datetime(2026, 1, 1, tzinfo=timezone.utc)
    assert parse_deadline("2h", now=now) == datetime(2026, 1, 1, 2, tzinfo=timezone.utc)
    assert parse_deadline("3d", now=now) == datetime(2026, 1, 4, tzinfo=timezone.utc)
    assert parse_deadline("30m", now=now) == datetime(2026, 1, 1, 0, 30, tzinfo=timezone.utc)


def test_parse_deadline_iso():
    dt = parse_deadline("2026-06-20T17:00:00+00:00")
    assert dt == datetime(2026, 6, 20, 17, tzinfo=timezone.utc)


def test_parse_deadline_iso_naive_gets_utc():
    dt = parse_deadline("2026-06-20T17:00:00")
    assert dt.tzinfo == timezone.utc


def test_parse_deadline_bad():
    import typer

    with pytest.raises(typer.BadParameter):
        parse_deadline("not-a-date")


def test_parse_invitee_email_only():
    inv = parse_invitee("a@b.com")
    assert inv.email == "a@b.com"
    assert inv.display_name is None


def test_parse_invitee_with_name():
    inv = parse_invitee("a@b.com:Alice Smith")
    assert inv.email == "a@b.com"
    assert inv.display_name == "Alice Smith"


# -- command wiring (orchestrator stubbed) --------------------------------- #
class FakeOrch:
    last: "FakeOrch | None" = None

    def __init__(self):
        FakeOrch.last = self
        self.calls = []
        self._session = CollaborationSession(
            session_id="sess123",
            deadline=datetime(2026, 6, 20, 17, tzinfo=timezone.utc),
            item=DriveItemRef(
                drive_id="d", item_id="i", name="Report.docx", web_url="https://x/R.docx"
            ),
            links=EditLinks(online_url="https://online", desktop_url="ms-word:ofe|u|https://x"),
            invitees=[Invitee(email="alice@contoso.com")],
            permissions=[GrantedPermission(email="alice@contoso.com", permission_id="p", role="write")],
        )

    def start_collaboration(self, *a, **k):
        self.calls.append(("start", a, k))
        return self._session

    def cleanup(self, session_id, *, force=False, **k):
        self.calls.append(("cleanup", session_id, force))
        s = self._session.model_copy()
        s.status = "cleaned_up"
        s.downloaded_path = "/tmp/Report.docx"
        return s

    def cleanup_due(self, **k):
        s = self._session.model_copy()
        s.downloaded_path = "/tmp/Report.docx"
        return [s]

    def status(self, session_id):
        return self._session

    def list_sessions(self):
        return [self._session]


@pytest.fixture
def stub(monkeypatch, settings, tmp_path):
    monkeypatch.setattr(cli, "load_settings", lambda **_: settings)
    monkeypatch.setattr(
        cli.CollaborationOrchestrator, "from_settings", classmethod(lambda cls, s: FakeOrch())
    )


def test_invite_command(stub, sample_docx):
    result = runner.invoke(
        app,
        [
            "invite",
            "--file", str(sample_docx),
            "--invitee", "alice@contoso.com:Alice",
            "--deadline", "2d",
            "--no-email",
        ],
    )
    assert result.exit_code == 0, result.output
    assert "session sess123" in result.output
    assert "ms-word:ofe|u|" in result.output
    # send_email=False propagated
    _, _, kwargs = FakeOrch.last.calls[0]
    assert kwargs["send_email"] is False


def test_cleanup_command(stub):
    result = runner.invoke(app, ["cleanup", "sess123"])
    assert result.exit_code == 0, result.output
    assert "cleaned up" in result.output
    assert "/tmp/Report.docx" in result.output


def test_cleanup_force_flag(stub):
    runner.invoke(app, ["cleanup", "sess123", "--force"])
    assert FakeOrch.last.calls[0] == ("cleanup", "sess123", True)


def test_cleanup_due_command(stub):
    result = runner.invoke(app, ["cleanup-due"])
    assert result.exit_code == 0, result.output
    assert "Cleaned up 1 session" in result.output


def test_status_command(stub):
    result = runner.invoke(app, ["status", "sess123"])
    assert result.exit_code == 0
    assert "sess123" in result.output


def test_list_command(stub):
    result = runner.invoke(app, ["list"])
    assert result.exit_code == 0
    assert "sess123" in result.output
    assert "Report.docx" in result.output


def test_preview_email_no_graph(stub):
    result = runner.invoke(app, ["preview-email", "--doc", "MyDoc.docx"])
    assert result.exit_code == 0, result.output
    assert "MyDoc.docx" in result.output
    assert "ms-word:ofe|u|" in result.output


def _capture_overrides(monkeypatch, settings):
    """Make cli.load_settings record the overrides it receives; return that dict."""
    captured: dict = {}

    def fake_load(**kw):
        captured.update(kw)
        return settings

    monkeypatch.setattr(cli, "load_settings", fake_load)
    monkeypatch.setattr(
        cli.CollaborationOrchestrator, "from_settings", classmethod(lambda cls, s: FakeOrch())
    )
    return captured


def test_invite_token_flag_propagates(monkeypatch, settings, sample_docx):
    captured = _capture_overrides(monkeypatch, settings)
    result = runner.invoke(
        app,
        ["invite", "-f", str(sample_docx), "-i", "a@b.com", "-d", "2d", "--no-email",
         "--token", "TOK123"],
    )
    assert result.exit_code == 0, result.output
    assert captured.get("access_token") == "TOK123"


def test_invite_token_from_env(monkeypatch, settings, sample_docx):
    captured = _capture_overrides(monkeypatch, settings)
    monkeypatch.setenv("COLLAB_ACCESS_TOKEN", "ENVTOK")
    result = runner.invoke(
        app, ["invite", "-f", str(sample_docx), "-i", "a@b.com", "-d", "2d", "--no-email"]
    )
    assert result.exit_code == 0, result.output
    assert captured.get("access_token") == "ENVTOK"


def test_invite_without_token_omits_override(monkeypatch, settings, sample_docx):
    captured = _capture_overrides(monkeypatch, settings)
    monkeypatch.delenv("COLLAB_ACCESS_TOKEN", raising=False)
    result = runner.invoke(
        app, ["invite", "-f", str(sample_docx), "-i", "a@b.com", "-d", "2d", "--no-email"]
    )
    assert result.exit_code == 0, result.output
    # None token must be filtered out so it doesn't clobber env/.env
    assert "access_token" not in captured


def test_cleanup_token_flag_propagates(monkeypatch, settings):
    captured = _capture_overrides(monkeypatch, settings)
    result = runner.invoke(app, ["cleanup", "sess123", "--token", "TOK456"])
    assert result.exit_code == 0, result.output
    assert captured.get("access_token") == "TOK456"


def test_config_error_exit_code(monkeypatch):
    from collab_edit.errors import ConfigError

    def boom(**_):
        raise ConfigError("missing tenant")

    monkeypatch.setattr(cli, "load_settings", boom)
    result = runner.invoke(app, ["list"])
    assert result.exit_code == 2
    assert "Configuration error" in result.output
