"""Command-line interface for the collab-edit demo.

Examples
--------
  # Invite two people to edit a doc, deadline in 2 days
  collab-edit invite --file ./report.docx \\
      --invitee alice@contoso.com:Alice --invitee bob@contoso.com \\
      --deadline 2d

  # After the deadline: revoke, download, delete
  collab-edit cleanup <session_id>

  # Run cleanup for every session whose deadline passed (e.g. from cron)
  collab-edit cleanup-due

  # Render the invitation email locally (no Graph calls)
  collab-edit preview-email --doc report.docx
"""

from __future__ import annotations

import logging
import re
from datetime import datetime, timedelta, timezone
from pathlib import Path

import typer

from .config import Settings, load_settings
from .errors import CollabEditError
from .models import EditLinks, Invitee
from .orchestrator import CollaborationOrchestrator

app = typer.Typer(add_completion=False, help="Collaborative online editing on SharePoint (demo).")

_REL = re.compile(r"^(\d+)\s*([mhd])$", re.IGNORECASE)


def _setup_logging(level: str) -> None:
    logging.basicConfig(
        level=getattr(logging, level.upper(), logging.INFO),
        format="%(asctime)s %(levelname)-7s %(name)s: %(message)s",
    )


def parse_deadline(value: str, *, now: datetime | None = None) -> datetime:
    """Parse an absolute ISO-8601 timestamp or a relative duration (e.g. 30m, 2h, 3d)."""
    now = now or datetime.now(timezone.utc)
    m = _REL.match(value.strip())
    if m:
        amount, unit = int(m.group(1)), m.group(2).lower()
        delta = {"m": timedelta(minutes=amount), "h": timedelta(hours=amount), "d": timedelta(days=amount)}[unit]
        return now + delta
    try:
        dt = datetime.fromisoformat(value)
    except ValueError as exc:
        raise typer.BadParameter(
            f"Could not parse deadline '{value}'. Use ISO-8601 or relative like 30m/2h/3d."
        ) from exc
    return dt if dt.tzinfo else dt.replace(tzinfo=timezone.utc)


def parse_invitee(value: str) -> Invitee:
    """Parse 'email' or 'email:Display Name'."""
    if ":" in value and not value.startswith("http"):
        email, _, name = value.partition(":")
        return Invitee(email=email.strip(), display_name=name.strip() or None)
    return Invitee(email=value.strip())


def _settings(**overrides: object) -> Settings:
    # Drop None overrides so an absent --token doesn't clobber env/.env values.
    overrides = {k: v for k, v in overrides.items() if v is not None}
    try:
        return load_settings(**overrides)
    except CollabEditError as exc:
        typer.secho(f"Configuration error: {exc}", fg=typer.colors.RED, err=True)
        raise typer.Exit(code=2)


# Shared option: a pre-generated Graph token (also read from COLLAB_ACCESS_TOKEN).
_TOKEN_OPT = typer.Option(
    None,
    "--token",
    envvar="COLLAB_ACCESS_TOKEN",
    help="Pre-generated Graph access token; bypasses MSAL (short-lived).",
)


@app.command()
def invite(
    file: Path = typer.Option(..., "--file", "-f", exists=True, dir_okay=False, help="Word .docx to upload"),
    invitee: list[str] = typer.Option(..., "--invitee", "-i", help="email or email:Name (repeatable)"),
    deadline: str = typer.Option(..., "--deadline", "-d", help="ISO-8601 or relative (30m/2h/3d)"),
    message: str = typer.Option("", "--message", "-m", help="Optional note included in the invite"),
    no_email: bool = typer.Option(False, "--no-email", help="Skip sending invitation emails"),
    token: str = _TOKEN_OPT,
) -> None:
    """Upload the document, grant edit access, and email both edit links."""
    settings = _settings(access_token=token)
    _setup_logging(settings.log_level)
    invitees = [parse_invitee(v) for v in invitee]
    dl = parse_deadline(deadline)
    orch = CollaborationOrchestrator.from_settings(settings)
    try:
        session = orch.start_collaboration(
            file, invitees, dl, message=message, send_email=not no_email
        )
    except CollabEditError as exc:
        typer.secho(f"Failed: {exc}", fg=typer.colors.RED, err=True)
        raise typer.Exit(code=1)
    typer.secho(f"✓ Collaboration started: session {session.session_id}", fg=typer.colors.GREEN)
    typer.echo(f"  Document : {session.item.name}")
    typer.echo(f"  Online   : {session.links.online_url}")
    typer.echo(f"  Desktop  : {session.links.desktop_url}")
    typer.echo(f"  Invitees : {', '.join(str(i.email) for i in session.invitees)}")
    typer.echo(f"  Deadline : {session.deadline.isoformat()}")


@app.command()
def cleanup(
    session_id: str = typer.Argument(..., help="Session id returned by `invite`"),
    force: bool = typer.Option(False, "--force", help="Clean up even before the deadline"),
    token: str = _TOKEN_OPT,
) -> None:
    """Revoke access, download a copy, and delete the document for one session."""
    settings = _settings(access_token=token)
    _setup_logging(settings.log_level)
    orch = CollaborationOrchestrator.from_settings(settings)
    try:
        session = orch.cleanup(session_id, force=force)
    except CollabEditError as exc:
        typer.secho(f"Failed: {exc}", fg=typer.colors.RED, err=True)
        raise typer.Exit(code=1)
    if session.status == "cleaned_up":
        typer.secho(f"✓ Session {session_id} cleaned up.", fg=typer.colors.GREEN)
        typer.echo(f"  Archived copy: {session.downloaded_path}")
    else:
        typer.secho(
            f"Session {session_id} not past deadline ({session.deadline.isoformat()}); "
            f"use --force to override.",
            fg=typer.colors.YELLOW,
        )


@app.command(name="cleanup-due")
def cleanup_due(token: str = _TOKEN_OPT) -> None:
    """Clean up every active session whose deadline has passed (cron-friendly)."""
    settings = _settings(access_token=token)
    _setup_logging(settings.log_level)
    orch = CollaborationOrchestrator.from_settings(settings)
    done = orch.cleanup_due()
    typer.secho(f"✓ Cleaned up {len(done)} session(s).", fg=typer.colors.GREEN)
    for s in done:
        typer.echo(f"  {s.session_id} -> {s.downloaded_path}")


@app.command()
def status(session_id: str = typer.Argument(...)) -> None:
    """Show a session's current state."""
    settings = _settings()
    orch = CollaborationOrchestrator.from_settings(settings)
    try:
        s = orch.status(session_id)
    except CollabEditError as exc:
        typer.secho(f"Failed: {exc}", fg=typer.colors.RED, err=True)
        raise typer.Exit(code=1)
    typer.echo(s.model_dump_json(indent=2))


@app.command(name="list")
def list_sessions() -> None:
    """List all known sessions."""
    settings = _settings()
    orch = CollaborationOrchestrator.from_settings(settings)
    sessions = orch.list_sessions()
    if not sessions:
        typer.echo("No sessions.")
        return
    for s in sessions:
        typer.echo(f"{s.session_id}  {s.status:<11}  deadline={s.deadline.isoformat()}  {s.item.name}")


@app.command(name="preview-email")
def preview_email(
    doc: str = typer.Option("Demo.docx", "--doc", help="Document name to show in the email"),
    to: str = typer.Option("alice@contoso.com:Alice", "--to", help="email or email:Name"),
) -> None:
    """Render the invitation email to stdout without contacting Graph."""
    from .services.mail import MailService

    # No tenant config required — this is purely a local render of the templates.
    invitee = parse_invitee(to)
    links = EditLinks(
        online_url="https://contoso.sharepoint.com/:w:/r/sites/Collab/Doc.docx?web=1",
        desktop_url="ms-word:ofe|u|https://contoso.sharepoint.com/sites/Collab/Doc.docx",
    )
    mail = MailService(client=None, settings=None)
    typer.echo(
        mail.render(
            invitee=invitee,
            document_name=doc,
            links=links,
            deadline_iso="2026-06-20 17:00 UTC",
            body_html=False,
        )
    )


if __name__ == "__main__":  # pragma: no cover
    app()
