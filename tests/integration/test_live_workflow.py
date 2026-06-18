"""End-to-end live test against a real tenant.

Performs the full lifecycle and cleans up after itself even on failure:
upload -> invite -> build links -> (optional email) -> revoke -> download -> delete.

Skipped automatically unless COLLAB_RUN_INTEGRATION=1 and tenant env vars exist.
"""

from __future__ import annotations

import io
import zipfile
from datetime import datetime, timedelta, timezone
from pathlib import Path

import pytest

from collab_edit.models import Invitee
from collab_edit.orchestrator import CollaborationOrchestrator

pytestmark = pytest.mark.integration


def _make_docx(path: Path) -> Path:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/'
            'package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
        )
        z.writestr("word/document.xml", "<w:document><w:body/></w:document>")
    path.write_bytes(buf.getvalue())
    return path


def test_full_lifecycle(live_settings, integration_invitee, tmp_path):
    docx = _make_docx(tmp_path / "Integration-Demo.docx")
    orch = CollaborationOrchestrator.from_settings(live_settings)
    deadline = datetime.now(timezone.utc) + timedelta(minutes=5)

    session = orch.start_collaboration(
        docx,
        [Invitee(email=integration_invitee, display_name="Integration Tester")],
        deadline,
        send_email=False,  # avoid spamming during CI; flip to True to verify mail
    )
    try:
        assert session.item.item_id
        assert session.links.online_url.startswith("http")
        assert session.links.desktop_url.startswith("ms-word:ofe|u|")
        assert session.permissions, "expected at least one granted permission"
    finally:
        # force cleanup regardless of deadline so we never leave artifacts behind
        result = orch.cleanup(session.session_id, force=True)
        assert result.status == "cleaned_up"
        assert Path(result.downloaded_path).exists()
