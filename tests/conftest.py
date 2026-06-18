"""Shared pytest fixtures and test doubles."""

from __future__ import annotations

import io
import os
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable

import pytest

from collab_edit.config import Settings
from collab_edit.models import DriveItemRef, EditLinks


@pytest.fixture(autouse=True)
def _isolate_settings_env(monkeypatch):
    """Keep unit tests hermetic: ignore any real .env and ambient COLLAB_* vars.

    Without this, a developer's local .env (or exported COLLAB_* variables) would
    leak into Settings and break tests that assert on missing/explicit config.
    """
    monkeypatch.setitem(Settings.model_config, "env_file", None)
    for key in list(os.environ):
        if key.startswith("COLLAB_"):
            monkeypatch.delenv(key, raising=False)


# --------------------------------------------------------------------------- #
# Settings
# --------------------------------------------------------------------------- #
@pytest.fixture
def settings(tmp_path: Path) -> Settings:
    return Settings(
        tenant_id="11111111-1111-1111-1111-111111111111",
        client_id="22222222-2222-2222-2222-222222222222",
        client_secret="super-secret",
        sharepoint_host="contoso.sharepoint.com",
        site_path="/sites/Collab",
        library_name="Documents",
        target_folder="Collaboration",
        mail_sender="automation@contoso.com",
        session_dir=tmp_path / "sessions",
        download_dir=tmp_path / "downloads",
    )


# --------------------------------------------------------------------------- #
# A tiny but valid .docx (zip with the minimal OOXML parts)
# --------------------------------------------------------------------------- #
@pytest.fixture
def sample_docx(tmp_path: Path) -> Path:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/'
            'package/2006/content-types"><Default Extension="xml" '
            'ContentType="application/xml"/></Types>',
        )
        z.writestr("word/document.xml", "<w:document><w:body/></w:document>")
    path = tmp_path / "Report.docx"
    path.write_bytes(buf.getvalue())
    return path


@pytest.fixture
def item_ref() -> DriveItemRef:
    return DriveItemRef(
        drive_id="drive-1",
        item_id="item-1",
        name="Report.docx",
        web_url="https://contoso.sharepoint.com/sites/Collab/_layouts/15/Doc.aspx?sourcedoc=%7BGUID%7D&file=Report.docx&action=default",
    )


@pytest.fixture
def edit_links() -> EditLinks:
    return EditLinks(
        online_url="https://contoso.sharepoint.com/:w:/r/sites/Collab/Report.docx?web=1",
        desktop_url="ms-word:ofe|u|https://contoso.sharepoint.com/sites/Collab/Report.docx",
    )


@pytest.fixture
def deadline() -> datetime:
    return datetime(2026, 6, 20, 17, 0, tzinfo=timezone.utc)


# --------------------------------------------------------------------------- #
# Fake Graph client — records calls, returns programmed responses.
# --------------------------------------------------------------------------- #
class FakeResponse:
    def __init__(self, status_code: int = 200, content: bytes = b"", json_data: Any = None):
        self.status_code = status_code
        self.content = content
        self._json = json_data

    def json(self) -> Any:
        return self._json


class FakeGraphClient:
    """Drop-in for GraphClient. Configure return values per (METHOD, match)."""

    def __init__(self) -> None:
        self.calls: list[dict[str, Any]] = []
        # routes: list of (method, predicate(path)->bool, handler(**kw)->value)
        self._routes: list[tuple[str, Callable[[str], bool], Callable[..., Any]]] = []
        self.download_bytes = b"DOWNLOADED"

    # configuration -------------------------------------------------------- #
    def route(self, method: str, contains: str, value: Any) -> "FakeGraphClient":
        """Return `value` (or call it) for `method` requests whose path contains `contains`."""
        handler = value if callable(value) else (lambda **_: value)
        self._routes.append((method.upper(), lambda p, c=contains: c in p, handler))
        return self

    def _dispatch(self, method: str, path: str, **kw: Any) -> Any:
        self.calls.append({"method": method, "path": path, **kw})
        for m, pred, handler in self._routes:
            if m == method and pred(path):
                return handler(path=path, **kw)
        raise AssertionError(f"No fake route for {method} {path}")

    # GraphClient interface ------------------------------------------------ #
    def get_json(self, path: str, *, params: Any = None) -> dict:
        return self._dispatch("GET", path, params=params)

    def post_json(self, path: str, json: Any = None, *, headers: Any = None) -> dict:
        return self._dispatch("POST", path, json=json, headers=headers)

    def put_bytes(self, path: str, data: bytes, *, content_type: str, headers: Any = None) -> dict:
        return self._dispatch("PUT", path, data=data, content_type=content_type, headers=headers)

    def delete(self, path: str) -> None:
        self._dispatch("DELETE", path)

    def download(self, path: str) -> bytes:
        self.calls.append({"method": "GET", "path": path, "download": True})
        return self.download_bytes

    def iter_paged(self, path: str, *, params: Any = None) -> list[dict]:
        result = self._dispatch("GET", path, params=params)
        return result if isinstance(result, list) else result.get("value", [])

    def request(self, method: str, path: str, **kw: Any) -> FakeResponse:
        value = self._dispatch(method.upper(), path, **kw)
        if isinstance(value, FakeResponse):
            return value
        return FakeResponse(200, json_data=value)

    # assertions helper ---------------------------------------------------- #
    def find_calls(self, method: str, contains: str) -> list[dict]:
        return [c for c in self.calls if c["method"] == method and contains in c["path"]]


# Expose the response double so tests can build precise responses without a
# fragile `from tests.conftest import ...` (tests/ is not a package).
FakeGraphClient.Response = FakeResponse  # type: ignore[attr-defined]


@pytest.fixture
def fake_client() -> FakeGraphClient:
    return FakeGraphClient()
