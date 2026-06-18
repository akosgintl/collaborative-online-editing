import pytest

from collab_edit.errors import SessionNotFoundError
from collab_edit.models import CollaborationSession
from collab_edit.store import SessionStore


def _session(sid="abc123", **over):
    base = dict(
        session_id=sid,
        deadline="2026-06-20T17:00:00+00:00",
        item={
            "drive_id": "d",
            "item_id": "i",
            "name": "R.docx",
            "web_url": "https://x/R.docx",
        },
        links={"online_url": "https://o", "desktop_url": "ms-word:ofe|u|https://x"},
    )
    base.update(over)
    return CollaborationSession(**base)


def test_save_and_load_roundtrip(tmp_path):
    store = SessionStore(tmp_path / "s")
    s = _session()
    path = store.save(s)
    assert path.exists()
    loaded = store.load("abc123")
    assert loaded.session_id == "abc123"
    assert loaded.item.name == "R.docx"


def test_load_missing_raises(tmp_path):
    store = SessionStore(tmp_path / "s")
    with pytest.raises(SessionNotFoundError):
        store.load("nope")


def test_list_ids_and_sessions(tmp_path):
    store = SessionStore(tmp_path / "s")
    store.save(_session("aaa"))
    store.save(_session("bbb"))
    assert store.list_ids() == ["aaa", "bbb"]
    assert {s.session_id for s in store.list_sessions()} == {"aaa", "bbb"}


def test_list_ids_empty_dir(tmp_path):
    assert SessionStore(tmp_path / "missing").list_ids() == []
