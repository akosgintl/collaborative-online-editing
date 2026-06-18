from datetime import datetime, timezone

from collab_edit.models import CollaborationSession


def _session(deadline):
    return CollaborationSession(
        session_id="x",
        deadline=deadline,
        item={"drive_id": "d", "item_id": "i", "name": "n", "web_url": "https://x"},
        links={"online_url": "https://o", "desktop_url": "ms-word:ofe|u|https://x"},
    )


def test_is_past_deadline_true():
    s = _session(datetime(2020, 1, 1, tzinfo=timezone.utc))
    assert s.is_past_deadline(datetime(2026, 1, 1, tzinfo=timezone.utc)) is True


def test_is_past_deadline_false():
    s = _session(datetime(2030, 1, 1, tzinfo=timezone.utc))
    assert s.is_past_deadline(datetime(2026, 1, 1, tzinfo=timezone.utc)) is False


def test_is_past_deadline_naive_treated_as_utc():
    s = _session(datetime(2026, 6, 20, 17, 0))  # naive
    assert s.is_past_deadline(datetime(2026, 6, 20, 18, 0, tzinfo=timezone.utc)) is True
