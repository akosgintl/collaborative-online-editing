"""JSON-file persistence for collaboration sessions.

Keeps the demo dependency-free (no database). Each session is a file
``<session_dir>/<session_id>.json``.
"""

from __future__ import annotations

from pathlib import Path

from .errors import SessionNotFoundError
from .models import CollaborationSession


class SessionStore:
    def __init__(self, session_dir: Path) -> None:
        self._dir = Path(session_dir)

    def _path(self, session_id: str) -> Path:
        return self._dir / f"{session_id}.json"

    def save(self, session: CollaborationSession) -> Path:
        self._dir.mkdir(parents=True, exist_ok=True)
        path = self._path(session.session_id)
        path.write_text(session.model_dump_json(indent=2), encoding="utf-8")
        return path

    def load(self, session_id: str) -> CollaborationSession:
        path = self._path(session_id)
        if not path.exists():
            raise SessionNotFoundError(f"No session '{session_id}' in {self._dir}")
        return CollaborationSession.model_validate_json(path.read_text(encoding="utf-8"))

    def list_ids(self) -> list[str]:
        if not self._dir.exists():
            return []
        return sorted(p.stem for p in self._dir.glob("*.json"))

    def list_sessions(self) -> list[CollaborationSession]:
        return [self.load(sid) for sid in self.list_ids()]
