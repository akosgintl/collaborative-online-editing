"""SharePoint document operations via Microsoft Graph drives API.

Resolves the target site + document library (drive), then uploads, downloads,
and deletes the Word document. Small files use a simple PUT; files larger than
4 MiB use a resumable upload session (chunked).
"""

from __future__ import annotations

import logging
import urllib.parse
from pathlib import Path

from ..config import Settings
from ..errors import NotFoundError
from ..graph_client import GraphClient
from ..models import DriveItemRef

logger = logging.getLogger(__name__)

# Word .docx MIME type
DOCX_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
# Simple-upload size ceiling; above this we use an upload session.
SIMPLE_UPLOAD_LIMIT = 4 * 1024 * 1024
# Chunk size for resumable uploads must be a multiple of 320 KiB.
UPLOAD_CHUNK = 5 * 320 * 1024  # ~1.6 MiB


class SharePointService:
    def __init__(self, client: GraphClient, settings: Settings) -> None:
        self._client = client
        self._settings = settings
        self._site_id: str | None = None
        self._drive_id: str | None = None

    # -- discovery -----------------------------------------------------------
    def resolve_site_id(self) -> str:
        if self._site_id:
            return self._site_id
        host = self._settings.sharepoint_host
        rel = self._settings.normalized_site_path()
        path = f"sites/{host}" if not rel else f"sites/{host}:/{rel}"
        site = self._client.get_json(path)
        self._site_id = str(site["id"])
        logger.info("Resolved site '%s' -> %s", rel or "(root)", self._site_id)
        return self._site_id

    def resolve_drive_id(self) -> str:
        if self._drive_id:
            return self._drive_id
        site_id = self.resolve_site_id()
        wanted = self._settings.library_name.strip().lower()
        drives = self._client.iter_paged(f"sites/{site_id}/drives")
        for drive in drives:
            if str(drive.get("name", "")).strip().lower() == wanted:
                self._drive_id = str(drive["id"])
                logger.info("Resolved library '%s' -> drive %s", self._settings.library_name, self._drive_id)
                return self._drive_id
        available = ", ".join(d.get("name", "?") for d in drives)
        raise NotFoundError(
            f"Document library '{self._settings.library_name}' not found. Available: {available}"
        )

    # -- path helpers --------------------------------------------------------
    def _item_path(self, filename: str) -> str:
        """Build the drive-relative path (folder/filename) for the upload target."""
        folder = (self._settings.target_folder or "").strip("/")
        rel = f"{folder}/{filename}" if folder else filename
        return rel

    @staticmethod
    def _encode_path(rel_path: str) -> str:
        # Encode each path segment but keep the slashes.
        return "/".join(urllib.parse.quote(seg) for seg in rel_path.split("/"))

    # -- upload --------------------------------------------------------------
    def upload(self, local_path: Path) -> DriveItemRef:
        local_path = Path(local_path)
        if not local_path.is_file():
            raise FileNotFoundError(local_path)
        drive_id = self.resolve_drive_id()
        rel = self._item_path(local_path.name)
        size = local_path.stat().st_size
        if size <= SIMPLE_UPLOAD_LIMIT:
            item = self._simple_upload(drive_id, rel, local_path.read_bytes())
        else:
            item = self._session_upload(drive_id, rel, local_path, size)
        logger.info("Uploaded '%s' (%d bytes) -> item %s", local_path.name, size, item["id"])
        return self._to_ref(drive_id, item)

    def _simple_upload(self, drive_id: str, rel: str, content: bytes) -> dict:
        enc = self._encode_path(rel)
        path = f"drives/{drive_id}/root:/{enc}:/content"
        # @microsoft.graph.conflictBehavior=replace keeps demo idempotent.
        return self._client.put_bytes(
            f"{path}?@microsoft.graph.conflictBehavior=replace",
            content,
            content_type=DOCX_CONTENT_TYPE,
        )

    def _session_upload(self, drive_id: str, rel: str, local_path: Path, size: int) -> dict:
        enc = self._encode_path(rel)
        session = self._client.post_json(
            f"drives/{drive_id}/root:/{enc}:/createUploadSession",
            {"item": {"@microsoft.graph.conflictBehavior": "replace"}},
        )
        upload_url = session["uploadUrl"]
        with local_path.open("rb") as fh:
            start = 0
            last: dict = {}
            while start < size:
                chunk = fh.read(UPLOAD_CHUNK)
                end = start + len(chunk) - 1
                resp = self._client.request(
                    "PUT",
                    upload_url,
                    data=chunk,
                    headers={
                        "Content-Length": str(len(chunk)),
                        "Content-Range": f"bytes {start}-{end}/{size}",
                    },
                )
                start = end + 1
                if resp.content:
                    last = resp.json()
        return last

    # -- download / delete ---------------------------------------------------
    def download(self, item: DriveItemRef, dest_dir: Path) -> Path:
        dest_dir = Path(dest_dir)
        dest_dir.mkdir(parents=True, exist_ok=True)
        content = self._client.download(f"drives/{item.drive_id}/items/{item.item_id}/content")
        dest = dest_dir / item.name
        dest.write_bytes(content)
        logger.info("Downloaded item %s -> %s (%d bytes)", item.item_id, dest, len(content))
        return dest

    def delete(self, item: DriveItemRef) -> None:
        self._client.delete(f"drives/{item.drive_id}/items/{item.item_id}")
        logger.info("Deleted item %s", item.item_id)

    def get_item(self, drive_id: str, item_id: str) -> DriveItemRef:
        item = self._client.get_json(f"drives/{drive_id}/items/{item_id}")
        return self._to_ref(drive_id, item)

    # -- helpers -------------------------------------------------------------
    @staticmethod
    def _to_ref(drive_id: str, item: dict) -> DriveItemRef:
        return DriveItemRef(
            drive_id=drive_id,
            item_id=str(item["id"]),
            name=str(item["name"]),
            web_url=str(item["webUrl"]),
            download_url=item.get("@microsoft.graph.downloadUrl"),
        )
