"""Thin Microsoft Graph HTTP client built on requests.

Responsibilities:
  * inject the bearer token on every request,
  * resolve relative paths against the Graph base URL,
  * parse Graph error envelopes into :class:`GraphError` / :class:`NotFoundError`,
  * retry transient failures (429 / 503 / 504) honouring ``Retry-After``.

It deliberately knows nothing about SharePoint semantics — the services layer
builds on top of this.
"""

from __future__ import annotations

import logging
import time
from typing import Any, Mapping

import requests

from .auth import TokenProvider
from .config import Settings
from .errors import GraphError, NotFoundError

logger = logging.getLogger(__name__)

_RETRYABLE = {429, 503, 504}


class GraphClient:
    def __init__(
        self,
        settings: Settings,
        token_provider: TokenProvider,
        session: requests.Session | None = None,
        sleep: Any = time.sleep,
    ) -> None:
        self._settings = settings
        self._tokens = token_provider
        self._session = session or requests.Session()
        self._sleep = sleep  # injectable so tests don't actually wait

    # -- URL helpers ---------------------------------------------------------
    def _url(self, path: str) -> str:
        if path.startswith("http://") or path.startswith("https://"):
            return path
        return f"{self._settings.graph_base_url.rstrip('/')}/{path.lstrip('/')}"

    def _headers(self, extra: Mapping[str, str] | None = None) -> dict[str, str]:
        headers = {"Authorization": f"Bearer {self._tokens.get_token()}"}
        if extra:
            headers.update(extra)
        return headers

    # -- core request with retry --------------------------------------------
    def request(
        self,
        method: str,
        path: str,
        *,
        json: Any = None,
        data: bytes | None = None,
        params: Mapping[str, Any] | None = None,
        headers: Mapping[str, str] | None = None,
        stream: bool = False,
        allow_redirects: bool = True,
    ) -> requests.Response:
        url = self._url(path)
        attempt = 0
        while True:
            attempt += 1
            resp = self._session.request(
                method,
                url,
                json=json,
                data=data,
                params=params,
                headers=self._headers(headers),
                timeout=self._settings.request_timeout,
                stream=stream,
                allow_redirects=allow_redirects,
            )
            if resp.status_code in _RETRYABLE and attempt <= self._settings.max_retries:
                delay = self._retry_after(resp, attempt)
                logger.warning(
                    "Graph %s %s -> %s; retrying in %ss (attempt %d/%d)",
                    method, url, resp.status_code, delay, attempt, self._settings.max_retries,
                )
                self._sleep(delay)
                continue
            if resp.status_code >= 400:
                self._raise(resp)
            return resp

    @staticmethod
    def _retry_after(resp: requests.Response, attempt: int) -> float:
        header = resp.headers.get("Retry-After")
        if header:
            try:
                return float(header)
            except ValueError:
                pass
        return float(2 ** (attempt - 1))  # 1s, 2s, 4s ...

    @staticmethod
    def _raise(resp: requests.Response) -> None:
        code = None
        message = resp.reason or "Graph request failed"
        try:
            body = resp.json()
            err = body.get("error", {}) if isinstance(body, dict) else {}
            code = err.get("code")
            message = err.get("message", message)
            payload: object = body
        except ValueError:
            payload = resp.text
        request_id = resp.headers.get("request-id") or resp.headers.get("client-request-id")
        exc_cls = NotFoundError if resp.status_code == 404 else GraphError
        raise exc_cls(
            message,
            status=resp.status_code,
            code=code,
            request_id=request_id,
            payload=payload,
        )

    # -- typed convenience methods ------------------------------------------
    def get_json(self, path: str, *, params: Mapping[str, Any] | None = None) -> dict[str, Any]:
        return self.request("GET", path, params=params).json()

    def post_json(
        self, path: str, json: Any = None, *, headers: Mapping[str, str] | None = None
    ) -> dict[str, Any]:
        resp = self.request("POST", path, json=json, headers=headers)
        if resp.status_code == 204 or not resp.content:
            return {}
        return resp.json()

    def put_bytes(
        self, path: str, data: bytes, *, content_type: str, headers: Mapping[str, str] | None = None
    ) -> dict[str, Any]:
        merged = {"Content-Type": content_type, **(headers or {})}
        return self.request("PUT", path, data=data, headers=merged).json()

    def delete(self, path: str) -> None:
        self.request("DELETE", path)

    def download(self, path: str) -> bytes:
        """GET an item's content, following the 302 to the storage backend."""
        resp = self.request("GET", path, stream=False)
        return resp.content

    def iter_paged(self, path: str, *, params: Mapping[str, Any] | None = None) -> list[dict[str, Any]]:
        """Collect all pages of a Graph collection, following @odata.nextLink."""
        items: list[dict[str, Any]] = []
        page = self.get_json(path, params=params)
        while True:
            items.extend(page.get("value", []))
            next_link = page.get("@odata.nextLink")
            if not next_link:
                return items
            page = self.get_json(next_link)
