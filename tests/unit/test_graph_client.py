import pytest
import responses

from collab_edit.config import Settings
from collab_edit.errors import GraphError, NotFoundError
from collab_edit.graph_client import GraphClient


class StaticToken:
    def get_token(self) -> str:
        return "TOKEN"


@pytest.fixture
def client(settings: Settings) -> GraphClient:
    # No real sleeping during retries.
    return GraphClient(settings, StaticToken(), sleep=lambda *_: None)


BASE = "https://graph.microsoft.com/v1.0"


@responses.activate
def test_get_json_sends_bearer(client):
    responses.add(responses.GET, f"{BASE}/me", json={"id": "x"}, status=200)
    data = client.get_json("me")
    assert data == {"id": "x"}
    assert responses.calls[0].request.headers["Authorization"] == "Bearer TOKEN"


@responses.activate
def test_404_raises_notfound(client):
    responses.add(
        responses.GET,
        f"{BASE}/sites/none",
        json={"error": {"code": "itemNotFound", "message": "nope"}},
        status=404,
    )
    with pytest.raises(NotFoundError) as ei:
        client.get_json("sites/none")
    assert ei.value.status == 404
    assert ei.value.code == "itemNotFound"


@responses.activate
def test_500_raises_grapherror(client):
    responses.add(responses.GET, f"{BASE}/boom", json={"error": {"code": "x"}}, status=500)
    with pytest.raises(GraphError):
        client.get_json("boom")


@responses.activate
def test_retries_on_429_then_succeeds(client):
    responses.add(responses.GET, f"{BASE}/r", status=429, headers={"Retry-After": "0"})
    responses.add(responses.GET, f"{BASE}/r", json={"ok": True}, status=200)
    assert client.get_json("r") == {"ok": True}
    assert len(responses.calls) == 2


@responses.activate
def test_retries_exhausted_raises(client):
    # initial try + max_retries(3) = 4 attempts, so register exactly 4.
    for _ in range(4):
        responses.add(responses.GET, f"{BASE}/r", status=503)
    with pytest.raises(GraphError) as ei:
        client.get_json("r")
    assert ei.value.status == 503
    # initial try + max_retries(3) = 4 calls
    assert len(responses.calls) == 4


@responses.activate
def test_iter_paged_follows_nextlink(client):
    responses.add(
        responses.GET,
        f"{BASE}/things",
        json={"value": [{"id": 1}], "@odata.nextLink": f"{BASE}/things?page=2"},
        status=200,
    )
    responses.add(responses.GET, f"{BASE}/things?page=2", json={"value": [{"id": 2}]}, status=200)
    items = client.iter_paged("things")
    assert [i["id"] for i in items] == [1, 2]


@responses.activate
def test_put_bytes_sets_content_type(client):
    responses.add(responses.PUT, f"{BASE}/upload", json={"id": "i"}, status=201)
    client.put_bytes("upload", b"data", content_type="text/plain")
    assert responses.calls[0].request.headers["Content-Type"] == "text/plain"


@responses.activate
def test_download_returns_bytes(client):
    responses.add(responses.GET, f"{BASE}/file/content", body=b"BINARY", status=200)
    assert client.download("file/content") == b"BINARY"


@responses.activate
def test_absolute_url_passthrough(client):
    responses.add(responses.PUT, "https://upload.example/abc", json={"id": "z"}, status=200)
    resp = client.request("PUT", "https://upload.example/abc", data=b"x")
    assert resp.json() == {"id": "z"}
