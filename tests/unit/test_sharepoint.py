import pytest

from collab_edit.errors import NotFoundError
from collab_edit.services.sharepoint import SharePointService, SIMPLE_UPLOAD_LIMIT


@pytest.fixture
def sp(fake_client, settings):
    return SharePointService(fake_client, settings)


def _item(name="Report.docx"):
    return {
        "id": "item-1",
        "name": name,
        "webUrl": f"https://contoso.sharepoint.com/sites/Collab/_layouts/15/Doc.aspx?file={name}",
        "@microsoft.graph.downloadUrl": "https://dl/Report.docx",
    }


def test_resolve_site_uses_path_addressing(fake_client, sp):
    fake_client.route("GET", "sites/contoso.sharepoint.com:/sites/Collab", {"id": "site-1"})
    assert sp.resolve_site_id() == "site-1"
    # cached on second call (no extra route needed)
    assert sp.resolve_site_id() == "site-1"


def test_resolve_root_site(fake_client, settings):
    settings.site_path = "/"
    sp = SharePointService(fake_client, settings)
    fake_client.route("GET", "sites/contoso.sharepoint.com", {"id": "root-site"})
    assert sp.resolve_site_id() == "root-site"


def test_resolve_drive_matches_by_name(fake_client, sp):
    fake_client.route("GET", "sites/contoso.sharepoint.com:/sites/Collab", {"id": "site-1"})
    fake_client.route(
        "GET",
        "sites/site-1/drives",
        [{"name": "Other", "id": "d0"}, {"name": "Documents", "id": "drive-1"}],
    )
    assert sp.resolve_drive_id() == "drive-1"


def test_resolve_drive_missing_raises(fake_client, sp):
    fake_client.route("GET", "sites/contoso.sharepoint.com:/sites/Collab", {"id": "site-1"})
    fake_client.route("GET", "sites/site-1/drives", [{"name": "Other", "id": "d0"}])
    with pytest.raises(NotFoundError, match="not found"):
        sp.resolve_drive_id()


def test_simple_upload(fake_client, sp, sample_docx):
    fake_client.route("GET", "sites/contoso.sharepoint.com:/sites/Collab", {"id": "site-1"})
    fake_client.route("GET", "sites/site-1/drives", [{"name": "Documents", "id": "drive-1"}])
    fake_client.route("PUT", "root:/Collaboration/Report.docx:/content", _item())

    ref = sp.upload(sample_docx)
    assert ref.item_id == "item-1"
    assert ref.drive_id == "drive-1"
    puts = fake_client.find_calls("PUT", "/content")
    assert puts and puts[0]["content_type"].endswith("wordprocessingml.document")
    # conflictBehavior=replace keeps it idempotent
    assert "conflictBehavior=replace" in puts[0]["path"]


def test_session_upload_for_large_file(fake_client, sp, tmp_path, monkeypatch, settings):
    settings.target_folder = None
    big = tmp_path / "Big.docx"
    big.write_bytes(b"x" * (SIMPLE_UPLOAD_LIMIT + 10))
    fake_client.route("GET", "sites/contoso.sharepoint.com:/sites/Collab", {"id": "site-1"})
    fake_client.route("GET", "sites/site-1/drives", [{"name": "Documents", "id": "drive-1"}])
    fake_client.route(
        "POST", "createUploadSession", {"uploadUrl": "https://upload.example/sess"}
    )

    # final chunk PUT returns the completed item
    Response = fake_client.Response
    state = {"n": 0}

    def put_handler(**kw):
        state["n"] += 1
        # Return item only on the final chunk (when range end == size-1)
        rng = kw["headers"]["Content-Range"]
        size = int(rng.split("/")[-1])
        end = int(rng.split("/")[0].split("-")[1])
        if end == size - 1:
            return Response(201, content=b"{}", json_data=_item("Big.docx"))
        return Response(202, content=b"")

    fake_client.route("PUT", "upload.example/sess", put_handler)

    ref = sp.upload(big)
    assert ref.name == "Big.docx"
    assert state["n"] >= 2  # multiple chunks


def test_download_writes_file(fake_client, sp, item_ref, tmp_path):
    fake_client.download_bytes = b"DOCBYTES"
    dest = sp.download(item_ref, tmp_path / "dl")
    assert dest.read_bytes() == b"DOCBYTES"
    assert dest.name == "Report.docx"


def test_delete_calls_graph(fake_client, sp, item_ref):
    fake_client.route("DELETE", "drives/drive-1/items/item-1", {})
    sp.delete(item_ref)
    assert fake_client.find_calls("DELETE", "items/item-1")
