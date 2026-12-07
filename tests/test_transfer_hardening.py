"""Offline regression tests for upload and download transfer boundaries."""

import base64
import logging

import httpx
import pytest
from msgraph.generated.models.drive_item import DriveItem
from msgraph.generated.models.upload_session import UploadSession

from microsoft365 import download_range as download
from microsoft365 import upload_session as upload
from tests.test_upload_session import DRIVE, _session_client

URL = "https://tenant.sharepoint.com/transfer?tempauth=secret-test-value"  # pragma: allowlist secret


@pytest.mark.parametrize("ranges", [
    ["٠-"], ["²-"], ["1"], ["1-garbage"], ["1-10"], ["5-4"],
    ["1-3", "3-5"], ["5-7", "1-3"], ["1-", "5-7"], [9],
    ["1" * 5000 + "-"],
])
def test_invalid_missing_ranges_fail_without_sending_again(ranges):
    sent = []

    def put(_url, start, end, *_args):
        sent.append((start, end))
        if len(sent) > 1:
            return upload.ChunkOutcome(201)
        return upload.ChunkOutcome(202, ranges)

    with pytest.raises(upload.UploadSessionError) as caught:
        upload.upload_chunks(upload_url="https://tenant.sharepoint.com/upload", payload=b"x" * 10,
                             start_offset=0, chunk_size=4, content_type="text/plain", put=put,
                             sleep=lambda _: None)
    assert caught.value.status == upload.UPLOAD_SESSION_INCOMPLETE
    assert sent == [(0, 3)]


def test_fragment_ends_at_first_missing_interval_boundary():
    sent = []

    def put(_url, start, end, *_args):
        sent.append((start, end))
        if len(sent) == 1:
            return upload.ChunkOutcome(202, ["4-5", "8-"])
        if len(sent) == 2:
            return upload.ChunkOutcome(202, ["8-"])
        return upload.ChunkOutcome(201)

    upload.upload_chunks(upload_url="https://tenant.sharepoint.com/upload", payload=b"x" * 10,
                         start_offset=0, chunk_size=4, content_type="text/plain", put=put,
                         sleep=lambda _: None)
    assert sent == [(0, 3), (4, 5), (8, 9)]


def test_graph_fragment_limit_is_exclusive():
    with pytest.raises(upload.UploadSessionError):
        upload.validate_chunk_size(60 * 1024 * 1024)
    assert upload.validate_chunk_size(60 * 1024 * 1024 - upload.CHUNK_SIZE_MULTIPLE)


def _mock_http(monkeypatch, handler):
    real_client = httpx.Client

    def isolated(**kwargs):
        assert kwargs["follow_redirects"] is False
        assert kwargs["trust_env"] is False
        return real_client(transport=httpx.MockTransport(handler), **kwargs)

    monkeypatch.setattr(httpx, "Client", isolated)


def _upload(size, *, cancel):
    client = _session_client(UploadSession(upload_url=URL, next_expected_ranges=["0-"]))
    return upload.upload_file_session(
        client, drive_id=DRIVE, path="reports/q3.txt", content_type="text/plain",
        content_base64=base64.b64encode(b"x" * size).decode("ascii"),
        chunk_size=upload.CHUNK_SIZE_MULTIPLE, put=upload.put_chunk_default,
        sleep=lambda _: None, cancel=cancel,
    )


@pytest.mark.parametrize("failure", ["reset", 416, 503])
def test_ambiguous_fragment_queries_status_before_resuming(monkeypatch, failure):
    calls = []
    split = upload.CHUNK_SIZE_MULTIPLE

    def reply(request):
        calls.append((request.method, request.headers.get("Content-Range")))
        assert "Authorization" not in request.headers
        if len(calls) == 1:
            if failure == "reset":
                raise httpx.ReadError("lost response")
            return httpx.Response(failure)
        if request.method == "GET":
            return httpx.Response(200, json={"nextExpectedRanges": [f"{split}-"]})
        return httpx.Response(201, json={"id": "committed", "cTag": "ctag"})

    _mock_http(monkeypatch, reply)
    cancelled = []
    result = _upload(split + 1, cancel=cancelled.append)
    assert calls == [("PUT", f"bytes 0-{split - 1}/{split + 1}"), ("GET", None),
                     ("PUT", f"bytes {split}-{split}/{split + 1}")]
    assert result["item_id"] == "committed"
    assert result["c_tag"] == "ctag"
    assert cancelled == []


@pytest.mark.parametrize("committed", [False, True])
def test_lost_final_response_never_replays_or_cancels_without_proof(monkeypatch, committed):
    calls = []

    def reply(request):
        calls.append(request.method)
        assert "Authorization" not in request.headers
        if len(calls) == 1:
            raise httpx.ReadError(URL)
        if request.method == "GET" and committed:
            return httpx.Response(200, json={"id": "committed", "eTag": "version"})
        return httpx.Response(404)

    _mock_http(monkeypatch, reply)
    cancelled = []
    if committed:
        assert _upload(1, cancel=cancelled.append)["e_tag"] == "version"
    else:
        with pytest.raises(upload.UploadSessionError) as caught:
            _upload(1, cancel=cancelled.append)
        assert caught.value.status == "upload_commit_uncertain"
        assert "secret-test-value" not in str(caught.value.to_result())
    assert calls == ["PUT", "GET"]
    assert cancelled == []


class Wire(httpx.SyncByteStream):
    def __init__(self, chunks):
        self.chunks = chunks
        self.reads = 0
        self.closed = False

    def __iter__(self):
        for chunk in self.chunks:
            self.reads += 1
            yield chunk

    def close(self):
        self.closed = True


@pytest.mark.parametrize("status, encoding, reads", [(500, "", 0), (202, "gzip", 0), (202, "", 2)])
def test_upload_only_reads_bounded_identity_json(monkeypatch, status, encoding, reads):
    stream = Wire([b"x" * (64 * 1024), b"y", b"should not be read"])
    _mock_http(monkeypatch, lambda _: httpx.Response(status, stream=stream,
                                                    headers={"Content-Encoding": encoding}))
    outcome = upload.put_chunk_default(URL, 0, 0, 1, b"x", "text/plain")
    assert outcome.status == status
    assert outcome.next_expected_ranges == []
    assert stream.reads == reads
    assert stream.closed


@pytest.mark.parametrize("url", [
    "https://example.test/", "https://tenant.sharepoint.com.attacker.test/",
    "https://sharepoint.com/", "https://tenant.sharepoint.com:8443/",
    "https://user@tenant.sharepoint.com/", "https://@tenant.sharepoint.com/",
    "https://[malformed/", "https://tenant.sharepoint.com:bogus/",
    "https://tenant.sharepoint.com\\@example.test/", "https://tenant.sharepoint.com/x\n",
    "http://tenant.sharepoint.com/", "https://tenant.sharepoint.com/#fragment",
])
def test_shared_destination_policy_refuses_untrusted_urls(url):
    with pytest.raises(upload.UploadSessionError) as uploaded:
        upload.validate_upload_url(url)
    assert uploaded.value.status == "invalid_upload_url"

    def no_request(_request):
        pytest.fail("rejected capability URL reached the network boundary")

    with httpx.Client(transport=httpx.MockTransport(no_request)) as client:
        with pytest.raises(download.DownloadRangeError) as downloaded:
            download.fetch_preauthenticated(url, size=1, http_client=client)
    assert downloaded.value.status == "download_url_invalid"


def test_capability_http_logs_never_include_the_url(monkeypatch, caplog):
    caplog.set_level(logging.INFO, logger="httpx")
    _mock_http(monkeypatch, lambda _: httpx.Response(200, json={"id": "committed"}))
    assert upload.put_chunk_default(URL, 0, 0, 1, b"x", "text/plain").item.id == "committed"
    assert "secret-test-value" not in caplog.text


def test_download_never_uses_client_default_credentials_or_redirects():
    calls = []

    def handle(request):
        calls.append(request)
        return httpx.Response(302, headers={"Location": "https://attacker.example.test/"})

    with httpx.Client(transport=httpx.MockTransport(handle), follow_redirects=True,
                      headers={"Authorization": "Bearer fake", "Cookie": "example=secret"}) as client:
        with pytest.raises(download.DownloadRangeError) as caught:
            download.fetch_preauthenticated(URL, size=1, http_client=client)
    assert caught.value.status == "download_redirect_refused"
    assert len(calls) == 1
    assert "Authorization" not in calls[0].headers and "Cookie" not in calls[0].headers


@pytest.mark.parametrize("slow_headers", [False, True])
def test_download_deadline_covers_headers_and_stops_before_raw_pieces_coalesce(monkeypatch, slow_headers):
    now = [0.0]
    read_timeouts = []
    monkeypatch.setattr(download.time, "monotonic", lambda: now[0])
    monkeypatch.setattr(download, "DOWNLOAD_TIMEOUT_SECONDS", 5.0)

    def reply(request):
        now[0] += 6.0 if slow_headers else 2.0

        def drip():
            for _ in range(10):
                read_timeouts.append(request.extensions["timeout"]["read"])
                now[0] += 1.0
                yield b"a"

        return httpx.Response(206, headers={"Content-Range": "bytes 0-9/10"}, stream=Wire(drip()))

    with httpx.Client(transport=httpx.MockTransport(reply), timeout=4.0) as client:
        with pytest.raises(download.DownloadRangeError) as caught:
            download.fetch_preauthenticated(URL, size=10, http_client=client)
    assert caught.value.status == "range_failed"
    assert read_timeouts == ([] if slow_headers else [3.0, 2.0, 1.0])


def test_production_download_caps_each_blocking_socket_read(monkeypatch):
    import httpcore

    now = [0.0]
    read_timeouts = []
    monkeypatch.setattr(download.time, "monotonic", lambda: now[0])
    monkeypatch.setattr(download, "DOWNLOAD_TIMEOUT_SECONDS", 5.0)

    class Socket(httpcore.NetworkStream):
        def start_tls(self, *args, **kwargs):
            return self

        def write(self, *args, **kwargs):
            pass

        def read(self, max_bytes, timeout=None):
            read_timeouts.append(timeout)
            if len(read_timeouts) == 1:
                now[0] += 2.0
                return b"HTTP/1.1 206 Partial Content\r\nContent-Range: bytes 0-3/4\r\n"
            if len(read_timeouts) == 2:
                now[0] += 2.0
                return b"Content-Length: 4\r\n\r\na"
            if len(read_timeouts) == 3:
                now[0] += timeout
                raise httpcore.ReadTimeout()
            pytest.fail("late bytes must not be read")

        def close(self):
            pass

    monkeypatch.setattr(httpcore.SyncBackend, "connect_tcp", lambda *a, **k: Socket())
    with download.http_client_default() as client:
        with pytest.raises(download.DownloadRangeError) as caught:
            download.fetch_preauthenticated(URL, size=4, http_client=client)
    assert caught.value.status == "range_failed"
    assert read_timeouts == [5.0, 3.0, 1.0]


@pytest.mark.parametrize("behavior, commit, readback, expected, reads", [
    ("rename", {}, {"id": "old", "e_tag": "old"}, "unverified", 0),
    ("replace", {"id": "new"}, {"id": "new"}, "unverified", 0),
    ("replace", {"id": "new", "e_tag": "new-tag"}, {"id": "new"}, "unverified", 1),
    ("replace", {"id": "new", "c_tag": "new-tag"}, {"id": "new", "c_tag": "old-tag"}, "mismatched", 1),
    ("replace", {"id": "new", "e_tag": "new-tag"}, {"id": "other", "e_tag": "new-tag"}, "mismatched", 1),
    ("replace", {"id": "new", "c_tag": "new-tag"}, {"id": "new", "c_tag": "new-tag"}, "confirmed", 1),
])
def test_upload_reconciliation_pins_commit_identity_and_version(monkeypatch, behavior, commit, readback, expected, reads):
    from microsoft365.handlers import files
    from tests.test_handlers_files import (
        DRIVE, ITEM_ENCODED_PATH, SESSION_PARENT_LOOKUP, SESSION_POST_PATH, SHAREPOINT_UPLOAD,
        HandlerGraphAdapter, run,
    )

    committed = DriveItem(name="b.txt", size=1, **commit)
    observed = DriveItem(name="b.txt", size=1, **readback)
    adapter = HandlerGraphAdapter({
        ("GET", SESSION_PARENT_LOOKUP): DriveItem(id="parent"),
        ("POST", SESSION_POST_PATH): UploadSession(upload_url=URL),
        ("PUT", f"{ITEM_ENCODED_PATH}/content"): committed,
        ("GET", ITEM_ENCODED_PATH): observed,
        ("GET", f"/drives/{DRIVE}/items/new"): observed,
    })
    monkeypatch.setattr(files, "put_chunk_default", lambda *a: upload.ChunkOutcome(201, item=committed))
    result = run(SHAREPOINT_UPLOAD, {
        "action": "upload_files", "drive_id": DRIVE, "item_path": "a/b.txt",
        "content_base64": "eA==", "conflict_behavior": behavior,
    }, adapter)
    assert result["reconciliation"]["status"] == expected
    assert len(adapter.requests) == 1 + (behavior == "rename") + reads
    if reads:
        assert adapter.requests[-1].url.endswith("/items/new")
    if expected == "confirmed":
        assert set(result["reconciliation"]["compared"]) == {"size", "id", "name", "etag"}



def test_ambiguous_retry_uses_the_same_isolated_client(monkeypatch):
    seen = []
    clients = []
    real_client = httpx.Client

    def reply(request):
        seen.append(request.method)
        if seen == ["PUT"]:
            return httpx.Response(416)
        if request.method == "GET":
            return httpx.Response(200, json={"nextExpectedRanges": ["0-"]},
                                  headers={"Set-Cookie": "resume=nope"})
        assert "Cookie" not in request.headers
        return httpx.Response(201, json={"id": "committed"})

    def client(**kwargs):
        instance = real_client(transport=httpx.MockTransport(reply), **kwargs)
        clients.append(instance)
        return instance

    monkeypatch.setattr(httpx, "Client", client)
    assert _upload(1, cancel=lambda _: pytest.fail("must not cancel"))["item_id"] == "committed"
    assert seen == ["PUT", "GET", "PUT"]
    assert len(clients) == 1 and clients[0].is_closed


def test_lost_response_to_last_known_gap_is_also_an_uncertain_commit(monkeypatch):
    methods = []
    split = upload.CHUNK_SIZE_MULTIPLE

    def reply(request):
        methods.append(request.method)
        if len(methods) == 1:
            return httpx.Response(202, json={"nextExpectedRanges": [f"{split}-{2 * split - 1}"]})
        if len(methods) == 2:
            raise httpx.ReadError("lost response")
        return httpx.Response(404)

    _mock_http(monkeypatch, reply)
    cancelled = []
    with pytest.raises(upload.UploadSessionError) as caught:
        _upload(3 * split, cancel=cancelled.append)
    assert caught.value.status == "upload_commit_uncertain"
    assert methods == ["PUT", "PUT", "GET"]
    assert cancelled == []
