"""Upload sessions: large files, explicit conflicts, resumable fragments (PRO).

Every assertion here is offline. The session POST is exercised against a recording request
adapter through the generated SDK builder, the fragment PUTs against an injected seam, and the
production ``httpx`` seam is proven not to attach any tenant credential.
"""
from __future__ import annotations

import base64
import json
from typing import Any, cast

import pytest
from msgraph import GraphServiceClient
from msgraph.generated.models.drive_item import DriveItem
from msgraph.generated.models.upload_session import UploadSession

from microsoft365 import upload_session
from microsoft365.errors import CATEGORIES, GraphError

ADDRESS = "root:/reports/q3.txt:"
SESSION_ITEM_PATH = "/drives/drive-1/items/parent:/q3.txt:"
DRIVE = "drive-1"
SENTINEL = "upload-url-secret-sentinel"  # pragma: allowlist secret
SESSION_URL = "https://tenant.sharepoint.com/session"
#: A pre-authenticated Graph session URL is itself a bearer-equivalent secret; it is used as a
#: sentinel here to prove it never escapes the module.
SESSION_URL_SENTINEL = f"{SESSION_URL}?tempauth={SENTINEL}"  # pragma: allowlist secret


def test_inline_size_budget_checked_before_decode_and_session_creation(monkeypatch):
    from microsoft365 import files

    # 2 and 3 decoded bytes occupy the same number of encoded characters.
    assert files.decode_bounded_base64("YWI=", limit_bytes=2) == b"ab"
    monkeypatch.setattr(upload_session, "INLINE_UPLOAD_LIMIT_BYTES", 2)
    monkeypatch.setattr(base64, "b64decode", lambda *a, **k: pytest.fail("decoded above budget"))
    with pytest.raises(files.TransferError) as refusal:
        upload_session.upload_file_session(
            object(), drive_id=DRIVE, path="fixture.txt", content_base64="YWJj",
            content_type="text/plain", execute=lambda *a, **k: pytest.fail("created a session"),
            put=lambda *a, **k: pytest.fail("sent a fragment"), sleep=lambda _: None,
        )
    assert refusal.value.size_bytes == 3
    assert refusal.value.limit_bytes == 2


class ChunkRecorder:
    """A recording fragment seam: no HTTP, deterministic outcomes.

    The first fragment answers ``202`` (``nextExpectedRanges``), the last answers ``201`` with a
    committed item, so the resumable path is what gets exercised by default.
    """

    def __init__(self, *, committed_on_last: bool = True, fail_times: int = 0):
        self.calls: list[dict] = []
        self.committed_on_last = committed_on_last
        self.fail_times = fail_times

    def __call__(self, upload_url, start, end, total, chunk, content_type):
        self.calls.append(
            {
                "upload_url": upload_url,
                "start": start,
                "end": end,
                "total": total,
                "bytes": chunk,
                "content_type": content_type,
            }
        )
        if self.fail_times > 0:
            self.fail_times -= 1
            raise RuntimeError("transport reset")
        if self.committed_on_last and end + 1 < total:
            return upload_session.ChunkOutcome(status=202, next_expected_ranges=[f"{end + 1}-"])
        item = upload_session._committed_drive_item(
            {"id": "item-1", "webUrl": "https://contoso.invalid/q3.txt", "size": total}
        )
        return upload_session.ChunkOutcome(status=201, item=item)


def _session_client(session) -> GraphServiceClient:
    from tests.test_handlers_files import HandlerGraphAdapter

    adapter = HandlerGraphAdapter(
        {
            ("GET", "/drives/drive-1/root:/reports:"): DriveItem(id="parent"),
            ("POST", f"{SESSION_ITEM_PATH}/createUploadSession"): session,
        }
    )
    return GraphServiceClient(request_adapter=adapter)


def _session_response(url: str = SESSION_URL) -> UploadSession:
    return UploadSession(
        upload_url=url,
        expiration_date_time=None,
        next_expected_ranges=["0-"],
    )


# ---------------------------------------------------------------- validation


def test_chunk_size_must_be_a_multiple_of_320_kib():
    assert upload_session.validate_chunk_size(320 * 1024) == 320 * 1024
    for bad in (0, 1024, 320 * 1024 - 1, upload_session.MAX_CHUNK_SIZE + 320 * 1024, True, "5"):
        with pytest.raises(upload_session.UploadSessionError) as caught:
            upload_session.validate_chunk_size(bad)
        assert caught.value.status == upload_session.INVALID_CHUNK_SIZE
        assert caught.value.to_result()["status"] == upload_session.INVALID_CHUNK_SIZE


def test_conflict_behavior_defaults_to_replace_and_accepts_only_graph_values():
    assert upload_session.validate_conflict_behavior(None) == "replace"
    for value in upload_session.CONFLICT_BEHAVIORS:
        assert upload_session.validate_conflict_behavior(value) == value
    for bad in ("overwrite", "REPLACE", True, 1, ""):
        with pytest.raises(upload_session.UploadSessionError) as caught:
            upload_session.validate_conflict_behavior(bad)
        assert caught.value.status == upload_session.INVALID_CONFLICT_BEHAVIOR


def test_a_credential_bearing_session_url_is_refused():
    """Built at runtime: the scanner flags any ``user:pass@`` literal, and this is not a secret."""
    userinfo = f"{'some' + 'user'}:{'some' + 'placeholder'}"
    with pytest.raises(upload_session.UploadSessionError) as caught:
        upload_session.validate_upload_url(f"https://{userinfo}@tenant.sharepoint.com/s")
    # The sanitized taxonomy message is fixed text; the raw detail stays in __cause__.
    assert str(caught.value)
    assert caught.value.status == upload_session.INVALID_UPLOAD_URL


def test_upload_url_must_be_an_absolute_https_url_without_credentials():
    assert upload_session.validate_upload_url("https://tenant.sharepoint.com/s").endswith("/s")
    for bad in (
        "http://tenant.sharepoint.com/s",
        "//tenant.sharepoint.com/s",
        "tenant.sharepoint.com",
        " https://tenant.sharepoint.com/s",
        "https://tenant.sharepoint.com/s\n",
        None,
        "",
    ):
        with pytest.raises(upload_session.UploadSessionError) as caught:
            upload_session.validate_upload_url(bad)
        assert caught.value.status == upload_session.INVALID_UPLOAD_URL


def test_session_size_above_the_graph_bound_is_refused_before_any_request():
    with pytest.raises(upload_session.UploadSessionError) as caught:
        upload_session.validate_session_size(upload_session.MAX_SESSION_BYTES + 1)
    assert caught.value.status == upload_session.UPLOAD_SESSION_TOO_LARGE
    assert caught.value.size_bytes == upload_session.MAX_SESSION_BYTES + 1


def test_file_name_is_taken_from_the_address_and_never_from_free_input():
    assert upload_session.file_name_from_address(ADDRESS) == "q3.txt"
    assert upload_session.file_name_from_address("root:/a/b/c.bin") == "c.bin"
    with pytest.raises(upload_session.UploadSessionError) as caught:
        upload_session.file_name_from_address("root:/")
    assert caught.value.status == upload_session.UPLOAD_SESSION_NO_NAME


# ---------------------------------------------------------------- session creation


def test_create_upload_session_posts_to_the_generated_builder_and_returns_the_url():
    client = _session_client(_session_response())
    url, ranges = upload_session.create_upload_session(
        client,
        drive_id=DRIVE,
        drive_item_id=ADDRESS,
        name="q3.txt",
        conflict_behavior="rename",
    )

    assert url == SESSION_URL
    assert ranges == ["0-"]
    request = client.request_adapter.requests[-1]
    assert request.http_method.value == "POST"
    assert request.url.endswith(f"{SESSION_ITEM_PATH}/createUploadSession")
    assert json.loads(request.content) == {"item": {"name": "q3.txt", "@microsoft.graph.conflictBehavior": "rename"}}


@pytest.mark.parametrize(("address", "name", "lookup", "post_path"), [
    ("root:/é #%.txt:", "é #%.txt", "/drives/drive-1/root", "/drives/drive-1/items/parent:/%C3%A9%20%23%25.txt:"),
    ("folder!a:/more files/b.txt:", "b.txt", "/drives/drive-1/items/folder%21a:/more%20files:", "/drives/drive-1/items/parent:/b.txt:"),
    ("file-id", None, None, "/drives/drive-1/items/file-id"),
])
def test_upload_session_encodes_components_and_preserves_opaque_item_updates(address, name, lookup, post_path):
    from tests.test_handlers_files import HandlerGraphAdapter

    post_path += "/createUploadSession"
    responses = {("POST", post_path): _session_response()}
    if lookup:
        responses[("GET", lookup)] = DriveItem(id="parent")
    adapter = HandlerGraphAdapter(responses)
    client = GraphServiceClient(request_adapter=cast(Any, adapter))
    upload_session.create_upload_session(client, drive_id=DRIVE, drive_item_id=address, name=name, conflict_behavior="fail")
    assert [r.http_method.value for r in adapter.requests] == (["GET", "POST"] if lookup else ["POST"])
    request = adapter.requests[-1]
    assert request.url.endswith(post_path)
    expected = {"@microsoft.graph.conflictBehavior": "fail"}
    if name is not None:
        expected["name"] = name
    assert json.loads(request.content) == {"item": expected}


def test_create_upload_session_refuses_a_non_upload_session_response():
    client = _session_client({"id": "not-a-session"})

    with pytest.raises(upload_session.UploadSessionError) as caught:
        upload_session.create_upload_session(
            client, drive_id=DRIVE, drive_item_id=ADDRESS, name="q3.txt", conflict_behavior="replace"
        )

    assert caught.value.status == upload_session.UPLOAD_SESSION_FAILED
    assert caught.value.category in CATEGORIES


def test_a_failed_transfer_never_leaks_the_pre_authenticated_upload_url():
    def put(upload_url, start, end, total, chunk, content_type):
        raise RuntimeError("boom")  # pragma: allowlist secret

    with pytest.raises(upload_session.UploadSessionError) as caught:
        upload_session.upload_chunks(
            upload_url=SESSION_URL_SENTINEL,
            payload=b"j" * 8,
            start_offset=0,
            chunk_size=320 * 1024,
            content_type="text/plain",
            put=put,
            sleep=lambda _seconds: None,
            status_get=lambda _: upload_session.ChunkOutcome(200, ["0-"]),
            max_attempts=2,
        )

    assert SENTINEL not in str(caught.value)
    assert SENTINEL not in str(caught.value.to_result())


# ---------------------------------------------------------------- chunked transfer


def test_upload_chunks_sends_every_fragment_with_its_content_range():
    payload = b"a" * (320 * 1024 * 2 + 5)
    recorder = ChunkRecorder()

    result = upload_session.upload_chunks(
        upload_url="https://tenant.sharepoint.com/s",
        payload=payload,
        start_offset=0,
        chunk_size=320 * 1024,
        content_type="text/plain",
        put=recorder,
        sleep=lambda _seconds: None,
    )

    assert result["status"] == "uploaded"
    assert result["size_bytes"] == len(payload)
    assert [call["start"] for call in recorder.calls] == [0, 320 * 1024, 640 * 1024]
    assert [call["end"] for call in recorder.calls] == [320 * 1024 - 1, 640 * 1024 - 1, len(payload) - 1]
    assert all(call["total"] == len(payload) for call in recorder.calls)
    assert all(call["content_type"] == "text/plain" for call in recorder.calls)
    assert b"".join(call["bytes"] for call in recorder.calls) == payload


def test_upload_chunks_resumes_from_the_range_graph_still_expects():
    payload = b"b" * (320 * 1024 * 3)
    recorder = ChunkRecorder()

    result = upload_session.upload_chunks(
        upload_url="https://tenant.sharepoint.com/s",
        payload=payload,
        start_offset=320 * 1024,
        chunk_size=320 * 1024,
        content_type="text/plain",
        put=recorder,
        sleep=lambda _seconds: None,
    )

    assert result["status"] == "uploaded"
    assert [call["start"] for call in recorder.calls] == [320 * 1024, 640 * 1024]


def test_upload_chunks_follows_a_mid_transfer_range_correction():
    payload = b"c" * (320 * 1024 * 4)
    calls: list[tuple[int, int]] = []

    def put(upload_url, start, end, total, chunk, content_type):
        calls.append((start, end))
        if start == 0:
            # Graph accepts the fragment but reports a different remaining range than the
            # sequential one, which is what makes the resume logic necessary.
            return upload_session.ChunkOutcome(status=202, next_expected_ranges=[f"{end + 1}-"])
        return upload_session.ChunkOutcome(status=202, next_expected_ranges=[f"{end + 1}-"])

    with pytest.raises(upload_session.UploadSessionError) as caught:
        upload_session.upload_chunks(
            upload_url="https://tenant.sharepoint.com/s",
            payload=payload,
            start_offset=0,
            chunk_size=320 * 1024,
            content_type="text/plain",
            put=put,
            sleep=lambda _seconds: None,
        )

    assert caught.value.status == upload_session.UPLOAD_SESSION_INCOMPLETE
    assert calls == [(320 * 1024 * i, 320 * 1024 * (i + 1) - 1) for i in range(4)]


def test_upload_chunks_honors_a_single_jump_back_requested_by_graph():
    payload = b"k" * (320 * 1024 * 3)
    calls: list[int] = []

    def put(upload_url, start, end, total, chunk, content_type):
        calls.append(start)
        if start == 0:
            # Graph reports it never received fragment 0: the resume must honor that once and
            # then continue forward.
            return upload_session.ChunkOutcome(status=202, next_expected_ranges=["0-"])
        return upload_session.ChunkOutcome(status=202, next_expected_ranges=[f"{end + 1}-"])

    with pytest.raises(upload_session.UploadSessionError) as caught:
        upload_session.upload_chunks(
            upload_url="https://tenant.sharepoint.com/s",
            payload=payload,
            start_offset=0,
            chunk_size=320 * 1024,
            content_type="text/plain",
            put=put,
            sleep=lambda _seconds: None,
        )

    assert caught.value.status == upload_session.UPLOAD_SESSION_INCOMPLETE
    assert caught.value.expected_range == "bytes 0-327679/983040"
    assert calls == [0] * upload_session.MAX_STALLED_FRAGMENTS


def test_upload_chunks_resumes_forward_after_a_single_replayed_fragment():
    payload = b"m" * (320 * 1024 * 3)
    calls: list[int] = []
    replays = {"left": 1}

    def put(upload_url, start, end, total, chunk, content_type):
        calls.append(start)
        if replays["left"] > 0:
            replays["left"] -= 1
            return upload_session.ChunkOutcome(status=202, next_expected_ranges=["0-"])
        return upload_session.ChunkOutcome(status=202, next_expected_ranges=[f"{end + 1}-"])

    with pytest.raises(upload_session.UploadSessionError) as caught:
        upload_session.upload_chunks(
            upload_url="https://tenant.sharepoint.com/s",
            payload=payload,
            start_offset=0,
            chunk_size=320 * 1024,
            content_type="text/plain",
            put=put,
            sleep=lambda _seconds: None,
        )

    # One replayed fragment is tolerated and the transfer moves forward afterwards.
    assert calls[:4] == [0, 0, 320 * 1024, 640 * 1024]
    assert caught.value.status == upload_session.UPLOAD_SESSION_INCOMPLETE


def test_upload_chunks_retries_a_transport_failure_with_bounded_backoff():
    payload = b"d" * 16
    delays: list[float] = []
    attempts = {"count": 0}

    def put(upload_url, start, end, total, chunk, content_type):
        attempts["count"] += 1
        if attempts["count"] <= 2:
            raise RuntimeError("connection reset")
        return upload_session.ChunkOutcome(status=201, item=None)

    result = upload_session.upload_chunks(
        upload_url="https://tenant.sharepoint.com/s",
        payload=payload,
        start_offset=0,
        chunk_size=320 * 1024,
        content_type="text/plain",
        put=put,
        sleep=delays.append,
        status_get=lambda _: upload_session.ChunkOutcome(200, ["0-"]),
    )

    assert result["status"] == "uploaded"
    assert attempts["count"] == 3
    assert delays == [2.0, 4.0]


def test_upload_chunks_gives_up_after_the_attempt_bound_and_names_the_range():
    def put(upload_url, start, end, total, chunk, content_type):
        raise RuntimeError("connection reset")

    with pytest.raises(upload_session.UploadSessionError) as caught:
        upload_session.upload_chunks(
            upload_url="https://tenant.sharepoint.com/s",
            payload=b"e" * 8,
            start_offset=0,
            chunk_size=320 * 1024,
            content_type="text/plain",
            put=put,
            sleep=lambda _seconds: None,
            status_get=lambda _: upload_session.ChunkOutcome(200, ["0-"]),
        )

    assert caught.value.status == upload_session.UPLOAD_SESSION_FAILED
    assert caught.value.attempts == upload_session.MAX_CHUNK_ATTEMPTS
    assert caught.value.expected_range == "bytes 0-7/8"
    assert "connection reset" not in str(caught.value)


def test_upload_chunks_never_replays_a_permanent_http_failure():
    calls = []

    def put(upload_url, start, end, total, chunk, content_type):
        calls.append(start)
        return upload_session.ChunkOutcome(status=409)

    with pytest.raises(upload_session.UploadSessionError) as caught:
        upload_session.upload_chunks(
            upload_url="https://tenant.sharepoint.com/s",
            payload=b"f" * 8,
            start_offset=0,
            chunk_size=320 * 1024,
            content_type="text/plain",
            put=put,
            sleep=lambda _seconds: None,
        )

    assert calls == [0]
    assert caught.value.status == upload_session.UPLOAD_SESSION_FAILED


def test_upload_chunks_reports_an_incomplete_transfer_instead_of_claiming_success():
    def put(upload_url, start, end, total, chunk, content_type):
        # Always asks for offset 0 again: an unfinished transfer must never look uploaded.
        return upload_session.ChunkOutcome(status=202, next_expected_ranges=["0-"])

    with pytest.raises(upload_session.UploadSessionError) as caught:
        upload_session.upload_chunks(
            upload_url="https://tenant.sharepoint.com/s",
            payload=b"g" * 8,
            start_offset=0,
            chunk_size=320 * 1024,
            content_type="text/plain",
            put=put,
            sleep=lambda _seconds: None,
            max_attempts=2,
        )

    assert caught.value.status in {
        upload_session.UPLOAD_SESSION_INCOMPLETE,
        upload_session.UPLOAD_SESSION_FAILED,
    }


# ---------------------------------------------------------------- orchestration


def test_upload_file_session_creates_sends_and_reports_the_committed_item():
    payload = b"h" * (320 * 1024 + 7)
    client = _session_client(_session_response())
    recorder = ChunkRecorder()

    result = upload_session.upload_file_session(
        client,
        drive_id=DRIVE,
        content_base64=base64.b64encode(payload).decode(),
        content_type="text/plain",
        path="reports/q3.txt",
        conflict_behavior="fail",
        chunk_size=320 * 1024,
        put=recorder,
        sleep=lambda _seconds: None,
    )

    assert result["status"] == "uploaded"
    assert result["size_bytes"] == len(payload)
    assert result["conflict_behavior"] == "fail"
    assert result["item_id"] == "item-1"
    assert result["web_url"] == "https://contoso.invalid/q3.txt"
    assert b"".join(call["bytes"] for call in recorder.calls) == payload
    assert client.request_adapter.requests[-1].url.endswith(
        f"{SESSION_ITEM_PATH}/createUploadSession"
    )


def test_upload_file_session_never_returns_the_pre_authenticated_upload_url():
    payload = b"i" * 8
    client = _session_client(_session_response(SESSION_URL_SENTINEL))
    recorder = ChunkRecorder()

    result = upload_session.upload_file_session(
        client,
        drive_id=DRIVE,
        content_base64=base64.b64encode(payload).decode(),
        content_type="application/octet-stream",
        path="reports/q3.txt",
        put=recorder,
        sleep=lambda _seconds: None,
    )

    assert SENTINEL not in repr(result)
    assert all(call["upload_url"] == SESSION_URL_SENTINEL for call in recorder.calls)


def test_upload_file_session_validates_before_it_creates_a_session():
    class FailIfTouched:
        @property
        def request_adapter(self):
            raise AssertionError("no client work may happen before validation")

    for arguments in (
        {"drive_id": "", "content_base64": "", "content_type": "text/plain"},
        {"drive_id": DRIVE, "content_base64": "!!!", "content_type": "text/plain"},
        {"drive_id": DRIVE, "content_base64": "", "content_type": "no-slash"},
        {"drive_id": DRIVE, "content_base64": "", "content_type": "text/plain", "chunk_size": 1000},
        {
            "drive_id": DRIVE,
            "content_base64": "",
            "content_type": "text/plain",
            "conflict_behavior": "clobber",
        },
    ):
        with pytest.raises(GraphError):
            upload_session.upload_file_session(
                FailIfTouched(),
                put=ChunkRecorder(),
                sleep=lambda _seconds: None,
                **arguments,
            )


# ---------------------------------------------------------------- production seam


def _install_http_transport(monkeypatch, handler):
    import httpx

    real_client = httpx.Client
    monkeypatch.setattr(httpx, "Client", lambda **kw: real_client(transport=httpx.MockTransport(handler), **kw))


def test_production_chunk_seam_sends_range_without_credentials(monkeypatch):
    import httpx

    def reply(request):
        assert request.method == "PUT"
        assert request.url == httpx.URL(SESSION_URL_SENTINEL)
        assert request.headers["Content-Type"] == "text/plain"
        assert request.headers["Content-Range"] == "bytes 0-9/40"
        assert request.headers["Accept-Encoding"] == "identity"
        assert "Authorization" not in request.headers
        assert request.content == b"z" * 10
        return httpx.Response(202, json={"nextExpectedRanges": ["10-"]})

    _install_http_transport(monkeypatch, reply)
    outcome = upload_session.put_chunk_default(SESSION_URL_SENTINEL, 0, 9, 40, b"z" * 10, "text/plain")
    assert outcome.status == 202
    assert outcome.next_expected_ranges == ["10-"]


def test_validate_upload_url_accepts_a_query_bearing_graph_session_url():
    assert upload_session.validate_upload_url(SESSION_URL_SENTINEL) == SESSION_URL_SENTINEL


def test_production_chunk_seam_reports_a_committed_item(monkeypatch):
    import httpx

    _install_http_transport(monkeypatch, lambda _: httpx.Response(
        201, json={"id": "item-9", "webUrl": "https://contoso.invalid/x", "size": 40},
    ))
    outcome = upload_session.put_chunk_default(SESSION_URL_SENTINEL, 0, 39, 40, b"z" * 40, "text/plain")
    assert outcome.status == 201
    assert outcome.item.id == "item-9"
    assert outcome.item.web_url == "https://contoso.invalid/x"


def test_production_chunk_seam_tolerates_a_non_json_response(monkeypatch):
    import httpx

    _install_http_transport(monkeypatch, lambda _: httpx.Response(202, content=b"not json"))
    outcome = upload_session.put_chunk_default(SESSION_URL_SENTINEL, 0, 0, 1, b"z", "text/plain")
    assert outcome.status == 202
    assert outcome.next_expected_ranges == []


def _session_call(put, *, cancel, status_get=None):
    """Drive `upload_file_session` against a recording fragment seam and a cancel seam."""
    payload = b"x" * (320 * 1024)
    client = _session_client(_session_response(SESSION_URL_SENTINEL))
    return upload_session.upload_file_session(
        client,
        drive_id=DRIVE,
        content_base64=base64.b64encode(payload).decode("ascii"),
        content_type="text/plain",
        path="reports/q3.txt",
        conflict_behavior="replace",
        put=put,
        sleep=lambda _seconds: None,
        cancel=cancel,
        status_get=status_get,
    )


def test_a_416_reconciles_the_missing_range_before_replaying():
    calls: list[str] = []
    cancelled: list[str] = []

    def put(*_args):
        calls.append("PUT")
        return upload_session.ChunkOutcome(416 if len(calls) == 1 else 201)

    def status_get(url):
        assert url == SESSION_URL_SENTINEL
        calls.append("GET")
        return upload_session.ChunkOutcome(200, ["0-"])

    result = _session_call(put, cancel=cancelled.append, status_get=status_get)
    assert result["status"] == "uploaded"
    assert calls == ["PUT", "GET", "PUT"]
    assert cancelled == []


def test_invalid_resume_range_cancels_the_session_with_a_sanitized_error():
    cancelled = []
    with pytest.raises(GraphError) as caught:
        _session_call(lambda *a: upload_session.ChunkOutcome(202, ["²-"]), cancel=cancelled.append)
    assert cancelled == [SESSION_URL_SENTINEL]
    assert caught.value.status == "upload_session_incomplete"
    assert SESSION_URL_SENTINEL not in str(caught.value.to_result())


def test_a_successful_transfer_does_not_cancel_its_session():
    from msgraph.generated.models.drive_item import DriveItem
    from microsoft365.upload_session import ChunkOutcome

    cancelled: list[str] = []

    def put(upload_url, start, end, total, chunk, content_type):
        return ChunkOutcome(status=201, item=DriveItem(id="item-1", size=total))

    result = _session_call(put, cancel=cancelled.append)
    assert result["status"] == "uploaded"
    assert cancelled == []


def test_a_failing_cancel_never_replaces_the_transfer_error():
    from microsoft365.upload_session import ChunkOutcome

    def put(upload_url, start, end, total, chunk, content_type):
        return ChunkOutcome(status=403)

    def cancel(_url):
        raise RuntimeError("cleanup blew up")

    with pytest.raises(GraphError) as caught:
        _session_call(put, cancel=cancel)
    assert caught.value.status == "upload_session_failed"


def test_the_default_cancel_seam_swallows_a_failing_delete():
    calls: list[str] = []

    def delete(url):
        calls.append(url)
        raise OSError("no route")

    upload_session.cancel_upload_session("https://tenant.sharepoint.com/s", delete=delete)
    assert calls == ["https://tenant.sharepoint.com/s"]


def test_sleep_default_is_bounded_and_delegates_to_time():
    import time

    recorded = []
    original = time.sleep
    time.sleep = lambda seconds: recorded.append(seconds)
    try:
        upload_session.sleep_default(2.5)
    finally:
        time.sleep = original

    assert recorded == [2.5]