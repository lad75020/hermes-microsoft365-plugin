"""SharePoint and OneDrive handlers: search, read, download_files and upload_files (WP7).

The same rules as the Outlook and Calendar modules apply: each request is built on the
generated SDK builders from the declared arguments and pinned against the verified
request-information contract of the operation (``microsoft365/sdk_contract.py``; see
``tests/test_handlers_files.py``). No URL is assembled by hand and no secret is read here.

Action-specific rules this module owns (what the shared argument contract cannot express)
---------------------------------------------------------------------------------------
* ``sharepoint.search`` scopes a search by one container at most. With no container it
  searches **sites** (``GET /sites?$search=…``); with ``drive_id`` it searches that drive
  (``GET /drives/{drive_id}/search(q='…')``); with ``site_id`` it resolves the site to its
  default document library first (``GET /sites/{site_id}/drive``) and then searches the
  resolved drive. ``onedrive.search`` is drive-scoped only: a ``site_id`` is refused (OneDrive
  is not site-scoped) and a search without ``drive_id`` is refused (there is no tenant-wide
  drive search in application mode).
* ``read`` addresses one drive item by an opaque ``item_id`` or a validated relative
  ``item_path``, through ``microsoft365.files.drive_item_address`` — the generated builder
  renders the path and percent-encodes it, never this module.
* ``download_files``/``upload_files`` go through the bounded ``microsoft365/files.py``/
  ``microsoft365/download_range.py`` transfer. Downloads at or under
  ``download_range.SMALL_DOWNLOAD_BUDGET_BYTES`` (2 MiB) are fetched through a real
  bounded-streaming transport (preauthenticated URL, separate unauthenticated client, strict
  byte budget enforced during the read, pre/post metadata pinned by id+eTag); anything larger
  still fails closed (``download_range_not_implemented``) until a bounded host artifact sink
  exists to carry a larger file without fully buffering it. Uploads enforce the 10 MiB
  simple-transfer bound before allocation, with the content type of a download read from
  authenticated metadata only, and an upload whose size exceeds the simple-transfer bound is
  *not* refused -- it is routed through the resumable upload session in
  ``microsoft365/upload_session.py``, which is also what carries the explicit
  ``conflict_behavior`` (``replace``/``rename``/``fail``) a simple ``PUT /content`` cannot honor.

The six reads and two uploads are executable in supported authentication modes and
contract-pinned by offline tests. Upload dispatch requires host approval; binding that
approval to the final arguments remains a host responsibility. Live tenant behavior is
not verified.
"""
from __future__ import annotations

from typing import Mapping

from ..execution import execute_request
from ..download_range import download_file_auto
from ..files import drive_item_address
from ..reconciliation import reconcile_drive_item
from ..paging import paginate
from ..upload_session import (
    DEFAULT_CHUNK_SIZE,
    put_chunk_default,
    sleep_default,
    upload_file_auto,
    validate_conflict_behavior,
)
from . import (
    HandlerContext,
    collection_payload,
    handler,
    identifier,
    item_budget,
    open_graph_client,
    refuse,
    select,
    success_payload,
    typed_configuration,
)

SHAREPOINT_SEARCH = "sharepoint.search"
SHAREPOINT_READ = "sharepoint.read"
SHAREPOINT_DOWNLOAD = "sharepoint.download_files"
SHAREPOINT_UPLOAD = "sharepoint.upload_files"
ONEDRIVE_SEARCH = "onedrive.search"
ONEDRIVE_READ = "onedrive.read"
ONEDRIVE_DOWNLOAD = "onedrive.download_files"
ONEDRIVE_UPLOAD = "onedrive.upload_files"

#: The media type of an upload whose caller did not declare one. A simple ``PUT /content``
#: with a byte body has this as its natural, standard type.
DEFAULT_UPLOAD_CONTENT_TYPE = "application/octet-stream"

#: OData doubles a single quote inside a literal; the generated ``search_with_q`` path segment
#: then percent-encodes it. Matches ``microsoft365.sdk_contract`` (WP1).
_ODATA_ESCAPE = "'", "''"


def _required_query(arguments: Mapping, *, key: str) -> str:
    value = arguments.get("query")
    if not isinstance(value, str) or not value.strip():
        refuse("validation_error", f"{key}: query must be a non-blank search string")
    return value


def _drive_search(client, adapter, key: str, drive_id: str, query: str, limit: int) -> dict:
    escaped = query.replace(*_ODATA_ESCAPE)
    builder = client.drives.by_drive_id(drive_id).search_with_q(escaped)
    configuration = typed_configuration(builder, top=limit)
    paged = paginate(builder, adapter=adapter, limit=limit, configuration=configuration)
    return collection_payload(key, paged)


def _sites_search(client, adapter, key: str, query: str, limit: int) -> dict:
    builder = client.sites
    configuration = typed_configuration(builder, search=query, top=limit)
    paged = paginate(builder, adapter=adapter, limit=limit, configuration=configuration)
    return collection_payload(key, paged)


def _site_drive_search(client, adapter, key: str, site_id: str, query: str, limit: int) -> dict:
    drive = execute_request(client.sites.by_site_id(site_id).drive, method="GET", adapter=adapter)
    resolved = getattr(drive, "id", None)
    if not isinstance(resolved, str) or not resolved.strip():
        refuse("service_error", f"{key}: the site did not resolve to a drive with an id")
    return _drive_search(client, adapter, key, resolved, query, limit)


def _search(arguments: Mapping, context: HandlerContext, *, key: str, site_scoped: bool) -> dict:
    query = _required_query(arguments, key=key)
    drive_id = arguments.get("drive_id")
    site_id = arguments.get("site_id")
    if drive_id is not None and site_id is not None:
        # Re-checked here (the shared argument contract refuses it too): two containers would
        # mean two different searches and only one of them would be sent.
        refuse("validation_error", f"{key}: scope the search by drive_id or site_id, not both")
    limit = item_budget(arguments, operation=key)

    if drive_id is not None:
        resolved_drive = identifier(arguments, "drive_id", operation=key)
        client, adapter = open_graph_client(context)
        return _drive_search(client, adapter, key, resolved_drive, query, limit)
    if site_id is not None:
        if not site_scoped:
            refuse("validation_error", f"{key}: OneDrive is not site-scoped, so site_id is refused")
        resolved_site = identifier(arguments, "site_id", operation=key)
        client, adapter = open_graph_client(context)
        return _site_drive_search(client, adapter, key, resolved_site, query, limit)
    if not site_scoped:
        # OneDrive has no tenant-wide search: a drive is required to scope the search.
        refuse("validation_error", f"{key}: onedrive search requires drive_id to scope the search")
    client, adapter = open_graph_client(context)
    return _sites_search(client, adapter, key, query, limit)


@handler("sharepoint", "search")
def sharepoint_search(arguments: Mapping, context: HandlerContext) -> dict:
    """Search SharePoint sites, or one site's/drive's contents when scoped."""
    return _search(arguments, context, key=SHAREPOINT_SEARCH, site_scoped=True)


@handler("onedrive", "search")
def onedrive_search(arguments: Mapping, context: HandlerContext) -> dict:
    """Search one drive's contents, scoped by ``drive_id``."""
    return _search(arguments, context, key=ONEDRIVE_SEARCH, site_scoped=False)


# ---------------------------------------------------------------- reads


def _drive_read(arguments: Mapping, context: HandlerContext, *, key: str) -> dict:
    drive_id = identifier(arguments, "drive_id", operation=key)
    # Addressing is validated before the client exists (defence in depth); the transfer layer
    # re-validates it. Exactly one of item_id/item_path must be supplied.
    drive_item_address(drive_item_id=arguments.get("item_id"), path=arguments.get("item_path"))
    fields = select(arguments, operation=key)

    client, adapter = open_graph_client(context)
    builder = client.drives.by_drive_id(drive_id).items.by_drive_item_id(
        drive_item_address(drive_item_id=arguments.get("item_id"), path=arguments.get("item_path"))
    )
    configuration = typed_configuration(builder, select=fields)
    response = execute_request(builder, method="GET", configuration=configuration, adapter=adapter)
    return success_payload(key, response)


@handler("sharepoint", "read")
def sharepoint_read(arguments: Mapping, context: HandlerContext) -> dict:
    """Read one SharePoint drive item by id or by validated relative path."""
    return _drive_read(arguments, context, key=SHAREPOINT_READ)


@handler("onedrive", "read")
def onedrive_read(arguments: Mapping, context: HandlerContext) -> dict:
    """Read one OneDrive drive item by id or by validated relative path."""
    return _drive_read(arguments, context, key=ONEDRIVE_READ)


# ---------------------------------------------------------------- transfers


def _drive_download(arguments: Mapping, context: HandlerContext, *, key: str) -> dict:
    drive_id = identifier(arguments, "drive_id", operation=key)
    drive_item_address(drive_item_id=arguments.get("item_id"), path=arguments.get("item_path"))

    client, _adapter = open_graph_client(context)
    # Small files (<= download_range.SMALL_DOWNLOAD_BUDGET_BYTES) are fetched through the
    # bounded-streaming preauthenticated-URL transport, with the final result re-verified
    # against freshly re-read metadata. Anything larger still fails closed with
    # ``download_range_not_implemented``: there is no bounded host artifact sink yet to carry
    # a larger file without fully buffering it.
    result = download_file_auto(
        client,
        drive_id=drive_id,
        drive_item_id=arguments.get("item_id"),
        path=arguments.get("item_path"),
    )
    return success_payload(key, result)


@handler("sharepoint", "download_files")
def sharepoint_download_files(arguments: Mapping, context: HandlerContext) -> dict:
    """Download the exact bytes of one SharePoint file, bounded before allocation."""
    return _drive_download(arguments, context, key=SHAREPOINT_DOWNLOAD)


@handler("onedrive", "download_files")
def onedrive_download_files(arguments: Mapping, context: HandlerContext) -> dict:
    """Download the exact bytes of one OneDrive file, bounded before allocation."""
    return _drive_download(arguments, context, key=ONEDRIVE_DOWNLOAD)


def _upload_strategy(arguments: Mapping, *, key: str) -> str:
    """Resolve the upload strategy from the caller's conflict request.

    ``conflict_behavior`` is the definitive name: ``replace`` keeps the historical simple-PUT
    behavior (also selected by the legacy ``overwrite=True``), ``fail`` and ``rename`` require
    the upload session because a simple ``PUT /content`` cannot express them.
    """
    legacy = arguments.get("overwrite")
    behavior = arguments.get("conflict_behavior")
    if legacy is not None and behavior is not None:
        # Refused rather than letting one silently outrank the other: the caller stated two
        # different intents and whichever won would be a surprise.
        refuse(
            "validation_error",
            f"{key}: pass conflict_behavior or the deprecated overwrite, not both",
        )
    if legacy is not None:
        if type(legacy) is not bool:
            refuse("validation_error", f"{key}: overwrite must be a boolean")
        behavior = "replace" if legacy else "fail"
    if behavior is None:
        return "replace"
    return validate_conflict_behavior(behavior)


def _drive_upload(arguments: Mapping, context: HandlerContext, *, key: str) -> dict:
    drive_id = identifier(arguments, "drive_id", operation=key)
    drive_item_address(drive_item_id=arguments.get("item_id"), path=arguments.get("item_path"))
    behavior = _upload_strategy(arguments, key=key)
    content_base64 = arguments.get("content_base64")
    content_type = arguments.get("content_type") or DEFAULT_UPLOAD_CONTENT_TYPE
    chunk_size = arguments.get("chunk_size")

    client, _adapter = open_graph_client(context)
    result = upload_file_auto(
        client,
        drive_id=drive_id,
        content_base64=content_base64,
        content_type=content_type,
        drive_item_id=arguments.get("item_id"),
        path=arguments.get("item_path"),
        conflict_behavior=behavior,
        chunk_size=DEFAULT_CHUNK_SIZE if chunk_size is None else chunk_size,
        put=put_chunk_default,
        sleep=sleep_default,
    )

    # A 2xx means the request was accepted, not that the bytes are there. The write is
    # confirmed against the server's own state before this payload claims success; a caller
    # that must skip the extra read can say so explicitly.
    payload = success_payload(key, result)
    if arguments.get("verify") is False:
        payload["reconciliation"] = {"status": "skipped", "compared": []}
        return payload

    path = arguments.get("item_path")
    declared = result.get("size_bytes")
    # Only the exact id from the write receipt can identify a renamed item. Even for a
    # replace, the requested path and byte count alone do not identify the written version.
    verdict = reconcile_drive_item(
        client,
        drive_id=drive_id,
        expected_size=declared if type(declared) is int else None,
        expected_name=_declared_file_name(path) if behavior != "rename" else None,
        expected_id=result.get("item_id"),
        expected_etag={name: result.get(name) for name in ("e_tag", "c_tag")},
        require_commit_version=True,
    )
    payload["reconciliation"] = verdict.to_result()
    return payload


def _declared_file_name(path) -> str | None:
    """The name the caller asked for, from the same relative path the write addressed.

    Only a path-shaped request names its own target; an upload addressed by an opaque
    ``item_id`` declares no name, and reconciliation then checks what it can (the size and the
    tag) rather than inventing one.
    """
    if not isinstance(path, str) or not path:
        return None
    return path.rstrip("/").rpartition("/")[2] or None


@handler("sharepoint", "upload_files")
def sharepoint_upload_files(arguments: Mapping, context: HandlerContext) -> dict:
    """Upload base64 content as the exact bytes of one SharePoint file."""
    return _drive_upload(arguments, context, key=SHAREPOINT_UPLOAD)


@handler("onedrive", "upload_files")
def onedrive_upload_files(arguments: Mapping, context: HandlerContext) -> dict:
    """Upload base64 content as the exact bytes of one OneDrive file."""
    return _drive_upload(arguments, context, key=ONEDRIVE_UPLOAD)
