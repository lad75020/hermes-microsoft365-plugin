"""Read-only site discovery and SharePoint list data."""
from __future__ import annotations

from typing import Mapping

from ..execution import execute_request
from ..paging import paginate
from ..sdk_contract import sharepoint_fields_expansion, sharepoint_read_builder
from ..validation import validate_arguments
from . import (
    HandlerContext,
    collection_payload,
    handler,
    item_budget,
    open_graph_client,
    success_payload,
    typed_configuration,
)


def _read(action: str, arguments: Mapping, context: HandlerContext) -> dict:
    key = f"sharepoint.{action}"
    validate_arguments(key, context.settings.authentication_mode, arguments)
    limit = item_budget(arguments, operation=key)
    client, adapter = open_graph_client(context)
    builder = sharepoint_read_builder(client, action, arguments)

    if action == "list_sites":
        configuration = typed_configuration(builder, search=arguments.get("query"))
    elif action in {"list_items", "get_item"}:
        configuration = typed_configuration(
            builder, expand=sharepoint_fields_expansion(arguments.get("select")),
            filter=arguments.get("filter"),
        )
    else:
        configuration = None

    if action == "get_item":
        return success_payload(
            key, execute_request(builder, method="GET", adapter=adapter, configuration=configuration),
        )
    # Kiota escapes the commas in a composite site ID. Graph continuations can
    # spell those same delimiters literally while keeping the same collection path.
    first_url = builder.to_get_request_information().url
    expected_paths = (first_url, first_url.replace("%2C", ","))
    return collection_payload(
        key,
        paginate(
            builder, adapter=adapter, limit=limit, configuration=configuration,
            expected_paths=expected_paths,
        ),
    )


@handler("sharepoint", "list_sites")
def list_sites(arguments: Mapping, context: HandlerContext) -> dict:
    return _read("list_sites", arguments, context)


@handler("sharepoint", "list_lists")
def list_lists(arguments: Mapping, context: HandlerContext) -> dict:
    return _read("list_lists", arguments, context)


@handler("sharepoint", "list_columns")
def list_columns(arguments: Mapping, context: HandlerContext) -> dict:
    return _read("list_columns", arguments, context)


@handler("sharepoint", "list_items")
def list_items(arguments: Mapping, context: HandlerContext) -> dict:
    return _read("list_items", arguments, context)


@handler("sharepoint", "get_item")
def get_item(arguments: Mapping, context: HandlerContext) -> dict:
    return _read("get_item", arguments, context)
