"""SharePoint site discovery and opt-in list mutations."""
from __future__ import annotations

import re
from datetime import datetime
from decimal import Decimal
from typing import Mapping
from uuid import UUID

from kiota_abstractions.api_error import APIError
from kiota_abstractions.response_handler import ResponseHandler
from kiota_http.middleware.options.response_handler_option import ResponseHandlerOption

from ..errors import GraphError
from ..execution import execute_request
from ..paging import paginate
from ..reconciliation import CONFIRMED, MISMATCHED, NULL_FIELD, UNVERIFIED, Reconciliation, reconcile_resource
from ..results import normalize_result
from ..sdk_contract import (
    sharepoint_fields_expansion,
    sharepoint_read_builder,
    sharepoint_single_request_options,
    sharepoint_write_body,
    sharepoint_write_configuration,
    sharepoint_write_method,
    sharepoint_write_target,
)
from ..validation import (
    MAX_IDENTIFIER_LENGTH,
    SHAREPOINT_COLUMN_METADATA,
    SHAREPOINT_COLUMN_TYPES,
    validate_arguments,
)
from . import (
    HandlerContext,
    collection_payload,
    handler,
    item_budget,
    open_graph_client,
    refuse,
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


class _DeleteResponse(ResponseHandler):
    """Require the documented DELETE status before attempting to verify absence."""

    def __init__(self):
        self.accepted = False

    async def handle_response_async(self, response, error_map):
        if response.status_code != 204:
            raise APIError(response_status_code=response.status_code)
        self.accepted = True


def _read_once(builder, adapter, **query):
    configuration = typed_configuration(builder, **query)
    configuration.options = sharepoint_single_request_options()
    return execute_request(builder, method="GET", adapter=adapter, configuration=configuration, max_attempts=1)


def _verify_delete(builder, adapter, item_id):
    try:
        item = _read_once(builder, adapter)
    except GraphError as error:
        if error.status_code == 404:
            return Reconciliation(CONFIRMED, reason="item_get_returned_404", compared=("absent",))
        return Reconciliation(UNVERIFIED, reason="the_resource_could_not_be_read_back")
    if getattr(item, "id", None) == item_id:
        return Reconciliation(MISMATCHED, reason="item_still_exists", compared=("absent",))
    return Reconciliation(UNVERIFIED, reason="the_read_did_not_return_the_requested_item")


# Only plain decimal notation: no padding, exponents, whitespace, or leading plus.
_CANONICAL_NUMBER = re.compile(r"-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?")


def _normalize_readback(value, written):
    """Use the written representation only after typed readback proves equivalence."""
    if isinstance(value, list) and isinstance(written, list) and len(value) == len(written):
        return [_normalize_readback(observed, expected) for observed, expected in zip(value, written)]
    if isinstance(written, str):
        if isinstance(value, UUID) and str(value) == written.lower():
            return written
        if isinstance(value, datetime) and value.utcoffset() is not None and "T" in written:
            try:
                instant = datetime.fromisoformat(written)
            except ValueError:
                instant = None
            if instant is not None and instant == value:
                return written
        # Never coerce between two text values or treat bool as a number. Decimal
        # comparison avoids rounding the written text to the observed float first.
        if type(value) in {int, float} and _CANONICAL_NUMBER.fullmatch(written):
            if Decimal(written) == Decimal(str(value)):
                return written
    return normalize_result(value, _field_values=True) if isinstance(value, (list, datetime, UUID)) else value


def _field_value(item, name, written):
    fields = getattr(item, "fields", None)
    if fields is None:
        return None
    data = fields.additional_data or {}
    if name not in data:
        return fields.id if name == "id" else None
    value = data[name]
    return NULL_FIELD if value is None else _normalize_readback(value, written)


_COLUMN_SELECT_NAMES = {
    "display_name": "displayName",
    "enforce_unique_values": "enforceUniqueValues",
    "date_time": "dateTime",
}


def _column_type(column):
    return next((name for name in SHAREPOINT_COLUMN_TYPES if getattr(column, name, None) is not None), None)


def _verify_write(client, adapter, action, arguments, identity):
    expected = {"id": identity}
    extractors = {}
    if action in {"create_item", "update_item"}:
        fields = arguments["fields"]
        builder = sharepoint_read_builder(client, "get_item", {**arguments, "item_id": identity})
        query = {"expand": sharepoint_fields_expansion(fields)}
        for name, value in fields.items():
            key = f"fields.{name}"
            expected[key] = NULL_FIELD if value is None else value
            extractors[key] = lambda item, name=name, value=value: _field_value(item, name, value)
    elif action == "create_list":
        builder = sharepoint_read_builder(client, "list_lists", arguments).by_list_id(identity)
        expected.update(display_name=arguments["display_name"])
        if "description" in arguments:
            expected["description"] = arguments["description"]
        expected["template"] = "genericList"
        extractors["template"] = lambda item: getattr(getattr(item, "list_", None), "template", None)
        query = {"select": ["list" if name == "template" else _COLUMN_SELECT_NAMES.get(name, name)
                            for name in expected]}
    else:
        builder = sharepoint_read_builder(client, "list_columns", arguments).by_column_definition_id(identity)
        if action == "create_column" and "name" in arguments:
            expected["name"] = arguments["name"]
        expected.update({name: arguments[name] for name in SHAREPOINT_COLUMN_METADATA if name in arguments})
        select = [_COLUMN_SELECT_NAMES.get(name, name) for name in expected]
        if action == "create_column":
            facet = arguments["column_type"]
            expected["column_type"] = facet
            extractors["column_type"] = _column_type
            select.append(_COLUMN_SELECT_NAMES.get(facet, facet))
            if facet == "choice":
                expected["choices"] = arguments["choices"]
                extractors["choices"] = lambda item: getattr(getattr(item, "choice", None), "choices", None)
        query = {"select": select}

    return reconcile_resource(
        lambda: _read_once(builder, adapter, **query),
        expected=expected, identity_field="id", extractors=extractors, attempts=1,
    )


def _usable_identity(value):
    return (
        isinstance(value, str) and 0 < len(value) <= MAX_IDENTIFIER_LENGTH and value == value.strip()
        and value not in {".", ".."} and not any(
            char in "/\\%" or ord(char) < 32 or ord(char) == 127 or 0xD800 <= ord(char) <= 0xDFFF
            for char in value
        )
    )


def _write(action: str, arguments: Mapping, context: HandlerContext) -> dict:
    key = f"sharepoint.{action}"
    validate_arguments(key, context.settings.authentication_mode, arguments)
    body = sharepoint_write_body(action, arguments)
    configuration = sharepoint_write_configuration(arguments.get("etag"))
    delete = _DeleteResponse() if action == "delete_item" else None
    if delete is not None:
        configuration.options.append(ResponseHandlerOption(delete))

    client, adapter = open_graph_client(context)
    builder = sharepoint_write_target(client, action, arguments)
    response = execute_request(
        builder, method=sharepoint_write_method(action), adapter=adapter,
        body=body, configuration=configuration, max_attempts=1,
    )

    if delete is not None:
        if not delete.accepted:
            refuse("service_error", "SharePoint did not report the expected 204 delete status")
        identity = arguments["item_id"]
        verdict = _verify_delete(builder, adapter, identity)
    else:
        identity = arguments.get("item_id") or arguments.get("column_id") or getattr(response, "id", None)
        if _usable_identity(identity):
            verdict = _verify_write(client, adapter, action, arguments, identity)
        else:
            verdict = Reconciliation(UNVERIFIED, reason="the_write_did_not_return_a_usable_identity", attempts=0)

    payload = success_payload(key, {"id": identity} if _usable_identity(identity) else None)
    # Report the comparison keys and verdict without echoing user data or remote values.
    payload["reconciliation"] = {
        "status": verdict.status,
        "compared": list(verdict.compared),
        "attempts": verdict.attempts,
    }
    if verdict.reason:
        reason = "a_readback_value_differs" if verdict.status == MISMATCHED and delete is None else verdict.reason
        payload["reconciliation"]["reason"] = reason
    return payload


@handler("sharepoint", "create_item")
def create_item(arguments: Mapping, context: HandlerContext) -> dict:
    return _write("create_item", arguments, context)


@handler("sharepoint", "update_item")
def update_item(arguments: Mapping, context: HandlerContext) -> dict:
    return _write("update_item", arguments, context)


@handler("sharepoint", "delete_item")
def delete_item(arguments: Mapping, context: HandlerContext) -> dict:
    return _write("delete_item", arguments, context)


@handler("sharepoint", "create_column")
def create_column(arguments: Mapping, context: HandlerContext) -> dict:
    return _write("create_column", arguments, context)


@handler("sharepoint", "update_column")
def update_column(arguments: Mapping, context: HandlerContext) -> dict:
    return _write("update_column", arguments, context)


@handler("sharepoint", "create_list")
def create_list(arguments: Mapping, context: HandlerContext) -> dict:
    return _write("create_list", arguments, context)
