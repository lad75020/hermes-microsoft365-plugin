"""Sanitized Graph model and binary result normalization."""
from __future__ import annotations

import base64
from dataclasses import asdict, dataclass
from datetime import datetime
from itertools import chain, islice
from typing import Any, Iterable, Mapping
from uuid import UUID

from .errors import (
    GraphError,
    is_capability_annotation_key,
    is_sensitive_key,
    is_structural_key,
    to_graph_error,
)

_MAX_EXPANDED_FIELD_ENTRIES = 100
# Ceilings per result (including collection pages), not per row. Mapping keys count
# toward text; containers and values count as nodes. Binary carriers keep exact bytes.
_MAX_RESULT_CHARS = 200_000
_MAX_RESULT_NODES = 20_000
_MAX_KEY_CHARS = 256
_TRUNCATED = "[TRUNCATED]"
_TEXT_SUFFIX = "..." + _TRUNCATED
_OMITTED = object()

_COLUMN_METADATA = ("description", "column_group", "hidden", "indexed", "read_only",
                    "required", "enforce_unique_values")
_COLUMN_FACETS = (
    "boolean", "calculated", "choice", "content_approval_status", "currency",
    "date_time", "geolocation", "hyperlink_or_picture", "lookup", "number",
    "person_or_group", "term", "text", "thumbnail",
)

_MODEL_FIELDS = (
    "id", "name", "display_name", "subject", "title", "content", "size", "web_url",
    "created_date_time", "last_modified_date_time", "status", "plan_id", "bucket_id",
)


@dataclass(frozen=True)
class BinaryResult:
    content_base64: str
    content_type: str
    size: int
    name: str | None = None


def binary_result(payload, *, content_type: str, name: str | None = None) -> BinaryResult:
    """Build the exact-byte carrier for a binary payload.

    Base64 is an integrity-bearing transport field, so it is encoded here -- the single
    place it is produced -- and :func:`normalize_result` recognizes the carrier *before* any
    string rule applies, which is what keeps a large file intact instead of being truncated
    as text. The empty payload is a valid file: it keeps an empty ``content_base64`` rather
    than a missing one, so "no file" and "zero bytes" never look alike.
    """
    if not isinstance(payload, (bytes, bytearray, memoryview)):
        raise TypeError("payload must be bytes")
    normalized_type = str(content_type or "").strip()
    if not normalized_type:
        raise ValueError("content_type is required")
    data = bytes(payload)
    normalized_name = str(name).strip() if name is not None else ""
    return BinaryResult(
        content_base64=base64.b64encode(data).decode("ascii"),
        content_type=normalized_type,
        size=len(data),
        name=normalized_name or None,
    )


def normalize_collection_page(
    values: Any,
    *,
    odata_count: Any = None,
    next_link: Any = None,
    max_items: int = 100,
    max_string: int = 4000,
) -> dict:
    """Normalize a page and its metadata under one budget, consuming rows lazily.

    Only validated continuation links belong here. The paginator owns the authoritative
    link; the display copy here can be truncated like any other string.
    """
    normalizer = _Normalizer(max_items, max_string, max_depth=8)
    # Reserve the envelope and its value list before adding metadata. Normalize metadata
    # first so an oversized row collection cannot crowd out its count or continuation.
    normalizer.take(nodes=2, chars=len("value"))
    envelope: dict = {"value": []}
    if odata_count is not None:
        normalizer.put(envelope, "@odata.count", odata_count, depth=0)
    if next_link:
        normalizer.put(envelope, "@odata.nextLink", next_link, depth=0)
    if values is not None and not normalizer.exhausted:
        envelope["value"] = normalizer.sequence(values, depth=0, field_values=False)
    return normalizer.finish(envelope)


def normalize_result(
    value: Any,
    *,
    max_items: int = 100,
    max_string: int = 4000,
    max_depth: int = 8,
    _field_values: bool = False,
) -> Any:
    """Return sanitized JSON-shaped data, with a marker when content was omitted."""
    normalizer = _Normalizer(max_items, max_string, max_depth)
    return normalizer.finish(normalizer.walk(value, depth=0, field_values=_field_values))


@dataclass(frozen=True)
class _FieldEntries:
    """Lazy list-item field overlay; do not copy all columns to insert a fallback ID."""

    items: Iterable[tuple[Any, Any]]


class _Normalizer:
    def __init__(self, max_items: int, max_string: int, max_depth: int):
        self.max_items = max(0, min(max_items, _MAX_RESULT_NODES))
        self.max_string = max(0, max_string)
        self.max_depth = max_depth
        # A non-scalar result can always report omissions without exceeding either cap.
        self.nodes = _MAX_RESULT_NODES - 1
        self.chars = _MAX_RESULT_CHARS - len(_TRUNCATED)
        self.truncated = False
        self.exhausted = False
        self.seen: set[int] = set()

    def take(self, *, nodes: int = 0, chars: int = 0) -> bool:
        if self.exhausted or nodes > self.nodes or chars > self.chars:
            self.truncated = self.exhausted = True
            return False
        self.nodes -= nodes
        self.chars -= chars
        return True

    def finish(self, result: Any) -> Any:
        if result is _OMITTED:
            return _TRUNCATED
        if self.truncated:
            if isinstance(result, dict):
                result[_TRUNCATED] = True
            elif isinstance(result, list):
                result.append(_TRUNCATED)
        return result

    def fixed_text(self, text: str) -> Any:
        """Charge internal markers without applying user-specified value truncation."""
        return text if self.take(chars=len(text)) else _OMITTED

    def text(self, value: str) -> Any:
        if len(value) <= min(self.max_string, self.chars):
            return self.fixed_text(value)
        if self.chars < len(_TEXT_SUFFIX):
            self.take(chars=len(_TEXT_SUFFIX))
            return _OMITTED
        limit = min(self.max_string, self.chars - len(_TEXT_SUFFIX))
        result = self.fixed_text(value[:limit] + _TEXT_SUFFIX)
        if limit < min(self.max_string, len(value)):
            self.exhausted = self.truncated = True
        return result

    def limited(self, values: Iterable, field_values: bool):
        """Yield the bounded prefix and inspect at most one extra item for omissions."""
        limit = _MAX_EXPANDED_FIELD_ENTRIES if field_values else self.max_items
        items = enumerate(islice(values, limit + 1))
        while not self.exhausted:
            entry = next(items, None)
            if entry is None:
                return
            index, item = entry
            if index == limit:
                self.truncated = True
                return
            yield item

    def sequence(self, values: Iterable, depth: int, field_values: bool) -> list:
        output = []
        for item in self.limited(values, field_values):
            rendered = self.walk(item, depth, field_values)
            if rendered is not _OMITTED:
                output.append(rendered)
        return output

    def put(self, output: dict, key: str, value: Any, depth: int, field_values: bool = False, *, redact=False):
        if not self.take(chars=len(key)):
            return
        if redact:
            rendered = self.fixed_text("[REDACTED]") if self.take(nodes=1) else _OMITTED
        else:
            rendered = self.walk(value, depth, field_values)
        if rendered is not _OMITTED:
            output[key] = rendered

    def mapping(self, items: Iterable, depth: int, field_values: bool) -> dict:
        output: dict = {}
        for key, item in self.limited(items, field_values):
            # Skip overlong keys instead of clipping them into collisions or changing
            # which annotation/credential rules apply. Never stringify arbitrary objects.
            if isinstance(key, str) and len(key) <= _MAX_KEY_CHARS:
                key = label = str.__str__(key)
            elif isinstance(key, bytes) and len(key) <= _MAX_KEY_CHARS:
                key = bytes.__bytes__(key)
                label = str(key)
            elif type(key) in {int, float, bool, type(None)} and not (
                type(key) is int and key.bit_length() > _MAX_KEY_CHARS * 3
            ):
                label = str(key)
            else:
                label = None
            if label is None or len(label) > _MAX_KEY_CHARS:
                self.truncated = True
                self.take(nodes=1)
                continue
            # Capability annotations are omitted entirely; other canonical rules preserve
            # the field name but replace its value.
            if is_capability_annotation_key(key):
                self.take(nodes=1)
                continue
            self.put(output, label, item, depth, field_values,
                     redact=is_sensitive_key(key) or is_structural_key(key))
        return output

    def walk(self, value: Any, depth: int, field_values: bool) -> Any:
        if isinstance(value, BinaryResult):
            # Count nodes, but never pass an integrity-bearing carrier through text rules.
            result = {key: item for key, item in asdict(value).items() if item is not None}
            return result if self.take(nodes=1 + len(result)) else _OMITTED
        if not self.take(nodes=1):
            return _OMITTED
        if depth > self.max_depth:
            return self.fixed_text(_TRUNCATED)
        if isinstance(value, (GraphError, BaseException)):
            # Never render SDK exception strings, headers, bodies or request objects.
            error = value if isinstance(value, GraphError) else to_graph_error(value)
            return self.metadata(error.to_result(), depth)
        if value is None or type(value) in {bool, int, float}:
            return value
        if field_values:
            # Kiota parses date/time and UUID strings in additional data into Python scalars.
            if isinstance(value, datetime):
                timestamp = value.isoformat()
                return self.text(timestamp[:-6] + "Z" if timestamp.endswith("+00:00") else timestamp)
            if isinstance(value, UUID):
                return self.text(str(value))
        if isinstance(value, str):
            return self.text(value)
        if isinstance(value, (bytes, bytearray, memoryview)):
            return self.metadata({"type": "bytes", "size": len(value)}, depth)

        identity = id(value)
        if identity in self.seen:
            return self.fixed_text("[CYCLE]")
        self.seen.add(identity)
        try:
            if isinstance(value, Mapping):
                return self.mapping(value.items(), depth + 1, field_values)
            if isinstance(value, _FieldEntries):
                return self.mapping(value.items, depth + 1, field_values)
            if isinstance(value, (list, tuple, set)):
                return self.sequence(value, depth + 1, field_values)
            return self.model(value, depth + 1, field_values)
        finally:
            self.seen.discard(identity)

    def metadata(self, values: dict, depth: int) -> dict:
        """Count synthesized fields without treating them as arbitrary input entries."""
        output: dict = {}
        for key, value in values.items():
            self.put(output, key, value, depth + 1)
        return output

    def model(self, value: Any, depth: int, field_values: bool) -> dict:
        output: dict = {}

        def put(key, item, *, expanded=field_values):
            self.put(output, key, item, depth, expanded)

        if hasattr(value, "value"):
            put("value", getattr(value, "value") or [])
        if getattr(value, "odata_count", None) is not None:
            put("@odata.count", value.odata_count)
        if getattr(value, "odata_next_link", None):
            put("@odata.nextLink", value.odata_next_link)
        for field_name in _MODEL_FIELDS:
            if (item := getattr(value, field_name, None)) is not None:
                put(field_name, item)
        if type(value).__name__ == "ColumnDefinition":
            from msgraph.generated.models.column_definition import ColumnDefinition

            if isinstance(value, ColumnDefinition):
                for name in _COLUMN_METADATA:
                    if (metadata := getattr(value, name)) is not None:
                        put(name, metadata)
                if value.type is not None:
                    put("type", value.type.value)
                else:
                    # List columns often expose their type only via the facet.
                    facet = next((name for name in _COLUMN_FACETS if getattr(value, name) is not None), None)
                    if facet is not None:
                        put("type", facet)
                if value.choice is not None and value.choice.choices is not None:
                    put("choices", value.choice.choices, expanded=True)
        if type(value).__name__ == "DriveItem":
            from msgraph.generated.models.drive_item import DriveItem

            if isinstance(value, DriveItem) and isinstance(value.e_tag, str):
                put("e_tag", value.e_tag)
        if type(value).__name__ == "ListItem":
            from msgraph.generated.models.list_item import ListItem

            if isinstance(value, ListItem):
                etag = value.e_tag or (value.additional_data or {}).get("@odata.etag")
                if isinstance(etag, str) and etag:
                    put("etag", etag)
                if value.fields is not None:
                    fields = value.fields.additional_data or {}
                    fallback = (("id", value.fields.id),) if value.fields.id is not None and "id" not in fields else ()
                    # Collection row limits do not limit the columns of an individual row.
                    put("fields", _FieldEntries(chain(fields.items(), fallback)), expanded=True)
        if hasattr(value, "additional_data"):
            put("additional_data", getattr(value, "additional_data") or {})
        if not output and not self.exhausted:
            # Unknown objects may expose secrets via __str__; emit only a bounded type name.
            put("type", type(value).__name__[:100] or "unknown")
        return output
