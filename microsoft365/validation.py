"""Operation-specific argument validation, run before approval *and* before dispatch (WP13).

One validator, two call sites
----------------------------
:func:`check` is the only validator in this plugin. The ``pre_tool_call`` hook
(``microsoft365.registration``) calls it before it can return an approval directive, and the
tool dispatch path calls it again immediately before a handler is looked up, so the same
payload gets the same answer before approval and before any handler, secret, credential or
Graph client is touched. It is deliberately the same function with the same arguments — not a
second, weaker check — and it never mutates or normalizes the payload: the arguments that were
approved are the arguments that are executed (R5).

What it rejects
---------------
* a call whose arguments are not an object; an unknown operation; an operation disabled by
  configuration; an authentication mode the operation does not support (or that is not
  implemented at all);
* any property the operation does not declare, any missing required property, and ``None``
  where a value is required;
* coercion: ``True``/``1``/``"false"`` are not booleans, a number or a list is not an
  identifier, a string is not an integer;
* empty, unbounded, unstripped or control-character-carrying strings; collections beyond their
  bounded size; recipients that are not addresses; paths that are absolute, traversing,
  backslashed or addressed; timestamps that are not ISO-8601 date-times (a naive one is
  accepted only when the operation also carries ``time_zone``); time zones that are not a
  plausible zone name; ETags that are blank, wildcards or header-injection attempts;
* base64 that is not padded base64, is larger than the encoded ceiling, or would decode larger
  than the decoded ceiling — both size gates run **before** any decode of the payload;
* a PATCH that is empty, carries a field outside the operation's allowlist, or carries ``None``
  or a nested object as a value;
* mutually exclusive argument forms (exactly one, or at most one, of the declared forms);
* ``/me`` as a user id in application mode, and a user-scoped operation with no user id at all.

What it may never leak
----------------------
A rejection message is assembled from static templates plus a **bounded, sanitized name** of
the offending argument. No value from the payload is ever interpolated: a rejected value cannot
appear in the message, in the tool result or in a log line built from it. Values are always
described by their kind and their bound, never by their content.

No credential surface
---------------------
This module never reads a secret, never builds a credential and never builds a Graph client —
it imports neither the host's scoped secret lookup, the credential library, nor the Graph client
library (pinned by test), so the guard sits strictly in front of that whole surface. It imports
only the operation registry, the argument-free settings record and the error taxonomy.
"""
from __future__ import annotations

import base64
import binascii
import math
import re
from dataclasses import dataclass
from datetime import datetime
from typing import Any, Mapping

from .contract import (
    OPERATIONS,
    OPERATION_REGISTRY,
    SHAREPOINT_LIST_ACTIONS,
    SHAREPOINT_WRITE_ACTIONS,
    TODO_TASK_WRITE_FIELDS,
    Settings,
    operation_status,
)
from .errors import CATEGORIES, GraphError
from .files import SESSION_TRANSFER_LIMIT_BYTES
from .upload_session import CHUNK_SIZE_MULTIPLE, CONFLICT_BEHAVIORS, MAX_CHUNK_SIZE

#: Ceiling for an opaque Graph identifier (``user_id``, ``message_id``, ``drive_id`` ...).
MAX_IDENTIFIER_LENGTH = 256
#: Ceiling for a long free-text value (a mail or message body).
MAX_TEXT_LENGTH = 100_000
#: Ceiling for a short free-text value (a subject, a query, a filter, a title, a location).
MAX_SHORT_TEXT_LENGTH = 512
#: Ceiling for a drive-relative item path.
MAX_PATH_LENGTH = 400
#: Ceiling for the number of entries of a bounded collection.
MAX_COLLECTION_ITEMS = 100
#: Ceiling for the number of fields of a ``$select`` list.
MAX_SELECT_FIELDS = 20
#: Ceiling for a time zone name.
MAX_TIME_ZONE_LENGTH = 64
#: Ceiling for an ETag value, header-injection shaped input included.
MAX_ETAG_LENGTH = 200
#: Ceiling for a media type.
MAX_MEDIA_TYPE_LENGTH = 128
#: Ceiling for the decoded size of an encoded upload payload. The simple ``PUT /content``
#: contract tops out at 10 MiB; anything larger is carried by a resumable upload session, so
#: the validator must accept a payload the simple transfer alone could never hold.
MAX_UPLOAD_DECODED_BYTES = SESSION_TRANSFER_LIMIT_BYTES
#: Ceiling for the *encoded* representation, computed from the decoded ceiling so the encoded
#: gate is the exact size of a maximum payload (a test pins the arithmetic).
MAX_UPLOAD_ENCODED_CHARS = 4 * ((MAX_UPLOAD_DECODED_BYTES + 2) // 3)

#: Above this decoded size the validator stops decoding and only checks the exact shape
#: (alphabet, padding, length). The transfer layer decodes with ``validate=True`` under its
#: own bound before any byte is sent, so this stays a memory decision, not a safety hole.
BASE64_EXACT_DECODE_BYTES = 1 * 1024 * 1024

#: Every argument kind this validator knows.
KINDS = frozenset(
    {
        "identifier",
        "text",
        "boolean",
        "integer",
        "timestamp",
        "time_zone",
        "etag",
        "base64",
        "recipients",
        "path",
        "select",
        "enum",
        "media_type",
        "mapping",
        "sharepoint_fields",
        "choice_labels",
    }
)

#: The bounds of every integer PATCH field, keyed by field name. A mapping field of kind
#: ``integer`` without an entry here is refused while the contract table is built, so an
#: unbounded integer can never be accepted.
PATCH_INTEGER_BOUNDS: Mapping[str, tuple[int, int]] = {
    "percent_complete": (0, 100),
    "priority": (0, 10),
}

#: The two exclusion forms: exactly one of the forms, or at most one of them.
EXCLUSION_MODES = frozenset({"exactly_one", "at_most_one"})

_TEXT_KIND_DEFAULTS: Mapping[str, Mapping[str, Any]] = {
    "identifier": {"max_length": MAX_IDENTIFIER_LENGTH},
    "text": {"max_length": MAX_SHORT_TEXT_LENGTH},
    "path": {"max_length": MAX_PATH_LENGTH},
    "etag": {"max_length": MAX_ETAG_LENGTH},
    "time_zone": {"max_length": MAX_TIME_ZONE_LENGTH},
    "base64": {"max_length": MAX_UPLOAD_ENCODED_CHARS},
    "select": {"max_items": MAX_SELECT_FIELDS},
    "recipients": {"max_items": MAX_COLLECTION_ITEMS},
}

_LABEL_PATTERN = re.compile(r"^[A-Za-z0-9_.\-]{1,48}$")
#: Control characters a free-text value may carry (none of the fatal ones, plus no DEL).
_CONTROL_PATTERN = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
#: Control characters no identifier, path or name may carry at all -- line breaks included,
#: because an identifier ends up in a URL path and a name ends up in a request header.
_ANY_CONTROL_PATTERN = re.compile(r"[\x00-\x1f\x7f]")
_EMAIL_PATTERN = re.compile(
    r"^[A-Za-z0-9!#$%&'*+/=?^_`{|}~.\-]{1,64}@[A-Za-z0-9](?:[A-Za-z0-9\-.]{0,251}[A-Za-z0-9])?$"
)
_MEDIA_TYPE_PATTERN = re.compile(r"^[A-Za-z0-9][A-Za-z0-9!#$&^_.+\-]{0,63}/[A-Za-z0-9][A-Za-z0-9!#$&^_.+\-]{0,63}$")
_TIME_ZONE_PATTERN = re.compile(r"^[A-Za-z][A-Za-z0-9 ._+\-/]{0,63}$")
_ETAG_PATTERN = re.compile(r'^(?:W/)?"[\x21\x23-\x7e]{1,200}"$|^[A-Za-z0-9._~\-]{1,200}$')
_BASE64_PATTERN = re.compile(r"^[A-Za-z0-9+/]*={0,2}$")
_SELECT_PATTERN = re.compile(r"^[A-Za-z_][A-Za-z0-9_.]{0,63}$")
SHAREPOINT_COLUMN_TYPES = ("text", "number", "boolean", "choice", "date_time")
SHAREPOINT_COLUMN_METADATA = ("display_name", "description", "hidden", "indexed", "required",
                              "enforce_unique_values")
_MAX_SHAREPOINT_FIELDS = 50
_MAX_SHAREPOINT_SCALARS = 100
_MAX_SHAREPOINT_FIELD_LENGTH = 4000
_MAX_CHOICE_LABEL_LENGTH = 255
_SURROGATE_PATTERN = re.compile(r"[\ud800-\udfff]")
_SHAREPOINT_ETAG = re.compile(r'(?:W/)?"[\x21\x23-\x7e]+"')

_COLUMN_NAME = r"[A-Za-z_][A-Za-z0-9_]{0,63}"
_ODATA_STRING = r"'(?:[^']|'')*'"
_ODATA_LITERAL = rf"(?:{_ODATA_STRING}|-?[0-9]+(?:\.[0-9]+)?|true|false|null)"
_LIST_ITEM_FILTER = re.compile(
    rf"(?:fields/{_COLUMN_NAME} +(?:eq|ne|lt|gt|le|ge) +{_ODATA_LITERAL}"
    rf"|startswith\(fields/{_COLUMN_NAME}, *{_ODATA_STRING}\))"
)

_TIMESTAMP_MAX_LENGTH = 64

#: The identifiers that name a user, and therefore the ones ``/me`` may not stand in for when
#: the caller authenticates as an application.
USER_IDENTIFIERS = ("user_id",)

#: Operations whose Graph endpoint indexes by ``/users/{user_id}``. Derived from the endpoint
#: tables where one is declared (Planner has none, To Do declares ``user_id`` on every
#: operation) and declared here for the services whose endpoint table WP1/WP6-WP9 will add.
#: ``validate`` requires ``user_id`` for exactly these operations; a test pins the two
#: sources against each other.
USER_SCOPED_OPERATIONS = frozenset(
    {
        "outlook.search",
        "outlook.read",
        "outlook.create_draft",
        "outlook.send",
        "calendar.search",
        "calendar.create_events",
        "calendar.update_events",
        "teams.list_teams",
        "teams.list_chats",
        "todo.list_task_lists",
        "todo.search",
        "todo.read",
        "todo.create_tasks",
        "todo.update_tasks",
    }
)

#: The kinds of the To Do task fields a write may carry. The *allowlist* comes from
#: ``contract.TODO_TASK_WRITE_FIELDS`` (WP3 owns it); this only says how to check a value.
TODO_FIELD_KINDS: Mapping[str, str] = {
    "title": "text",
    "body": "text",
    "due_date_time": "timestamp",
    "status": "text",
}


class OperationArgumentsError(ValueError):
    """An argument contract that is itself malformed. Raised while the table is built."""


@dataclass(frozen=True)
class MutualExclusion:
    """Argument forms of which only one (or at most one) may be supplied."""

    forms: tuple[tuple[str, ...], ...]
    mode: str

    def __post_init__(self) -> None:
        if self.mode not in EXCLUSION_MODES:
            raise OperationArgumentsError(f"unknown exclusion mode: {self.mode!r}")
        if not self.forms or any(not form for form in self.forms):
            raise OperationArgumentsError("an exclusion needs at least one non-empty form")

    @property
    def description(self) -> str:
        return " OR ".join("+".join(form) for form in self.forms)


@dataclass(frozen=True)
class ArgumentSpec:
    """One argument an operation accepts, with the bounds it must respect."""

    name: str
    kind: str
    required: bool = False
    max_length: int = MAX_SHORT_TEXT_LENGTH
    max_items: int = MAX_COLLECTION_ITEMS
    minimum: int | None = None
    maximum: int | None = None
    values: tuple[str, ...] = ()
    fields: tuple[tuple[str, str], ...] = ()
    require_fields: tuple[str, ...] = ()

    @property
    def field_kinds(self) -> dict[str, str]:
        return dict(self.fields)


@dataclass(frozen=True)
class OperationArguments:
    """The complete argument contract of one operation (``"<service>.<operation>"``).

    Validated on construction, so a contract that would silently accept anything (an integer
    without bounds, an enum without values, a PATCH without an allowlist, a duplicated or
    structural property name, an exclusion naming a property that does not exist) cannot be
    added to the table.
    """

    key: str
    properties: tuple[ArgumentSpec, ...]
    exclusions: tuple[MutualExclusion, ...] = ()
    implementation_note: str = ""

    def __post_init__(self) -> None:
        if not self.key or "." not in self.key:
            raise OperationArgumentsError(f"{self.key!r} is not a <service>.<operation> key")
        seen: set[str] = set()
        for spec in self.properties:
            if spec.kind not in KINDS:
                raise OperationArgumentsError(
                    f"{self.key}.{spec.name} declares unknown argument kind {spec.kind!r}"
                )
            if spec.name in {"action", "operation"}:
                raise OperationArgumentsError(
                    f"{self.key}.{spec.name} is a structural argument and cannot be a property"
                )
            if spec.name in seen:
                raise OperationArgumentsError(
                    f"{self.key} declares the property {spec.name!r} more than once: property "
                    "names must be unique"
                )
            seen.add(spec.name)
            if spec.kind == "integer" and (spec.minimum is None or spec.maximum is None):
                raise OperationArgumentsError(
                    f"{self.key}.{spec.name} is an integer and must declare its bounds"
                )
            if spec.minimum is not None and spec.maximum is not None and spec.minimum > spec.maximum:
                raise OperationArgumentsError(f"{self.key}.{spec.name} has inverted bounds")
            if spec.kind == "enum" and not spec.values:
                raise OperationArgumentsError(
                    f"{self.key}.{spec.name} is an enum and must declare its allowed values"
                )
            if spec.kind == "mapping" and not spec.fields:
                raise OperationArgumentsError(
                    f"{self.key}.{spec.name} is a mapping and must declare its field allowlist"
                )
            if spec.kind == "mapping":
                names = [name for name, _ in spec.fields]
                if len(names) != len(set(names)):
                    raise OperationArgumentsError(
                        f"{self.key}.{spec.name} declares a field twice"
                    )
                for name, kind in spec.fields:
                    if kind not in KINDS or kind == "mapping":
                        raise OperationArgumentsError(
                            f"{self.key}.{spec.name}.{name} declares unknown field kind {kind!r}"
                        )
                    if kind == "integer" and name not in PATCH_INTEGER_BOUNDS:
                        raise OperationArgumentsError(
                            f"{self.key}.{spec.name}.{name} is an integer and must declare its "
                            "bounds in PATCH_INTEGER_BOUNDS"
                        )
                missing = [name for name in spec.require_fields if name not in set(names)]
                if missing:
                    raise OperationArgumentsError(
                        f"{self.key}.{spec.name} requires undeclared field {missing[0]!r}"
                    )
            if spec.kind in {"select", "recipients"} and spec.max_items < 1:
                raise OperationArgumentsError(
                    f"{self.key}.{spec.name} is a collection and needs a positive bound"
                )
        mappings = [spec for spec in self.properties if spec.kind == "mapping"]
        if len(mappings) > 1:
            raise OperationArgumentsError(f"{self.key} declares more than one mapping property")
        for exclusion in self.exclusions:
            for form in exclusion.forms:
                for name in form:
                    if name not in seen:
                        raise OperationArgumentsError(
                            f"{self.key} excludes undeclared property {name!r}"
                        )

    def spec(self, name: str) -> ArgumentSpec | None:
        return next((spec for spec in self.properties if spec.name == name), None)

    @property
    def property_names(self) -> tuple[str, ...]:
        return tuple(spec.name for spec in self.properties)

    @property
    def patch_allowlist(self) -> tuple[str, ...]:
        """The fields a PATCH of this operation may carry (empty when it has none)."""
        mapping = next((spec for spec in self.properties if spec.kind == "mapping"), None)
        return tuple(name for name, _ in mapping.fields) if mapping is not None else ()


def _spec(name: str, kind: str, *, required: bool = False, **overrides: Any) -> ArgumentSpec:
    values: dict[str, Any] = dict(_TEXT_KIND_DEFAULTS.get(kind, {}))
    values.update(overrides)
    return ArgumentSpec(name=name, kind=kind, required=required, **values)


def _integer(name: str, minimum: int, maximum: int, *, required: bool = False) -> ArgumentSpec:
    return _spec(name, "integer", required=required, minimum=minimum, maximum=maximum)


def _fields(allowlist: Mapping[str, str], *, required: bool = False, require: tuple[str, ...] = ()) -> ArgumentSpec:
    return _spec("fields", "mapping", required=required, fields=tuple(allowlist.items()), require_fields=require)


def _exclusive(*forms: tuple[str, ...]) -> MutualExclusion:
    return MutualExclusion(forms=tuple(forms), mode="exactly_one")


def _at_most_one(*forms: tuple[str, ...]) -> MutualExclusion:
    return MutualExclusion(forms=tuple(forms), mode="at_most_one")


#: The PATCH allowlist of ``calendar.update_events``. Everything else an ``event`` model
#: declares is either service-maintained or outside what this plugin writes.
EVENT_PATCH_FIELDS: Mapping[str, str] = {
    "subject": "text",
    "body": "text",
    "start_date_time": "timestamp",
    "end_date_time": "timestamp",
    "time_zone": "time_zone",
    "location": "text",
    "attendees": "recipients",
    "is_all_day": "boolean",
}

#: The PATCH allowlist of ``planner.update_tasks``: the fields of a ``PlannerTask`` this
#: plugin is willing to send, and how each value is checked.
PLANNER_PATCH_FIELDS: Mapping[str, str] = {
    "title": "text",
    "bucket_id": "identifier",
    "due_date_time": "timestamp",
    "start_date_time": "timestamp",
    "percent_complete": "integer",
    "priority": "integer",
}

_RECIPIENTS = _spec("to_recipients", "recipients", required=True)
_ITEM_FORMS = (("item_id",), ("item_path",))


def _file_item_arguments() -> tuple[ArgumentSpec, ...]:
    return (
        _spec("item_id", "identifier"),
        _spec("item_path", "path"),
    )


def _build_contracts() -> dict[str, OperationArguments]:
    """Every operation's argument contract, built once at import.

    The To Do write allowlist is read from :data:`microsoft365.contract.TODO_TASK_WRITE_FIELDS`
    rather than re-declared, so the field policy has exactly one source; a test pins the two
    against each other.
    """
    todo_allowlist = {
        name: TODO_FIELD_KINDS[name] for name in TODO_TASK_WRITE_FIELDS if name in TODO_FIELD_KINDS
    }
    if set(todo_allowlist) != set(TODO_TASK_WRITE_FIELDS):
        raise OperationArgumentsError(
            "the To Do write field kinds and contract.TODO_TASK_WRITE_FIELDS disagree"
        )

    contracts = {
        "outlook.search": OperationArguments(
            key="outlook.search",
            properties=(
                _spec("user_id", "identifier", required=True),
                _spec("query", "text"),
                _spec("filter", "text"),
                _spec("select", "select"),
                _integer("top", 1, 100),
            ),
        ),
        "outlook.read": OperationArguments(
            key="outlook.read",
            properties=(
                _spec("user_id", "identifier", required=True),
                _spec("message_id", "identifier", required=True),
                _spec("select", "select"),
            ),
        ),
        "outlook.create_draft": OperationArguments(
            key="outlook.create_draft",
            properties=(
                _spec("user_id", "identifier", required=True),
                _spec("subject", "text", required=True),
                _spec("body", "text", max_length=MAX_TEXT_LENGTH),
                _RECIPIENTS,
                _spec("cc_recipients", "recipients"),
                _spec("bcc_recipients", "recipients"),
                # A write is confirmed by re-reading it unless the caller opts out explicitly.
                _spec("verify", "boolean"),
            ),
        ),
        "outlook.send": OperationArguments(
            key="outlook.send",
            properties=(
                _spec("user_id", "identifier", required=True),
                _spec("message_id", "identifier"),
                _spec("subject", "text"),
                _spec("body", "text", max_length=MAX_TEXT_LENGTH),
                _spec("to_recipients", "recipients"),
                _spec("cc_recipients", "recipients"),
                _spec("bcc_recipients", "recipients"),
                _spec("save_to_sent_items", "boolean"),
            ),
            # Sending an existing draft and composing a new message are two different calls;
            # mixing them would send one of them silently.
            exclusions=(_exclusive(("message_id",), ("subject", "to_recipients")),),
        ),
        "calendar.search": OperationArguments(
            key="calendar.search",
            properties=(
                _spec("user_id", "identifier", required=True),
                _spec("filter", "text"),
                _integer("top", 1, 100),
                _spec("start_date_time", "timestamp"),
                _spec("end_date_time", "timestamp"),
                _spec("time_zone", "time_zone"),
            ),
        ),
        "calendar.create_events": OperationArguments(
            key="calendar.create_events",
            properties=(
                _spec("user_id", "identifier", required=True),
                _spec("subject", "text", required=True),
                _spec("start_date_time", "timestamp", required=True),
                _spec("end_date_time", "timestamp", required=True),
                _spec("time_zone", "time_zone"),
                _spec("attendees", "recipients"),
                _spec("body", "text", max_length=MAX_TEXT_LENGTH),
                _spec("location", "text"),
                _spec("is_all_day", "boolean"),
                # Graph uses this client-supplied key to deduplicate event creation retries.
                _spec("transaction_id", "identifier"),
                # A write is confirmed by re-reading it unless the caller opts out explicitly.
                _spec("verify", "boolean"),
            ),
        ),
        "calendar.update_events": OperationArguments(
            key="calendar.update_events",
            properties=(
                _spec("user_id", "identifier", required=True),
                _spec("event_id", "identifier", required=True),
                # A calendar update is conditional: without the ETag the service cannot tell
                # whether the item changed since it was read (WP1/WP2 semantics).
                _spec("etag", "etag", required=True),
                _fields(EVENT_PATCH_FIELDS, required=True),
            ),
        ),
        "teams.list_teams": OperationArguments(
            key="teams.list_teams",
            properties=(_spec("user_id", "identifier", required=True),),
        ),
        "teams.list_channels": OperationArguments(
            key="teams.list_channels",
            properties=(
                _spec("team_id", "identifier", required=True),
                # ``$top`` is deliberately absent: Graph does not support it on this endpoint
                # (WP1 pins that), so ``top`` is an unknown property here.
                _spec("select", "select"),
            ),
        ),
        "teams.search_messages": OperationArguments(
            key="teams.search_messages",
            properties=(
                _spec("query", "text", required=True),
                _integer("from_", 0, 1000),
                _integer("size", 1, 100),
            ),
        ),
        "teams.send_messages": OperationArguments(
            key="teams.send_messages",
            properties=(
                _spec("team_id", "identifier", required=True),
                _spec("channel_id", "identifier", required=True),
                _spec("body", "text", max_length=MAX_TEXT_LENGTH, required=True),
                _spec("content_type", "enum", values=("text", "html")),
            ),
        ),
        "teams.list_chats": OperationArguments(
            key="teams.list_chats",
            properties=(_spec("user_id", "identifier", required=True), _integer("top", 1, 100)),
        ),
        "teams.read_chat_messages": OperationArguments(
            key="teams.read_chat_messages",
            properties=(_spec("chat_id", "identifier", required=True), _integer("top", 1, 100)),
        ),
        "teams.send_chat_message": OperationArguments(
            key="teams.send_chat_message",
            properties=(
                _spec("chat_id", "identifier", required=True),
                _spec("body", "text", max_length=MAX_TEXT_LENGTH, required=True),
                _spec("content_type", "enum", values=("text", "html")),
            ),
        ),
        "todo.list_task_lists": OperationArguments(
            key="todo.list_task_lists",
            properties=(
                _spec("user_id", "identifier", required=True),
                _integer("top", 1, 100),
            ),
        ),
        "todo.search": OperationArguments(
            key="todo.search",
            properties=(
                _spec("user_id", "identifier", required=True),
                _spec("todo_list_id", "identifier", required=True),
                # The To Do task field is ``title``; there is no ``subject`` (WP3).
                _spec("title", "text"),
                _integer("top", 1, 100),
                _spec("select", "select"),
            ),
        ),
        "todo.read": OperationArguments(
            key="todo.read",
            properties=(
                _spec("user_id", "identifier", required=True),
                _spec("todo_list_id", "identifier", required=True),
                _spec("todo_task_id", "identifier", required=True),
                _spec("select", "select"),
            ),
        ),
        "todo.create_tasks": OperationArguments(
            key="todo.create_tasks",
            properties=(
                _spec("user_id", "identifier", required=True),
                _spec("todo_list_id", "identifier", required=True),
                _fields(todo_allowlist, required=True, require=("title",)),
            ),
        ),
        "todo.update_tasks": OperationArguments(
            key="todo.update_tasks",
            properties=(
                _spec("user_id", "identifier", required=True),
                _spec("todo_list_id", "identifier", required=True),
                _spec("todo_task_id", "identifier", required=True),
                _fields(todo_allowlist, required=True),
            ),
        ),
        "planner.list_plans": OperationArguments(
            key="planner.list_plans",
            properties=(_spec("group_id", "identifier"),),
        ),
        "planner.list_buckets": OperationArguments(
            key="planner.list_buckets",
            properties=(_spec("plan_id", "identifier", required=True),),
        ),
        "planner.list_tasks": OperationArguments(
            key="planner.list_tasks",
            properties=(
                _spec("plan_id", "identifier", required=True),
                _integer("top", 1, 100),
            ),
        ),
        "planner.read": OperationArguments(
            key="planner.read",
            properties=(_spec("planner_task_id", "identifier", required=True),),
        ),
        "planner.create_tasks": OperationArguments(
            key="planner.create_tasks",
            properties=(
                _spec("plan_id", "identifier", required=True),
                _spec("bucket_id", "identifier", required=True),
                _spec("title", "text", max_length=MAX_IDENTIFIER_LENGTH, required=True),
                _spec("due_date_time", "timestamp"),
                _spec("start_date_time", "timestamp"),
                _integer("percent_complete", 0, 100),
                _integer("priority", 0, 10),
            ),
        ),
        "planner.update_tasks": OperationArguments(
            key="planner.update_tasks",
            properties=(
                _spec("planner_task_id", "identifier", required=True),
                _spec("etag", "etag", required=True),
                _fields(PLANNER_PATCH_FIELDS, required=True),
            ),
        ),
    }

    site_id = _spec("site_id", "identifier", required=True)
    list_id = _spec("list_id", "identifier", required=True)
    item_id = _spec("item_id", "identifier", required=True)
    top = _integer("top", 1, MAX_COLLECTION_ITEMS)
    projection = _spec("select", "select")
    fields = _spec("fields", "sharepoint_fields", required=True)
    etag = _spec("etag", "etag", required=True)
    column_id = _spec("column_id", "identifier", required=True)
    column_metadata = tuple(
        _spec(name, "text" if name in {"display_name", "description"} else "boolean")
        for name in SHAREPOINT_COLUMN_METADATA
    )
    for action, properties in (
        ("list_sites", (_spec("query", "text"), top)),
        ("list_lists", (site_id, top)),
        ("list_columns", (site_id, list_id, top)),
        ("list_items", (site_id, list_id, top, _spec("filter", "text"), projection)),
        ("get_item", (site_id, list_id, item_id, projection)),
        ("create_item", (site_id, list_id, fields)),
        ("update_item", (site_id, list_id, item_id, etag, fields)),
        ("delete_item", (site_id, list_id, item_id, etag)),
        ("create_column", (
            site_id, list_id, _spec("name", "identifier", max_length=64),
            _spec("display_name", "text", required=True),
            *column_metadata[1:],
            _spec("column_type", "enum", values=SHAREPOINT_COLUMN_TYPES, required=True),
            _spec("choices", "choice_labels"),
        )),
        ("update_column", (site_id, list_id, column_id, *column_metadata)),
        ("create_list", (site_id, _spec("display_name", "text", required=True), _spec("description", "text"))),
    ):
        key = f"sharepoint.{action}"
        contracts[key] = OperationArguments(key=key, properties=properties)

    for service in ("sharepoint", "onedrive"):
        download = f"{service}.download_files"
        contracts[download] = OperationArguments(
            key=download,
            # No ranged-read argument is declared here on purpose. The multi-range helpers in
            # ``microsoft365/download_range.py`` are experimental and disconnected from the
            # handler, so a ``range_size`` argument would be accepted by the contract and then
            # silently ignored by the download -- which is exactly the drift this contract is
            # supposed to make impossible. It is declared again only when the handler honours it.
            properties=(
                _spec("drive_id", "identifier", required=True),
                *_file_item_arguments(),
            ),
            exclusions=(_exclusive(*_ITEM_FORMS),),
        )
        upload = f"{service}.upload_files"
        contracts[upload] = OperationArguments(
            key=upload,
            properties=(
                _spec("drive_id", "identifier", required=True),
                *_file_item_arguments(),
                _spec("content_base64", "base64", required=True),
                _spec("content_type", "media_type", max_length=MAX_MEDIA_TYPE_LENGTH),
                _spec("conflict_behavior", "enum", values=CONFLICT_BEHAVIORS),
                # The pre-``conflict_behavior`` boolean, kept working: ``true`` means ``replace``
                # and ``false`` means ``fail``. Deprecated, and refused alongside the definitive
                # name rather than silently outranking it.
                _spec("overwrite", "boolean"),
                _integer("chunk_size", CHUNK_SIZE_MULTIPLE, MAX_CHUNK_SIZE),
                # A write is confirmed by re-reading it unless the caller opts out explicitly.
                _spec("verify", "boolean"),
            ),
            exclusions=(
                _exclusive(*_ITEM_FORMS),
                _at_most_one(("overwrite",), ("conflict_behavior",)),
            ),
        )
        read = f"{service}.read"
        contracts[read] = OperationArguments(
            key=read,
            properties=(
                _spec("drive_id", "identifier", required=True),
                *_file_item_arguments(),
                _spec("select", "select"),
            ),
            exclusions=(_exclusive(*_ITEM_FORMS),),
        )
        search = f"{service}.search"
        contracts[search] = OperationArguments(
            key=search,
            properties=(
                _spec("query", "text", required=True),
                _spec("drive_id", "identifier"),
                _spec("site_id", "identifier"),
                _integer("top", 1, 100),
            ),
            # A search is scoped by one container at most: both would mean two different
            # searches and only one of them would be sent.
            exclusions=(_at_most_one(("drive_id",), ("site_id",)),),
        )

    return contracts


#: Every operation's argument contract. ``tests/test_validation.py`` pins that it covers the
#: registry exactly, and that each contract rejects a malformed specification.
ARGUMENT_CONTRACTS: Mapping[str, OperationArguments] = _build_contracts()


@dataclass(frozen=True)
class Rejection:
    """Why a call must not proceed, in a form both call sites can report identically.

    ``message`` is a sanitized reason (static template plus a bounded argument name). The
    ``pre_tool_call`` hook returns it as the block message and the dispatch path returns it in
    the tool payload, so the same payload yields the same answer wherever it is checked.
    """

    category: str
    message: str

    def __post_init__(self) -> None:
        if self.category not in CATEGORIES:
            raise ValueError(f"unknown microsoft 365 error category: {self.category!r}")

    def to_payload(self) -> dict[str, Any]:
        """The tool payload for this rejection."""
        return {"error": self.category, "message": self.message, "retryable": False}

    def to_error(self) -> GraphError:
        """The same rejection as a raisable taxonomy error (for handlers)."""
        return GraphError(self.category, self.message)


def _label(value: Any) -> str:
    """A bounded, sanitized argument name: never the value, never an unbounded string."""
    if isinstance(value, str) and _LABEL_PATTERN.match(value):
        return value
    return "<unnamed>"


def _named(value: Any) -> str:
    """A bounded, printable argument name for a message: unusable names are truncated."""
    if isinstance(value, str):
        cleaned = "".join(character if character.isprintable() else "?" for character in value)
        return cleaned[:48]
    return type(value).__name__


class _Failure(Exception):
    """Internal control flow: one argument rule failed, with a sanitized detail."""

    def __init__(self, detail: str):
        super().__init__(detail)
        self.detail = detail


@dataclass(frozen=True)
class _Context:
    key: str
    mode: str
    arguments: Mapping[str, Any]


def _reject(detail: str) -> None:
    raise _Failure(detail)


def _mismatch(value: Any, expected: str) -> str:
    return f"must be {expected} (got {type(value).__name__})"


def _validate_identifier(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    if not isinstance(value, str):
        _reject(f"{name} {_mismatch(value, 'a string identifier')}")
    if value != value.strip():
        _reject(f"{name} must not carry surrounding whitespace")
    if not value:
        _reject(f"{name} must not be blank")
    if len(value) > spec.max_length:
        _reject(f"{name} is longer than the {spec.max_length} characters this call accepts")
    if _ANY_CONTROL_PATTERN.search(value):
        _reject(f"{name} must not carry control characters")
    if name in USER_IDENTIFIERS and context.mode == "application" and value.lower() == "/me":
        _reject(
            f"{name} must be a real user id in application mode, not /me: application "
            "authentication has no signed-in user to resolve it to"
        )


def _validate_text(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del context
    if not isinstance(value, str):
        _reject(f"{name} {_mismatch(value, 'a string')}")
    if not value:
        _reject(f"{name} must not be blank")
    if len(value) > spec.max_length:
        _reject(f"{name} is longer than the {spec.max_length} characters this call accepts")
    if _CONTROL_PATTERN.search(value):
        _reject(f"{name} must not carry control characters")


def _validate_boolean(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del context, spec
    if type(value) is not bool:
        _reject(
            f"{name} {_mismatch(value, 'a real boolean')}: this call does not coerce strings "
            "or numbers into a boolean"
        )


def _validate_integer(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del context
    if type(value) is not int:
        _reject(f"{name} {_mismatch(value, 'an integer')}: this call does not coerce it")
    if not spec.minimum <= value <= spec.maximum:
        _reject(f"{name} must be between {spec.minimum} and {spec.maximum}")


def _validate_timestamp(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del spec
    if not isinstance(value, str):
        _reject(f"{name} {_mismatch(value, 'an ISO-8601 date and time string')}")
    if len(value) > _TIMESTAMP_MAX_LENGTH:
        _reject(f"{name} is longer than the {_TIMESTAMP_MAX_LENGTH} characters a date and time accepts")
    if "T" not in value:
        _reject(f"{name} must be a date and time, not a date")
    try:
        parsed = datetime.fromisoformat(value)
    except ValueError:
        _reject(f"{name} must be a valid ISO-8601 date and time")
    if parsed.tzinfo is None and "time_zone" not in context.arguments:
        _reject(
            f"{name} must carry a UTC offset or be accompanied by time_zone: an offsetless "
            "date and time would be applied in the wrong zone"
        )


def parse_task_timestamp(name: str, value: Any) -> datetime:
    """Convert a task write timestamp with an explicit offset to a generated-model value."""
    if isinstance(value, str) and len(value) <= _TIMESTAMP_MAX_LENGTH and "T" in value:
        try:
            value = datetime.fromisoformat(value)
        except ValueError:
            value = None
    if not isinstance(value, datetime) or value.utcoffset() is None:
        raise ValueError(f"{name} must be a valid ISO-8601 date and time with a UTC offset")
    return value


def _validate_time_zone(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del context
    if not isinstance(value, str):
        _reject(f"{name} {_mismatch(value, 'a time zone name')}")
    if value != value.strip():
        _reject(f"{name} must not carry surrounding whitespace")
    if not value:
        _reject(f"{name} must not be blank")
    if len(value) > spec.max_length:
        _reject(f"{name} is longer than the {spec.max_length} characters a time zone name accepts")
    if not _TIME_ZONE_PATTERN.match(value):
        _reject(
            f"{name} must be a time zone name such as America/Sao_Paulo or "
            "'Pacific Standard Time'"
        )


def _validate_etag(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del context
    if not isinstance(value, str):
        _reject(f"{name} {_mismatch(value, 'a string etag')}")
    if not value:
        _reject(f"{name} must not be blank")
    if len(value) > spec.max_length:
        _reject(f"{name} is longer than the {spec.max_length} characters an etag accepts")
    if not _ETAG_PATTERN.match(value):
        _reject(
            f"{name} must be a quoted or token etag: a wildcard or a value carrying control "
            "characters cannot be used as a precondition"
        )


def _validate_base64(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del context
    if not isinstance(value, str):
        _reject(f"{name} {_mismatch(value, 'a base64 encoded string')}")
    if len(value) > spec.max_length:
        _reject(
            f"{name} is larger than the {spec.max_length} encoded characters this call accepts"
        )
    if len(value) % 4 or not _BASE64_PATTERN.match(value):
        _reject(f"{name} must be padded base64 with the standard alphabet")
    padding = len(value) - len(value.rstrip("="))
    decoded_size = (len(value) // 4) * 3 - padding
    if decoded_size > MAX_UPLOAD_DECODED_BYTES:
        _reject(
            f"{name} decodes to more than the {MAX_UPLOAD_DECODED_BYTES} bytes this call "
            "accepts"
        )
    if decoded_size > BASE64_EXACT_DECODE_BYTES:
        # A payload this large is already resident in memory in its encoded form; decoding it here
        # would double the allocation for no extra safety. The alphabet, padding and length
        # checks above are exact, and the transfer layer decodes with ``validate=True`` under
        # its own bound before any byte is sent, so nothing malformed reaches Graph.
        return
    try:
        decoded = base64.b64decode(value, validate=True)
    except (binascii.Error, ValueError):
        _reject(f"{name} must be valid base64")
    if len(decoded) != decoded_size:
        _reject(f"{name} is not a well formed base64 payload")


def _validate_recipient(context: _Context, name: str, index: int, value: Any) -> None:
    del context
    label = f"{name}[{index}]"
    if isinstance(value, str):
        address = value
        if not _EMAIL_PATTERN.match(address):
            _reject(f"{label} must be an email address")
        return
    if not isinstance(value, Mapping):
        _reject(f"{label} {_mismatch(value, 'an email address or an address/name object')}")
    unknown = sorted(str(key) for key in value if key not in {"address", "name"})
    if unknown:
        _reject(
            f"{label} carries the unknown field {_named(unknown[0])}: a recipient accepts "
            "address and name"
        )
    address = value.get("address")
    if not isinstance(address, str) or not address:
        _reject(f"{label}.address must be an email address")
    if not _EMAIL_PATTERN.match(address):
        _reject(f"{label}.address must be an email address")
    if "name" in value:
        display = value["name"]
        if not isinstance(display, str):
            _reject(f"{label}.name {_mismatch(display, 'a string')}")
        if display != display.strip() or not display:
            _reject(f"{label}.name must be a non-blank, trimmed display name")
        if len(display) > MAX_IDENTIFIER_LENGTH:
            _reject(f"{label}.name is longer than {MAX_IDENTIFIER_LENGTH} characters")
        if _CONTROL_PATTERN.search(display):
            _reject(f"{label}.name must not carry control characters")


def _validate_recipients(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    if type(value) is not list:
        _reject(f"{name} {_mismatch(value, 'a list of recipients')}")
    if not value:
        _reject(f"{name} must not be empty")
    if len(value) > spec.max_items:
        _reject(f"{name} accepts at most {spec.max_items} recipients")
    for index, recipient in enumerate(value):
        _validate_recipient(context, name, index, recipient)


def _validate_select(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del context
    if type(value) is not list:
        _reject(f"{name} {_mismatch(value, 'a list of field names')}")
    if not value:
        _reject(f"{name} must not be empty")
    if len(value) > spec.max_items:
        _reject(f"{name} accepts at most {spec.max_items} field names")
    for index, entry in enumerate(value):
        if not isinstance(entry, str) or not _SELECT_PATTERN.match(entry):
            _reject(f"{name}[{index}] must be a Graph field name")


def _validate_path(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del context
    if not isinstance(value, str):
        _reject(f"{name} {_mismatch(value, 'a relative path string')}")
    if value != value.strip():
        _reject(f"{name} must not carry surrounding whitespace")
    if not value:
        _reject(f"{name} must not be blank")
    if len(value) > spec.max_length:
        _reject(f"{name} is longer than the {spec.max_length} characters a path accepts")
    if _CONTROL_PATTERN.search(value):
        _reject(f"{name} must not carry control characters")
    if "\\" in value:
        _reject(f"{name} must use forward slashes")
    if value.startswith("/"):
        _reject(f"{name} must be relative to the drive, not absolute")
    if ":" in value:
        _reject(f"{name} must not carry an addressing prefix")
    if any(segment in {"", ".", ".."} for segment in value.split("/")):
        _reject(f"{name} must not contain empty, current or parent path segments")


def _validate_enum(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del context
    if not isinstance(value, str) or value not in spec.values:
        _reject(f"{name} must be one of: {', '.join(spec.values)}")


def _validate_media_type(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    if not isinstance(value, str) or not _MEDIA_TYPE_PATTERN.match(value):
        _reject(f"{name} must be a media type such as text/plain")
    if len(value) > spec.max_length:
        _reject(f"{name} is longer than the {spec.max_length} characters a media type accepts")


def _validate_mapping(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    if not isinstance(value, Mapping):
        _reject(f"{name} {_mismatch(value, 'an object of fields to change')}")
    if not value:
        _reject(f"{name} must not be empty: an empty update changes nothing")
    allowed = [field_name for field_name, _ in spec.fields]
    accepted = set(allowed)
    for key in value:
        if not isinstance(key, str) or key not in accepted:
            _reject(
                f"{name}.{_named(key)} is not a field this call may change; the fields it "
                f"accepts are {', '.join(allowed)}"
            )
    for required_name in spec.require_fields:
        if required_name not in value:
            _reject(f"{name}.{required_name} is required when this call creates the item")
    for key, entry in value.items():
        if entry is None:
            _reject(f"{name}.{key} must carry a value, not None")
        if isinstance(entry, Mapping):
            _reject(f"{name}.{key} must be a flat value, not a nested object")
        kind = spec.field_kinds[key]
        _KIND_VALIDATORS[kind](
            context, f"{name}.{key}", entry, _field_spec(key, kind)
        )


def _sharepoint_scalar(value: Any) -> bool:
    if value is None or type(value) is bool:
        return True
    if type(value) is int:
        return -(2**53 - 1) <= value <= 2**53 - 1
    if type(value) is float:
        return math.isfinite(value)
    return (
        type(value) is str and len(value) <= _MAX_SHAREPOINT_FIELD_LENGTH
        and not _CONTROL_PATTERN.search(value)
        and not _SURROGATE_PATTERN.search(value)
    )


def _validate_sharepoint_fields(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del context, spec
    if not isinstance(value, Mapping) or not 1 <= len(value) <= _MAX_SHAREPOINT_FIELDS:
        _reject(f"{name} must be an object with 1 to {_MAX_SHAREPOINT_FIELDS} internal column names")
    for field, entry in value.items():
        if not isinstance(field, str) or not re.fullmatch(_COLUMN_NAME, field):
            _reject(f"{name} must use bounded SharePoint internal column names")
        scalars = entry if type(entry) is list else [entry]
        if len(scalars) > _MAX_SHAREPOINT_SCALARS or not all(map(_sharepoint_scalar, scalars)):
            _reject(f"{name} values must be bounded JSON scalars or flat arrays of scalars")


def _validate_choice_labels(context: _Context, name: str, value: Any, spec: ArgumentSpec) -> None:
    del context, spec
    if type(value) is not list or not 1 <= len(value) <= _MAX_SHAREPOINT_SCALARS:
        _reject(f"{name} must be a non-empty bounded list of choice labels")
    if any(
        type(label) is not str or not label.strip() or len(label) > _MAX_CHOICE_LABEL_LENGTH
        or _ANY_CONTROL_PATTERN.search(label) or _SURROGATE_PATTERN.search(label)
        for label in value
    ) or len(set(value)) != len(value):
        _reject(f"{name} must contain distinct non-blank choice labels without control characters")


#: One validator per kind. Adding a kind to :data:`KINDS` without adding it here is a
#: programming error, not a silently skipped check.
_KIND_VALIDATORS: Mapping[str, Any] = {
    "identifier": _validate_identifier,
    "text": _validate_text,
    "boolean": _validate_boolean,
    "integer": _validate_integer,
    "timestamp": _validate_timestamp,
    "time_zone": _validate_time_zone,
    "etag": _validate_etag,
    "base64": _validate_base64,
    "recipients": _validate_recipients,
    "path": _validate_path,
    "select": _validate_select,
    "enum": _validate_enum,
    "media_type": _validate_media_type,
    "mapping": _validate_mapping,
    "sharepoint_fields": _validate_sharepoint_fields,
    "choice_labels": _validate_choice_labels,
}


def _field_spec(field_name: str, kind: str) -> ArgumentSpec:
    """The spec of a bounded PATCH field: its kind's defaults plus its declared integer bounds."""
    bounds = PATCH_INTEGER_BOUNDS.get(field_name)
    if kind == "integer":
        if bounds is None:  # pragma: no cover - refused while the contract table is built
            raise OperationArgumentsError(
                f"{field_name} is an integer PATCH field with no declared bounds"
            )
        return _integer(field_name, bounds[0], bounds[1])
    return _spec(field_name, kind)


def _validate_arguments(context: _Context, contract: OperationArguments) -> None:
    supplied = {name: value for name, value in context.arguments.items() if name != "action"}
    for name in supplied:
        if not isinstance(name, str):
            _reject(
                f"{context.key} arguments must be named: a {type(name).__name__} key cannot "
                "be an argument name"
            )
    allowed = set(contract.property_names)
    unknown = sorted(name for name in supplied if name not in allowed)
    if unknown:
        _reject(
            f"the argument {_named(unknown[0])} is not accepted by {context.key}; accepted "
            f"arguments are {', '.join(contract.property_names)}"
        )

    for spec in contract.properties:
        if spec.name not in supplied:
            if spec.required:
                _reject(f"{spec.name} is required by {context.key}")
            continue
        value = supplied[spec.name]
        if value is None:
            _reject(f"{spec.name} must carry a value, not None")
        _KIND_VALIDATORS[spec.kind](context, spec.name, value, spec)

    for exclusion in contract.exclusions:
        present = [form for form in exclusion.forms if all(name in supplied for name in form)]
        if exclusion.mode == "exactly_one" and len(present) != 1:
            _reject(
                f"{context.key} requires exactly one of these argument forms: "
                f"{exclusion.description}"
            )
        if exclusion.mode == "at_most_one" and len(present) > 1:
            _reject(
                f"{context.key} accepts at most one of these argument forms: "
                f"{exclusion.description}"
            )


def validate_arguments(key: str, mode: str, arguments: Mapping[str, Any]) -> None:
    """Check declared arguments and endpoint-specific refinements without opening a client."""
    context = _Context(key=key, mode=mode, arguments=arguments)
    try:
        _validate_arguments(context, ARGUMENT_CONTRACTS[key])
        if key in _SHAREPOINT_LIST_KEYS:
            _validate_sharepoint_list_arguments(context)
        if key in _SHAREPOINT_WRITE_KEYS:
            _validate_sharepoint_write_arguments(context)
    except _Failure as failure:
        raise GraphError("validation_error", f"microsoft365.{key}: {failure.detail}") from None


_SHAREPOINT_WRITE_KEYS = frozenset(f"sharepoint.{action}" for action in SHAREPOINT_WRITE_ACTIONS)
_SHAREPOINT_LIST_KEYS = frozenset(f"sharepoint.{action}" for action in SHAREPOINT_LIST_ACTIONS) | _SHAREPOINT_WRITE_KEYS


def _validate_sharepoint_list_arguments(context: _Context) -> None:
    arguments = context.arguments
    if context.key == "sharepoint.list_sites":
        query = arguments.get("query")
        if query is None and context.mode == "delegated":
            _reject("query is required for delegated site search")
        if query is not None and (not query.strip() or _ANY_CONTROL_PATTERN.search(query)):
            _reject("query must be non-blank and free of control characters")
    for name in ("site_id", "list_id", "item_id", "column_id"):
        value = arguments.get(name)
        if value is not None and (value in {".", ".."} or any(char in value for char in "/\\%")):
            _reject(f"{name} must be a single Graph identifier")
    for name in arguments.get("select", ()):
        if not re.fullmatch(_COLUMN_NAME, name):
            _reject("select must contain SharePoint column internal names")
    expression = arguments.get("filter")
    if expression is not None and (
        _ANY_CONTROL_PATTERN.search(expression) or not _LIST_ITEM_FILTER.fullmatch(expression)
    ):
        _reject("filter must be a single comparison or startswith on fields/<internal_name>")


def _validate_sharepoint_write_arguments(context: _Context) -> None:
    arguments = context.arguments
    action = context.key.split(".")[1]
    for name in ("site_id", "list_id", "item_id", "column_id", "display_name", "description"):
        value = arguments.get(name)
        if value is not None and (not value.strip() or _SURROGATE_PATTERN.search(value)):
            _reject(f"{name} must be non-blank and valid Unicode")
    if action in {"update_item", "delete_item"}:
        etag = arguments["etag"]
        if not _SHAREPOINT_ETAG.fullmatch(etag) or etag in {'"*"', 'W/"*"'}:
            _reject("etag must be one concrete quoted SharePoint item ETag")
    if action == "create_column":
        name = arguments.get("name")
        if name is not None and not re.fullmatch(_COLUMN_NAME, name):
            _reject("name must be a SharePoint column internal name")
        if ("choices" in arguments) != (arguments["column_type"] == "choice"):
            _reject("choices is required for choice columns and is only accepted for that type")
    if action == "update_column" and not any(name in arguments for name in SHAREPOINT_COLUMN_METADATA):
        _reject("at least one supported column metadata property is required")


def _check_bound_user(settings: Settings, key: str, arguments: Mapping[str, Any]) -> Rejection | None:
    """Enforce the configured profile's single-user resource boundary."""
    configured = settings.user_id.strip()
    definition = OPERATION_REGISTRY[key]
    if "user_id" not in definition.required_identifiers:
        return None
    supplied = arguments.get("user_id")
    if not configured:
        return Rejection(
            "configuration_error",
            f"microsoft365.{key}: a configured user_id is required for this user-scoped operation",
        )
    if not isinstance(supplied, str) or not supplied.strip() or supplied.strip() != configured:
        return Rejection(
            "validation_error",
            f"microsoft365.{key}: user_id is outside the configured single-user resource boundary",
        )
    return None


def check(settings: Settings | None, *, service: Any, arguments: Any) -> Rejection | None:
    """Reject a call that must not reach approval, a handler, a secret or a Graph client.

    Returns ``None`` when the call may proceed, otherwise a :class:`Rejection` naming the
    category and a sanitized reason. Both call sites use this function with the same payload,
    so the hook's block message and the dispatch path's error payload cannot disagree. The
    payload is never modified: the arguments that pass this check are the arguments that are
    approved and executed.
    """
    if not isinstance(service, str) or service not in OPERATIONS:
        return Rejection(
            "validation_error", f"microsoft365: {_named(service)} is not a declared service"
        )
    if settings is None:
        return Rejection(
            "configuration_error",
            f"microsoft365.{service}: the plugin configuration is unusable, so no operation "
            "may be run",
        )
    if not isinstance(arguments, Mapping):
        # The exact literal the hook already answered with before WP13, so the hook's early
        # guard and this validator cannot report two different things for the same payload.
        return Rejection("validation_error", "Microsoft 365 arguments must be an object")
    operation = arguments.get("action")
    if not isinstance(operation, str) or not operation:
        return Rejection(
            "validation_error",
            f"microsoft365.{service}: a string operation name is required as 'action'",
        )
    key = f"{service}.{operation}"
    definition = OPERATION_REGISTRY.get(key)
    if definition is None:
        return Rejection(
            "validation_error",
            f"microsoft365.{service}: {_named(operation)} is not a declared operation; "
            f"declared operations are {', '.join(OPERATIONS[service])}",
        )
    # The mode is a property of the whole call: an operation this mode cannot run is refused
    # as unsupported before its enablement is even considered, so an unavailable mode is never
    # reported as a configuration problem.
    support = definition.support_for(settings.authentication_mode)
    if support is None or support.status in {"unsupported_auth_mode", "not_implemented"}:
        reason = (
            support.reason
            if support is not None
            else (
                f"the configured authentication mode {_named(settings.authentication_mode)} is "
                "not supported"
            )
        )
        return Rejection("unsupported_auth_mode", f"microsoft365.{key}: {reason}")
    if operation not in settings.selected(service):
        return Rejection(
            "validation_error",
            f"microsoft365.{key} is disabled by the plugin configuration; enable "
            f"capabilities.{service}.{operation} to use it",
        )
    contract = ARGUMENT_CONTRACTS.get(key)
    if contract is None:
        # Unreachable while the contract table covers the registry (a test pins that); if it
        # ever happens, refusing is the only safe answer.
        return Rejection(
            "configuration_error",
            f"microsoft365.{key} has no argument contract, so it cannot be validated",
        )
    try:
        validate_arguments(key, settings.authentication_mode, arguments)
    except GraphError as failure:
        return Rejection(failure.category, failure.message)
    boundary_rejection = _check_bound_user(settings, key, arguments)
    if boundary_rejection is not None:
        return boundary_rejection
    # Executability is re-checked here, not only in the dispatch path and the hook's own gate.
    # This function is documented as the layer that refuses a call which must not reach
    # approval, a handler, a secret or a client; leaving executability out of it made that
    # claim false for a write whose mode support is `supported` while the catalogue withholds it
    # (the delegated case this milestone promoted). The message is the same one the dispatch
    # path returns, so the two doors report one verdict.
    if not operation_status(settings.authentication_mode, service, operation).executable:
        return Rejection(
            "operation_not_implemented",
            f"Microsoft 365 operation is not executable: {service}.{operation}",
        )
    return None


def operation_schema(key: str, *, mode: str | None = None) -> dict[str, Any]:
    """The JSON schema of one operation's arguments, derived from the same contract.

    This is the per-action schema WP13 owes: the model-facing surface of one operation, with
    ``additionalProperties`` off so an undeclared argument cannot be smuggled past the schema
    that the validator would reject anyway.
    """
    contract = ARGUMENT_CONTRACTS.get(key)
    if contract is None:
        raise KeyError(f"{key} has no argument contract")
    operation = key.split(".", 1)[1]
    properties: dict[str, Any] = {"action": {"type": "string", "enum": [operation]}}
    for spec in contract.properties:
        properties[spec.name] = _schema_for(spec)
    required = ["action"] + sorted(spec.name for spec in contract.properties if spec.required)
    if key == "sharepoint.list_sites":
        properties["query"].update(
            pattern=r"\S", description="Site search text. Required in delegated mode.",
        )
        if mode == "delegated":
            required.append("query")
    if key in {"sharepoint.list_items", "sharepoint.get_item"}:
        properties["select"]["items"]["pattern"] = f"^{_COLUMN_NAME}$"
        properties["select"]["description"] = "SharePoint column internal names to expand."
    if key in {"sharepoint.update_item", "sharepoint.delete_item"}:
        properties["etag"]["description"] = "One concrete quoted ETag from get_item or list_items."
    if key == "sharepoint.create_column":
        properties["choices"]["description"] = "Required for choice columns and accepted only for that type."
    if key == "sharepoint.list_items":
        properties["filter"]["description"] = (
            "One OData comparison or startswith on fields/<internal_name>."
        )
    return {
        "type": "object",
        "properties": properties,
        "required": required,
        "additionalProperties": False,
    }


def _schema_for(spec: ArgumentSpec) -> dict[str, Any]:
    if spec.kind == "integer":
        return {"type": "integer", "minimum": spec.minimum, "maximum": spec.maximum}
    if spec.kind == "boolean":
        return {"type": "boolean"}
    if spec.kind in {"select", "recipients"}:
        items: dict[str, Any] = {"type": "string", "maxLength": 64}
        if spec.kind == "recipients":
            items = {
                "oneOf": [
                    {"type": "string", "maxLength": 318, "description": "an email address"},
                    {
                        "type": "object",
                        "properties": {"address": {"type": "string", "maxLength": 318}, "name": {"type": "string", "maxLength": MAX_IDENTIFIER_LENGTH}},
                        "required": ["address"],
                        "additionalProperties": False,
                    },
                ]
            }
        return {"type": "array", "items": items, "minItems": 1, "maxItems": spec.max_items}
    if spec.kind == "enum":
        return {"type": "string", "enum": list(spec.values)}
    if spec.kind == "sharepoint_fields":
        scalar = {
            "type": ["string", "number", "boolean", "null"],
            "maxLength": _MAX_SHAREPOINT_FIELD_LENGTH,
        }
        return {
            "type": "object", "minProperties": 1, "maxProperties": _MAX_SHAREPOINT_FIELDS,
            "propertyNames": {"pattern": f"^{_COLUMN_NAME}$"},
            "additionalProperties": {"anyOf": [
                scalar, {"type": "array", "maxItems": _MAX_SHAREPOINT_SCALARS, "items": scalar},
            ]},
        }
    if spec.kind == "choice_labels":
        return {
            "type": "array", "minItems": 1, "maxItems": _MAX_SHAREPOINT_SCALARS,
            "uniqueItems": True,
            "items": {"type": "string", "minLength": 1, "maxLength": _MAX_CHOICE_LABEL_LENGTH},
        }
    if spec.kind == "mapping":
        return {
            "type": "object",
            "additionalProperties": False,
            "minProperties": 1,
            "properties": {
                name: _schema_for(_field_spec(name, kind)) for name, kind in spec.fields
            },
            "required": sorted(spec.require_fields),
        }
    schema: dict[str, Any] = {"type": "string", "maxLength": spec.max_length}
    if spec.kind == "timestamp":
        schema["maxLength"] = _TIMESTAMP_MAX_LENGTH
        schema["description"] = "an ISO-8601 date and time; add time_zone when it has no offset"
    return schema
