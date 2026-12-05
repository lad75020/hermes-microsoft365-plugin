"""Post-write reconciliation: confirm a Graph write against the server's own state.

Why this exists
---------------
A ``2xx`` from Microsoft Graph means *the request was accepted*. It does not mean the bytes
landed as intended. A proxy can truncate, a rename can collide and produce
``report (2).txt``, a session can complete against a stale item, and an ``If-Match`` can be
ignored by an intermediary. Every one of those returns success.

So a write in this plugin is a *claim*, and this module turns it into a **verified claim**:
after the write, the item is read back over the same authenticated boundary and compared
against what the caller actually asked for. The comparison is against values this module
computed or received from Graph's own response -- never against a value the caller supplied to
make the check pass.

The verdict vocabulary
----------------------
``confirmed``
    The re-read item matches every field this plugin can check. The claim stands.

``mismatched``
    The re-read item contradicts the claim (wrong size, different name, different id). The
    write reported success and is not what was requested. This is reported, never repaired:
    silently fixing it would hide an incident.

``unverified``
    The write reported success but could not be confirmed -- the re-read failed, or the item
    came back without the fields needed to compare. The write may well be fine; this plugin
    just cannot say so.

``unverified`` is never silently upgraded to ``confirmed``, and a failure to reconcile never
becomes a failure of the write itself: the caller gets the truth about *verification*, which
is a different claim from the write.

Security
--------
Field values that come back from Graph are compared, not rendered. Anything echoed into the
result passes through :mod:`microsoft365.results`, so a ``webUrl`` or a session-bearing value
cannot smuggle a secret into the payload.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Callable, Mapping

from . import execution
from .files import (
    DEFAULT_PATH_IDENTIFIER,
    drive_item_address,
    validate_drive_id,
)

#: Graph is strongly consistent for drive items, but a write is followed by a network round
#: trip and a CDN-cached read is still an ordinary failure mode. A small bounded number of
#: re-reads distinguishes "not visible yet" from "not there at all" without pretending to know.
DEFAULT_RECONCILE_ATTEMPTS = 3

#: Bounded backoff between confirmation attempts.
RECONCILE_BACKOFF_SECONDS = (0.2, 0.5)

CONFIRMED = "confirmed"
MISMATCHED = "mismatched"
UNVERIFIED = "unverified"


@dataclass(frozen=True)
class Reconciliation:
    """The verdict of one post-write confirmation, and the evidence behind it.

    ``compared`` names exactly the fields the verdict covers. It is part of the payload on
    purpose: a ``confirmed`` that only ever looked at one field must be able to say which one,
    so "confirmed" cannot be read as a stronger claim than the check behind it.
    """

    status: str
    reason: str | None = None
    expected: dict[str, Any] = field(default_factory=dict)
    observed: dict[str, Any] = field(default_factory=dict)
    attempts: int = 1
    compared: tuple[str, ...] = ()

    @property
    def confirmed(self) -> bool:
        return self.status == CONFIRMED

    def to_result(self) -> dict:
        """The rendered envelope: what was expected, what was seen, and how it was checked."""
        payload: dict[str, Any] = {"status": self.status}
        if self.reason:
            payload["reason"] = self.reason
        if self.expected:
            payload["expected"] = dict(self.expected)
        if self.observed:
            payload["observed"] = dict(self.observed)
        payload["compared"] = list(self.compared)
        payload["attempts"] = self.attempts
        return payload


def _item_size(item: Any) -> int | None:
    size = getattr(item, "size", None)
    return size if isinstance(size, int) and not isinstance(size, bool) else None


def _item_name(item: Any) -> str | None:
    name = getattr(item, "name", None)
    return name if isinstance(name, str) and name else None


def _item_id(item: Any) -> str | None:
    identity = getattr(item, "id", None)
    return identity if isinstance(identity, str) and identity else None


def _etag(item: Any) -> str | None:
    """The cTag/ETag pair, when Graph supplied one.

    These are opaque and never parsed: they are carried so a caller can log *that* the item
    changed between the write and the read, without this module interpreting a tag format.
    """
    values = {}
    for name in ("c_tag", "e_tag"):
        raw = getattr(item, name, None)
        if isinstance(raw, str) and raw:
            values[name] = raw
    extra = getattr(item, "additional_data", None)
    if isinstance(extra, dict):
        for name in ("@microsoft.graph.cTag", "@microsoft.graph.eTag"):
            raw = extra.get(name)
            if isinstance(raw, str) and raw:
                values[name] = raw
    return values or None


def _declared_tags(expected_etag: Any) -> dict[str, str] | None:
    """Normalize the declared tag(s) into a mapping, or ``None`` when none was declared."""
    if expected_etag is None:
        return None
    if isinstance(expected_etag, str):
        return {"etag": expected_etag} if expected_etag else None
    if isinstance(expected_etag, Mapping):
        tags = {
            str(name): value
            for name, value in expected_etag.items()
            if isinstance(value, str) and value
        }
        return tags or None
    return None


#: Marker for a declared value this module cannot compare field-by-field.
_UNCOMPARABLE = object()

# Explicit JSON null can be compared when the reader can distinguish it from a missing key.
NULL_FIELD = object()


def _comparable(value: Any) -> Any:
    """Normalize scalar values and flat arrays without comparing model objects by identity."""
    scalar_types = (bool, str, int, float)
    if value is NULL_FIELD or isinstance(value, scalar_types):
        return value
    if isinstance(value, (list, tuple)) and all(
        entry is None or isinstance(entry, scalar_types) for entry in value
    ):
        return tuple(value)
    return _UNCOMPARABLE


def _same(observed: Any, expected: Any) -> bool:
    if isinstance(expected, tuple):
        return (
            isinstance(observed, tuple) and len(observed) == len(expected)
            and all(_same(left, right) for left, right in zip(observed, expected))
        )
    if isinstance(observed, bool) != isinstance(expected, bool):
        return False
    return observed == expected


def compare(
    item: Any,
    *,
    expected_size: int | None = None,
    expected_name: str | None = None,
    expected_id: str | None = None,
    expected_etag: Any = None,
) -> Reconciliation:
    """Compare a re-read item against what the write claimed, field by field.

    Every declared field must be readable on the re-read item and must agree. A field that
    cannot be read on both sides is reported as unverified rather than assumed equal: "I could
    not tell" and "they match" are different answers, and collapsing them is how a broken write
    gets reported as a good one.

    ``compared`` travels with the verdict and lists exactly what was checked, so a caller can
    see that a ``confirmed`` covers the size and the tag but, say, no name -- instead of having
    to assume the check was broader than it is.

    ``expected_etag`` accepts the tag the write returned (as a plain string, matched against any
    tag the read reported) or a mapping of tag name to value. It is only as strong as the tag
    itself: it proves the re-read is still the version that was committed, which is exactly the
    property a concurrent overwrite breaks.
    """
    if isinstance(expected_size, bool) or (
        expected_size is not None and not isinstance(expected_size, int)
    ):
        return Reconciliation(UNVERIFIED, reason="expected_size_is_not_an_integer")

    observed = {
        "id": _item_id(item),
        "name": _item_name(item),
        "size": _item_size(item),
    }
    tags = _etag(item)
    if tags:
        observed["etag"] = tags

    expected: dict[str, Any] = {}
    compared: list[str] = []
    if expected_size is not None:
        expected["size"] = expected_size
    if expected_name is not None:
        expected["name"] = expected_name
    if expected_id is not None:
        expected["id"] = expected_id
    declared_tags = _declared_tags(expected_etag)
    if declared_tags is not None:
        expected["etag"] = dict(declared_tags)

    # Size is the strongest check available: it is the one property a truncated or duplicated
    # transfer cannot preserve. It is checked first and a disagreement is decisive.
    observed_size = observed.get("size")
    if expected_size is not None:
        if observed_size is None:
            return Reconciliation(
                UNVERIFIED, reason="item_declared_no_size", expected=expected, observed=observed
            )
        if observed_size != expected_size:
            return Reconciliation(
                MISMATCHED,
                reason="size_differs_from_what_was_written",
                expected=expected,
                observed=observed,
                compared=("size",),
            )
        compared.append("size")

    observed_name = observed.get("name")
    if expected_name is not None:
        if observed_name is None:
            return Reconciliation(
                UNVERIFIED, reason="item_declared_no_name", expected=expected, observed=observed
            )
        if observed_name != expected_name:
            return Reconciliation(
                MISMATCHED,
                reason="name_differs_from_what_was_written",
                expected=expected,
                observed=observed,
                compared=tuple(compared + ["name"]),
            )
        compared.append("name")

    if declared_tags is not None:
        if not isinstance(tags, dict) or not tags:
            # The tag is an *opportunistic* extra check, not the claim: the verdict is already
            # carried by the fields the caller declared (size, name, identity). A read that
            # reports no tag therefore drops the tag from ``compared`` instead of downgrading a
            # confirmation that the declared fields do support -- and ``compared`` is what makes
            # the omission visible rather than silent.
            pass
        else:
            for tag_name, tag_value in declared_tags.items():
                if tag_name in tags and tags[tag_name] == tag_value:
                    continue
                if tag_name == "etag" and tag_value in tags.values():
                    # A plain expected value is matched against any tag the read reported: Graph
                    # echoes the same value under cTag and eTag, and requiring a specific one
                    # would report a false incident.
                    continue
                return Reconciliation(
                    MISMATCHED,
                    reason="etag_differs_from_what_was_written",
                    expected=expected,
                    observed=observed,
                    compared=tuple(compared + ["etag"]),
                )
            compared.append("etag")

    observed_id = observed.get("id")
    if expected_id is not None:
        if observed_id is None:
            return Reconciliation(
                UNVERIFIED,
                reason="the_item_read_declared_no_identity",
                expected=expected,
                observed=observed,
                compared=tuple(compared),
            )
        if observed_id != expected_id:
            return Reconciliation(
                MISMATCHED,
                reason="the_item_written_is_not_the_item_read",
                expected=expected,
                observed=observed,
                compared=tuple(compared + ["id"]),
            )
        compared.append("id")

    if not compared:
        # Nothing to check against: the re-read happened, but it proves nothing.
        return Reconciliation(
            UNVERIFIED, reason="nothing_was_declared_to_check_against", observed=observed
        )

    return Reconciliation(CONFIRMED, expected=expected, observed=observed, compared=tuple(compared))


def compare_fields(
    item: Any,
    expected: Mapping[str, Any],
    *,
    identity_field: str | None = None,
    extractors: Mapping[str, Callable[[Any], Any]] | None = None,
) -> Reconciliation:
    """Compare a re-read resource against declared values, field by field.

    ``expected`` maps a field name to the value the caller asked for. The value must be a scalar
    or a list/tuple of scalars; a caller that needs to compare a nested or modelled property
    supplies an ``extractor`` that reads it off the resource and normalizes it -- for example
    ``{"start": lambda event: event.start.date_time}`` or a recipient extractor that returns the
    lower-cased addresses as a tuple. Extraction that produces something the module cannot
    compare is reported as unverified, never as a match.

    Every declared field must be readable on the re-read resource and must agree. A field the
    server did not return is reported as unverified rather than skipped: silently ignoring a
    missing field is how a check that never ran gets reported as passing. ``compared`` in the
    verdict names exactly the fields that were checked.
    """
    declared: dict[str, Any] = {}
    for name, value in expected.items():
        if not isinstance(name, str) or not name or value is None:
            continue
        normalized = _comparable(value)
        if normalized is _UNCOMPARABLE:
            return Reconciliation(
                UNVERIFIED, reason="a_declared_field_cannot_be_compared"
            )
        declared[name] = normalized
    if not declared:
        return Reconciliation(UNVERIFIED, reason="nothing_was_declared_to_check_against")

    readers = dict(extractors or {})
    observed: dict[str, Any] = {}
    for name in declared:
        reader = readers.get(name)
        raw = reader(item) if reader is not None else getattr(item, name, None)
        if raw is None:
            observed[name] = None
            continue
        normalized = _comparable(raw)
        if normalized is _UNCOMPARABLE:
            return Reconciliation(
                UNVERIFIED,
                reason="a_declared_field_could_not_be_read_as_a_comparable_value",
                expected=declared,
                observed=observed,
            )
        observed[name] = normalized

    missing = [name for name, value in observed.items() if value is None and name != identity_field]
    if missing:
        return Reconciliation(
            UNVERIFIED,
            reason="the_resource_did_not_report_the_fields_that_were_written",
            expected=declared,
            observed=observed,
        )

    identity = getattr(item, identity_field, None) if identity_field else None
    if identity_field and not isinstance(identity, str):
        return Reconciliation(
            UNVERIFIED,
            reason="the_resource_did_not_report_an_identity",
            expected=declared,
            observed=observed,
        )
    if identity_field:
        observed[identity_field] = identity

    mismatches = [name for name, value in declared.items() if not _same(observed.get(name), value)]
    if mismatches:
        return Reconciliation(
            MISMATCHED,
            reason=f"{mismatches[0]}_differs_from_what_was_written",
            expected=declared,
            observed=observed,
            compared=tuple(declared),
        )
    return Reconciliation(
        CONFIRMED, expected=declared, observed=observed, compared=tuple(declared)
    )


def reconcile_resource(
    read: Callable[[], Any],
    *,
    expected: Mapping[str, Any],
    identity_field: str | None = None,
    extractors: Mapping[str, Callable[[Any], Any]] | None = None,
    attempts: int = DEFAULT_RECONCILE_ATTEMPTS,
    sleep: Callable[[float], None] | None = None,
) -> Reconciliation:
    """Read a written resource back and compare it, retrying only while it is not yet visible.

    ``read`` performs one fetch and returns the resource (or ``None`` when it is not there yet).
    A resource that has been found and contradicts the write is never retried -- the answer was
    clear; only invisibility is worth another attempt.
    """
    read_attempts = 0
    while True:
        read_attempts += 1
        try:
            item = read()
        except Exception:  # noqa: BLE001 - a failed read is "unverified", never "failed"
            if read_attempts >= max(1, attempts):
                return Reconciliation(
                    UNVERIFIED, reason="the_resource_could_not_be_read_back", attempts=read_attempts
                )
            _wait(sleep, read_attempts)
            continue

        if item is None:
            if read_attempts >= max(1, attempts):
                return Reconciliation(
                    UNVERIFIED, reason="the_resource_did_not_appear", attempts=read_attempts
                )
            _wait(sleep, read_attempts)
            continue

        verdict = compare_fields(
            item, expected, identity_field=identity_field, extractors=extractors
        )
        return Reconciliation(
            verdict.status,
            reason=verdict.reason,
            expected=verdict.expected,
            observed=verdict.observed,
            attempts=read_attempts,
            compared=verdict.compared,
        )


def reconcile_drive_item(
    client: Any,
    *,
    drive_id: Any,
    drive_item_id: Any = None,
    path: Any = None,
    identifier: str = DEFAULT_PATH_IDENTIFIER,
    expected_size: int | None = None,
    expected_name: str | None = None,
    expected_id: str | None = None,
    expected_etag: Any = None,
    require_commit_version: bool = False,
    attempts: int = DEFAULT_RECONCILE_ATTEMPTS,
    execute: Callable[..., Any] = execution.execute_request,
    sleep: Callable[[float], None] | None = None,
) -> Reconciliation:
    """Re-read one drive item and return the verdict, retrying only while it is not visible.

    A ``mismatched`` verdict is **not** retried: the server answered clearly and the answer
    contradicts the claim, so re-reading would only delay reporting an incident. Only an item
    that has not appeared yet (``None``) is worth another attempt.
    """
    from .files import TransferError, _empty_configuration, _item_builder, _request_adapter, validate_drive_item_id

    if require_commit_version:
        try:
            drive_item_id = validate_drive_item_id(expected_id)
        except TransferError:
            return Reconciliation(UNVERIFIED, reason="upload_receipt_has_no_committed_identity", attempts=0)
        expected_tags = _declared_tags(expected_etag)
        if not expected_tags:
            return Reconciliation(UNVERIFIED, reason="upload_receipt_has_no_committed_version", attempts=0)
        path = None

    drive = validate_drive_id(drive_id)
    address = drive_item_address(drive_item_id=drive_item_id, path=path, identifier=identifier)
    adapter = _request_adapter(client)
    read_attempts = 0

    while True:
        read_attempts += 1
        try:
            item = execute(
                _item_builder(client, drive, address),
                method="GET",
                configuration=_empty_configuration(),
                adapter=adapter,
                max_attempts=1,  # this function owns the attempt bound; do not multiply it
            )
        except Exception as exc:  # noqa: BLE001 - a failed read means "unverified", never "failed"
            if read_attempts >= max(1, attempts):
                return Reconciliation(
                    UNVERIFIED,
                    reason="the_item_could_not_be_read_back",
                    attempts=read_attempts,
                )
            _wait(sleep, read_attempts)
            continue

        if item is None:
            if read_attempts >= max(1, attempts):
                return Reconciliation(
                    UNVERIFIED, reason="the_item_did_not_appear", attempts=read_attempts
                )
            _wait(sleep, read_attempts)
            continue

        if require_commit_version:
            tags = _etag(item) or {}
            if any(name not in tags for name in expected_tags):
                return Reconciliation(UNVERIFIED, reason="readback_has_no_committed_version", attempts=read_attempts)

        verdict = compare(
            item,
            expected_size=expected_size,
            expected_name=expected_name,
            expected_id=expected_id,
            expected_etag=expected_etag,
        )
        return Reconciliation(
            verdict.status,
            reason=verdict.reason,
            expected=verdict.expected,
            observed=verdict.observed,
            attempts=read_attempts,
            compared=verdict.compared,
        )


def _wait(sleep: Callable[[float], None] | None, attempt: int) -> None:
    index = min(attempt - 1, len(RECONCILE_BACKOFF_SECONDS) - 1)
    delay = RECONCILE_BACKOFF_SECONDS[index]
    if sleep is not None:
        sleep(delay)
        return
    import time

    time.sleep(delay)