"""Write promotion: every write is executable exactly where its own mode matrix supports it.

The policy this file pins is the inverse of the one it used to pin. Writes are no longer
withheld: they were implemented, contract-pinned and exercised offline, and the product decision
that kept them out of the model surface has been taken. What must remain true is that promotion
is *not* a blanket flip:

* a write is executable only in an authentication mode whose permission record can carry it, so
  the Teams sends stay delegated-only and the To Do writes stay out of application mode, where
  their write support is ``not_verified``;
* every executable write is model-facing and asks the host for an approval decision on every
  call;
* a write the matrix does not support is still refused at the hook *and* at dispatch, before a
  handler, a secret, a credential or a client is reached.
"""
import json

import pytest

from microsoft365.contract import (
    OPERATION_REGISTRY,
    WRITE_OPERATIONS,
    Settings,
    operation_status,
)
from microsoft365.registration import (
    HANDLER_TABLE,
    active_actions,
    schema_for,
    service_tool_handler,
)

MODES = ("application", "delegated")


def _settings(mode: str) -> Settings:
    services = ("outlook", "calendar", "sharepoint", "onedrive", "teams", "todo", "planner")
    return Settings.from_mapping(
        {
            "tenant_id": "tenant",
            "client_id": "client",
            "user_id": "user@example.com",
            "authentication_mode": mode,
            "capabilities": {service: True for service in services},
        }
    )


def _supported_in(definition, mode: str) -> bool:
    """Whether the operation's own mode record allows execution in ``mode``."""
    support = definition.support_for(mode)
    if support is None or not definition.executable:
        return False
    return support.status not in {"unsupported_auth_mode", "not_implemented", "not_verified"}


def _writes() -> dict[str, object]:
    return {
        key: definition
        for key, definition in OPERATION_REGISTRY.items()
        if definition.write
    }


class _RecordingContext:
    """The smallest context ``register_plugin`` accepts, recording what it registers."""

    def __init__(self, configuration):
        self._configuration = configuration
        self.tools: dict[str, dict] = {}
        self.hooks: dict[str, object] = {}

    def get_config(self, name, default=None):
        return self._configuration.get(name, default)

    def register_tool(self, *, name, toolset=None, schema=None, handler=None, **kwargs):
        del toolset, kwargs
        self.tools[name] = {"schema": schema, "handler": handler}

    def register_hook(self, name, callback):
        self.hooks[name] = callback


def _registered(mode: str):
    from microsoft365 import register

    context = _RecordingContext(
        {
            "tenant_id": "tenant",
            "client_id": "client",
            "user_id": "user@example.com",
            "authentication_mode": mode,
            "capabilities": {service: True for service in (
                "outlook", "calendar", "sharepoint", "onedrive", "teams", "todo", "planner"
            )},
        }
    )
    register(context)
    return context


@pytest.mark.parametrize("mode", MODES)
def test_every_write_is_executable_exactly_where_its_mode_matrix_supports_it(mode):
    """Promotion follows the permission matrix, not the write list."""
    settings = _settings(mode)
    writes = _writes()
    assert writes

    for key, definition in writes.items():
        service, operation = key.split(".", 1)
        expected = _supported_in(definition, mode)
        assert operation_status(mode, service, operation).executable is expected, key
        assert (operation in active_actions(settings, service)) is expected, key
        if expected:
            assert key in HANDLER_TABLE, key


@pytest.mark.parametrize("mode", MODES)
def test_the_model_surface_offers_exactly_the_executable_actions(mode):
    settings = _settings(mode)
    for service in ("outlook", "calendar", "sharepoint", "onedrive", "teams", "todo", "planner"):
        actions = active_actions(settings, service)
        schema = schema_for(service, actions)
        offered = set(schema["parameters"]["properties"]["action"]["enum"])
        assert offered == set(actions), service
        for key, definition in _writes().items():
            write_service, operation = key.split(".", 1)
            if write_service != service:
                continue
            assert (operation in offered) is _supported_in(definition, mode), key


@pytest.mark.parametrize("mode", MODES)
def test_every_executable_write_asks_for_approval_and_every_unsupported_one_is_blocked(mode):
    context = _registered(mode)
    hook = context.hooks["pre_tool_call"]

    for key, definition in _writes().items():
        service, operation = key.split(".", 1)
        payload = _minimal_payload(key)
        if payload is None:
            continue
        directive = hook(tool_name=f"microsoft365_{service}", args=payload)
        assert directive is not None, key
        if _supported_in(definition, mode):
            assert directive["action"] == "approve", key
            assert directive["rule_key"] == f"microsoft365.{key}", key
        else:
            assert directive["action"] == "block", key
            # Two independent refusals can answer here, and both are correct: the mode matrix
            # refuses the permission (Teams in application mode) or the executability gate
            # refuses the operation. Either way the message names the operation it refused.
            assert key in directive["message"], key


@pytest.mark.parametrize("mode", MODES)
def test_a_write_the_matrix_does_not_support_never_reaches_a_handler(mode):
    settings = _settings(mode)
    for key, definition in _writes().items():
        if _supported_in(definition, mode):
            continue
        service, operation = key.split(".", 1)
        called: list = []
        refused = json.loads(
            service_tool_handler(
                service,
                {"action": operation},
                settings=settings,
                dispatch_table={key: lambda args: called.append(args)},
            )
        )
        assert refused["error"] == "operation_not_implemented", key
        assert not called, key


def _minimal_payload(key: str):
    """A contract-valid, runtime-free payload for one write, or ``None`` when not buildable.

    The values are opaque placeholders: the hook validates shape and gates execution, it never
    contacts a service, so no real identifier is needed.
    """
    user, drive = "user@example.com", "drive-1"
    site = {"site_id": "site-1"}
    sharepoint_list = {**site, "list_id": "list-1"}
    item = {**sharepoint_list, "item_id": "42", "etag": '"version-1"'}
    payloads = {
        "outlook.create_draft": {
            "action": "create_draft", "user_id": user, "subject": "s",
            "body": "b", "to_recipients": ["a@example.com"],
        },
        "outlook.send": {"action": "send", "user_id": user, "message_id": "m-1"},
        "calendar.create_events": {
            "action": "create_events", "user_id": user, "subject": "s",
            "start_date_time": "2026-01-01T10:00:00", "end_date_time": "2026-01-01T11:00:00",
            "time_zone": "America/Sao_Paulo",
        },
        "calendar.update_events": {
            "action": "update_events", "user_id": user, "event_id": "e-1",
            "etag": '"etag-1"', "fields": {"subject": "s"},
        },
        "sharepoint.upload_files": {
            "action": "upload_files", "drive_id": drive, "item_path": "a/b.txt",
            "content_base64": "aGk=",
        },
        "sharepoint.create_item": {"action": "create_item", **sharepoint_list, "fields": {"Title": "A"}},
        "sharepoint.update_item": {"action": "update_item", **item, "fields": {"Title": "B"}},
        "sharepoint.delete_item": {"action": "delete_item", **item},
        "sharepoint.create_column": {
            "action": "create_column", **sharepoint_list, "column_type": "text", "display_name": "A",
        },
        "sharepoint.update_column": {
            "action": "update_column", **sharepoint_list, "column_id": "col-1", "hidden": False,
        },
        "sharepoint.create_list": {"action": "create_list", **site, "display_name": "A"},
        "onedrive.upload_files": {
            "action": "upload_files", "drive_id": drive, "item_path": "a/b.txt",
            "content_base64": "aGk=",
        },
        "teams.send_messages": {
            "action": "send_messages", "team_id": "t-1", "channel_id": "c-1", "body": "hi",
        },
        "teams.send_chat_message": {"action": "send_chat_message", "chat_id": "chat-1", "body": "hi"},
        "todo.create_tasks": {
            "action": "create_tasks", "user_id": user, "todo_list_id": "list-1",
            "fields": {"title": "t"},
        },
        "todo.update_tasks": {
            "action": "update_tasks", "user_id": user, "todo_list_id": "list-1",
            "todo_task_id": "task-1", "fields": {"title": "t"},
        },
        "planner.create_tasks": {
            "action": "create_tasks", "plan_id": "plan-1", "bucket_id": "bucket-1", "title": "t",
        },
        "planner.update_tasks": {
            "action": "update_tasks", "planner_task_id": "task-1", "etag": '"etag-1"',
            "fields": {"title": "t"},
        },
    }
    return payloads.get(key)
