from __future__ import annotations

import pytest

EXPECTED_OPERATIONS = {
    "outlook": ("search", "read", "create_draft", "send"),
    "sharepoint": (
        "search", "read", "download_files", "upload_files",
        "list_sites", "list_lists", "list_columns", "list_items", "get_item",
        "create_item", "update_item", "delete_item", "create_column", "update_column", "create_list",
    ),
    "onedrive": ("search", "read", "download_files", "upload_files"),
    "calendar": ("search", "create_events", "update_events"),
    "teams": ("list_teams", "list_channels", "search_messages", "send_messages", "list_chats", "read_chat_messages", "send_chat_message"),
    "todo": ("list_task_lists", "search", "read", "create_tasks", "update_tasks"),
    "planner": ("list_plans", "list_buckets", "list_tasks", "read", "create_tasks", "update_tasks"),
}

#: The exact executable read set across all services.
#: Spelled out literally, so neither a lost read flag nor a write that fell out of the surface
#: passes unnoticed.
EXECUTABLE_READS = frozenset(
    {
        "outlook.search", "outlook.read", "calendar.search",
        "sharepoint.search", "sharepoint.read", "sharepoint.download_files",
        "sharepoint.list_sites", "sharepoint.list_lists", "sharepoint.list_columns",
        "sharepoint.list_items", "sharepoint.get_item",
        "onedrive.search", "onedrive.read", "onedrive.download_files",
        "teams.list_teams", "teams.list_channels", "teams.list_chats", "teams.read_chat_messages",
        "todo.list_task_lists", "todo.search", "todo.read",
        "planner.list_plans", "planner.list_buckets", "planner.list_tasks", "planner.read",
    }
)

#: The writes promoted in this milestone. They are executable in the authentication modes whose
#: permission record can carry them (``operation_status`` decides), and each call is approved by
#: the host before dispatch.
PROMOTED_WRITES = frozenset(
    {
        "outlook.create_draft", "outlook.send",
        "calendar.create_events", "calendar.update_events",
        "sharepoint.upload_files", "onedrive.upload_files",
        "sharepoint.create_item", "sharepoint.update_item", "sharepoint.delete_item",
        "sharepoint.create_column", "sharepoint.update_column", "sharepoint.create_list",
        "teams.send_messages", "teams.send_chat_message",
        "todo.create_tasks", "todo.update_tasks",
        "planner.create_tasks", "planner.update_tasks",
    }
)

#: The operations whose service now declares a verified endpoint table with a contract case
#: per row (Outlook and Calendar, WP6). Every other operation reports "not recorded".
MESSAGING_OPERATIONS = frozenset(
    {"outlook.search", "outlook.read", "outlook.create_draft", "outlook.send",
     "calendar.search", "calendar.create_events", "calendar.update_events"}
)

#: The SharePoint and OneDrive operations, whose service now declares a verified endpoint table
#: with a contract case per row (WP7).
DRIVE_OPERATIONS = frozenset(
    {"sharepoint.search", "sharepoint.read", "sharepoint.download_files", "sharepoint.upload_files",
     "sharepoint.list_sites", "sharepoint.list_lists", "sharepoint.list_columns",
     "sharepoint.list_items", "sharepoint.get_item",
     "sharepoint.create_item", "sharepoint.update_item", "sharepoint.delete_item",
     "sharepoint.create_column", "sharepoint.update_column", "sharepoint.create_list",
     "onedrive.search", "onedrive.read", "onedrive.download_files", "onedrive.upload_files"}
)


def test_operation_registry_preserves_complete_product_contract():
    from microsoft365.contract import OPERATIONS, OPERATION_REGISTRY

    assert OPERATIONS == EXPECTED_OPERATIONS
    assert set(OPERATION_REGISTRY) == {
        f"{service}.{operation}"
        for service, operations in EXPECTED_OPERATIONS.items()
        for operation in operations
    }


def test_application_auth_matrix_keeps_unsupported_and_unverified_explicit():
    from microsoft365.contract import operation_status

    assert operation_status("application", "teams", "search_messages").auth_status == "unsupported_auth_mode"
    assert operation_status("application", "teams", "send_messages").auth_status == "unsupported_auth_mode"
    assert operation_status("application", "todo", "create_tasks").auth_status == "not_verified"
    assert operation_status("application", "outlook", "search").auth_status == "supported"
    assert operation_status("delegated", "outlook", "search").auth_status == "supported"


def test_capabilities_accept_only_real_booleans_and_known_names():
    from microsoft365.contract import ConfigurationError, Settings

    settings = Settings.from_mapping({"capabilities": {"outlook": {"search": True, "send": False}}})
    assert settings.selected("outlook") == {"search"}
    assert Settings.from_mapping({"capabilities": {"outlook": False}}).selected("outlook") == set()

    for malformed in ("false", 0, 1, None, []):
        with pytest.raises(ConfigurationError, match="must be a boolean or operation mapping"):
            Settings.from_mapping({"capabilities": {"outlook": malformed}})
    with pytest.raises(ConfigurationError, match="must be a boolean"):
        Settings.from_mapping({"capabilities": {"outlook": {"search": "false"}}})
    with pytest.raises(ConfigurationError, match="unknown capability"):
        Settings.from_mapping({"capabilities": {"mail": {"search": True}}})
    with pytest.raises(ConfigurationError, match="unknown operation"):
        Settings.from_mapping({"capabilities": {"outlook": {"delete": True}}})


def test_service_true_enables_every_administrative_operation_without_hiding_status():
    from microsoft365.contract import Settings

    settings = Settings.from_mapping({"capabilities": {"teams": True}})
    assert settings.selected("teams") == set(EXPECTED_OPERATIONS["teams"])


def test_supported_action_enum_never_becomes_empty():
    from microsoft365.registration import active_actions, schema_for
    from microsoft365.contract import Settings

    unsupported_only = Settings.from_mapping({"capabilities": {"teams": {"send_messages": True}}})
    assert active_actions(unsupported_only, "teams") == ()
    assert schema_for("teams", ()) is None


def test_every_operation_records_its_endpoint_write_class_and_statuses():
    """WP13: the per-mode matrix adds fields; nothing may be left implicit."""
    from microsoft365.contract import (
        IMPLEMENTATION_STATUS_LABELS,
        OPERATION_REGISTRY,
        PLANNER_OPERATIONS,
        REMOTE_VERIFICATION_STATUSES,
        TODO_OPERATIONS,
        WRITE_OPERATIONS,
    )

    assert REMOTE_VERIFICATION_STATUSES == frozenset({"not_tested", "verified"})
    verified = {
        key
        for key, definition in OPERATION_REGISTRY.items()
        if definition.implementation_status == "implemented"
    }
    assert verified == set(PLANNER_OPERATIONS) | set(TODO_OPERATIONS) | set(MESSAGING_OPERATIONS) | set(DRIVE_OPERATIONS) | set(OPERATION_REGISTRY) - set(MESSAGING_OPERATIONS) - set(DRIVE_OPERATIONS) - set(PLANNER_OPERATIONS) - set(TODO_OPERATIONS)

    for key, definition in OPERATION_REGISTRY.items():
        service, operation = key.split(".", 1)
        assert (definition.service, definition.operation) == (service, operation), key
        assert definition.write is (operation in WRITE_OPERATIONS), key
        assert definition.implementation_status in IMPLEMENTATION_STATUS_LABELS, key
        assert definition.remote_verification == "not_tested", key
        # The catalogue's exact executable set is pinned literally: the reads and the promoted
        # writes, and nothing else. A lost flag fails here.
        assert definition.executable is (key in EXECUTABLE_READS | PROMOTED_WRITES), key
        assert definition.app.mode == "application", key
        assert definition.delegated.mode == "delegated", key
        assert definition.endpoint == "; ".join(definition.endpoints), key
        if key in verified or key in MESSAGING_OPERATIONS or key in DRIVE_OPERATIONS or key.startswith("teams.") or key in PLANNER_OPERATIONS or key in TODO_OPERATIONS:
            # A declared endpoint table and the strict offline contract case of every row.
            assert definition.endpoints, key
            assert definition.contract_cases, key
        else:
            # No endpoint table is declared for this service yet (WP8-WP9 add them):
            # the endpoint is reported as unrecorded rather than invented.
            assert definition.endpoints == (), key
            assert definition.contract_cases == (), key


def test_application_support_status_is_recorded_per_operation():
    """The application support status now lives in the registry, per operation."""
    from microsoft365.contract import OPERATION_REGISTRY, TODO_WRITE_OPERATIONS

    assert OPERATION_REGISTRY["outlook.search"].app.status == "supported"
    assert OPERATION_REGISTRY["outlook.search"].app.permissions == ("Mail.Read",)
    assert OPERATION_REGISTRY["teams.send_messages"].app.status == "unsupported_auth_mode"
    assert OPERATION_REGISTRY["teams.send_messages"].app.permissions == ()

    unsupported = {
        key
        for key, definition in OPERATION_REGISTRY.items()
        if definition.app.status == "unsupported_auth_mode"
    }
    assert unsupported == {"teams.search_messages", "teams.send_messages", "teams.send_chat_message"}
    not_verified = {
        key for key, definition in OPERATION_REGISTRY.items() if definition.app.status == "not_verified"
    }
    assert not_verified == set(TODO_WRITE_OPERATIONS)

    for key, definition in OPERATION_REGISTRY.items():
        if definition.app.status not in {"unsupported_auth_mode", "not_verified"}:
            assert definition.app.status == "supported", key
            assert definition.app.permissions, key
        assert definition.delegated.status == "supported", key
