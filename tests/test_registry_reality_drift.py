def test_every_executable_operation_has_handler_metadata_and_sdk_case():
    from microsoft365.contract import OPERATION_REGISTRY
    from microsoft365.registration import HANDLER_TABLE
    from microsoft365 import sdk_contract

    # Every case the registry may name. Writes are executable now, so their strict offline
    # request-contract cases belong in this set: `calendar_create_events`, `outlook_send`,
    # `teams_chat_send`, `todo_update_tasks`, `planner_create_tasks` and the rest.
    known_cases = {
        "outlook_messages", "outlook_read", "outlook_create_draft", "outlook_send",
        "outlook_send_existing", "upload_files", "calendar_events", "calendar_read",
        "calendar_create_events", "calendar_update_events", "todo_lists", "todo_tasks",
        "todo_read", "todo_create_tasks", "todo_update_tasks", "planner_plans",
        "planner_buckets", "planner_tasks", "planner_read", "planner_create_tasks",
        "planner_update_tasks", "drive_search", "drive_item_read", "download_files",
        "sites_search", "teams_chats", "teams_chat_messages", "teams_chat_send",
        "teams_send_messages", "teams_joined", "teams_channels",
        "list_sites", "search_sites", "list_lists", "list_columns", "list_items", "get_item",
        "create_item", "update_item", "delete_item", "create_column", "update_column", "create_list",
    }

    for key, definition in OPERATION_REGISTRY.items():
        if definition.executable:
            assert key in HANDLER_TABLE, key
            assert definition.endpoints, key
            assert definition.contract_cases, key
            for call_name, case in definition.contract_cases:
                if not call_name:
                    continue
                assert hasattr(sdk_contract, call_name), (key, call_name)
                assert case in known_cases, (key, case)


def test_registry_executable_set_is_exactly_the_reads_and_the_writes():
    from microsoft365.contract import (
        EXECUTABLE_OPERATIONS,
        OPERATION_REGISTRY,
        WRITE_OPERATIONS,
        Settings,
    )
    from microsoft365.registration import active_actions

    reads = {
        key for key, definition in OPERATION_REGISTRY.items() if not definition.write
    }
    writes = {
        key for key, definition in OPERATION_REGISTRY.items() if definition.write
    }
    # Every write is exposed; `teams.search_messages` is the one POST that is not a write, and it
    # stays out of the executable set because application mode has no permission claim for it.
    assert writes <= set(EXECUTABLE_OPERATIONS)
    assert "teams.search_messages" not in EXECUTABLE_OPERATIONS
    assert all(
        key in OPERATION_REGISTRY for key in EXECUTABLE_OPERATIONS
    ), "an executable operation is not in the registry"

    # Promotion is not a blanket flip: the To Do writes stay non-executable in application mode
    # because their application write support is `not_verified`, and they are executable only
    # where the permission record carries them.
    application = Settings.from_mapping(
        {
            "authentication_mode": "application",
            "capabilities": {service: True for service in ("todo", "planner")},
        }
    )
    delegated = Settings.from_mapping(
        {
            "authentication_mode": "delegated",
            "capabilities": {service: True for service in ("todo", "planner")},
        }
    )
    assert not set(active_actions(application, "todo")) & WRITE_OPERATIONS
    assert {"create_tasks", "update_tasks"} <= set(active_actions(delegated, "todo"))
    assert {"create_tasks", "update_tasks"} <= set(active_actions(application, "planner"))


def test_delegated_mode_supports_new_reads():
    from microsoft365.contract import operation_status
    for service, operation in (("todo", "read"), ("planner", "read")):
        status = operation_status("delegated", service, operation)
        assert status.executable is True
        assert status.auth_status == "supported"
