from __future__ import annotations

import json

import pytest


def _settings(*, user_id="user-a", mode="application", capabilities=None):
    from microsoft365.contract import Settings

    return Settings.from_mapping(
        {
            "tenant_id": "tenant-a",
            "client_id": "client-a",
            "user_id": user_id,
            "authentication_mode": mode,
            "capabilities": capabilities or {"outlook": {"search": True}},
        }
    )


def test_preflight_derives_identity_requirements_and_redacts_identifiers(monkeypatch):
    import agent.secret_scope
    from microsoft365.preflight import build_preflight

    calls = []
    monkeypatch.setattr(agent.secret_scope, "get_secret", lambda *args: calls.append(args) or "secret")
    result = build_preflight(_settings(), sdk_available=True)

    assert calls == [("MICROSOFT365_CLIENT_SECRET", None)]
    assert result["requirements"] == {"tenant_id": True, "client_id": True, "user_id": True}
    assert result["configuration"] == {
        "tenant_id_configured": True,
        "client_id_configured": True,
        "user_id_configured": True,
        "authentication_mode": "application",
        "capabilities": {"outlook": {"search": True}},
    }
    assert "tenant-a" not in json.dumps(result)
    assert "client-a" not in json.dumps(result)
    assert "user-a" not in json.dumps(result)


def test_preflight_reports_missing_profile_user_for_user_scoped_selection(monkeypatch):
    import agent.secret_scope
    from microsoft365.preflight import build_preflight

    monkeypatch.setattr(agent.secret_scope, "get_secret", lambda *args: "secret")
    result = build_preflight(_settings(user_id=""), sdk_available=True)

    assert result["requirements"]["user_id"] is True
    assert result["missing"] == ["user_id"]
    assert result["locally_ready"] is False


@pytest.mark.parametrize(("tenant_id", "client_id", "missing"), [
    ("", "", ["client_id", "tenant_id"]),
    ("", "client-a", ["tenant_id"]),
    ("tenant-a", "", ["client_id"]),
    ("tenant-a", "client-a", []),
])
def test_planner_delegated_preflight_requires_tenant_and_client_only(monkeypatch, tenant_id, client_id, missing):
    import agent.secret_scope
    from microsoft365.preflight import build_preflight
    from microsoft365.contract import Settings

    secret_calls = []
    monkeypatch.setattr(agent.secret_scope, "get_secret", lambda *args: secret_calls.append(args) or "secret-sentinel")
    result = build_preflight(
        Settings.from_mapping({
            "tenant_id": tenant_id, "client_id": client_id,
            "authentication_mode": "delegated", "capabilities": {"planner": True},
        }),
        sdk_available=True,
    )

    assert secret_calls == []
    assert result["secret_present"] is None
    assert result["secret_scope_error"] is None
    assert result["locally_ready"] is (not missing)
    assert result["requirements"] == {"tenant_id": True, "client_id": True, "user_id": False}
    assert result["missing"] == missing
    assert result["configuration"] == {
        "tenant_id_configured": bool(tenant_id),
        "client_id_configured": bool(client_id),
        "user_id_configured": False,
        "authentication_mode": "delegated",
        "capabilities": {"planner": {key: True for key in (
            "list_plans", "list_buckets", "list_tasks", "read", "create_tasks", "update_tasks"
        )}},
    }


def test_preflight_user_requirement_is_derived_from_selected_operation_metadata():
    from microsoft365.contract import Settings
    from microsoft365.preflight import build_preflight

    result = build_preflight(
        Settings.from_mapping({"tenant_id": "t", "client_id": "c", "capabilities": {"planner": True}}),
        sdk_available=True,
    )
    assert result["requirements"]["user_id"] is False
    assert "user_id" not in result["missing"]


def test_preflight_selected_status_carries_definition_remote_verification_truth():
    from microsoft365.contract import OPERATION_REGISTRY, Settings
    from microsoft365.preflight import build_preflight

    settings = Settings.from_mapping({"capabilities": {"outlook": {"search": True}, "planner": {"read": True}}})
    result = build_preflight(settings, sdk_available=True)

    assert result["selected_operations"] == ["outlook.search", "planner.read"]
    for key in result["selected_operations"]:
        definition = OPERATION_REGISTRY[key]
        status = result["operation_status"][key]
        assert status["remote_verification"] == definition.remote_verification
        assert status["remote_verification_evidence"] == list(definition.remote_verification_evidence)


@pytest.mark.parametrize(("mode", "kind", "permission"), [
    ("application", "application_role", "Chat.Read.All"),
    ("delegated", "delegated_scope", "Chat.Read"),
])
def test_preflight_reports_permissions_for_configured_mode(mode, kind, permission):
    from microsoft365.preflight import build_preflight

    result = build_preflight(
        _settings(mode=mode, capabilities={"teams": {"read_chat_messages": True}}),
        sdk_available=True,
    )
    status = result["operation_status"]["teams.read_chat_messages"]
    assert status["permissions"] == [permission]
    assert status["permission_kind"] == kind


def test_preflight_without_settings_has_no_operation_verification_rows():
    from microsoft365.preflight import build_preflight

    result = build_preflight(None, sdk_available=True)

    assert result["selected_operations"] == []
    assert result["operation_status"] == {}


def test_divergent_user_is_rejected_before_secret_credential_and_client(monkeypatch):
    import agent.secret_scope
    import azure.identity
    import msgraph
    from microsoft365 import register
    from tests.test_validation import RecordingContext

    reached = []
    for module, name in ((agent.secret_scope, "secret"), (azure.identity, "credential"), (msgraph, "client")):
        monkeypatch.setattr(module, "get_secret" if name == "secret" else (
            "ClientSecretCredential" if name == "credential" else "GraphServiceClient"
        ), lambda *args, _name=name, **kwargs: reached.append(_name))

    ctx = RecordingContext({
        "tenant_id": "tenant-a", "client_id": "client-a", "user_id": "user-a",
        "capabilities": {"outlook": {"search": True}},
    })
    register(ctx)
    result = json.loads(ctx.tools["microsoft365_outlook"]["handler"](
        {"action": "search", "user_id": "user-b"}
    ))
    assert result["error"] == "validation_error"
    assert "user-a" not in json.dumps(result) and "user-b" not in json.dumps(result)
    assert reached == []


def test_cross_profile_a_b_a_binding_is_fail_closed_without_secret_or_client(monkeypatch):
    from microsoft365.validation import check

    profile_a = _settings(user_id="user-a")
    profile_b = _settings(user_id="user-b")
    for settings, supplied, allowed in (
        (profile_a, "user-a", True),
        (profile_b, "user-a", False),
        (profile_a, "user-a", True),
    ):
        rejection = check(settings, service="outlook", arguments={"action": "search", "user_id": supplied})
        assert (rejection is None) is allowed


def test_the_user_boundary_never_bypasses_a_write_mode_gate():
    """The user-scoped boundary is an authorization check, not an executability switch.

    Promotion did not widen it: a write is executable only in the modes its permission record
    carries, and the boundary still refuses a user_id that contradicts the configured profile
    even for a promoted write.
    """
    from microsoft365.contract import OPERATION_REGISTRY, WRITE_OPERATIONS, Settings, operation_status
    from microsoft365.validation import check

    writes = {
        key for key, definition in OPERATION_REGISTRY.items() if definition.write
    }
    assert writes == {f"{service}.{operation}" for service in ("outlook", "calendar", "sharepoint", "onedrive", "teams", "todo", "planner") for operation in WRITE_OPERATIONS if f"{service}.{operation}" in OPERATION_REGISTRY}

    # A promoted write still refuses a divergent user before any runtime work.
    settings = _settings(user_id="user-a")
    rejection = check(
        settings,
        service="outlook",
        arguments={"action": "create_draft", "user_id": "user-b", "subject": "s", "body": "b", "to_recipients": ["a@example.com"]},
    )
    assert rejection is not None and rejection.category == "validation_error"

    # And the mode matrix still withholds a write the mode cannot carry.
    application = Settings.from_mapping(
        {"tenant_id": "t", "client_id": "c", "user_id": "u", "capabilities": {"todo": True, "teams": True}}
    )
    for service, operation in (("todo", "create_tasks"), ("teams", "send_messages")):
        assert operation_status("application", service, operation).executable is False
