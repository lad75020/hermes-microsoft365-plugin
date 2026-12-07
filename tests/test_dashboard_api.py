import json
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from microsoft365.contract import OPERATION_REGISTRY, OPERATIONS
from microsoft365.dashboard import plugin_api
from microsoft365 import registration


@pytest.fixture
def client(monkeypatch):
    monkeypatch.setattr(plugin_api, "load_config", lambda: {})
    monkeypatch.setattr(plugin_api, "save_config", lambda config, **kwargs: None)
    return TestClient(plugin_api.create_app())


@pytest.mark.parametrize("key, expected", [
    ("sharepoint.list_sites", {"action": "list_sites", "top": 1}),
    ("teams.list_teams", {"action": "list_teams", "user_id": "bound-user"}),
    ("todo.list_task_lists", {"action": "list_task_lists", "user_id": "bound-user", "top": 1}),
])
def test_graph_access_uses_only_saved_scope_and_returns_only_status(monkeypatch, key, expected):
    service, operation = key.split(".")
    settings = plugin_api.Settings(user_id="bound-user", capabilities={service: {operation: True}})
    monkeypatch.setattr(plugin_api, "_settings_from_config", lambda: (settings, []))
    monkeypatch.setattr(plugin_api, "save_config", lambda *a: pytest.fail("must not save"))
    calls = []

    def dispatch(service, args, *, settings):
        calls.append((service, args, settings))
        return json.dumps({"operation": key, "status": "succeeded", "result": ["private"],
                           "continuation": {"pages_fetched": 1}})

    monkeypatch.setattr(registration, "service_tool_handler", dispatch)
    client = TestClient(plugin_api.create_app())
    assert client.get("/graph-access").status_code == 405
    assert client.post("/graph-access", json={"operation": "outlook.send"}).status_code == 400
    assert client.post("/graph-access", json={"operation": key, "user_id": "other"}).status_code == 400
    assert calls == []
    assert client.post("/graph-access", json={"operation": key}).json() == {"operation": key, "status": "passed"}
    assert calls == [(service, expected, settings)]


def test_graph_access_does_not_dispatch_disabled_or_delegated_checks(client, monkeypatch):
    monkeypatch.setattr(registration, "service_tool_handler", lambda *a, **k: pytest.fail("must not dispatch"))
    key = "sharepoint.list_sites"
    for settings in (plugin_api.Settings(), plugin_api.Settings(
        authentication_mode="delegated", capabilities={"sharepoint": {"list_sites": True}},
    )):
        monkeypatch.setattr(plugin_api, "_settings_from_config", lambda: (settings, []))
        assert client.post("/graph-access", json={"operation": key}).json()["status"] == "unavailable"


def test_configuration_is_sanitized(client):
    plugin_api.load_config = lambda: {"plugins": {"entries": {"microsoft365": {"settings": {
        "tenant_id": "tenant-sentinel", "client_id": "client-sentinel", "user_id": "user-sentinel",
        "authentication_mode": "application", "capabilities": {"outlook": {"search": True}},
    }}}}}
    body = client.get("/configuration").json()
    text = json.dumps(body)
    assert "tenant-sentinel" not in text
    assert "client-sentinel" not in text
    assert "user-sentinel" not in text
    assert body["tenant_id_configured"] is True
    assert body["client_id_configured"] is True
    assert body["user_id_configured"] is True


def test_configuration_put_rejects_unknown_and_authority_fields(client):
    base = {"tenant_id": "t", "client_id": "c", "user_id": "u", "authentication_mode": "application", "capabilities": {}}
    for extra in ({"secret": "x"}, {"executable": True}, {"verified": True}, {"unexpected": "x"}):
        response = client.put("/configuration", json={**base, **extra})
        assert response.status_code in (400, 422)
        assert "x" not in response.text


def test_configuration_put_persists_only_plugin_settings(monkeypatch):
    saved = []
    monkeypatch.setattr(plugin_api, "load_config", lambda: {"other": {"keep": True}})
    monkeypatch.setattr(plugin_api, "save_config", lambda config, **kwargs: saved.append(config))
    client = TestClient(plugin_api.create_app())
    payload = {"tenant_id": "tenant-sentinel", "client_id": "client-sentinel", "user_id": "user-sentinel",
               "authentication_mode": "application", "capabilities": {"outlook": {"search": True}}}
    response = client.put("/configuration", json=payload)
    assert response.status_code == 200
    assert saved == [{"other": {"keep": True}, "plugins": {"entries": {"microsoft365": {"settings": payload}}}}]
    assert "tenant-sentinel" not in json.dumps(response.json())


def test_capabilities_put_updates_only_operation_flags(monkeypatch):
    saved = []
    original = {
        "other": {"keep": True},
        "plugins": {"entries": {"microsoft365": {"settings": {
            "tenant_id": "tenant-sentinel", "client_id": "client-sentinel", "user_id": "user-sentinel",
            "authentication_mode": "application", "capabilities": {"outlook": {"search": True}},
        }}}},
    }
    monkeypatch.setattr(plugin_api, "load_config", lambda: original)
    monkeypatch.setattr(plugin_api, "save_config", lambda config, **kwargs: saved.append(config))
    client = TestClient(plugin_api.create_app())
    capabilities = {"sharepoint": {"list_sites": True, "create_list": False}}

    response = client.put("/configuration/capabilities", json={"capabilities": capabilities})

    assert response.status_code == 200
    assert response.json() == {"capabilities": capabilities}
    assert saved == [{
        "other": {"keep": True},
        "plugins": {"entries": {"microsoft365": {"settings": {
            "tenant_id": "tenant-sentinel", "client_id": "client-sentinel", "user_id": "user-sentinel",
            "authentication_mode": "application", "capabilities": capabilities,
        }}}},
    }]
    assert "tenant-sentinel" not in response.text
    assert "client-sentinel" not in response.text
    assert "user-sentinel" not in response.text


@pytest.mark.parametrize("capabilities", [
    {"unknown_service": {"read": True}},
    {"sharepoint": {"unknown_operation": True}},
    {"sharepoint": {"search": "true"}},
])
def test_capabilities_put_rejects_unknown_or_non_boolean_flags(monkeypatch, capabilities):
    saved = []
    monkeypatch.setattr(plugin_api, "load_config", lambda: {})
    monkeypatch.setattr(plugin_api, "save_config", lambda config, **kwargs: saved.append(config))

    response = TestClient(plugin_api.create_app()).put(
        "/configuration/capabilities", json={"capabilities": capabilities}
    )

    assert response.status_code == 400
    assert saved == []


def test_capabilities_contains_every_registry_operation(client):
    response = client.get("/capabilities")
    assert response.status_code == 200
    rows = response.json()["operations"]
    assert {row["key"] for row in rows} == set(OPERATION_REGISTRY)
    assert len(rows) == sum(map(len, OPERATIONS.values())) == 44


@pytest.mark.parametrize(("mode", "kind", "permission"), [
    ("application", "application_role", "Chat.Read.All"),
    ("delegated", "delegated_scope", "Chat.Read"),
])
def test_capabilities_reports_permissions_for_configured_mode(client, monkeypatch, mode, kind, permission):
    monkeypatch.setattr(plugin_api, "load_config", lambda: {"plugins": {"entries": {"microsoft365": {"settings": {
        "authentication_mode": mode,
    }}}}})
    response = client.get("/capabilities")
    assert response.status_code == 200
    body = response.json()
    assert body["authentication_mode"] == mode
    row = next(item for item in body["operations"] if item["key"] == "teams.read_chat_messages")
    assert row["permissions"] == [permission]
    assert row["permission_kind"] == kind
    send = next(item for item in body["operations"] if item["key"] == "teams.send_chat_message")
    assert send["permissions"] == ([] if mode == "application" else ["ChatMessage.Send"])


def test_preflight_is_local_and_sanitized(monkeypatch):
    sentinel = "token-sentinel"
    monkeypatch.setattr(plugin_api, "load_config", lambda: {"plugins": {"entries": {"microsoft365": {"settings": {
        "tenant_id": sentinel, "client_id": sentinel, "user_id": sentinel, "capabilities": {}
    }}}}})
    called = []
    monkeypatch.setattr(plugin_api, "build_preflight", lambda settings, **kwargs: called.append(settings) or {"locally_ready": False, "remote_verification": "not_tested"})
    response = TestClient(plugin_api.create_app()).get("/preflight")
    assert response.status_code == 200
    assert response.json()["remote_verification"] == "not_tested"
    assert sentinel not in response.text
    assert called
