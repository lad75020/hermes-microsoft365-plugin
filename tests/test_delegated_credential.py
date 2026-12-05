"""Exercise delegated device-code reuse without contacting Azure."""

import json
import os
from concurrent.futures import ThreadPoolExecutor
from stat import S_IMODE

import azure.identity
import pytest
from azure.core.credentials import AccessToken

from microsoft365 import client
from microsoft365.contract import Settings


def settings(tenant="tenant-a", application="client-a", operation="search"):
    return Settings(
        authentication_mode="delegated", tenant_id=tenant, client_id=application,
        capabilities={"outlook": {operation: True}},
    )


@pytest.fixture
def device_code(monkeypatch, tmp_path):
    monkeypatch.setenv("HERMES_HOME", str(tmp_path))
    instances, prompts = [], []

    class DeviceCode:
        def __init__(self, *, tenant_id, client_id, authentication_record=None, **options):
            self.tenant_id = tenant_id
            self.client_id = client_id
            self.record = authentication_record
            self.automatic = not options.get("disable_automatic_authentication", False)
            instances.append(self)

        def get_token(self, *scopes, **kwargs):
            if self.record is None:
                if not self.automatic:
                    raise azure.identity.AuthenticationRequiredError(scopes)
                self.authenticate(scopes=scopes, **kwargs)
            return AccessToken("test-only-access-token", 9999999999)

        def authenticate(self, *, scopes, **kwargs):
            prompts.append((self.tenant_id, self.client_id, scopes))
            self.record = azure.identity.AuthenticationRecord(
                self.tenant_id, self.client_id, "login.microsoftonline.com", "test-account", "test@example.invalid",
            )
            return self.record

    monkeypatch.setattr(azure.identity, "DeviceCodeCredential", DeviceCode)
    monkeypatch.setattr(client, "_graph_sdk_client", lambda settings, credential, scopes: credential)
    return instances, prompts


def test_delegated_client_reuses_one_credential_and_prompt_within_process(device_code):
    instances, prompts = device_code

    def use_client(_):
        credential = client.create_graph_client(settings())
        credential.get_token("Mail.Read", enable_cae=True)
        return credential

    with ThreadPoolExecutor(max_workers=4) as pool:
        credentials = list(pool.map(use_client, range(4)))
    assert len(instances) == len(prompts) == 1
    assert all(credential is credentials[0] for credential in credentials)


@pytest.mark.skipif(os.name != "posix", reason="account record persistence requires POSIX file permissions")
def test_delegated_client_restores_only_the_account_record_after_restart(device_code, monkeypatch, tmp_path):
    instances, prompts = device_code
    client.create_graph_client(settings()).get_token("Mail.Read", enable_cae=True)
    records = list(tmp_path.rglob("*.json"))
    assert len(records) == 1
    record = records[0]
    assert S_IMODE(record.stat().st_mode) == 0o600
    assert set(json.loads(record.read_text())) == {
        "version", "authority", "clientId", "homeAccountId", "tenantId", "username",
    }

    # Retain the host's data directory but replace the process-local cache.
    monkeypatch.setattr(client, "_DELEGATED_CREDENTIALS", {})
    client.create_graph_client(settings()).get_token("Mail.Read", enable_cae=True)
    assert len(instances) == 2
    assert len(prompts) == 1
    assert instances[-1].record.home_account_id == "test-account"


def test_delegated_records_are_isolated_by_tenant_client_scopes_and_profile(device_code, monkeypatch, tmp_path):
    instances, prompts = device_code
    for config in (settings(), settings(tenant="tenant-b"), settings(application="client-b"), settings(operation="send")):
        client.create_graph_client(config).get_token("Mail.Read")
    monkeypatch.setenv("HERMES_HOME", str(tmp_path / "other-profile"))
    client.create_graph_client(settings()).get_token("Mail.Read")
    assert len(instances) == len(prompts) == 5
    if os.name == "posix":
        assert len(list(tmp_path.rglob("*.json"))) == 5
