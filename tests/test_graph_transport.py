"""Exercise the production Graph adapter over an offline HTTP transport."""

import asyncio

import httpx
import pytest
from azure.core.credentials import AccessToken
from msgraph.generated.models.message import Message
from msgraph.generated.users.item.send_mail.send_mail_post_request_body import SendMailPostRequestBody

from microsoft365.client import _graph_sdk_client
from microsoft365.contract import Settings


class Credential:
    async def get_token(self, *args, **kwargs):
        return AccessToken("fake", 9999999999)


@pytest.mark.parametrize("status", [204, 302, 503])
def test_send_mail_uses_graph_pipeline_without_replaying(monkeypatch, status):
    seen = []

    async def respond(self, request):
        seen.append((str(request.url), request.headers.copy()))
        if len(seen) > 1:
            pytest.fail("Graph transport replayed or redirected the write")
        headers = {"Retry-After": "0", "Location": "https://elsewhere.invalid/"}
        return httpx.Response(status, headers=headers, request=request)

    monkeypatch.setattr(httpx.AsyncHTTPTransport, "handle_async_request", respond)
    graph = _graph_sdk_client(Settings.from_mapping({}), Credential(), ["test-scope"])
    builder = graph.users.by_user_id("test-user").send_mail

    async def send():
        await builder.post(SendMailPostRequestBody(message=Message(subject="test")))

    if status == 204:
        asyncio.run(send())
    else:
        from kiota_abstractions.api_error import APIError

        with pytest.raises(APIError) as failure:
            asyncio.run(send())
        assert failure.value.response_status_code == status
    assert len(seen) == 1
    url, headers = seen[0]
    assert url == "https://graph.microsoft.com/v1.0/users/test-user/sendMail"
    assert "kiota" in headers["User-Agent"].lower()
    assert headers["SdkVersion"]


def test_read_replay_is_owned_by_the_plugin(monkeypatch):
    from microsoft365.execution import execute_request

    seen = []
    sleeps = []

    async def respond(self, request):
        seen.append(str(request.url))
        if len(seen) == 1:
            return httpx.Response(503, headers={"Retry-After": "1"}, request=request)
        return httpx.Response(200, json={"value": []}, request=request)

    monkeypatch.setattr(httpx.AsyncHTTPTransport, "handle_async_request", respond)
    graph = _graph_sdk_client(Settings.from_mapping({}), Credential(), ["test-scope"])
    builder = graph.users.by_user_id("test-user").messages
    result = execute_request(builder, method="GET", adapter=graph.request_adapter, sleep=sleeps.append)
    assert result.value == []
    assert seen == ["https://graph.microsoft.com/v1.0/users/test-user/messages"] * 2
    assert sleeps == [1]


def test_exact_sharepoint_read_does_not_repeat_on_a_claims_challenge(monkeypatch):
    from kiota_abstractions.api_error import APIError
    from microsoft365.sdk_contract import sharepoint_write_configuration

    seen = []

    async def respond(self, request):
        seen.append(str(request.url))
        return httpx.Response(401, headers={'WWW-Authenticate': 'Bearer claims="e30="'}, request=request)

    monkeypatch.setattr(httpx.AsyncHTTPTransport, "handle_async_request", respond)
    graph = _graph_sdk_client(Settings.from_mapping({}), Credential(), ["test-scope"])
    builder = graph.sites.by_site_id("test-site")
    with pytest.raises(APIError) as failure:
        asyncio.run(builder.get(sharepoint_write_configuration()))
    assert failure.value.response_status_code == 401
    assert seen == ["https://graph.microsoft.com/v1.0/sites/test-site"]
