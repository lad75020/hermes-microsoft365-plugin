"""A failed mutation never invites blind replay at the host tool boundary."""

import asyncio
import json
from types import SimpleNamespace

import httpx
import pytest
from kiota_abstractions.api_error import APIError

from microsoft365 import execution, registration
from microsoft365.contract import Settings
from microsoft365.errors import GraphError, run_with_retry
from tests.test_sdk_contract import StrictTransportAdapter


@pytest.mark.parametrize("method", ["POST", "PUT", "PATCH", "DELETE"])
@pytest.mark.parametrize("status", [None, 429, 500, 502, 503, 504])
def test_failed_mutation_reports_non_retryable_and_unknown_if_ambiguous(method, status):
    calls = []

    def send():
        calls.append(method)
        if status is None:
            raise httpx.ReadTimeout("sensitive upstream exception")
        raise APIError("sensitive upstream exception", status)

    with pytest.raises(GraphError) as failure:
        run_with_retry(send, method=method)
    payload = failure.value.to_result()
    assert calls == [method]
    assert payload["retryable"] is False
    assert payload.get("outcome_unknown", False) is (status != 429)
    if status != 429:
        assert "verify" in payload["message"].lower()
    assert "sensitive upstream exception" not in json.dumps(payload)


def test_write_caller_argument_mismatch_is_a_known_pre_send_failure() -> None:
    adapter = StrictTransportAdapter()
    sleeps = []

    async def send(configuration, required_argument):
        pytest.fail("a request with invalid call arguments must not run")

    builder = SimpleNamespace(
        request_adapter=adapter,
        to_post_request_information=lambda configuration: None,
        post=send,
    )
    with pytest.raises(GraphError) as failure:
        execution.execute_request(builder, method="POST", adapter=adapter, sleep=sleeps.append)

    payload = failure.value.to_result()
    assert "outcome_unknown" not in payload
    assert payload["error"] == "configuration_error"
    assert payload["retryable"] is False
    assert "verify" not in payload["message"].lower()
    assert sleeps == []


@pytest.mark.parametrize("error_type", [httpx.ReadTimeout, TypeError, ValueError])
def test_write_failure_after_sdk_starts_stays_unknown(error_type: type[Exception]) -> None:
    adapter = StrictTransportAdapter()
    calls = []
    sleeps = []

    async def send(configuration):
        calls.append("request dispatched")
        raise error_type("sensitive upstream exception")

    builder = SimpleNamespace(
        request_adapter=adapter,
        to_post_request_information=lambda configuration: None,
        post=send,
    )
    with pytest.raises(GraphError) as failure:
        execution.execute_request(builder, method="POST", adapter=adapter, sleep=sleeps.append)

    payload = failure.value.to_result()
    assert calls == ["request dispatched"]
    assert sleeps == []
    assert payload["retryable"] is False
    assert payload["outcome_unknown"] is True
    assert "verify" in payload["message"].lower()
    assert "sensitive upstream exception" not in json.dumps(payload)


@pytest.mark.parametrize("worker_timeout", [False, True])
def test_host_serializes_write_uncertainty_from_execution_seam(monkeypatch, worker_timeout):
    adapter = StrictTransportAdapter()
    monkeypatch.setattr(execution, "_WORKER_TIMEOUT_SECONDS", 0.1)

    async def send(configuration):
        if worker_timeout:
            await asyncio.sleep(10)
        else:
            raise APIError("sensitive upstream exception", 503)

    builder = SimpleNamespace(
        request_adapter=adapter,
        to_post_request_information=lambda configuration: None,
        post=send,
    )

    def dispatch():
        return json.loads(registration.service_tool_handler(
            "outlook", {"action": "send"},
            settings=Settings(capabilities={"outlook": {"send": True}}),
            dispatch_table={"outlook.send": lambda _: execution.execute_request(
                builder, method="POST", adapter=adapter,
            )},
        ))

    async def in_host_loop():
        return dispatch()

    payload = asyncio.run(in_host_loop()) if worker_timeout else dispatch()
    assert payload["retryable"] is False
    assert payload["outcome_unknown"] is True
    assert "verify" in payload["message"].lower()
    assert "sensitive upstream exception" not in json.dumps(payload)
    if not worker_timeout:
        assert payload["status_code"] == 503
