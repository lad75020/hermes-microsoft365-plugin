"""Hardening regressions: no hang on a re-entrant callback, and malformed input is a 400.

Each case here is a failure mode that used to be worse than it should be: a callback that
re-entered the registry *deadlocked* the request thread (a plain ``Lock`` held across the
callback), a deeply nested JSON body answered a retryable 500, and a malformed lifecycle field
raised a ``TypeError`` out of the boundary.
"""
from __future__ import annotations

import threading
import time

import pytest

from microsoft365.teams_inbound import (
    ConversationRegistry,
    Identity,
    InboundTeamsError,
    REGISTRY_REENTERED,
    admit_activity,
)
from tests.test_teams_inbound import (
    AUDIENCE,
    CONVERSATION,
    NOW,
    SENDER,
    TENANT,
    activity_payload,
    bound_registry,
    token_for,
    verifier,
)
from tests.test_teams_webhook import application, call

ADMIT = dict(
    authorization="Bearer " + token_for(),
    audience=AUDIENCE,
    keys=[{"kty": "RSA"}],
    verify_signature=verifier(),
    now=NOW,
)


def _in_thread(function, *, timeout=5.0):
    """Run ``function`` on a worker and fail the test if it does not finish in time."""
    result = {}

    def runner():
        try:
            result["value"] = function()
        except BaseException as exc:  # noqa: BLE001 - the test inspects it
            result["error"] = exc

    worker = threading.Thread(target=runner, daemon=True)
    worker.start()
    worker.join(timeout)
    assert not worker.is_alive(), "the call did not return: the registry deadlocked"
    return result


def test_a_handoff_that_reenters_the_registry_is_refused_not_deadlocked():
    """The lock is held across the callback, so re-entry used to hang the request thread."""

    def handoff(decision):
        registry.mark_delivered("another-activity", identity=decision.identity)

    registry = bound_registry()

    def run():
        return admit_activity(payload=activity_payload(), registry=registry, on_activity=handoff, **ADMIT)

    outcome = _in_thread(run)
    error = outcome.get("error")
    # The callback's exception is wrapped by the handoff contract; the refusal is the cause.
    assert isinstance(error, RuntimeError), outcome
    assert isinstance(error.__cause__, InboundTeamsError)
    assert error.__cause__.status == REGISTRY_REENTERED
    # The failed handoff left the delivery retryable, so the same Activity can be admitted again.
    assert _in_thread(lambda: admit_activity(payload=activity_payload(), registry=registry, **ADMIT))


def test_a_handoff_that_rebinds_an_identity_is_refused_not_deadlocked():
    registry = bound_registry()

    def handoff(decision):
        registry.bind(Identity(TENANT, SENDER, CONVERSATION), "session-b")

    outcome = _in_thread(
        lambda: admit_activity(payload=activity_payload(), registry=registry, on_activity=handoff, **ADMIT)
    )
    assert isinstance(outcome.get("error"), RuntimeError)
    assert isinstance(outcome["error"].__cause__, InboundTeamsError)
    assert outcome["error"].__cause__.status == REGISTRY_REENTERED
    # The binding is unchanged: the refused rebind did not take effect.
    assert registry.session_for(Identity(TENANT, SENDER, CONVERSATION)) == "session-a"


def test_a_handoff_that_calls_admit_activity_again_is_refused_not_deadlocked():
    registry = bound_registry()

    def handoff(decision):
        admit_activity(payload=activity_payload(), registry=registry, **ADMIT)

    outcome = _in_thread(
        lambda: admit_activity(payload=activity_payload(), registry=registry, on_activity=handoff, **ADMIT)
    )
    assert isinstance(outcome.get("error"), RuntimeError)
    assert isinstance(outcome["error"].__cause__, InboundTeamsError)
    assert outcome["error"].__cause__.status == REGISTRY_REENTERED


def test_an_ordinary_handoff_still_completes_and_commits_the_dedupe_marker():
    registry = bound_registry()
    delivered = []
    decision = admit_activity(
        payload=activity_payload(), registry=registry, on_activity=delivered.append, **ADMIT
    )
    assert delivered and delivered[0].activity.activity_id == decision.activity.activity_id
    retry = admit_activity(payload=activity_payload(), registry=registry, **ADMIT)
    assert retry.duplicate is True


def test_a_deeply_nested_json_body_is_a_400_not_a_retryable_500():
    """``json.loads`` raises ``RecursionError`` past its depth limit; that is the caller's fault."""
    body = (b"[" * 5000) + b"1" + (b"]" * 5000)
    status, _headers, parsed, _raw = call(application(), body=body)
    assert status == 400
    assert parsed["status"] == "invalid_request"


@pytest.mark.parametrize("declared", ["+445", "44_5", "٤٤٥"])
def test_a_content_length_that_is_not_plain_ascii_digits_is_refused(declared):
    status, _headers, parsed, _raw = call(application(), declare_length=declared)
    assert status == 400
    assert parsed["status"] == "invalid_request"


def test_a_malformed_lifecycle_member_list_is_a_400_not_a_retryable_500():
    """A signed Activity whose ``membersAdded`` is not a list is malformed, not our failure."""
    payload = activity_payload(activity_type="conversationUpdate", extra={"membersAdded": 123})
    status, _headers, parsed, _raw = call(application(), body=__import__("json").dumps(payload).encode())
    assert status == 400
    assert parsed["status"] == "invalid_request"


def test_a_missing_pyjwt_is_a_configuration_error_not_a_bad_token(monkeypatch):
    """The boundary cannot verify without PyJWT; that is our failure, not the token's."""
    import microsoft365.teams_inbound as inbound

    def unavailable(_token):
        raise ImportError("No module named 'jwt'")

    monkeypatch.setattr(inbound, "_token_header", unavailable)
    with pytest.raises(InboundTeamsError) as caught:
        inbound.verify_activity_token("a.b.c", audience=AUDIENCE, keys=[{"kty": "RSA"}])
    assert caught.value.category == "configuration_error"


def test_a_host_supplied_error_label_cannot_reach_the_response_verbatim():
    """The reply status is rendered into an HTTP body, so only taxonomy-shaped text passes."""
    from microsoft365.teams_loopback import ReplyPlan, deliver_reply

    plan = ReplyPlan(
        chat_id="chat-1", body="hi", content_type="text", session_id="s-1", activity_id="a-1"
    )
    hostile = deliver_reply(
        plan, send=lambda args: {"status": "failed", "error": "<script>alert(1)</script>"}
    )
    assert hostile.error_status == "send_failed"
    free_text = deliver_reply(
        plan, send=lambda args: {"status": "failed", "error": "permission denied by policy"}
    )
    assert free_text.error_status == "send_failed"
    taxonomy = deliver_reply(
        plan, send=lambda args: {"status": "failed", "error": "permission_denied"}
    )
    assert taxonomy.error_status == "permission_denied"


def test_an_inbound_error_status_is_also_sanitized():
    from microsoft365.teams_loopback import ReplyPlan, deliver_reply

    plan = ReplyPlan(
        chat_id="chat-1", body="hi", content_type="text", session_id="s-1", activity_id="a-1"
    )
    outcome = deliver_reply(
        plan,
        send=lambda args: (_ for _ in ()).throw(
            InboundTeamsError("service_error", status="reply not deliverable")
        ),
    )
    assert outcome.error_status == "send_failed"
