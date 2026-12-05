"""Offline Teams binding and webhook interoperability regressions."""
from __future__ import annotations

import pytest

from microsoft365.contract import Settings
from microsoft365.registration import service_tool_handler
from microsoft365.teams_inbound import Identity, admit_activity
from microsoft365.teams_loopback import LoopbackError, ReplyPlan, ReplyRoute, ReplyRouter, deliver_reply, plan_reply_for
from microsoft365.teams_webhook import build_application
from tests.test_teams_inbound import (
    AUDIENCE, CONVERSATION, NOW, SENDER, TENANT, activity_payload, bound_registry,
    claims, token_for, verifier,
)
from tests.test_teams_inbound_jwt import jwks, signing_key, token_for as signed_token
from tests.test_teams_webhook import call


@pytest.mark.parametrize("other_tenant, other_conversation", [
    (TENANT, "19:other-conversation@thread.v2"), ("other-tenant", CONVERSATION),
])
def test_equal_activity_ids_deliver_once_per_tenant_and_conversation(other_tenant, other_conversation):
    registry = bound_registry()
    registry.bind(Identity(other_tenant, SENDER, other_conversation), "session-b")
    seen = []

    def admit(tenant, conversation):
        return admit_activity(
            authorization=f"Bearer {token_for()}",
            payload=activity_payload(tenant=tenant, conversation=conversation),
            registry=registry, audience=AUDIENCE, verify_signature=verifier(),
            now=NOW, on_activity=seen.append,
        )

    assert not admit(TENANT, CONVERSATION).duplicate
    assert not admit(other_tenant, other_conversation).duplicate
    assert admit(TENANT, CONVERSATION).duplicate
    assert admit(other_tenant, other_conversation).duplicate
    assert [decision.session_id for decision in seen] == ["session-a", "session-b"]


def test_webhook_reuses_signing_keys_supplied_as_an_iterator(signing_key, jwks):
    token = signed_token(signing_key, now=NOW, serviceUrl=activity_payload()["serviceUrl"])
    app = build_application(registry=bound_registry(), audience=AUDIENCE, keys=iter(jwks), clock=lambda: NOW)
    bearer = f"Bearer {token}"
    assert call(app, authorization=bearer)[2] == {"status": "accepted"}
    assert call(app, authorization=bearer)[2] == {"status": "duplicate"}


def test_registered_dispatcher_result_is_read_as_a_delivery_envelope():
    plan = ReplyPlan("test-chat", "hello", "text", "test-session", "test-activity")
    settings = Settings.from_mapping({
        "tenant_id": "t", "client_id": "c", "authentication_mode": "delegated", "capabilities": {"teams": True},
    })
    calls = []

    def handler(arguments):
        calls.append(arguments)
        return {"status": "succeeded", "result": {"id": "test-message"}}

    def send(arguments):
        result = service_tool_handler(
            "teams", arguments, settings=settings, dispatch_table={"teams.send_chat_message": handler},
        )
        assert isinstance(result, str)
        return result

    outcome = deliver_reply(plan, send=send)
    assert calls == [plan.to_send_arguments()]
    assert outcome.delivered is True
    assert outcome.message_id == "test-message"


@pytest.mark.parametrize("claim_value", [None, "", "https://different.example/", 17])
def test_admission_refuses_without_an_exact_signed_service_url(claim_value):
    seen = []
    token_claims = claims()
    if claim_value is None:
        token_claims.pop("serviceUrl")
    else:
        token_claims["serviceUrl"] = claim_value
    app = build_application(
        registry=bound_registry(), audience=AUDIENCE, clock=lambda: NOW,
        verify_signature=verifier(token_claims), on_activity=seen.append,
    )
    code, _, body, _ = call(app)
    assert (code, body) == (401, {"status": "unauthorized"})
    assert seen == []


def test_a_valid_signed_teams_activity_with_an_endorsed_key_is_accepted(signing_key, jwks):
    token = signed_token(signing_key, now=NOW, serviceUrl=activity_payload()["serviceUrl"])
    endorsed = [{**jwks[0], "endorsements": ["msteams"]}]
    app = build_application(registry=bound_registry(), audience=AUDIENCE, keys=endorsed, clock=lambda: NOW)
    assert call(app, authorization=f"Bearer {token}")[2] == {"status": "accepted"}


@pytest.mark.parametrize("endorsements", [None, [], ["synthetic-channel"], "msteams"])
def test_only_an_endorsement_on_the_selected_key_can_authorize_teams(endorsements):
    selected = {"kid": "key-1"}
    if endorsements is not None:
        selected["endorsements"] = endorsements
    keys = [selected, {"kid": "key-2", "endorsements": ["msteams"]}]
    seen = []
    app = build_application(
        registry=bound_registry(), audience=AUDIENCE, clock=lambda: NOW,
        keys=keys, verify_signature=verifier(), on_activity=seen.append,
    )
    code, _, body, _ = call(app)
    assert (code, body) == (403, {"status": "forbidden"})
    assert seen == []


def test_admission_enforces_the_teams_channel():
    from tests.test_teams_webhook import payload_bytes

    app = build_application(
        registry=bound_registry(), audience=AUDIENCE, clock=lambda: NOW,
        verify_signature=verifier(),
    )
    payload = activity_payload(extra={"channelId": "synthetic-channel"})
    code, _, body, _ = call(app, body=payload_bytes(payload))
    assert (code, body) == (403, {"status": "forbidden"})


@pytest.mark.parametrize("nbf", [None, "timestamp", True, float("nan"), 10**400],
                         ids=["null", "text", "bool", "nan", "overflow"])
def test_malformed_not_before_is_an_anonymous_auth_refusal(nbf):
    app = build_application(
        registry=bound_registry(), audience=AUDIENCE, clock=lambda: NOW,
        verify_signature=verifier(claims(nbf=nbf)),
    )
    code, _, body, _ = call(app)
    assert (code, body) == (401, {"status": "unauthorized"})


def test_a_callable_signing_key_source_is_resolved_for_each_request(signing_key, jwks):
    token = signed_token(signing_key, now=NOW, serviceUrl=activity_payload()["serviceUrl"])
    resolutions = []

    def keys():
        resolutions.append(True)
        return iter(jwks)

    app = build_application(registry=bound_registry(), audience=AUDIENCE, keys=keys, clock=lambda: NOW)
    assert not resolutions
    assert call(app, authorization=f"Bearer {token}")[2] == {"status": "accepted"}
    assert call(app, authorization=f"Bearer {token}")[2] == {"status": "duplicate"}
    assert resolutions == [True, True]


@pytest.mark.parametrize("envelope, status", [
    ('{"error":"permission_denied","message":"private text"}', "permission_denied"),
    ('{"error":"unknown_label"}', "send_failed"),
    ('{"status":"succeeded","error":"permission_denied"}', "permission_denied"),
    ('[]', "send_failed"),
    ('{"status":', "send_failed"),
])
def test_send_failure_envelopes_remain_sanitized(envelope, status):
    plan = ReplyPlan("test-chat", "hello", "text", "test-session", "test-activity")
    outcome = deliver_reply(plan, send=lambda _: envelope)
    assert outcome.delivered is False
    assert outcome.error_status == status
    assert "private text" not in str(outcome.to_result())


@pytest.mark.parametrize("next_session, next_chat", [
    ("session-b", "chat-after"), ("session-a", "chat-before"),
])
def test_reply_requires_the_session_and_route_to_still_match_admission(next_session, next_chat):
    registry = bound_registry()
    identity = Identity(TENANT, SENDER, CONVERSATION)
    router = ReplyRouter(registry)
    router.bind(identity, ReplyRoute("chat-before"), session_id="session-a")
    admitted = admit_activity(
        authorization=f"Bearer {token_for()}", payload=activity_payload(),
        registry=registry, audience=AUDIENCE, verify_signature=verifier(), now=NOW,
    )
    render = lambda _: "reply"
    plan = plan_reply_for(decision=admitted, router=router, render=render)
    assert plan.chat_id == "chat-before"

    assert registry.unbind(identity)
    registry.bind(identity, next_session)
    router.bind(identity, ReplyRoute(next_chat), session_id=next_session)
    with pytest.raises(LoopbackError) as caught:
        plan_reply_for(decision=admitted, router=router, render=render)
    assert caught.value.status == "no_reply_route"
    calls = []
    outcome = deliver_reply(plan, send=calls.append)
    assert not outcome.delivered
    assert outcome.error_status == "no_reply_route"
    assert not calls


def test_public_delivery_mark_mutates_under_the_admission_lock():
    registry = bound_registry()
    identity = Identity(TENANT, SENDER, CONVERSATION)
    lock = registry._delivery_lock

    class LockCheckedDeliveries(dict):
        def __setitem__(self, key, value):
            assert lock.locked()
            super().__setitem__(key, value)

    registry._delivered = LockCheckedDeliveries()
    registry.mark_delivered("test-activity", identity=identity)
    assert registry.already_delivered("test-activity", identity=identity)


