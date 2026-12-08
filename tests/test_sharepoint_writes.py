"""SharePoint mutations through the pinned generated models and strict offline transport."""
import json
from importlib.metadata import version
from urllib.parse import parse_qs, unquote, urlsplit

import httpx
import pytest
from kiota_abstractions.api_error import APIError
from kiota_http.middleware.options.redirect_handler_option import RedirectHandlerOption
from kiota_http.middleware.options.response_handler_option import ResponseHandlerOption
from kiota_http.middleware.options.retry_handler_option import RetryHandlerOption
from kiota_serialization_json.json_parse_node import JsonParseNode
from msgraph import GraphServiceClient
from msgraph.generated.models.column_definition import ColumnDefinition
from msgraph.generated.models.field_value_set import FieldValueSet
from msgraph.generated.models.list_ import List_
from msgraph.generated.models.list_item import ListItem

from microsoft365.contract import OPERATION_REGISTRY, drive_endpoints
from microsoft365.registration import register_plugin
from tests.test_handlers_sharepoint import COLUMNS, ITEM_ARGS, ITEMS, LIST_ARGS, LISTS, PluginContext, SITE_ARGS
from tests.test_sdk_contract_writes import StrictSerializingTransportAdapter

ETAG = 'W/"{row-guid},7"'
FIELDS = {
    "Title": "Alpha", "Rate": 1.25, "Count": 0, "Active": False,
    "Tags": ["A", "B"], "Empty": [], "Optional": None, "Mixed": [None, 1, False, ""],
    "Due": "2026-12-05T00:00:00Z",
}
ITEM = f"{ITEMS}/42"
COLUMN = f"{COLUMNS}/column-id"
COLUMN_ARGS = {**LIST_ARGS, "column_id": "column-id"}
LIST_ID_PATH = f"{LISTS}/new-list"
UPDATE_ITEM_ARGS = {**ITEM_ARGS, "etag": ETAG, "fields": FIELDS}
DELETE_ITEM_ARGS = {**ITEM_ARGS, "etag": ETAG}


def model(factory, **data):
    return JsonParseNode(data).get_object_value(factory)


class WriteTransport(StrictSerializingTransportAdapter):
    def __init__(self, expected=()):
        super().__init__()
        self.expected = list(expected)
        self.sent = []

    def check_request(self, request, factory):
        self.sent.append(request)
        assert self.expected, "unexpected request or mutation replay"
        method, path, body, query, etag, response = self.expected.pop(0)
        url = urlsplit(request.url)
        assert url.netloc in ("", "graph.microsoft.com")
        assert unquote(url.path).removeprefix("/v1.0") == path
        assert request.http_method.value == method
        assert parse_qs(url.query) == query
        assert (json.loads(request.content) if request.content else None) == body
        assert request.headers.get("If-Match") == ({etag} if etag else set())
        if method != "GET":
            assert request.request_options[RetryHandlerOption.get_key()].max_retry == 0
            assert not request.request_options[RedirectHandlerOption.get_key()].should_redirect
        if isinstance(response, APIError):
            raise response
        if factory is not None and response is not None:
            assert factory is type(response)
        return response

    async def send_async(self, request_information, parsable_factory, error_map):
        return self.check_request(request_information, parsable_factory)

    async def send_no_response_content_async(self, request_information, error_map):
        status = self.check_request(request_information, None)
        option = request_information.request_options[ResponseHandlerOption.get_key()]
        await option.response_handler.handle_response_async(httpx.Response(status), error_map)


@pytest.fixture
def setup(monkeypatch):
    from microsoft365 import registration

    def register(mode, capabilities, transport):
        context = PluginContext(mode, capabilities)
        opened = []

        def client_factory(_settings):
            opened.append(True)
            return GraphServiceClient(request_adapter=transport)

        monkeypatch.setattr(registration, "create_graph_client", client_factory)
        register_plugin(context)
        return context, opened

    return register


def call(context, action, arguments):
    return json.loads(context.tools["microsoft365_sharepoint"]["handler"]({"action": action, **arguments}))


ITEM_RESPONSE = model(ListItem, id="42", fields=FIELDS)
COLUMN_RESPONSE = model(ColumnDefinition, id="column-id", name="Stage", displayName="Stage",
                        choice={"choices": ["Open", "Closed"]})
LIST_RESPONSE = model(List_, id="new-list", displayName="Projects", description="Work",
                      list={"template": "genericList"})


CASES = (
    ("create_item", {**LIST_ARGS, "fields": FIELDS},
     ("POST", ITEMS, {"@odata.type": "#microsoft.graph.listItem", "fields": FIELDS}, {}, None, ListItem(id="42")),
     ITEM, {"$expand": [f"fields($select={','.join(FIELDS)})"]}, ITEM_RESPONSE,
     ("id", *(f"fields.{key}" for key in FIELDS)), "Sites.ReadWrite.All"),
    ("update_item", UPDATE_ITEM_ARGS,
     ("PATCH", f"{ITEM}/fields", FIELDS, {}, ETAG, FieldValueSet()),
     ITEM, {"$expand": [f"fields($select={','.join(FIELDS)})"]}, ITEM_RESPONSE,
     ("id", *(f"fields.{key}" for key in FIELDS)), "Sites.ReadWrite.All"),
    ("delete_item", DELETE_ITEM_ARGS, ("DELETE", ITEM, None, {}, ETAG, 204),
     ITEM, {}, APIError(response_status_code=404), ("absent",), "Sites.ReadWrite.All"),
    ("create_column", {**LIST_ARGS, "name": "Stage", "display_name": "Stage",
                       "column_type": "choice", "choices": ["Open", "Closed"]},
     ("POST", COLUMNS, {"name": "Stage", "displayName": "Stage",
                        "choice": {"choices": ["Open", "Closed"]}}, {}, None, COLUMN_RESPONSE),
     COLUMN, {"$select": ["id,name,displayName,choice"]}, COLUMN_RESPONSE,
     ("id", "name", "display_name", "column_type", "choices"), "Sites.Manage.All"),
    ("update_column", {**COLUMN_ARGS, "display_name": "Phase", "hidden": False},
     ("PATCH", COLUMN, {"displayName": "Phase", "hidden": False}, {}, None,
      ColumnDefinition(id="column-id")),
     COLUMN, {"$select": ["id,displayName,hidden"]},
     ColumnDefinition(id="column-id", display_name="Phase", hidden=False),
     ("id", "display_name", "hidden"), "Sites.Manage.All"),
    ("create_list", {**SITE_ARGS, "display_name": "Projects", "description": "Work"},
     ("POST", LISTS, {"@odata.type": "#microsoft.graph.list", "displayName": "Projects", "description": "Work",
                      "list": {"template": "genericList"}},
      {}, None, LIST_RESPONSE),
     LIST_ID_PATH, {"$select": ["id,displayName,description,list"]}, LIST_RESPONSE,
     ("id", "display_name", "description", "template"), "Sites.Manage.All"),
)


@pytest.mark.parametrize("mode", ["application", "delegated"])
@pytest.mark.parametrize("action,args,mutation,path,query,read,compared,permission", CASES)
def test_write_and_separate_exact_readback(setup, mode, action, args, mutation, path, query, read,
                                           compared, permission):
    assert version("msgraph-sdk") == "1.64.0"
    transport = WriteTransport([mutation, ("GET", path, None, query, None, read)])
    context, opened = setup(mode, {action: True}, transport)
    assert opened == []
    approval = context.hooks["pre_tool_call"](tool_name="microsoft365_sharepoint", args={"action": action, **args})
    assert approval["action"] == "approve"
    assert approval["rule_key"] == f"microsoft365.sharepoint.{action}"
    assert opened == []
    result = call(context, action, args)
    assert result.get("status") == "succeeded", result
    assert result["reconciliation"]["status"] == "confirmed", result
    assert result["reconciliation"]["compared"] == list(compared)
    assert opened == [True]
    assert not transport.expected
    definition = OPERATION_REGISTRY[f"sharepoint.{action}"]
    assert definition.write and definition.executable
    assert definition.support_for(mode).permissions == (permission,)
    assert definition.remote_verification == "not_tested"



@pytest.mark.parametrize("action,args,mutation,path,query,read,compared,permission", CASES)
def test_write_endpoint_contract(action, args, mutation, path, query, read, compared, permission):
    from microsoft365 import sdk_contract

    endpoint, = drive_endpoints(f"sharepoint.{action}")
    build = getattr(sdk_contract, endpoint.contract_call)
    transport = WriteTransport([mutation])
    client = GraphServiceClient(request_adapter=transport)
    request = build(client, endpoint.contract_case, **args)
    assert endpoint.method == mutation[0]
    assert endpoint.path_template.format(**args) == mutation[1]
    assert endpoint.required_headers == (("If-Match",) if mutation[4] else ())
    transport.check_request(request, None)
    assert not transport.expected


@pytest.mark.parametrize(("action", "args"), [
    ("create_item", {**LIST_ARGS, "fields": {}}),
    ("create_item", {**LIST_ARGS, "fields": {"@odata.type": "x"}}),
    ("create_item", {**LIST_ARGS, "fields": {"A" * 65: "x"}}),
    ("create_item", {**LIST_ARGS, "fields": {"Title": {"nested": "x"}}}),
    ("create_item", {**LIST_ARGS, "fields": {"Title": [["nested"]]}}),
    ("create_item", {**LIST_ARGS, "fields": {"Rate": float("inf")}}),
    ("update_item", {**UPDATE_ITEM_ARGS, "etag": '*'}),
    ("update_item", {**UPDATE_ITEM_ARGS, "etag": '"*"' }),
    ("delete_item", ITEM_ARGS),
    ("delete_item", {**DELETE_ITEM_ARGS, "etag": '"a"\r\nInjected: yes'}),
    ("delete_item", {**DELETE_ITEM_ARGS, "etag": '"a"\n'}),
    ("delete_item", {**DELETE_ITEM_ARGS, "etag": '"a","b"'}),
    ("create_column", {**LIST_ARGS, "name": "A", "display_name": "A", "column_type": "choice"}),
    ("create_column", {**LIST_ARGS, "display_name": "A", "column_type": "lookup"}),
    ("create_column", {**LIST_ARGS, "display_name": "A", "column_type": "text", "choices": ["A"]}),
    ("update_column", COLUMN_ARGS),
    ("update_column", {**COLUMN_ARGS, "column_type": "text"}),
    ("update_column", {**COLUMN_ARGS, "display_name": "A", "etag": ETAG}),
    ("update_column", {**COLUMN_ARGS, "column_id": "../x", "display_name": "A"}),
    ("create_list", {**SITE_ARGS, "display_name": "A", "list": {"template": "documentLibrary"}}),
])
def test_invalid_writes_block_before_approval_or_client(setup, action, args):
    context, opened = setup("application", {action: True}, WriteTransport())
    hook = context.hooks["pre_tool_call"](tool_name="microsoft365_sharepoint", args={"action": action, **args})
    result = call(context, action, args)
    assert result["error"] == "validation_error", result
    assert hook == {"action": "block", "message": result["message"]}
    assert opened == []


@pytest.mark.parametrize(("status", "error"), [(403, "permission_denied"), (429, "throttled"), (503, "service_error")])
@pytest.mark.parametrize("action,args,mutation,path,query,read,compared,permission", CASES)
def test_mutation_failure_is_never_replayed_or_read_back(setup, status, error, action, args, mutation, path,
                                                       query, read, compared, permission):
    transport = WriteTransport([(*mutation[:-1], APIError(response_status_code=status))])
    context, _ = setup("application", {action: True}, transport)
    result = call(context, action, args)
    assert result["error"] == error, result
    assert len(transport.sent) == 1
    assert not transport.expected


@pytest.mark.parametrize(("written", "readback", "verdict"), [
    ("A1234567-B123-C123-D123-E123456789AB", "a1234567-b123-c123-d123-e123456789ab", "confirmed"),
    ("A1234567-B123-C123-D123-E123456789AB", "a1234567-b123-c123-d123-e123456789ac", "mismatched"),
    ("2026-12-05T00:00:00Z", "2026-12-05T05:30:00.000000+05:30", "confirmed"),
    ("2026-12-05T00:00:00Z", "2026-12-05T05:30:01+05:30", "mismatched"),
    ("2026-12-05T00:00:00", "2026-12-05T00:00:00Z", "mismatched"),
    (5, 5.0, "confirmed"),
    ("5", 5.0, "confirmed"),
    ("-1.25", -1.25, "confirmed"),
    ("5", "5.0", "mismatched"),
    ("05", 5.0, "mismatched"),
    ("5e0", 5.0, "mismatched"),
    ("9007199254740993", 9007199254740992.0, "mismatched"),
    ("5", 5.25, "mismatched"),
    ("1", True, "mismatched"),
    (["5", "A1234567-B123-C123-D123-E123456789AB"],
     [5.0, "a1234567-b123-c123-d123-e123456789ab"], "confirmed"),
])
def test_item_readback_checks_equivalent_typed_values(setup, written, readback, verdict):
    fields = {"Value": written}
    response = model(ListItem, id="42", fields={"Value": readback})
    transport = WriteTransport([
        ("PATCH", f"{ITEM}/fields", fields, {}, ETAG, FieldValueSet()),
        ("GET", ITEM, None, {"$expand": ["fields($select=Value)"]}, None, response),
    ])
    context, _ = setup("application", {"update_item": True}, transport)
    result = call(context, "update_item", {**UPDATE_ITEM_ARGS, "fields": fields})
    assert result.get("status") == "succeeded", result
    assert result["reconciliation"]["status"] == verdict, result
    assert result["reconciliation"]["compared"] == ["id", "fields.Value"]
    assert not transport.expected


@pytest.mark.parametrize(("response", "verdict"), [
    (model(ListItem, id="42", fields={**FIELDS, "Active": 0}), "mismatched"),
    (model(ListItem, id="42", fields={**FIELDS, "Rate": 2.5}), "mismatched"),
    (model(ListItem, id="42", fields={**FIELDS, "Optional": [None]}), "mismatched"),
    (model(ListItem, id="43", fields=FIELDS), "mismatched"),
    (model(ListItem, id="42", fields={"Title": "Alpha"}), "unverified"),
    (APIError(response_status_code=403), "unverified"),
])
def test_update_item_uses_readback_evidence(setup, response, verdict):
    action, args, mutation, path, query, _, _, _ = CASES[1]
    transport = WriteTransport([mutation, ("GET", path, None, query, None, response)])
    context, _ = setup("application", {action: True}, transport)
    result = call(context, action, args)
    assert result.get("status") == "succeeded", result
    assert result["reconciliation"]["status"] == verdict, result
    assert not transport.expected


@pytest.mark.parametrize(("status", "response", "verdict"), [
    (204, APIError(response_status_code=403), "unverified"),
    (204, APIError(response_status_code=503), "unverified"),
    (204, APIError(response_status_code=410), "unverified"),
    (204, ListItem(id="43"), "unverified"),
    (204, ListItem(id="42"), "mismatched"),
    (204, None, "unverified"),
    (202, None, None),
    (404, None, None),
    (412, None, None),
])
def test_delete_requires_204_and_only_same_item_404_confirms(setup, status, response, verdict):
    action, args, mutation, path, query, _, _, _ = CASES[2]
    expected = [(*mutation[:-1], status)]
    if verdict:
        expected.append(("GET", path, None, query, None, response))
    transport = WriteTransport(expected)
    context, _ = setup("delegated", {action: True}, transport)
    result = call(context, action, args)
    if verdict:
        assert result.get("status") == "succeeded", result
        assert result["reconciliation"]["status"] == verdict, result
    else:
        assert "error" in result and "reconciliation" not in result, result
    assert not transport.expected


@pytest.mark.parametrize("action,args,mutation,path,query,read,compared,permission", CASES)
def test_writes_are_opt_in(setup, action, args, mutation, path, query, read, compared, permission):
    context, opened = setup("application", {"get_item": True}, WriteTransport())
    assert action not in context.tools["microsoft365_sharepoint"]["schema"]["parameters"]["properties"]["action"]["enum"]
    hook = context.hooks["pre_tool_call"](tool_name="microsoft365_sharepoint", args={"action": action, **args})
    assert hook["action"] == "block"
    assert call(context, action, args)["error"] == "validation_error"
    assert "disabled" in hook["message"]
    assert opened == []


@pytest.mark.parametrize("column_type,wire_name", [
    ("text", "text"), ("number", "number"), ("boolean", "boolean"), ("date_time", "dateTime"),
])
def test_create_column_serializes_an_empty_typed_facet(column_type, wire_name):
    from microsoft365.sdk_contract import build_sharepoint_write_request_information

    request = build_sharepoint_write_request_information(
        GraphServiceClient(request_adapter=WriteTransport()),
        "create_column", **LIST_ARGS, display_name="Test", column_type=column_type,
    )
    assert json.loads(request.content) == {"displayName": "Test", wire_name: {}}


@pytest.mark.parametrize(("tag_property", "action"), [
    ("eTag", "get_item"), ("@odata.etag", "get_item"),
    ("eTag", "list_items"), ("@odata.etag", "list_items"),
])
def test_read_item_preserves_the_graph_etag(setup, tag_property, action):
    from msgraph.generated.models.list_item_collection_response import ListItemCollectionResponse

    item = model(ListItem, id="42", **{tag_property: ETAG})
    collection = action == "list_items"
    response = ListItemCollectionResponse(value=[item]) if collection else item
    transport = WriteTransport([("GET", ITEMS if collection else ITEM, None, {"$expand": ["fields"]}, None, response)])
    context, _ = setup("application", {action: True}, transport)
    result = call(context, action, LIST_ARGS if collection else ITEM_ARGS)["result"]
    assert (result["value"][0] if collection else result)["etag"] == ETAG
    assert not transport.expected


@pytest.mark.parametrize("action,index,response", [
    ("create_column", 3, model(ColumnDefinition, id="column-id", name="Stage", displayName="Stage",
                              choice={"choices": ["Open", "Archived"]})),
    ("update_column", 4, ColumnDefinition(id="column-id", display_name="Wrong", hidden=False)),
    ("create_list", 5, model(List_, id="new-list", displayName="Projects", description="Work",
                            list={"template": "documentLibrary"})),
])
def test_schema_readback_reports_a_mismatch(setup, action, index, response):
    _, args, mutation, path, query, _, compared, _ = CASES[index]
    transport = WriteTransport([mutation, ("GET", path, None, query, None, response)])
    context, _ = setup("application", {action: True}, transport)
    result = call(context, action, args)
    assert result.get("status") == "succeeded", result
    assert result["reconciliation"]["status"] == "mismatched"
    assert result["reconciliation"]["compared"] == list(compared)
    assert not transport.expected


@pytest.mark.parametrize("identity", [None, "..", "list%2Fanother", "x/y"])
def test_create_with_an_unusable_id_cannot_start_a_readback(setup, identity):
    action, args, mutation, *_ = CASES[5]
    transport = WriteTransport([(*mutation[:-1], List_(id=identity))])
    context, _ = setup("application", {action: True}, transport)
    result = call(context, action, args)
    assert result.get("status") == "succeeded", result
    assert result["reconciliation"]["status"] == "unverified"
    assert result["reconciliation"]["attempts"] == 0
    assert not transport.expected


@pytest.mark.parametrize(("status", "read_status", "verdict"), [
    (307, None, None), (401, None, None), (429, None, None), (503, None, None),
    (204, 404, "confirmed"), (204, 403, "unverified"),
])
def test_real_kiota_middleware_does_not_replay_sharepoint_delete(monkeypatch, status, read_status, verdict):
    from azure.core.credentials import AccessToken
    from msgraph_core import GraphClientFactory

    from microsoft365.client import _graph_sdk_client
    from microsoft365.contract import Settings
    from microsoft365.errors import GraphError
    from microsoft365.execution import run_async
    from microsoft365.handlers import HandlerContext
    from microsoft365.handlers.sharepoint import delete_item

    settings = Settings.from_mapping({
        "authentication_mode": "application",
        "capabilities": {"sharepoint": {"delete_item": True}},
    })
    requests = []

    def respond(request):
        requests.append(request)
        if request.method == "GET":
            assert read_status is not None
            return httpx.Response(read_status, json={"error": {"code": "offline", "message": "offline fixture"}})
        return httpx.Response(status, headers={
            "Location": "https://graph.microsoft.com/v1.0/elsewhere",
            "WWW-Authenticate": 'Bearer claims="e30="',
            "Retry-After": "0",
        })

    class OfflineCredential:
        def get_token(self, *scopes, **kwargs):
            return AccessToken("offline-fixture", 2**31)

    http_client = httpx.AsyncClient(
        base_url="https://graph.microsoft.com/v1.0",
        transport=httpx.MockTransport(respond),
        trust_env=False,
    )
    factory = GraphClientFactory.create_with_default_middleware
    monkeypatch.setattr(
        GraphClientFactory, "create_with_default_middleware",
        staticmethod(lambda *, client, **kwargs: factory(client=http_client, **kwargs)),
    )
    client = _graph_sdk_client(settings, OfflineCredential(), ["https://graph.microsoft.com/.default"])
    try:
        context = HandlerContext(settings, lambda: client)
        if verdict:
            result = delete_item(DELETE_ITEM_ARGS, context)
            assert result["reconciliation"]["status"] == verdict
        else:
            with pytest.raises(GraphError) as failure:
                delete_item(DELETE_ITEM_ARGS, context)
            assert failure.value.status_code == status
    finally:
        run_async(http_client.aclose())
    assert [request.method for request in requests] == (["DELETE", "GET"] if verdict else ["DELETE"])
    assert requests[0].headers["If-Match"] == ETAG
    if verdict:
        assert "If-Match" not in requests[1].headers
    for request in requests:
        assert request.url.host == "graph.microsoft.com"
        assert unquote(request.url.path).removeprefix("/v1.0") == ITEM


def test_preflight_reports_only_the_selected_writes_and_documented_permissions():
    from microsoft365.contract import Settings, delegated_scopes
    from microsoft365.preflight import build_preflight

    settings = Settings.from_mapping({
        "authentication_mode": "delegated",
        "capabilities": {"sharepoint": {"delete_item": True, "create_list": True}},
    })
    report = build_preflight(settings, sdk_available=True)
    assert report["selected_operations"] == ["sharepoint.create_list", "sharepoint.delete_item"]
    assert set(delegated_scopes(settings)) == {"Sites.Manage.All", "Sites.ReadWrite.All"}
    for action, permission in (("create_list", "Sites.Manage.All"), ("delete_item", "Sites.ReadWrite.All")):
        row = report["operation_status"][f"sharepoint.{action}"]
        assert row["write"] and row["executable"]
        assert row["permissions"] == [permission]
        assert row["remote_verification"] == "not_tested"


def test_delegated_scopes_ignore_unavailable_teams_operations():
    from microsoft365.contract import Settings, delegated_scopes
    from microsoft365.registration import active_actions

    settings = Settings.from_mapping({
        "authentication_mode": "delegated", "capabilities": {"teams": True},
    })
    assert "search_messages" not in active_actions(settings, "teams")
    assert "ChannelMessage.Read.All" not in delegated_scopes(settings)
    assert {"Chat.Read", "Channel.ReadBasic.All"} <= set(delegated_scopes(settings))
