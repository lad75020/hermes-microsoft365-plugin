"""SharePoint list reads through generated Graph builders and an offline transport."""
import json
from importlib.metadata import version
from urllib.parse import parse_qs, unquote, urlsplit

import pytest
from kiota_serialization_json.json_parse_node import JsonParseNode
from msgraph import GraphServiceClient
from msgraph.generated.models.column_definition import ColumnDefinition
from msgraph.generated.models.column_definition_collection_response import ColumnDefinitionCollectionResponse
from msgraph.generated.models.list_ import List_
from msgraph.generated.models.list_collection_response import ListCollectionResponse
from msgraph.generated.models.list_item import ListItem
from msgraph.generated.models.list_item_collection_response import ListItemCollectionResponse
from msgraph.generated.models.site import Site
from msgraph.generated.models.site_collection_response import SiteCollectionResponse

from microsoft365.contract import OPERATION_REGISTRY, Settings
from microsoft365.registration import active_actions, register_plugin
from tests.test_sdk_contract_reads import StrictTransportAdapter

SITE = "contoso.sharepoint.com,site-id,web-id"
LIST = "list-id"
LISTS = f"/sites/{SITE}/lists"
COLUMNS = f"{LISTS}/{LIST}/columns"
ITEMS = f"{LISTS}/{LIST}/items"
ACTIONS = ("list_sites", "list_lists", "list_columns", "list_items", "get_item")
SITE_ARGS = {"site_id": SITE}
LIST_ARGS = {**SITE_ARGS, "list_id": LIST}
ITEM_ARGS = {**LIST_ARGS, "item_id": "42"}


class SharePointTransport(StrictTransportAdapter):
    def __init__(self, expected):
        super().__init__()
        self.expected = list(expected)
        self.requests = []

    async def send_async(self, request_information, parsable_factory, error_map):
        self.requests.append(request_information)
        assert self.expected, "unexpected request"
        path, query, response = self.expected.pop(0)
        url = urlsplit(request_information.url)
        assert request_information.http_method.value == "GET"
        assert not request_information.content
        assert unquote(url.path).removeprefix("/v1.0") == path
        assert url.netloc in ("", "graph.microsoft.com")
        assert parse_qs(url.query) == query
        assert parsable_factory is type(response)
        return response


class PluginContext:
    def __init__(self, mode, capabilities):
        self.config = {
            "authentication_mode": mode,
            "capabilities": {"sharepoint": capabilities},
        }
        self.tools = {}
        self.hooks = {}

    def get_config(self, key, default=None):
        return self.config.get(key, default)

    def register_tool(self, **tool):
        self.tools[tool["name"]] = tool

    def register_hook(self, name, hook):
        self.hooks[name] = hook


@pytest.fixture
def register(monkeypatch):
    from microsoft365 import registration

    def setup(mode, capabilities, transport):
        context = PluginContext(mode, capabilities)
        opened = []

        def factory(_settings):
            opened.append(True)
            return GraphServiceClient(request_adapter=transport)

        monkeypatch.setattr(registration, "create_graph_client", factory)
        register_plugin(context)
        return context.tools["microsoft365_sharepoint"], opened

    return setup


@pytest.fixture
def item():
    return JsonParseNode({
        "id": "42",
        "fields": {
            "Title": "O'Brien & Sons",
            "Due": "2026-12-05T00:00:00Z",
            "ProjectId": "cf54eebc-6ae5-4c48-b6dc-ac8ed3c065c3",
            "Active": False,
            "Count": 0,
            "Tags": ["A", "B"],
            "Lookup": {"Label": "Engineering", "Id": 1},
            "Optional": None,
            "AccessToken": "redacted by result normalization",
        },
    }).get_object_value(ListItem)


@pytest.mark.parametrize(
    ("mode", "arguments", "query"),
    [
        ("application", {}, {}),
        ("application", {"query": "O'Brien & Sons"}, {"$search": ["O'Brien & Sons"]}),
        ("delegated", {"query": "Engineering"}, {"$search": ["Engineering"]}),
    ],
)
def test_list_sites_uses_search_only_when_supplied_and_top_locally(register, mode, arguments, query):
    assert version("msgraph-sdk") == "1.64.0"
    transport = SharePointTransport([
        ("/sites", query, SiteCollectionResponse(value=[Site(id="first"), Site(id="second")])),
    ])
    tool, opened = register(mode, {"list_sites": True}, transport)

    result = json.loads(tool["handler"]({"action": "list_sites", "top": 1, **arguments}))

    assert result["status"] == "succeeded", result
    assert [entry["id"] for entry in result["result"]["value"]] == ["first"]
    assert result["continuation"]["truncated"]
    assert opened == [True]
    assert not transport.expected


@pytest.mark.parametrize(
    ("action", "arguments", "path", "response", "expected"),
    [
        ("list_lists", SITE_ARGS, LISTS, ListCollectionResponse(value=[
            List_(id=LIST, display_name="Projects"),
        ]), {"id": LIST, "display_name": "Projects"}),
        ("list_columns", LIST_ARGS, COLUMNS, ColumnDefinitionCollectionResponse(value=[
            JsonParseNode({
                "id": "column-id", "name": "Project_x0020_Name", "displayName": "Project Name",
                "required": False, "indexed": True, "readOnly": False,
                "choice": {"choices": ["Alpha", "Beta"]},
            }).get_object_value(ColumnDefinition),
        ]), {
            "id": "column-id", "name": "Project_x0020_Name", "display_name": "Project Name",
            "required": False, "indexed": True, "read_only": False,
            "type": "choice", "choices": ["Alpha", "Beta"],
        }),
    ],
)
def test_lists_and_columns_use_their_own_collection(register, action, arguments, path, response, expected):
    transport = SharePointTransport([(path, {}, response)])
    tool, _ = register("delegated", {action: True}, transport)

    result = json.loads(tool["handler"]({"action": action, "top": 3, **arguments}))

    assert result["status"] == "succeeded", result
    assert expected.items() <= result["result"]["value"][0].items()
    assert not transport.expected


@pytest.mark.parametrize("action", ["list_items", "get_item"])
@pytest.mark.parametrize("projection", [None, ["Title", "Project_x0020_Name"]])
def test_items_expand_fields_and_keep_custom_values(register, item, action, projection):
    expansion = "fields"
    arguments = dict(LIST_ARGS)
    if projection:
        expansion = "fields($select=Title,Project_x0020_Name)"
        arguments["select"] = projection
    query = {"$expand": [expansion]}
    if action == "list_items":
        path = ITEMS
        arguments.update(top=2, filter="fields/Title eq 'O''Brien & Sons'")
        query["$filter"] = [arguments["filter"]]
        response = ListItemCollectionResponse(value=[item])
    else:
        path = f"{ITEMS}/42"
        arguments.update(item_id="42")
        response = item
    transport = SharePointTransport([(path, query, response)])
    tool, _ = register("application", {action: True}, transport)

    result = json.loads(tool["handler"]({"action": action, **arguments}))

    assert result["status"] == "succeeded", result
    row = result["result"]["value"][0] if action == "list_items" else result["result"]
    assert row["id"] == "42"
    assert row["fields"] == {
        "Title": "O'Brien & Sons",
        "Due": "2026-12-05T00:00:00Z",
        "ProjectId": "cf54eebc-6ae5-4c48-b6dc-ac8ed3c065c3",
        "Active": False,
        "Count": 0,
        "Tags": ["A", "B"],
        "Lookup": {"Label": "Engineering", "Id": 1},
        "Optional": None,
        "AccessToken": "[REDACTED]",
    }
    assert not transport.expected


@pytest.mark.parametrize(
    ("next_path", "pages", "reason"),
    [(ITEMS, 2, "complete"), (f"{LISTS}/another-list/items", 1, "rejected_next_link")],
)
def test_list_items_binds_continuation_to_the_original_collection(register, item, next_path, pages, reason):
    next_link = f"https://graph.microsoft.com/v1.0{next_path}?%24skiptoken=opaque"
    requests = [(ITEMS, {"$expand": ["fields"]}, ListItemCollectionResponse(
        value=[item], odata_next_link=next_link,
    ))]
    if pages == 2:
        requests.append((ITEMS, {"$skiptoken": ["opaque"]}, ListItemCollectionResponse(
            value=[ListItem(id="43")],
        )))
    transport = SharePointTransport(requests)
    tool, _ = register("application", {"list_items": True}, transport)

    result = json.loads(tool["handler"]({"action": "list_items", "top": 2, **LIST_ARGS}))

    assert result["status"] == "succeeded", result
    assert result["continuation"]["pages_fetched"] == pages
    assert result["continuation"]["stop_reason"] == reason
    assert not transport.expected


@pytest.mark.parametrize(
    ("mode", "action", "arguments", "field"),
    [
        ("delegated", "list_sites", {}, "query"),
        ("application", "list_sites", {"query": "  "}, "query"),
        ("application", "list_sites", {"query": "a\nb"}, "query"),
        ("application", "list_lists", {}, "site_id"),
        ("application", "list_columns", {**SITE_ARGS, "list_id": " "}, "list_id"),
        ("application", "get_item", LIST_ARGS, "item_id"),
        ("application", "list_items", {**LIST_ARGS, "top": 101}, "top"),
        ("application", "get_item", {**ITEM_ARGS, "top": 1}, "top"),
        ("application", "list_items", {**LIST_ARGS, "select": ["Title)"]}, "select"),
        ("application", "get_item", {**ITEM_ARGS, "select": ["fields.Title"]}, "select"),
        ("application", "get_item", {**ITEM_ARGS, "select": ["Title\n"]}, "select"),
        ("application", "list_items", {**LIST_ARGS, "filter": " "}, "filter"),
        ("application", "list_items", {**LIST_ARGS, "filter": "x" * 1025}, "filter"),
        ("application", "list_items", {
            **LIST_ARGS, "filter": "fields/Title eq 'x' or fields/Active eq true",
        }, "filter"),
    ],
)
def test_invalid_arguments_fail_before_client_creation(register, mode, action, arguments, field):
    tool, opened = register(mode, {action: True}, SharePointTransport([]))

    result = json.loads(tool["handler"]({"action": action, **arguments}))

    assert result["error"] == "validation_error", result
    assert field in result["message"]
    assert opened == []


@pytest.mark.parametrize("mode", ["application", "delegated"])
def test_sharepoint_capabilities_schema_and_permission_inventory(register, mode):
    settings = Settings.from_mapping({
        "authentication_mode": mode,
        "capabilities": {"sharepoint": {"search": True}},
    })
    assert active_actions(settings, "sharepoint") == ("search",)
    tool, opened = register(mode, {name: True for name in ACTIONS}, SharePointTransport([]))
    parameters = tool["schema"]["parameters"]
    assert parameters["properties"]["action"]["enum"] == list(ACTIONS)
    assert ("query" in parameters["oneOf"][0]["required"]) == (mode == "delegated")
    assert opened == []
    for name in ACTIONS:
        definition = OPERATION_REGISTRY[f"sharepoint.{name}"]
        assert definition.executable
        assert not definition.write
        assert definition.support_for(mode).permissions == ("Sites.Read.All",)
        assert definition.remote_verification == "not_tested"


@pytest.mark.parametrize(
    ("action", "case", "arguments", "query"),
    [
        ("list_sites", "list_sites", {}, {}),
        ("list_sites", "search_sites", {"query": "Engineering"}, {"$search": ["Engineering"]}),
        ("list_lists", "list_lists", SITE_ARGS, {}),
        ("list_columns", "list_columns", LIST_ARGS, {}),
        ("list_items", "list_items", {**LIST_ARGS, "top": 3}, {"$expand": ["fields"]}),
        ("get_item", "get_item", ITEM_ARGS, {"$expand": ["fields"]}),
    ],
)
def test_registry_endpoint_matches_the_generated_sdk_contract(action, case, arguments, query):
    from microsoft365 import sdk_contract
    from microsoft365.contract import drive_endpoints

    endpoint, = (row for row in drive_endpoints(f"sharepoint.{action}") if row.contract_case == case)
    build = getattr(sdk_contract, endpoint.contract_call)
    client = GraphServiceClient(request_adapter=StrictTransportAdapter())

    request = build(client, case, **arguments)

    url = urlsplit(request.url)
    assert request.http_method.value == endpoint.method
    assert unquote(url.path).removeprefix("/v1.0") == endpoint.path_template.format(**arguments)
    assert parse_qs(url.query) == query
