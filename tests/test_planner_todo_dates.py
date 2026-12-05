"""Exercise task date writes through the generated Kiota serialization boundary."""
import json
from datetime import datetime

import pytest
from msgraph.generated.models.planner_task import PlannerTask
from msgraph.generated.models.todo_task import TodoTask

from microsoft365.errors import GraphError
from microsoft365.handlers import planner, todo
from microsoft365.sdk_contract import build_write_request_information
from tests.test_handlers_outlook_calendar import HandlerGraphAdapter, graph_client
from tests.test_handlers_todo_planner import context

ETAG = 'W/"task-etag"'
PLANNER_CREATE = {"plan_id": "p", "bucket_id": "b", "title": "Task"}
PLANNER_FIELDS = {
    "due_date_time": "2026-12-05T00:00:00Z",
    "start_date_time": "2026-12-04T14:30:45.123456+05:30",
    "percent_complete": 0,
    "priority": 5,
}
TODO_IDS = {"user_id": "u", "todo_list_id": "l"}


@pytest.mark.parametrize("action,method,suffix", [("create_tasks", "POST", ""), ("update_tasks", "PATCH", "/t")])
def test_planner_handler_and_contract_serialize_all_supplied_fields(action, method, suffix):
    adapter = HandlerGraphAdapter({(method, f"/planner/tasks{suffix}"): PlannerTask(id="t")})
    if action == "create_tasks":
        arguments = {**PLANNER_CREATE, **PLANNER_FIELDS}
        expected = {"planId": "p", "bucketId": "b", "title": "Task"}
        oracle_arguments = arguments
    else:
        arguments = {"planner_task_id": "t", "etag": ETAG, "fields": PLANNER_FIELDS}
        expected = {}
        oracle_arguments = {"planner_task_id": "t", "etag": ETAG, "update_fields": PLANNER_FIELDS}
    getattr(planner, action)(arguments, context(adapter))
    sent, = adapter.requests
    body = json.loads(sent.content)
    assert datetime.fromisoformat(body.pop("dueDateTime")) == datetime.fromisoformat(PLANNER_FIELDS["due_date_time"])
    assert datetime.fromisoformat(body.pop("startDateTime")) == datetime.fromisoformat(PLANNER_FIELDS["start_date_time"])
    assert body == {**expected, "percentComplete": 0, "priority": 5}
    oracle = build_write_request_information(graph_client(adapter), f"planner_{action}", **oracle_arguments)
    assert (oracle.url, oracle.content, oracle.headers.get("If-Match")) == (
        sent.url, sent.content, {ETAG} if suffix else set(),
    )


def test_planner_create_refuses_a_field_dropped_by_the_serializer(monkeypatch):
    serialize = PlannerTask.serialize

    def without_priority(model, writer):
        model.priority = None
        serialize(model, writer)

    monkeypatch.setattr(PlannerTask, "serialize", without_priority)
    adapter = HandlerGraphAdapter({("POST", "/planner/tasks"): PlannerTask(id="t")})
    with pytest.raises(GraphError, match="priority would not change the request"):
        planner.create_tasks({**PLANNER_CREATE, "priority": 3}, context(adapter))
    assert not adapter.requests


@pytest.mark.parametrize("action", ["create_tasks", "update_tasks"])
@pytest.mark.parametrize("value", ["2026-12-05T00:00:00", "not-a-timestamp"])
def test_planner_handler_refuses_bad_timestamp_without_echoing_value(action, value):
    adapter = HandlerGraphAdapter({
        ("POST", "/planner/tasks"): PlannerTask(id="t"),
        ("PATCH", "/planner/tasks/t"): PlannerTask(id="t"),
    })
    fields = {"due_date_time": value}
    arguments = ({**PLANNER_CREATE, **fields} if action == "create_tasks" else
                 {"planner_task_id": "t", "etag": ETAG, "fields": fields})
    with pytest.raises(GraphError, match="due_date_time.*UTC offset") as error:
        getattr(planner, action)(arguments, context(adapter))
    assert error.value.category == "validation_error"
    assert value not in str(error.value)
    assert not adapter.requests


@pytest.mark.parametrize("action,method,suffix", [("create_tasks", "POST", ""), ("update_tasks", "PATCH", "/t")])
@pytest.mark.parametrize("timestamp,utc", [
    ("2026-12-05T00:00:00Z", "2026-12-05T00:00:00"),
    ("2026-12-05T00:00:00+00:00", "2026-12-05T00:00:00"),
    ("2026-12-05T00:15:00.123456+05:30", "2026-12-04T18:45:00.123456"),
    ("2026-12-04T23:15:00-03:30", "2026-12-05T02:45:00"),
])
def test_todo_handler_and_contract_serialize_utc_due_dates(action, method, suffix, timestamp, utc):
    adapter = HandlerGraphAdapter({(method, f"/users/u/todo/lists/l/tasks{suffix}"): TodoTask(id="t")})
    fields = {"due_date_time": timestamp}
    arguments = {**TODO_IDS, "fields": fields}
    if action == "create_tasks":
        fields["title"] = "Task"
        contract_args = fields
    else:
        arguments["todo_task_id"] = "t"
        contract_args = {"todo_task_id": "t", "update_fields": fields}
    getattr(todo, action)(arguments, context(adapter))
    sent, = adapter.requests
    expected = {"dueDateTime": {"dateTime": utc, "timeZone": "UTC"}}
    if action == "create_tasks":
        expected["title"] = "Task"
    assert json.loads(sent.content) == expected
    oracle = build_write_request_information(graph_client(adapter), f"todo_{action}", **TODO_IDS, **contract_args)
    assert (oracle.url, oracle.content) == (sent.url, sent.content)
