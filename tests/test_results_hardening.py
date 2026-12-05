"""Regression tests for the normalized Graph result boundary."""

import json

import pytest
from msgraph.generated.models.drive_item import DriveItem

from microsoft365.errors import is_sensitive_key
from microsoft365.results import binary_result, normalize_collection_page, normalize_result


@pytest.mark.parametrize("normalize", [normalize_result, normalize_collection_page])
def test_rows_share_one_total_text_budget(normalize):
    rows = [{"description": "x" * 4000} for _ in range(100)]
    rendered = json.dumps(normalize(rows))

    assert rendered.count("x") <= 200_000
    assert "[TRUNCATED]" in rendered
    # A later result starts with a fresh budget.
    assert normalize_result(rows[0]) == rows[0]


def test_nested_rows_share_one_total_node_budget():
    result = normalize_result([[[None] * 100 for _ in range(100)] for _ in range(10)])

    def nodes(value):
        if isinstance(value, list):
            return 1 + sum(nodes(item) for item in value)
        return 1

    assert nodes(result) <= 20_000
    assert "[TRUNCATED]" in result


def test_mapping_keys_have_an_individual_size_limit():
    result = normalize_result({"x" * 100_000: "omit with its key", "name": "keep"})

    assert max(map(len, result)) <= 256
    assert result["name"] == "keep"
    assert "[TRUNCATED]" in json.dumps(result)


@pytest.mark.parametrize("kind", ["page", "list", "mapping"])
def test_collection_caps_do_not_read_past_one_item_of_lookahead(kind):
    def bounded_iteration(items):
        yield from items
        raise AssertionError("normalization read beyond the cap and its lookahead")

    class ListProbe(list):
        def __iter__(self):
            return bounded_iteration(["first", "lookahead"])

    class DictProbe(dict):
        def items(self):
            return bounded_iteration([("first", 1), ("lookahead", 2)])

    if kind == "page":
        result = normalize_collection_page(bounded_iteration(["first", "lookahead"]), max_items=1)
        assert result["value"] == ["first"]
    elif kind == "list":
        result = normalize_result(ListProbe(), max_items=1)
        assert result[0] == "first"
        assert "lookahead" not in result
    else:
        result = normalize_result(DictProbe(), max_items=1)
        assert result["first"] == 1
        assert "lookahead" not in result
    assert "[TRUNCATED]" in result


def test_mapping_keys_count_toward_the_total_text_budget():
    row = {f"{index:03d}" + "x" * 245: None for index in range(100)}

    result = normalize_result([row] * 100)
    emitted_chars = sum(len(key) for item in result if isinstance(item, dict) for key in item)

    assert emitted_chars + len("[TRUNCATED]") <= 200_000
    assert result[-1] == "[TRUNCATED]"


def test_drive_item_keeps_typed_etag_as_ordinary_metadata():
    result = normalize_result(DriveItem(id="1", e_tag='"revision"'))

    assert result["e_tag"] == '"revision"'


def test_binary_carrier_does_not_consume_the_text_budget():
    result = binary_result(b"x" * 250_000, content_type="application/octet-stream", name="report")

    assert normalize_result(result)["content_base64"] == result.content_base64
    payload = normalize_result([result, {"description": "follows binary"}])
    assert payload[0]["content_base64"] == result.content_base64
    assert payload[1] == {"description": "follows binary"}


@pytest.mark.parametrize("normalize", [normalize_result, normalize_collection_page])
def test_drive_item_capability_annotations_do_not_leave_result_boundary(normalize):
    url = "https://example.invalid/file?tempauth=fixture-only"
    item = DriveItem(
        id="1",
        name="report.pdf",
        size=42,
        web_url="https://example.invalid/report.pdf",
        additional_data={
            "@microsoft.graph.downloadUrl": url,
            "eTag": '"revision"',
            "nested": [{
                "@MICROSOFT.GRAPH.previewURL": url,
                "@CoNtEnT.DoWnLoAdUrL": url,
                "file@content.uploadURL": url,
                b"file@Microsoft.Graph.downloadURL": url,
                "webUrl": "https://example.invalid/ordinary",
            }],
        },
    )

    payload = normalize([item])
    row = payload["value"][0] if isinstance(payload, dict) else payload[0]
    rendered = json.dumps(row).lower()

    assert "tempauth" not in rendered
    assert "@microsoft.graph." not in rendered
    assert "@content.downloadurl" not in rendered
    assert row["id"] == "1"
    assert row["name"] == "report.pdf"
    assert row["size"] == 42
    assert row["web_url"] == item.web_url
    assert row["additional_data"]["eTag"] == '"revision"'
    assert row["additional_data"]["nested"] == [{"webUrl": "https://example.invalid/ordinary"}]
    assert item.additional_data["@microsoft.graph.downloadUrl"] == url
    assert is_sensitive_key("@MICROSOFT.Graph.uploadUrl")
    assert is_sensitive_key("@content.downloadUrl")
    assert not is_sensitive_key("webUrl")
