"""Tests for tools/connector_definitions.py: the Power Platform custom connector files, made from the tool catalog."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import workbook_tools
from tools import connector_definitions as subject

CATALOG = workbook_tools.WorkbookTools(workbook_tools.ToolSettings(), workbook_tools.ConnectionsFromSettings(workbook_tools.ToolSettings()), workbook_tools.NoLinkedWorkbookFetcher()).catalog


def actions() -> dict[str, Any]:
    return subject.actions_definition(CATALOG)


def test_each_tool_is_one_action_that_starts_a_job() -> None:
    paths = actions()["paths"]

    assert set(paths) == {f"/tools/{tool.name}/jobs" for tool in CATALOG}
    for tool in CATALOG:
        operation = paths[f"/tools/{tool.name}/jobs"]["post"]
        assert operation["operationId"].isalnum()
        assert operation["description"] == tool.description
        assert set(operation["responses"]) >= {"200", "202", "400", "422"}
        assert set(operation["responses"]["202"]["headers"]) == {"Location", "Retry-After"}


def test_an_actions_body_lists_the_tools_properties_and_which_are_required() -> None:
    operation = actions()["paths"]["/tools/recalculate_workbook/jobs"]["post"]

    body = operation["parameters"][0]
    assert (body["in"], body["required"]) == ("body", True)
    schema = body["schema"]
    assert list(schema["properties"]) == ["workbook_base64", "file_name", "linked_workbooks"]
    assert schema["required"] == ["workbook_base64"]
    linked = schema["properties"]["linked_workbooks"]
    assert linked["type"] == "array"
    assert linked["items"]["required"] == ["file_name", "workbook_base64"]


def test_a_workbook_action_answers_with_the_workbook() -> None:
    result = actions()["paths"]["/tools/recalculate_workbook/jobs"]["post"]["responses"]["200"]["schema"]

    assert {"workbook_base64", "file_name", "content_type", "report"} <= set(result["properties"])


def test_the_other_actions_answer_with_their_own_results() -> None:
    paths = actions()["paths"]

    def result(name: str) -> set[str]:
        return set(paths[f"/tools/{name}/jobs"]["post"]["responses"]["200"]["schema"]["properties"])

    assert result("check_workbook_compatibility") == {"ready", "workbooks"}
    assert result("convert_power_query_to_trino") == {"queries", "left_untouched"}
    assert result("extract_power_query") == {"file_kind", "section", "queries"}


def test_the_actions_sign_in_with_a_function_key() -> None:
    definition = actions()

    assert definition["securityDefinitions"] == {"function_key": {"type": "apiKey", "in": "header", "name": "x-functions-key"}}
    assert definition["basePath"] == "/api"


def test_the_mcp_connector_is_the_documented_streamable_shape() -> None:
    definition = subject.mcp_definition()

    operation = definition["paths"]["/mcp"]["post"]
    assert operation["x-ms-agentic-protocol"] == "mcp-streamable-1.0"
    assert definition["basePath"] == "/runtime/webhooks"
    assert definition["securityDefinitions"]["function_key"]["name"] == "x-functions-key"


def test_the_committed_files_are_what_the_generator_makes_and_small_enough_to_import() -> None:
    folder = Path(__file__).resolve().parent.parent / "connector"

    for file_name, definition in subject.definitions(CATALOG).items():
        text = (folder / file_name).read_text(encoding="utf-8")
        assert json.loads(text) == definition, f"{file_name} is stale: run python tools/connector_definitions.py"
        assert len(text.encode("utf-8")) < 1_000_000
