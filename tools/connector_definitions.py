"""Write the Power Platform custom connector definitions (Swagger 2.0) for the function app, from the tool catalog.

    connector/workbook-tools-actions.swagger.json   one action per tool, for Power Automate and Power Apps
    connector/workbook-tools-mcp.swagger.json       the Model Context Protocol server, for Copilot Studio agents

Each action starts a job and answers 202 with a Location to poll; Power Automate polls it until the result
comes back, so a workbook may take longer than one request may (120 seconds). Replace the host,
your-function-app.azurewebsites.net, before importing.

Usage:
    python tools/connector_definitions.py
"""

from __future__ import annotations

import json
import sys
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import workbook_tools

HOST = "your-function-app.azurewebsites.net"
FUNCTION_KEY = {"function_key": {"type": "apiKey", "in": "header", "name": "x-functions-key"}}
ACTIONS_FILE = "workbook-tools-actions.swagger.json"
MCP_FILE = "workbook-tools-mcp.swagger.json"

# ---------------------------------------------------------------------------
# What each tool answers with
# ---------------------------------------------------------------------------

TEXT = {"type": "string"}
REPORT = {"type": "object", "description": "What was calculated, refreshed or left as it was, and why."}
WORKBOOK_RESULT = {
    "type": "object",
    "properties": {
        "workbook_base64": {"type": "string", "description": "The workbook, base64; use base64ToBinary() to save it as a file.", "x-ms-summary": "Workbook (base64)"},
        "file_name": {"type": "string", "x-ms-summary": "File name"},
        "content_type": {"type": "string", "x-ms-summary": "Content type"},
        "report": REPORT,
    },
}
RESULTS: Mapping[str, Mapping[str, Any]] = {
    "check_workbook_compatibility": {
        "type": "object",
        "properties": {
            "ready": {"type": "boolean", "description": "True when nothing blocks a refresh and calculation.", "x-ms-summary": "Ready"},
            "workbooks": {"type": "array", "items": {"type": "object"}, "description": "Each workbook's findings, the root last.", "x-ms-summary": "Workbooks"},
        },
    },
    "convert_power_query_to_trino": {
        "type": "object",
        "properties": {
            "queries": {
                "type": "array",
                "x-ms-summary": "Queries",
                "items": {
                    "type": "object",
                    "properties": {"name": TEXT, "sql": TEXT, "columns": {"type": "array", "items": TEXT}, "connection": TEXT},
                },
            },
            "left_untouched": {"type": "array", "x-ms-summary": "Left untouched", "items": {"type": "object", "properties": {"name": TEXT, "reason": TEXT}}},
        },
    },
    "extract_power_query": {
        "type": "object",
        "properties": {
            "file_kind": {"type": "string", "x-ms-summary": "File kind"},
            "section": {"type": "string", "description": "The whole section as the file keeps it, when it keeps one.", "x-ms-summary": "Section"},
            "queries": {
                "type": "array",
                "x-ms-summary": "Queries",
                "items": {
                    "type": "object",
                    "properties": {"name": TEXT, "expression": TEXT, "is_shared_query": {"type": "boolean"}, "table": TEXT},
                },
            },
        },
    },
}
REFUSAL = {"type": "object", "properties": {"error": TEXT, "error_kind": TEXT}}
REFUSALS = {
    "400": "The arguments are wrong; the error says which.",
    "404": "There is no such tool.",
    "422": "The file cannot be read as the tool needs.",
    "503": "A setting the tool needs is missing.",
}

# ---------------------------------------------------------------------------
# The actions connector
# ---------------------------------------------------------------------------

LINKED_WORKBOOK = {
    "type": "object",
    "required": ["file_name", "workbook_base64"],
    "properties": {
        "file_name": {"type": "string", "x-ms-summary": "File name"},
        "workbook_base64": {"type": "string", "x-ms-summary": "Workbook (base64)"},
    },
}


def title_of(name: str) -> str:
    return name.replace("_", " ").capitalize()


def operation_id(name: str) -> str:
    return "".join(word.capitalize() for word in name.split("_"))


def property_schema(tool_property: workbook_tools.ToolProperty) -> dict[str, Any]:
    if tool_property.is_array and tool_property.kind == "object":
        item = LINKED_WORKBOOK
    else:
        item = {"type": tool_property.kind}
    schema: dict[str, Any] = {"type": "array", "items": item} if tool_property.is_array else dict(item)
    schema.update({"description": tool_property.description, "x-ms-summary": title_of(tool_property.name)})
    return schema


def body_schema(tool: workbook_tools.Tool) -> dict[str, Any]:
    schema: dict[str, Any] = {"type": "object", "properties": {item.name: property_schema(item) for item in tool.properties}}
    required = [item.name for item in tool.properties if item.required]
    if required:
        schema["required"] = required
    return schema


def responses(tool: workbook_tools.Tool) -> dict[str, Any]:
    answered: dict[str, Any] = {
        "200": {"description": "The tool's result.", "schema": WORKBOOK_RESULT if tool.returns_workbook else RESULTS[tool.name]},
        "202": {
            "description": "Started; poll the Location until the result comes back.",
            "headers": {"Location": {"type": "string", "description": "Where to poll."}, "Retry-After": {"type": "integer", "description": "Seconds to wait."}},
        },
    }
    answered.update({status: {"description": description, "schema": REFUSAL} for status, description in REFUSALS.items()})
    return answered


def action(tool: workbook_tools.Tool) -> dict[str, Any]:
    return {
        "post": {
            "operationId": operation_id(tool.name),
            "summary": title_of(tool.name),
            "description": tool.description,
            "consumes": ["application/json"],
            "produces": ["application/json"],
            "parameters": [{"name": "body", "in": "body", "required": True, "schema": body_schema(tool)}],
            "responses": responses(tool),
        }
    }


def actions_definition(catalog: Sequence[workbook_tools.Tool]) -> dict[str, Any]:
    return {
        "swagger": "2.0",
        "info": {
            "title": "Workbook tools",
            "description": "Refresh and calculate Excel workbooks without Excel, and read or convert their Power Query. Files go in and come out as base64.",
            "version": "1.0.0",
        },
        "host": HOST,
        "basePath": "/api",
        "schemes": ["https"],
        "paths": {f"/tools/{tool.name}/jobs": action(tool) for tool in catalog},
        "securityDefinitions": FUNCTION_KEY,
        "security": [{"function_key": []}],
    }


# ---------------------------------------------------------------------------
# The Model Context Protocol connector
# ---------------------------------------------------------------------------


def mcp_definition() -> dict[str, Any]:
    return {
        "swagger": "2.0",
        "info": {
            "title": "Workbook tools (Model Context Protocol)",
            "description": "The workbook tools as a Model Context Protocol server (streamable transport) for Copilot Studio agents.",
            "version": "1.0.0",
        },
        "host": HOST,
        "basePath": "/runtime/webhooks",
        "schemes": ["https"],
        "paths": {
            "/mcp": {
                "post": {
                    "summary": "Workbook tools",
                    "x-ms-agentic-protocol": "mcp-streamable-1.0",
                    "operationId": "InvokeMCP",
                    "responses": {"200": {"description": "Success"}},
                }
            }
        },
        "securityDefinitions": FUNCTION_KEY,
        "security": [{"function_key": []}],
    }


def definitions(catalog: Sequence[workbook_tools.Tool]) -> dict[str, dict[str, Any]]:
    return {ACTIONS_FILE: actions_definition(catalog), MCP_FILE: mcp_definition()}


def main() -> int:
    tools = workbook_tools.WorkbookTools(
        workbook_tools.ToolSettings(), workbook_tools.ConnectionsFromSettings(workbook_tools.ToolSettings()), workbook_tools.NoLinkedWorkbookFetcher()
    )
    folder = Path(__file__).resolve().parent.parent / "connector"
    folder.mkdir(exist_ok=True)
    for file_name, definition in definitions(tools.catalog).items():
        (folder / file_name).write_text(json.dumps(definition, indent=2) + "\n", encoding="utf-8")
        print(f"wrote connector/{file_name}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
