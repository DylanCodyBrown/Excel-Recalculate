"""Tests for function_app.py: the functions the host indexes, read from the app the way the worker reads it."""

from __future__ import annotations

import functools
import json
from typing import Any

import azure.functions as func

import function_app as subject


@functools.cache
def app_functions() -> tuple[func.decorators.function_app.Function, ...]:
    """Indexed once, as the worker does: the library refuses a second indexing of the same app."""
    return tuple(subject.app.get_functions())


def indexed_functions() -> dict[str, dict[str, Any]]:
    return {str(function.get_function_name()): json.loads(function.get_function_json()) for function in app_functions()}


def bindings_of(function: dict[str, Any]) -> list[dict[str, Any]]:
    return list(function["bindings"])


def http_trigger_of(function: dict[str, Any]) -> dict[str, Any]:
    return next(binding for binding in bindings_of(function) if binding["type"] == "httpTrigger")


def test_every_tool_is_one_model_context_protocol_tool() -> None:
    functions = indexed_functions()

    for tool in subject.TOOLS.catalog:
        trigger = bindings_of(functions[f"mcp_{tool.name}"])[0]
        assert trigger["type"] == "mcpToolTrigger"
        assert trigger["toolName"] == tool.name
        assert json.loads(trigger["toolProperties"]) == json.loads(tool.mcp_tool_properties())


def test_the_http_routes_are_the_documented_ones() -> None:
    functions = indexed_functions()

    routes = {name: http_trigger_of(functions[name]) for name in ("run_tool", "start_tool_job", "job_status")}

    assert routes["run_tool"]["route"] == "tools/{tool_name}"
    assert routes["start_tool_job"]["route"] == "tools/{tool_name}/jobs"
    assert routes["job_status"]["route"] == "jobs/{job_id}"
    assert routes["job_status"]["authLevel"] == "ANONYMOUS"
    assert routes["run_tool"]["authLevel"] == "FUNCTION"


def test_jobs_go_through_one_queue_and_its_poison_queue() -> None:
    functions = indexed_functions()

    queued = next(binding for binding in bindings_of(functions["start_tool_job"]) if binding["type"] == "queue")
    runner = bindings_of(functions["run_tool_job"])[0]
    poison = bindings_of(functions["give_up_tool_job"])[0]

    assert queued["queueName"] == runner["queueName"] == "workbook-jobs"
    assert poison["queueName"] == "workbook-jobs-poison"
    assert {queued["connection"], runner["connection"], poison["connection"]} == {"JobStorage"}


def test_function_names_are_unique() -> None:
    names = [function.get_function_name() for function in app_functions()]

    assert len(names) == len(set(names)) == len(subject.TOOLS.catalog) + 5
