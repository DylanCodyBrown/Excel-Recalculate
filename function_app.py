"""The Azure Functions app (Python v2 model, Flex Consumption): the workbook tools as Model Context Protocol tools,
as HTTP actions for a Power Platform custom connector, and as HTTP jobs for workbooks that take longer than a
flow waits.

    Model Context Protocol   /runtime/webhooks/mcp                 the mcp_extension system key
    HTTP, answered at once   POST /api/tools/{tool_name}           a function key
    HTTP job, start          POST /api/tools/{tool_name}/jobs      a function key; answers 202 and a Location
    HTTP job, status         GET  /api/jobs/{job_id}               no key: the long random job id is the secret

Every call takes the workbook as base64 and gives the workbook back as base64 (see workbook_tools.py).
"""

from __future__ import annotations

import functools
import os

import azure.functions as func

import tool_channels
import workbook_tools

# A file share helper that fetches linked workbooks not sent with the call goes here: any object with
# fetch(link_target: str) -> bytes | None (see workbook_tools.LinkedWorkbookFetcher).
LINKED_WORKBOOK_FETCHER: workbook_tools.LinkedWorkbookFetcher = workbook_tools.NoLinkedWorkbookFetcher()

JOB_QUEUE = "workbook-jobs"
JOB_POISON_QUEUE = f"{JOB_QUEUE}-poison"  # where the queue puts a message after its last retry

TOOLS = workbook_tools.default_tools(os.environ, LINKED_WORKBOOK_FETCHER)
app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)


@functools.cache
def jobs() -> tool_channels.Jobs:
    """Connects to job storage on the first job, so the other tools run without it configured."""
    return tool_channels.Jobs(TOOLS, tool_channels.blob_job_store(os.environ))


def http_response(answer: tool_channels.HttpAnswer) -> func.HttpResponse:
    return func.HttpResponse(answer.body_text(), status_code=answer.status, headers=dict(answer.headers), mimetype="application/json")


# ---------------------------------------------------------------------------
# Model Context Protocol: one tool trigger per tool in the catalog
# ---------------------------------------------------------------------------


def register_mcp_tool(tool: workbook_tools.Tool) -> None:
    @app.function_name(name=f"mcp_{tool.name}")
    @app.mcp_tool_trigger(arg_name="context", tool_name=tool.name, description=tool.description, tool_properties=tool.mcp_tool_properties())
    def call_tool(context: str) -> str:
        return tool_channels.mcp_tool_call(TOOLS, tool.name, context)


for catalog_tool in TOOLS.catalog:
    register_mcp_tool(catalog_tool)


# ---------------------------------------------------------------------------
# HTTP, for the custom connector and other automation
# ---------------------------------------------------------------------------


@app.function_name(name="run_tool")
@app.route(route="tools/{tool_name}", methods=["POST"])
def run_tool(req: func.HttpRequest) -> func.HttpResponse:
    return http_response(tool_channels.answer_tool_call(TOOLS, req.route_params["tool_name"], req.get_body()))


@app.function_name(name="start_tool_job")
@app.route(route="tools/{tool_name}/jobs", methods=["POST"])
@app.queue_output(arg_name="queued", queue_name=JOB_QUEUE, connection=tool_channels.JOB_STORAGE)
def start_tool_job(req: func.HttpRequest, queued: func.Out[str]) -> func.HttpResponse:
    try:
        answer, job_id = jobs().start(req.route_params["tool_name"], req.get_body(), lambda new_id: tool_channels.status_url_for(req.url, new_id))
    except workbook_tools.ServiceNotConfigured as error:
        return http_response(tool_channels.HttpAnswer(503, {"error": str(error), "error_kind": "service not configured"}))
    if job_id is not None:
        queued.set(job_id)
    return http_response(answer)


@app.function_name(name="job_status")
@app.route(route="jobs/{job_id}", methods=["GET"], auth_level=func.AuthLevel.ANONYMOUS)
def job_status(req: func.HttpRequest) -> func.HttpResponse:
    return http_response(jobs().status(req.route_params["job_id"], req.url))


@app.function_name(name="run_tool_job")
@app.queue_trigger(arg_name="message", queue_name=JOB_QUEUE, connection=tool_channels.JOB_STORAGE)
def run_tool_job(message: func.QueueMessage) -> None:
    jobs().run(message.get_body().decode("utf-8"))


@app.function_name(name="give_up_tool_job")
@app.queue_trigger(arg_name="message", queue_name=JOB_POISON_QUEUE, connection=tool_channels.JOB_STORAGE)
def give_up_tool_job(message: func.QueueMessage) -> None:
    jobs().give_up(message.get_body().decode("utf-8"))
