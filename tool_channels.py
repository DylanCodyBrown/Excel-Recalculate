"""The workbook tools over each channel a function app offers, kept apart from the Azure Functions decorators so
they can be tested: Model Context Protocol tool calls, HTTP calls answered in the request, and HTTP jobs.

A job answers 202 Accepted with a Location to poll and a Retry-After, the asynchronous pattern Power Automate
and Logic Apps follow, so a workbook can take longer than a flow waits for one request (120 seconds). The
request and the result are kept in Azure Blob Storage, one folder per job, under a job id that is long and
random: the id is what lets a caller read the result, so the status address needs no key.
"""

from __future__ import annotations

import json
import logging
import re
import secrets
from collections.abc import Callable, Mapping
from dataclasses import dataclass, field
from typing import Protocol
from urllib.parse import urlsplit, urlunsplit

from azure.core.exceptions import ResourceExistsError, ResourceNotFoundError

import workbook_tools

# ---------------------------------------------------------------------------
# What every channel needs from the tools
# ---------------------------------------------------------------------------


class ToolRunner(Protocol):
    def run(self, name: str, arguments: object) -> dict[str, object]: ...

    def tool(self, name: str) -> object: ...


REFUSALS: tuple[tuple[type[Exception], int, str], ...] = (
    (workbook_tools.ToolInputError, 400, "invalid arguments"),
    (workbook_tools.UnknownTool, 404, "unknown tool"),
    (workbook_tools.WorkbookNotProcessed, 422, "file not processed"),
    (workbook_tools.ServiceNotConfigured, 503, "service not configured"),
)
REFUSAL_KINDS = tuple(kind for kind, _, _ in REFUSALS)


def refusal_of(error: Exception) -> tuple[int, dict[str, object]]:
    """The HTTP status and body for a refusal the caller can act on."""
    for kind, status, name in REFUSALS:
        if isinstance(error, kind):
            return status, {"error": str(error), "error_kind": name}
    raise error


def json_arguments(text: str | bytes) -> object:
    if not text or not text.strip():
        return {}
    try:
        return json.loads(text)
    except (json.JSONDecodeError, UnicodeDecodeError) as error:
        raise workbook_tools.ToolInputError(f"the request body is not JSON: {error}") from None


# ---------------------------------------------------------------------------
# Model Context Protocol
# ---------------------------------------------------------------------------


def mcp_tool_call(tools: ToolRunner, tool_name: str, context: str) -> str:
    """The extension passes the call as JSON whose "arguments" holds the tool's arguments; the answer is text."""
    try:
        call = json_arguments(context)
        arguments = call.get("arguments") if isinstance(call, Mapping) else None
        return json.dumps(tools.run(tool_name, arguments or {}))
    except REFUSAL_KINDS as error:
        _, body = refusal_of(error)
        return json.dumps(body)


# ---------------------------------------------------------------------------
# HTTP, answered in the request
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class HttpAnswer:
    status: int
    body: Mapping[str, object]
    headers: Mapping[str, str] = field(default_factory=dict)

    def body_text(self) -> str:
        return json.dumps(self.body)


def answer_tool_call(tools: ToolRunner, tool_name: str, body: bytes) -> HttpAnswer:
    """Runs the tool now. Anything but a refusal is left to the host, which logs it and answers 500."""
    try:
        return HttpAnswer(200, tools.run(tool_name, json_arguments(body)))
    except REFUSAL_KINDS as error:
        return HttpAnswer(*refusal_of(error))


# ---------------------------------------------------------------------------
# HTTP jobs
# ---------------------------------------------------------------------------

LOGGER = logging.getLogger(__name__)
JOB_ID = re.compile(r"[A-Za-z0-9_-]{43}")  # what secrets.token_urlsafe(32) makes
RETRY_AFTER_SECONDS = "10"
JOB_STOPPED = "the job stopped before it finished and was not retried again; the workbook may need more memory than an instance has"


def status_url_for(request_url: str, job_id: str) -> str:
    """Where a job is polled: jobs/{job id} beside the tools/ route the job was started on."""
    parts = urlsplit(request_url)
    prefix = parts.path[: parts.path.rfind("/tools/") + 1]
    return urlunsplit((parts.scheme, parts.netloc, f"{prefix}jobs/{job_id}", "", ""))


def new_job_id() -> str:
    return secrets.token_urlsafe(32)


class JobStore(Protocol):
    def save_request(self, job_id: str, document: str) -> None: ...

    def read_request(self, job_id: str) -> str | None: ...

    def delete_request(self, job_id: str) -> None: ...

    def save_result(self, job_id: str, document: str) -> None: ...

    def read_result(self, job_id: str) -> str | None: ...


class Jobs:
    def __init__(self, tools: ToolRunner, store: JobStore, new_job_id: Callable[[], str] = new_job_id) -> None:
        self._tools = tools
        self._store = store
        self._new_job_id = new_job_id

    def start(self, tool_name: str, body: bytes, status_url_for: Callable[[str], str]) -> tuple[HttpAnswer, str | None]:
        """Saves the request and answers 202; the job id is returned to be queued (None when refused at once)."""
        try:
            self._tools.tool(tool_name)
            arguments = json_arguments(body)
        except REFUSAL_KINDS as error:
            return HttpAnswer(*refusal_of(error)), None
        job_id = self._new_job_id()
        self._store.save_request(job_id, json.dumps({"tool": tool_name, "arguments": arguments}))
        return self._still_running(status_url_for(job_id)), job_id

    def run(self, job_id: str) -> None:
        request = self._store.read_request(job_id)
        if request is None:
            return  # already run: a queue may deliver a message more than once
        call = json.loads(request)
        self._store.save_result(job_id, json.dumps(self._answer(job_id, call["tool"], call["arguments"])))
        self._store.delete_request(job_id)

    def give_up(self, job_id: str) -> None:
        """For a job whose message the queue stopped retrying: the caller stops polling and is told why."""
        self._store.save_result(job_id, json.dumps({"status": 500, "body": {"error": JOB_STOPPED, "error_kind": "job stopped"}}))
        self._store.delete_request(job_id)

    def status(self, job_id: str, status_url: str) -> HttpAnswer:
        if not JOB_ID.fullmatch(job_id):
            return HttpAnswer(404, {"error": "there is no such job", "error_kind": "unknown job"})
        result = self._store.read_result(job_id)
        if result is None:
            return self._still_running(status_url)
        answer = json.loads(result)
        return HttpAnswer(answer["status"], answer["body"])

    def _answer(self, job_id: str, tool_name: str, arguments: object) -> dict[str, object]:
        try:
            return {"status": 200, "body": self._tools.run(tool_name, arguments)}
        except REFUSAL_KINDS as error:
            status, body = refusal_of(error)
            return {"status": status, "body": body}
        except Exception as error:  # the job's caller is polling: it is told, and the host log keeps the detail
            LOGGER.exception("job %s (%s on %s) failed", job_id, tool_name, file_name_for_log(arguments))
            return {"status": 500, "body": {"error": f"the tool failed: {type(error).__name__}", "error_kind": "tool failed"}}

    @staticmethod
    def _still_running(status_url: str) -> HttpAnswer:
        return HttpAnswer(202, {"status": "running"}, {"Location": status_url, "Retry-After": RETRY_AFTER_SECONDS})


def file_name_for_log(arguments: object) -> str:
    """What the log may say about a job: its file name, never its contents."""
    return str(arguments.get("file_name", "")) if isinstance(arguments, Mapping) else ""


# ---------------------------------------------------------------------------
# Job storage in Azure Blob Storage
# ---------------------------------------------------------------------------

JOB_CONTAINER = "workbook-jobs"
JOB_STORAGE = "JobStorage"  # the connection name; its settings are JobStorage, or JobStorage__blobServiceUri and friends


class BlobDownload(Protocol):
    def readall(self) -> bytes: ...


class Blob(Protocol):
    def upload_blob(self, data: bytes, *, overwrite: bool) -> object: ...

    def download_blob(self) -> BlobDownload: ...

    def delete_blob(self) -> object: ...


class BlobContainer(Protocol):
    def get_blob_client(self, blob: str) -> Blob: ...


class BlobJobStore:
    """{job id}/request.json and {job id}/result.json. A lifecycle rule on the container should delete what is
    older than a day, so results nobody fetched do not stay."""

    def __init__(self, container: BlobContainer) -> None:
        self._container = container

    def save_request(self, job_id: str, document: str) -> None:
        self._save(f"{job_id}/request.json", document)

    def read_request(self, job_id: str) -> str | None:
        return self._read(f"{job_id}/request.json")

    def delete_request(self, job_id: str) -> None:
        try:
            self._container.get_blob_client(f"{job_id}/request.json").delete_blob()
        except ResourceNotFoundError:
            pass

    def save_result(self, job_id: str, document: str) -> None:
        self._save(f"{job_id}/result.json", document)

    def read_result(self, job_id: str) -> str | None:
        return self._read(f"{job_id}/result.json")

    def _save(self, name: str, document: str) -> None:
        self._container.get_blob_client(name).upload_blob(document.encode("utf-8"), overwrite=True)

    def _read(self, name: str) -> str | None:
        try:
            return self._container.get_blob_client(name).download_blob().readall().decode("utf-8")
        except ResourceNotFoundError:
            return None


@dataclass(frozen=True)
class JobContainerSettings:
    connection_string: str | None = None
    blob_service_uri: str | None = None
    managed_identity_client_id: str | None = None


def job_container_settings(environment: Mapping[str, str]) -> JobContainerSettings:
    """The same settings the queue binding's JobStorage connection reads: a connection string, or an identity."""
    connection_string = environment.get(JOB_STORAGE)
    if connection_string:
        return JobContainerSettings(connection_string=connection_string)
    blob_service_uri = environment.get(f"{JOB_STORAGE}__blobServiceUri")
    if blob_service_uri:
        return JobContainerSettings(blob_service_uri=blob_service_uri, managed_identity_client_id=environment.get(f"{JOB_STORAGE}__clientId") or None)
    raise workbook_tools.ServiceNotConfigured(
        f"job storage is not configured: set {JOB_STORAGE}__blobServiceUri and {JOB_STORAGE}__queueServiceUri "
        f"(with {JOB_STORAGE}__credential=managedidentity), or {JOB_STORAGE} to a connection string"
    )


def blob_job_store(environment: Mapping[str, str]) -> BlobJobStore:
    from azure.storage.blob import ContainerClient

    settings = job_container_settings(environment)
    if settings.connection_string is not None:
        container = ContainerClient.from_connection_string(settings.connection_string, JOB_CONTAINER)
    else:
        from azure.identity import ManagedIdentityCredential

        assert settings.blob_service_uri is not None
        credential = ManagedIdentityCredential(client_id=settings.managed_identity_client_id)
        container = ContainerClient(settings.blob_service_uri, JOB_CONTAINER, credential=credential)
    try:
        container.create_container()
    except ResourceExistsError:
        pass
    return BlobJobStore(container)
