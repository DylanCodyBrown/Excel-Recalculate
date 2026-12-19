"""Tests for tool_channels.py: the tools over Model Context Protocol, HTTP, and HTTP jobs that outlast a request."""

from __future__ import annotations

import json

import pytest
from azure.core.exceptions import ResourceNotFoundError

import tool_channels as subject
import workbook_tools

# ---------------------------------------------------------------------------
# A small catalog standing in for the workbook tools
# ---------------------------------------------------------------------------


class EchoTools:
    """Runs "echo" (returns its arguments), and fails in each way the real tools can."""

    def __init__(self) -> None:
        self.calls: list[tuple[str, object]] = []

    def run(self, name: str, arguments: object) -> dict[str, object]:
        self.calls.append((name, arguments))
        failures: dict[str, Exception] = {
            "refuse_input": workbook_tools.ToolInputError("workbook_base64 is required"),
            "refuse_workbook": workbook_tools.WorkbookNotProcessed("Sales.xlsx cannot be read"),
            "not_configured": workbook_tools.ServiceNotConfigured("Trino is not configured"),
            "break": RuntimeError("something unexpected"),
        }
        if name in failures:
            raise failures[name]
        if name != "echo" and name not in failures:
            raise workbook_tools.UnknownTool(f"there is no tool named {name}")
        return {"echoed": arguments}

    def tool(self, name: str) -> object:
        if name not in ("echo", "refuse_input", "refuse_workbook", "not_configured", "break"):
            raise workbook_tools.UnknownTool(f"there is no tool named {name}")
        return name


class MemoryJobStore:
    def __init__(self) -> None:
        self.requests: dict[str, str] = {}
        self.results: dict[str, str] = {}

    def save_request(self, job_id: str, document: str) -> None:
        self.requests[job_id] = document

    def read_request(self, job_id: str) -> str | None:
        return self.requests.get(job_id)

    def delete_request(self, job_id: str) -> None:
        self.requests.pop(job_id, None)

    def save_result(self, job_id: str, document: str) -> None:
        self.results[job_id] = document

    def read_result(self, job_id: str) -> str | None:
        return self.results.get(job_id)


JOB_ID = "A" * 43


def jobs(tools: EchoTools | None = None, store: MemoryJobStore | None = None) -> subject.Jobs:
    return subject.Jobs(tools or EchoTools(), store or MemoryJobStore(), new_job_id=lambda: JOB_ID)


def status_url(job_id: str) -> str:
    return f"https://app.example/api/jobs/{job_id}"


# ---------------------------------------------------------------------------
# Model Context Protocol
# ---------------------------------------------------------------------------


def test_a_tool_call_runs_the_tool_with_the_calls_arguments() -> None:
    tools = EchoTools()

    answer = subject.mcp_tool_call(tools, "echo", json.dumps({"arguments": {"file_name": "Sales.xlsx"}}))

    assert json.loads(answer) == {"echoed": {"file_name": "Sales.xlsx"}}
    assert tools.calls == [("echo", {"file_name": "Sales.xlsx"})]


def test_a_tool_call_without_arguments_runs_with_none() -> None:
    tools = EchoTools()

    subject.mcp_tool_call(tools, "echo", json.dumps({"name": "echo"}))

    assert tools.calls == [("echo", {})]


@pytest.mark.parametrize("tool_name", ["refuse_input", "refuse_workbook", "not_configured"])
def test_a_refused_tool_call_answers_with_the_reason_for_the_agent(tool_name: str) -> None:
    answer = json.loads(subject.mcp_tool_call(EchoTools(), tool_name, json.dumps({"arguments": {}})))

    assert set(answer) == {"error", "error_kind"}
    assert answer["error"]


def test_a_tool_call_whose_context_is_not_json_is_refused() -> None:
    answer = json.loads(subject.mcp_tool_call(EchoTools(), "echo", "not json"))

    assert answer["error_kind"] == "invalid arguments"


# ---------------------------------------------------------------------------
# HTTP, answered in the request
# ---------------------------------------------------------------------------


def test_an_http_call_answers_200_with_the_tools_result() -> None:
    answer = subject.answer_tool_call(EchoTools(), "echo", b'{"file_name": "Sales.xlsx"}')

    assert answer.status == 200
    assert json.loads(answer.body_text()) == {"echoed": {"file_name": "Sales.xlsx"}}


def test_an_empty_http_body_is_no_arguments() -> None:
    tools = EchoTools()

    subject.answer_tool_call(tools, "echo", b"")

    assert tools.calls == [("echo", {})]


@pytest.mark.parametrize(
    ("tool_name", "status"),
    [("refuse_input", 400), ("missing", 404), ("refuse_workbook", 422), ("not_configured", 503)],
)
def test_each_refusal_has_its_http_status(tool_name: str, status: int) -> None:
    answer = subject.answer_tool_call(EchoTools(), tool_name, b"{}")

    assert answer.status == status
    assert json.loads(answer.body_text())["error"]


def test_a_body_that_is_not_json_is_a_400() -> None:
    answer = subject.answer_tool_call(EchoTools(), "echo", b"{not json")

    assert answer.status == 400
    assert "not JSON" in json.loads(answer.body_text())["error"]


def test_an_unexpected_failure_is_not_hidden_from_the_host() -> None:
    with pytest.raises(RuntimeError):
        subject.answer_tool_call(EchoTools(), "break", b"{}")


# ---------------------------------------------------------------------------
# HTTP jobs: 202 and a location to poll, as Power Automate and Logic Apps follow
# ---------------------------------------------------------------------------


def test_starting_a_job_saves_the_request_and_answers_202_with_where_to_poll() -> None:
    store = MemoryJobStore()

    answer, queued = jobs(store=store).start("echo", b'{"a": 1}', status_url)

    assert answer.status == 202
    assert answer.headers == {"Location": status_url(JOB_ID), "Retry-After": "10"}
    assert queued == JOB_ID
    assert json.loads(store.requests[JOB_ID]) == {"tool": "echo", "arguments": {"a": 1}}


def test_a_job_for_a_tool_that_does_not_exist_is_refused_before_it_is_queued() -> None:
    store = MemoryJobStore()

    answer, queued = jobs(store=store).start("missing", b"{}", status_url)

    assert (answer.status, queued) == (404, None)
    assert store.requests == {}


def test_a_job_whose_body_is_not_json_is_refused_before_it_is_queued() -> None:
    answer, queued = jobs().start("echo", b"{", status_url)

    assert (answer.status, queued) == (400, None)


def test_a_job_not_finished_answers_202_again() -> None:
    answer = jobs().status(JOB_ID, status_url(JOB_ID))

    assert answer.status == 202
    assert answer.headers["Location"] == status_url(JOB_ID)


def test_a_finished_job_answers_with_the_tools_result_and_forgets_its_request() -> None:
    store = MemoryJobStore()
    job_runner = jobs(store=store)
    job_runner.start("echo", b'{"a": 1}', status_url)

    job_runner.run(JOB_ID)
    answer = job_runner.status(JOB_ID, status_url(JOB_ID))

    assert answer.status == 200
    assert json.loads(answer.body_text()) == {"echoed": {"a": 1}}
    assert store.requests == {}


def test_a_refused_job_answers_with_the_refusals_status() -> None:
    job_runner = jobs()
    job_runner.start("refuse_workbook", b"{}", status_url)

    job_runner.run(JOB_ID)

    assert job_runner.status(JOB_ID, status_url(JOB_ID)).status == 422


def test_a_job_that_breaks_answers_500_with_the_kind_of_failure() -> None:
    job_runner = jobs()
    job_runner.start("break", b"{}", status_url)

    job_runner.run(JOB_ID)
    answer = job_runner.status(JOB_ID, status_url(JOB_ID))

    assert answer.status == 500
    assert "RuntimeError" in json.loads(answer.body_text())["error"]


def test_a_job_given_up_on_answers_500_so_polling_ends() -> None:
    job_runner = jobs()
    job_runner.start("echo", b"{}", status_url)

    job_runner.give_up(JOB_ID)

    assert job_runner.status(JOB_ID, status_url(JOB_ID)).status == 500


def test_a_job_whose_request_is_gone_is_not_run_twice() -> None:
    tools = EchoTools()
    job_runner = jobs(tools=tools)

    job_runner.run(JOB_ID)

    assert tools.calls == []


@pytest.mark.parametrize("job_id", ["short", "A" * 42 + "/", "../" + "A" * 40])
def test_a_job_id_not_made_here_is_not_found(job_id: str) -> None:
    assert jobs().status(job_id, status_url(job_id)).status == 404


def test_new_job_ids_are_long_and_safe_in_a_path() -> None:
    job_id = subject.new_job_id()

    assert subject.JOB_ID.fullmatch(job_id)
    assert job_id != subject.new_job_id()


# ---------------------------------------------------------------------------
# Job storage in Azure Blob Storage
# ---------------------------------------------------------------------------


class FakeDownload:
    def __init__(self, content: bytes) -> None:
        self._content = content

    def readall(self) -> bytes:
        return self._content


class FakeBlob:
    def __init__(self, blobs: dict[str, bytes], name: str) -> None:
        self._blobs = blobs
        self._name = name

    def upload_blob(self, data: bytes, *, overwrite: bool) -> None:
        assert overwrite
        self._blobs[self._name] = data

    def download_blob(self) -> FakeDownload:
        if self._name not in self._blobs:
            raise ResourceNotFoundError("no such blob")
        return FakeDownload(self._blobs[self._name])

    def delete_blob(self) -> None:
        if self._name not in self._blobs:
            raise ResourceNotFoundError("no such blob")
        del self._blobs[self._name]


class FakeContainer:
    def __init__(self) -> None:
        self.blobs: dict[str, bytes] = {}

    def get_blob_client(self, blob: str) -> FakeBlob:
        return FakeBlob(self.blobs, blob)


def test_the_blob_store_keeps_each_jobs_request_and_result_under_its_id() -> None:
    container = FakeContainer()
    store = subject.BlobJobStore(container)

    store.save_request(JOB_ID, "request")
    store.save_result(JOB_ID, "result")

    assert container.blobs == {f"{JOB_ID}/request.json": b"request", f"{JOB_ID}/result.json": b"result"}
    assert (store.read_request(JOB_ID), store.read_result(JOB_ID)) == ("request", "result")


def test_the_blob_store_reads_nothing_for_a_job_it_does_not_have_and_deletes_quietly() -> None:
    store = subject.BlobJobStore(FakeContainer())

    assert store.read_result(JOB_ID) is None
    store.delete_request(JOB_ID)


def test_the_job_storage_settings_say_what_is_missing() -> None:
    with pytest.raises(workbook_tools.ServiceNotConfigured, match="JobStorage"):
        subject.job_container_settings({})


def test_job_storage_takes_a_connection_string_or_an_identity() -> None:
    by_string = subject.job_container_settings({"JobStorage": "UseDevelopmentStorage=true"})
    by_identity = subject.job_container_settings(
        {"JobStorage__blobServiceUri": "https://account.blob.core.windows.net", "JobStorage__clientId": "identity"}
    )

    assert by_string == subject.JobContainerSettings(connection_string="UseDevelopmentStorage=true")
    assert by_identity == subject.JobContainerSettings(blob_service_uri="https://account.blob.core.windows.net", managed_identity_client_id="identity")


def test_the_status_address_sits_beside_the_tools_address() -> None:
    assert subject.status_url_for("https://app.example/api/tools/recalculate_workbook/jobs?x=1", JOB_ID) == f"https://app.example/api/jobs/{JOB_ID}"


def test_the_status_address_keeps_a_custom_route_prefix() -> None:
    assert subject.status_url_for("https://app.example/workbooks/tools/echo/jobs", JOB_ID) == f"https://app.example/workbooks/jobs/{JOB_ID}"
