"""Tests for workbook_tools.py: the scripts as tools, base64 workbooks in and out."""

from __future__ import annotations

import base64
import json
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

import convert_power_query_to_trino as converter
import extract_power_query as extractor
import refresh_power_bi_tables as shared
import refresh_trino_power_query as power_query
import workbook_tools as subject
from convert_power_query_to_trino import QueryResult
from tools.link_parts import add_external_link
from tools.power_query_parts import add_power_query_table, attach_power_query

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def workbook_bytes(sheet_name: str, cells: dict[str, str | int]) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = sheet_name
    for coordinate, value in cells.items():
        sheet[coordinate] = value
    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def linking_workbook(tmp_path: Path, link_target: str) -> bytes:
    """A workbook whose Front!B1 is three times [source.xlsx]Data!A1, its link stored as link_target."""
    path = tmp_path / "linking.xlsx"
    path.write_bytes(workbook_bytes("Front", {"B1": "=[1]Data!A1*3"}))
    add_external_link(path, link_target, ["Data"])
    return path.read_bytes()


def encoded(content: bytes) -> str:
    return base64.b64encode(content).decode("ascii")


def returned_workbook(result: dict[str, object]) -> Workbook:
    return load_workbook(BytesIO(base64.b64decode(str(result["workbook_base64"]))), data_only=True)


def returned_formulas(result: dict[str, object]) -> Workbook:
    return load_workbook(BytesIO(base64.b64decode(str(result["workbook_base64"]))))


class FetcherThatRemembers:
    def __init__(self, files: dict[str, bytes]) -> None:
        self.files = files
        self.asked: list[str] = []

    def fetch(self, link_target: str) -> bytes | None:
        self.asked.append(link_target)
        return self.files.get(link_target)


class QueriesNotExpected:
    def run(self, model_id: str, query: str) -> shared.QueryResult:
        raise AssertionError("Power BI was not expected")


class ModelsNotExpected:
    def run(self, workspace: str, model: str, query: str) -> shared.QueryResult:
        raise AssertionError("Power BI was not expected")


class NoServers:
    """A deployment with no Trino configured, whose tests must not reach Power BI."""

    def trino(self) -> converter.TrinoClient:
        raise subject.ServiceNotConfigured("Trino is not configured in this test")

    def power_bi_queries(self) -> shared.SemanticModelQueries:
        return QueriesNotExpected()

    def power_bi_models(self) -> power_query.PowerBIModels:
        return ModelsNotExpected()


class FakeTrino:
    def __init__(self, columns: tuple[str, ...]) -> None:
        self._columns = columns

    def run(self, connection: str, sql: str) -> QueryResult:
        return QueryResult(self._columns, ())


class TrinoConnections(NoServers):
    def __init__(self, columns: tuple[str, ...]) -> None:
        self._client = FakeTrino(columns)

    def trino(self) -> converter.TrinoClient:
        return self._client


def tools(connections: subject.ServiceConnections | None = None, fetcher: subject.LinkedWorkbookFetcher | None = None) -> subject.WorkbookTools:
    return subject.WorkbookTools(subject.ToolSettings.from_environment({}), connections or NoServers(), fetcher or subject.NoLinkedWorkbookFetcher())


def all_text_in(value: object) -> str:
    return json.dumps(value)


# ---------------------------------------------------------------------------
# Base64 and file names
# ---------------------------------------------------------------------------


def test_base64_is_decoded_strictly() -> None:
    assert subject.decoded_base64("aGk=", "workbook_base64") == b"hi"
    with pytest.raises(subject.ToolInputError, match="workbook_base64 is not base64"):
        subject.decoded_base64("not base64!", "workbook_base64")


def test_base64_that_is_not_text_names_the_argument() -> None:
    with pytest.raises(subject.ToolInputError, match="workbook_base64 must be text"):
        subject.decoded_base64(12, "workbook_base64")


def test_a_data_url_prefix_is_accepted_as_power_automate_sometimes_sends_one() -> None:
    assert subject.decoded_base64("data:application/octet-stream;base64,aGk=", "workbook_base64") == b"hi"


def test_a_file_name_keeps_only_its_last_part() -> None:
    assert subject.workbook_file_name("C:\\Reports\\..\\Sales.xlsx") == "Sales.xlsx"
    assert subject.workbook_file_name("../../etc/Sales.xlsm") == "Sales.xlsm"


def test_a_file_name_that_is_not_a_workbook_is_refused() -> None:
    with pytest.raises(subject.ToolInputError, match="must end with .xlsx or .xlsm"):
        subject.workbook_file_name("Sales.csv")


def test_a_missing_file_name_gets_a_default() -> None:
    assert subject.workbook_file_name(None) == "workbook.xlsx"


# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------


def test_settings_come_from_the_environment() -> None:
    settings = subject.ToolSettings.from_environment(
        {"TRINO_HOST": "trino.example", "TRINO_PORT": "8443", "TRINO_USER": "reader", "MAXIMUM_UNPACKED_MEGABYTES": "300", "DUCKDB_MEMORY_LIMIT": "2GB"}
    )

    assert (settings.trino_host, settings.trino_port, settings.trino_user) == ("trino.example", 8443, "reader")
    assert settings.maximum_unpacked_megabytes == 300
    assert settings.duckdb_memory_limit == "2GB"


def test_a_number_setting_that_is_not_a_number_is_refused_by_name() -> None:
    with pytest.raises(subject.ServiceNotConfigured, match="TRINO_PORT"):
        subject.ToolSettings.from_environment({"TRINO_PORT": "many"})


def test_trino_without_a_host_says_which_settings_are_missing() -> None:
    connections = subject.ConnectionsFromSettings(subject.ToolSettings.from_environment({}))

    with pytest.raises(subject.ServiceNotConfigured, match="TRINO_HOST and TRINO_USER"):
        connections.trino()


def test_power_bi_without_a_sign_in_fails_each_query_with_the_settings_to_add() -> None:
    connections = subject.ConnectionsFromSettings(subject.ToolSettings.from_environment({}))

    with pytest.raises(shared.QueryFailed, match="POWER_BI_TENANT_ID and POWER_BI_CLIENT_ID"):
        connections.power_bi_models().run("Workspace", "Model", "EVALUATE {1}")
    with pytest.raises(shared.QueryFailed, match="POWER_BI_TENANT_ID and POWER_BI_CLIENT_ID"):
        connections.power_bi_queries().run("model", "EVALUATE {1}")


# ---------------------------------------------------------------------------
# The catalog
# ---------------------------------------------------------------------------


def test_every_tool_has_a_unique_name_a_description_and_valid_properties() -> None:
    catalog = tools().catalog

    names = [tool.name for tool in catalog]
    assert len(names) == len(set(names))
    assert set(names) == {
        "recalculate_workbook",
        "refresh_power_bi_tables",
        "refresh_power_query_tables",
        "refresh_and_recalculate_workbook",
        "check_workbook_compatibility",
        "convert_power_query_to_trino",
        "extract_power_query",
    }
    for tool in catalog:
        assert tool.description
        for tool_property in tool.properties:
            assert tool_property.kind in ("string", "number", "integer", "boolean", "object")
            assert tool_property.description


def test_the_mcp_tool_properties_are_the_documented_json() -> None:
    recalculate = tools().tool("recalculate_workbook")

    properties = json.loads(recalculate.mcp_tool_properties())

    assert properties[0] == {
        "propertyName": "workbook_base64",
        "propertyType": "string",
        "description": recalculate.properties[0].description,
        "isRequired": True,
        "isArray": False,
    }
    assert {"propertyName": "linked_workbooks", "propertyType": "object", "isArray": True} == {
        key: value for key, value in properties[-1].items() if key in ("propertyName", "propertyType", "isArray")
    }


def test_an_unknown_tool_is_refused() -> None:
    with pytest.raises(subject.UnknownTool, match="no tool named sing"):
        tools().run("sing", {})


def test_a_missing_required_argument_is_refused_by_name() -> None:
    with pytest.raises(subject.ToolInputError, match="workbook_base64 is required"):
        tools().run("recalculate_workbook", {})


def test_arguments_that_are_not_an_object_are_refused() -> None:
    with pytest.raises(subject.ToolInputError, match="the arguments must be a JSON object"):
        tools().run("recalculate_workbook", ["not", "an", "object"])


# ---------------------------------------------------------------------------
# Recalculating
# ---------------------------------------------------------------------------


def test_a_workbook_comes_back_calculated_with_its_formulas_kept() -> None:
    result = tools().run("recalculate_workbook", {"workbook_base64": encoded(workbook_bytes("Front", {"A1": 2, "B1": "=A1*3"})), "file_name": "Sales.xlsx"})

    assert returned_workbook(result)["Front"]["B1"].value == 6
    assert returned_formulas(result)["Front"]["B1"].value == "=A1*3"
    assert result["file_name"] == "Sales.xlsx"
    assert result["content_type"] == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def test_the_report_names_files_without_the_staging_folder() -> None:
    result = tools().run("recalculate_workbook", {"workbook_base64": encoded(workbook_bytes("Front", {"A1": 2, "B1": "=A1*3"})), "file_name": "Sales.xlsx"})

    assert "Sales.xlsx" in all_text_in(result["report"])
    assert "workbook-tools-" not in all_text_in(result["report"])


def test_a_workbook_that_cannot_be_read_is_refused_as_such() -> None:
    with pytest.raises(subject.WorkbookNotProcessed, match="Sales.xlsx cannot be read"):
        tools().run("recalculate_workbook", {"workbook_base64": encoded(b"not a workbook"), "file_name": "Sales.xlsx"})


def test_a_linked_workbook_sent_as_base64_is_used(tmp_path: Path) -> None:
    root = linking_workbook(tmp_path, "\\\\fileshare\\finance\\source.xlsx")
    linked = {"file_name": "source.xlsx", "workbook_base64": encoded(workbook_bytes("Data", {"A1": 4}))}

    result = tools().run("recalculate_workbook", {"workbook_base64": encoded(root), "linked_workbooks": [linked]})

    assert returned_workbook(result)["Front"]["B1"].value == 12


def test_a_linked_workbook_not_sent_is_asked_of_the_fetcher_by_its_stored_target(tmp_path: Path) -> None:
    root = linking_workbook(tmp_path, "\\\\fileshare\\finance\\source.xlsx")
    fetcher = FetcherThatRemembers({"\\\\fileshare\\finance\\source.xlsx": workbook_bytes("Data", {"A1": 5})})

    result = tools(fetcher=fetcher).run("recalculate_workbook", {"workbook_base64": encoded(root)})

    assert fetcher.asked == ["\\\\fileshare\\finance\\source.xlsx"]
    assert returned_workbook(result)["Front"]["B1"].value == 15


def test_a_linked_workbook_the_fetcher_cannot_find_is_reported_and_the_workbook_still_returned(tmp_path: Path) -> None:
    root = linking_workbook(tmp_path, "\\\\fileshare\\finance\\source.xlsx")

    result = tools(fetcher=FetcherThatRemembers({})).run("recalculate_workbook", {"workbook_base64": encoded(root)})

    assert "workbook_base64" in result
    assert "source.xlsx" in all_text_in(result["report"])


def test_a_link_stored_as_a_path_on_this_server_is_not_read(tmp_path: Path) -> None:
    on_the_server = tmp_path / "source.xlsx"
    on_the_server.write_bytes(workbook_bytes("Data", {"A1": 7}))
    root = linking_workbook(tmp_path, str(on_the_server))

    result = tools().run("recalculate_workbook", {"workbook_base64": encoded(root)})

    assert returned_workbook(result)["Front"]["B1"].value != 21


def test_linked_workbooks_must_be_a_list_of_named_workbooks() -> None:
    with pytest.raises(subject.ToolInputError, match="linked_workbooks must be a list"):
        tools().run("recalculate_workbook", {"workbook_base64": encoded(workbook_bytes("A", {})), "linked_workbooks": "source.xlsx"})
    with pytest.raises(subject.ToolInputError, match="linked_workbooks\\[0\\].workbook_base64 is required"):
        tools().run("recalculate_workbook", {"workbook_base64": encoded(workbook_bytes("A", {})), "linked_workbooks": [{"file_name": "a.xlsx"}]})


def test_a_linked_workbook_with_the_root_workbooks_name_is_refused() -> None:
    linked = {"file_name": "Sales.xlsx", "workbook_base64": encoded(workbook_bytes("Data", {}))}

    with pytest.raises(subject.ToolInputError, match="Sales.xlsx is sent twice"):
        tools().run("recalculate_workbook", {"workbook_base64": encoded(workbook_bytes("A", {})), "file_name": "Sales.xlsx", "linked_workbooks": [linked]})


# ---------------------------------------------------------------------------
# Refreshing
# ---------------------------------------------------------------------------


def test_refreshing_a_workbook_without_queries_needs_no_server_and_still_calculates() -> None:
    arguments = {"workbook_base64": encoded(workbook_bytes("Front", {"A1": 2, "B1": "=A1+1"}))}

    for name in ("refresh_power_bi_tables", "refresh_power_query_tables", "refresh_and_recalculate_workbook"):
        result = tools(connections=TrinoConnections(())).run(name, arguments)
        assert returned_workbook(result)["Front"]["B1"].value == 3, name


class RefresherThatAdds:
    def __init__(self, sheet_name: str, source_name: str) -> None:
        self._sheet_name = sheet_name
        self._source_name = source_name

    def refresh(self, workbook: bytes) -> shared.RefreshOutcome:
        changed = workbook + self._sheet_name.encode()
        table = shared.TableRefresh(self._sheet_name, "Table1", shared.RefreshStatus.REFRESHED, row_count=1)
        return shared.RefreshOutcome(changed, (table,), (f"{self._sheet_name} pivot",), self._source_name)


def test_refreshers_in_turn_pass_the_workbook_along_and_keep_every_table() -> None:
    both = subject.RefreshersInTurn((RefresherThatAdds("First", "Power Query"), RefresherThatAdds("Second", "Power BI")))

    outcome = both.refresh(b"book")

    assert outcome.workbook == b"bookFirstSecond"
    assert [table.sheet_name for table in outcome.tables] == ["First", "Second"]
    assert outcome.left_for_excel == ("First pivot", "Second pivot")
    assert outcome.source_name == "Power Query and Power BI"


# ---------------------------------------------------------------------------
# Checking
# ---------------------------------------------------------------------------


def test_a_plain_workbook_is_ready() -> None:
    result = tools().run("check_workbook_compatibility", {"workbook_base64": encoded(workbook_bytes("Front", {"A1": 2, "B1": "=A1+1"})), "file_name": "Plain.xlsx"})

    assert result["ready"] is True
    assert "Plain.xlsx" in all_text_in(result["workbooks"])
    assert "workbook-tools-" not in all_text_in(result)


# ---------------------------------------------------------------------------
# Power Query: extracting and converting
# ---------------------------------------------------------------------------

SECTION = 'section Section1;\r\n\r\nshared Orders = let\r\n    Source = Odbc.DataSource("dsn=Trino", [HierarchicalNavigation=true]),\r\n    Table = Source{[Name="hive",Kind="Database"]}[Data]{[Name="sales",Kind="Schema"]}[Data]{[Name="orders",Kind="Table"]}[Data]\r\nin\r\n    Table;'


def workbook_with_power_query(tmp_path: Path) -> bytes:
    workbook = Workbook()
    add_power_query_table(workbook, "Sheet", "A1", ["order_id"], [[1]])
    path = tmp_path / "queries.xlsx"
    workbook.save(path)
    attach_power_query(path, "Orders", SECTION)
    return path.read_bytes()


def test_the_power_query_of_a_workbook_is_extracted(tmp_path: Path) -> None:
    result = tools().run("extract_power_query", {"file_base64": encoded(workbook_with_power_query(tmp_path)), "file_name": "queries.xlsx"})

    assert result["file_kind"] == "Excel workbook"
    assert [query["name"] for query in result["queries"]] == ["Orders"]  # type: ignore[attr-defined]


def test_extracting_from_a_file_that_is_not_a_workbook_or_power_bi_file_is_refused() -> None:
    with pytest.raises(subject.WorkbookNotProcessed, match="notes.txt is not a workbook"):
        tools().run("extract_power_query", {"file_base64": encoded(b"text"), "file_name": "notes.txt"})


def test_m_code_is_converted_to_trino_sql() -> None:
    result = tools(connections=TrinoConnections(("order_id", "amount"))).run("convert_power_query_to_trino", {"m_code": SECTION})

    queries = result["queries"]
    assert isinstance(queries, list)
    assert queries[0]["name"] == "Orders"
    assert "hive" in queries[0]["sql"] and "orders" in queries[0]["sql"]
    assert queries[0]["columns"] == ["order_id", "amount"]


def test_a_files_power_query_is_converted_to_trino_sql(tmp_path: Path) -> None:
    arguments = {"file_base64": encoded(workbook_with_power_query(tmp_path)), "file_name": "queries.xlsx"}

    result = tools(connections=TrinoConnections(("order_id",))).run("convert_power_query_to_trino", arguments)

    assert [query["name"] for query in result["queries"]] == ["Orders"]  # type: ignore[attr-defined]


def test_converting_needs_m_code_or_a_file_but_not_both() -> None:
    with pytest.raises(subject.ToolInputError, match="send m_code or file_base64"):
        tools().run("convert_power_query_to_trino", {})
    with pytest.raises(subject.ToolInputError, match="send m_code or file_base64"):
        tools().run("convert_power_query_to_trino", {"m_code": SECTION, "file_base64": "aGk="})


def test_queries_kept_only_in_a_data_model_become_one_section() -> None:
    queries = (
        extractor.ExtractedQuery("Sales", "let\n    Source = 1\nin\n    Source", is_shared_query=False, table="Sales"),
        extractor.ExtractedQuery('Odd "Name"', "2", is_shared_query=False, table='Odd "Name"'),
    )

    section = subject.section_text(extractor.ExtractedPowerQuery("Power BI file", None, queries))

    assert section == 'section Section1;\r\n\r\nshared Sales = let\n    Source = 1\nin\n    Source;\r\n\r\nshared #"Odd ""Name""" = 2;'


def test_a_power_query_table_is_left_as_it_was_when_trino_is_not_configured(tmp_path: Path) -> None:
    connections = subject.ConnectionsFromSettings(subject.ToolSettings.from_environment({}))
    workbook_tools = subject.WorkbookTools(subject.ToolSettings(), connections, subject.NoLinkedWorkbookFetcher())

    result = workbook_tools.run("refresh_power_query_tables", {"workbook_base64": encoded(workbook_with_power_query(tmp_path))})

    report = all_text_in(result["report"])
    assert "left as it was" in report
    assert "TRINO_HOST" in report
