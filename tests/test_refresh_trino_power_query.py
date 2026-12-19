"""Tests for refresh_trino_power_query.py.

Trino is the test server (tpch.tiny, see trino_test_server.py); Power BI is a fake
that answers with rows set by each test. The workbooks copy the layout of an
Excel-saved Power Query table (see tools/power_query_parts.py).
"""

from __future__ import annotations

import datetime as dt
import json
import urllib.request
import zipfile
from collections.abc import Sequence
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from typing import Any

import duckdb
import pytest
from openpyxl import Workbook, load_workbook
from trino_test_server import needs_trino, server_client

import convert_power_query_to_trino as converter
import refresh_power_bi_tables as power_bi
import refresh_trino_power_query as subject
from tools.power_query_parts import (
    add_power_query_table,
    attach_power_query,
    mashup_connection_xml,
)

SHEET = "Data"
NATIONS = """
shared Nations = let
    Source = Odbc.DataSource("dsn=Trino", [HierarchicalNavigation = true]),
    Catalog = Source{[Name = "tpch", Kind = "Database"]}[Data],
    Schema = Catalog{[Name = "tiny", Kind = "Schema"]}[Data],
    Nation = Schema{[Name = "nation", Kind = "Table"]}[Data],
    Asia = Table.SelectRows(Nation, each [regionkey] = 2),
    Kept = Table.SelectColumns(Asia, {"nationkey", "name"})
in
    Kept;
"""
TARGETS = """
shared Targets = AnalysisServices.Database("powerbi://api.powerbi.com/v1.0/myorg/Finance%20Team", "Budget", [Query = "EVALUATE Targets"]);
"""
WITH_TARGETS = """
shared WithTargets = let
    Joined = Table.NestedJoin(Nations, {"nationkey"}, Targets, {"Targets[nation]"}, "t", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Joined, "t", {"Targets[target]"}, {"target"}),
    Sorted = Table.Sort(Expanded, {{"nationkey", Order.Ascending}})
in
    Sorted;
"""
ASIA = [(8, "INDIA"), (9, "INDONESIA"), (12, "JAPAN"), (18, "CHINA"), (21, "VIETNAM")]
TARGET_ROWS = (("Targets[nation]", "Targets[target]"), ((8, 100.5), (12, 300)))


class FakePowerBIModels:
    """Answers every query with the result it was given, and remembers what it was asked."""

    def __init__(self, columns: Sequence[str] = (), rows: Sequence[Sequence[Any]] = (), failure: Exception | None = None) -> None:
        self._result = power_bi.QueryResult(tuple(columns), tuple(tuple(row) for row in rows))
        self._failure = failure
        self.asked: list[tuple[str, str, str]] = []

    def run(self, workspace: str, model: str, query: str) -> power_bi.QueryResult:
        self.asked.append((workspace, model, query))
        if self._failure is not None:
            raise self._failure
        return self._result


class RecordingTrino:
    """The test server's client, remembering every statement it ran."""

    def __init__(self, inner: converter.TrinoClient | None = None, failure: Exception | None = None) -> None:
        self._inner = inner
        self._failure = failure
        self.asked: list[str] = []

    def run(self, connection: str, sql: str) -> converter.QueryResult:
        self.asked.append(sql)
        if self._failure is not None or self._inner is None:
            raise self._failure or RuntimeError("no Trino here")
        return self._inner.run(connection, sql)


def section(*queries: str) -> str:
    return "section Section1;\n" + "".join(queries)


def build_power_query_workbook(folder: Path, query_name: str, text: str, columns: Sequence[str], name: str = "input.xlsx") -> Path:
    workbook = Workbook()
    front = workbook.active
    assert front is not None
    front.title = "Front"
    front["A1"] = "=SUM(Data!A:A)"
    add_power_query_table(workbook, SHEET, "A1", columns, [[0] * len(columns)])
    path = folder / name
    workbook.save(path)
    attach_power_query(path, query_name, text)
    return path


def refresh(path: Path, trino: converter.TrinoClient, models: FakePowerBIModels | None = None) -> power_bi.RefreshOutcome:
    return subject.PowerQueryRefresher(trino, models or FakePowerBIModels()).refresh(path.read_bytes())


def table_rows(workbook: bytes) -> list[tuple[object, ...]]:
    sheet = load_workbook(BytesIO(workbook))[SHEET]
    return [tuple(cell.value for cell in row) for row in sheet.iter_rows(min_row=2)]


def only_table(outcome: power_bi.RefreshOutcome) -> power_bi.TableRefresh:
    assert len(outcome.tables) == 1
    return outcome.tables[0]


# ---------------------------------------------------------------- finding Power Query tables


def test_a_power_query_table_is_found_with_its_query_name(tmp_path: Path) -> None:
    path = build_power_query_workbook(tmp_path, "Nations", section(NATIONS), ["nationkey", "name"])

    (table,) = subject.find_power_query_tables(path.read_bytes())

    assert (table.query_name, table.place.sheet_name, table.place.reference) == ("Nations", SHEET, "A1:B2")


def test_a_bracket_in_the_query_name_is_read_back_once() -> None:
    command = mashup_connection_xml("List[edit]")
    assert "SELECT * FROM [List[edit]]]" in command
    assert subject.query_name_of_command("SELECT * FROM [List[edit]]]") == "List[edit]"


def test_a_command_that_is_not_a_whole_query_names_no_query() -> None:
    assert subject.query_name_of_command("SELECT a FROM [Sales] WHERE a > 1") is None


def test_a_workbook_without_power_query_is_left_as_it_was(tmp_path: Path) -> None:
    workbook = Workbook()
    path = tmp_path / "plain.xlsx"
    workbook.save(path)

    outcome = refresh(path, RecordingTrino())

    assert outcome.tables == ()
    assert outcome.workbook == path.read_bytes()


# ---------------------------------------------------------------- Trino alone


@needs_trino
def test_a_query_that_reads_trino_alone_is_one_trino_statement(tmp_path: Path) -> None:
    path = build_power_query_workbook(tmp_path, "Nations", section(NATIONS), ["nationkey", "name"])
    trino = RecordingTrino(server_client())

    outcome = refresh(path, trino)

    assert only_table(outcome).status is power_bi.RefreshStatus.REFRESHED
    assert sorted(table_rows(outcome.workbook)) == ASIA
    statements = [sql for sql in trino.asked if "LIMIT 0" not in sql]
    assert len(statements) == 1 and "WHERE" in statements[0]


@needs_trino
def test_a_trino_failure_leaves_the_table_with_trino_s_words(tmp_path: Path) -> None:
    path = build_power_query_workbook(tmp_path, "Nations", section(NATIONS), ["nationkey", "name"])

    outcome = refresh(path, RecordingTrino(failure=RuntimeError("catalog tpch is offline")))

    table = only_table(outcome)
    assert table.status is power_bi.RefreshStatus.LEFT_AS_IT_WAS
    assert table.reason is not None and "catalog tpch is offline" in table.reason
    assert table_rows(outcome.workbook) == [(0, 0)]


# ---------------------------------------------------------------- Trino and Power BI in one query


@needs_trino
def test_trino_and_power_bi_rows_are_combined_in_the_function_app(tmp_path: Path) -> None:
    text = section(NATIONS, TARGETS, WITH_TARGETS)
    path = build_power_query_workbook(tmp_path, "WithTargets", text, ["nationkey", "name", "target"])
    trino = RecordingTrino(server_client())
    models = FakePowerBIModels(*TARGET_ROWS)

    outcome = refresh(path, trino, models)

    assert only_table(outcome).status is power_bi.RefreshStatus.REFRESHED
    assert table_rows(outcome.workbook) == [(8, "INDIA", 100.5), (9, "INDONESIA", None), (12, "JAPAN", 300), (18, "CHINA", None), (21, "VIETNAM", None)]
    assert models.asked == [("Finance Team", "Budget", "EVALUATE Targets")]


@needs_trino
def test_the_trino_side_of_a_combined_query_is_filtered_by_trino(tmp_path: Path) -> None:
    text = section(NATIONS, TARGETS, WITH_TARGETS)
    path = build_power_query_workbook(tmp_path, "WithTargets", text, ["nationkey", "name", "target"])
    trino = RecordingTrino(server_client())

    refresh(path, trino, FakePowerBIModels(*TARGET_ROWS))

    reads = [sql for sql in trino.asked if "nation" in sql and "LIMIT 0" not in sql]
    assert reads and all("WHERE" in sql for sql in reads)


@needs_trino
def test_an_odbc_source_written_inside_a_combined_query_is_read_through_trino(tmp_path: Path) -> None:
    inline = """
shared Both = let
    Nation = Odbc.DataSource("dsn=Trino", [HierarchicalNavigation = true]){[Name = "tpch", Kind = "Database"]}[Data]{[Name = "tiny", Kind = "Schema"]}[Data]{[Name = "nation", Kind = "Table"]}[Data],
    Asia = Table.SelectRows(Nation, each [regionkey] = 2),
    Joined = Table.NestedJoin(Asia, {"nationkey"}, Targets, {"Targets[nation]"}, "t", JoinKind.Inner),
    Expanded = Table.ExpandTableColumn(Joined, "t", {"Targets[target]"}, {"target"}),
    Kept = Table.Sort(Table.SelectColumns(Expanded, {"name", "target"}), {"name"})
in
    Kept;
"""
    path = build_power_query_workbook(tmp_path, "Both", section(TARGETS, inline), ["name", "target"])

    outcome = refresh(path, RecordingTrino(server_client()), FakePowerBIModels(*TARGET_ROWS))

    assert only_table(outcome).status is power_bi.RefreshStatus.REFRESHED
    assert table_rows(outcome.workbook) == [("INDIA", 100.5), ("JAPAN", 300)]


# ---------------------------------------------------------------- Power BI alone


def test_a_power_bi_query_alone_is_refreshed_without_trino(tmp_path: Path) -> None:
    path = build_power_query_workbook(tmp_path, "Targets", section(TARGETS), ["Targets[nation]", "Targets[target]"])
    models = FakePowerBIModels(*TARGET_ROWS)

    outcome = refresh(path, RecordingTrino(), models)

    assert only_table(outcome).status is power_bi.RefreshStatus.REFRESHED
    assert table_rows(outcome.workbook) == [(8, 100.5), (12, 300)]


def test_a_power_bi_failure_leaves_the_table_with_power_bi_s_words(tmp_path: Path) -> None:
    path = build_power_query_workbook(tmp_path, "Targets", section(TARGETS), ["Targets[nation]", "Targets[target]"])
    models = FakePowerBIModels(failure=power_bi.QueryFailed("Power BI answered 401: not allowed"))

    table = only_table(refresh(path, RecordingTrino(), models))

    assert table.status is power_bi.RefreshStatus.LEFT_AS_IT_WAS
    assert table.reason is not None and "not allowed" in table.reason


def test_a_power_bi_model_read_without_a_query_is_left_with_the_reason(tmp_path: Path) -> None:
    navigated = 'shared Targets = AnalysisServices.Database("powerbi://api.powerbi.com/v1.0/myorg/Finance", "Budget"){[Id = "Model"]}[Data];'
    path = build_power_query_workbook(tmp_path, "Targets", section(navigated), ["a"])

    table = only_table(refresh(path, RecordingTrino(), FakePowerBIModels()))

    assert table.status is power_bi.RefreshStatus.LEFT_AS_IT_WAS
    assert table.reason is not None and "Query option" in table.reason


def test_an_analysis_services_server_that_is_not_power_bi_is_left_with_the_reason(tmp_path: Path) -> None:
    server = 'shared Targets = AnalysisServices.Database("asazure://westus.asazure.windows.net/finance", "Budget", [Query = "EVALUATE T"]);'
    path = build_power_query_workbook(tmp_path, "Targets", section(server), ["a"])

    table = only_table(refresh(path, RecordingTrino(), FakePowerBIModels()))

    assert table.reason is not None and "powerbi://" in table.reason


def test_a_source_nothing_here_reads_is_left_with_the_reason(tmp_path: Path) -> None:
    csv = 'shared Files = Csv.Document(Web.Contents("https://example.com/a.csv"));'
    path = build_power_query_workbook(tmp_path, "Files", section(csv), ["Column1"])

    table = only_table(refresh(path, RecordingTrino(), FakePowerBIModels()))

    assert table.status is power_bi.RefreshStatus.LEFT_AS_IT_WAS
    assert table.reason is not None


# ---------------------------------------------------------------- Power BI semantic models by name


@pytest.mark.parametrize(
    ("server", "workspace"),
    [
        ("powerbi://api.powerbi.com/v1.0/myorg/Finance%20Team", "Finance Team"),
        ("powerbi://api.powerbi.com/v1.0/contoso.com/Sales Workspace", "Sales Workspace"),
    ],
)
def test_the_workspace_is_read_from_the_power_bi_address(server: str, workspace: str) -> None:
    assert subject.workspace_of(server) == workspace


def test_an_address_that_is_not_power_bi_is_refused() -> None:
    with pytest.raises(subject.NotPowerBI):
        subject.workspace_of("asazure://westus.asazure.windows.net/finance")


class RecordingSender:
    """Answers each request with the next body, and remembers the addresses asked."""

    def __init__(self, *bodies: object) -> None:
        self._bodies = list(bodies)
        self.addresses: list[str] = []

    def __call__(self, request: urllib.request.Request) -> bytes:
        self.addresses.append(request.full_url)
        return json.dumps(self._bodies.pop(0)).encode()


WORKSPACE_ID = "3d9b93c6-7b6d-4801-a491-1738910904fd"
MODEL_ID = "cfafbeb1-8037-4d0c-896e-a46fb27ff229"
ONE_ROW = {"results": [{"tables": [{"rows": [{"T[a]": 1}]}]}]}


def test_a_model_is_found_by_its_workspace_and_name_then_queried() -> None:
    sender = RecordingSender(
        {"value": [{"id": WORKSPACE_ID, "name": "Finance Team"}]},
        {"value": [{"id": "00000000-0000-0000-0000-000000000000", "name": "Other"}, {"id": MODEL_ID, "name": "Budget"}]},
        ONE_ROW,
    )
    models = subject.PowerBIModelsByName(lambda: "token", send=sender)

    result = models.run("Finance Team", "Budget", "EVALUATE T")

    assert result.rows == ((1,),)
    assert "$filter=name%20eq%20%27Finance%20Team%27" in sender.addresses[0]
    assert sender.addresses[1].endswith(f"/groups/{WORKSPACE_ID}/datasets")
    assert MODEL_ID in sender.addresses[2]


def test_a_workspace_name_with_its_identifier_is_not_looked_up() -> None:
    sender = RecordingSender({"value": [{"id": MODEL_ID, "name": "Budget"}]}, ONE_ROW)
    models = subject.PowerBIModelsByName(lambda: "token", send=sender)

    models.run(f"Finance Team - {WORKSPACE_ID}", "Budget", "EVALUATE T")

    assert sender.addresses[0].endswith(f"/groups/{WORKSPACE_ID}/datasets")


def test_a_model_that_is_not_in_the_workspace_is_a_failure() -> None:
    sender = RecordingSender({"value": [{"id": WORKSPACE_ID, "name": "Finance Team"}]}, {"value": []})
    models = subject.PowerBIModelsByName(lambda: "token", send=sender)

    with pytest.raises(power_bi.QueryFailed, match="Budget"):
        models.run("Finance Team", "Budget", "EVALUATE T")


# ---------------------------------------------------------------- values


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (None, None),
        (True, True),
        (7, 7),
        (Decimal("12.50"), 12.5),
        ("text", "text"),
        (dt.date(2024, 2, 29), "2024-02-29T00:00:00"),
        (dt.datetime(2024, 2, 29, 13, 30, 15), "2024-02-29T13:30:15"),  # noqa: DTZ001 - a time with no zone is what a cell holds
        (dt.time(18, 0), 0.75),
        (dt.timedelta(days=1, hours=12), 1.5),
    ],
)
def test_a_value_becomes_what_a_cell_holds(value: object, expected: object) -> None:
    assert subject.cell_value(value) == expected


@pytest.mark.parametrize("value", [dt.datetime(2024, 1, 1, tzinfo=dt.UTC), b"\x00", [1, 2], {"a": 1}])
def test_a_value_a_cell_cannot_hold_is_refused(value: object) -> None:
    with pytest.raises(power_bi.TableNotRefreshable):
        subject.cell_value(value)


def test_rows_load_into_duckdb_in_their_order_with_their_types() -> None:
    connection = subject.new_duckdb_connection()
    result = converter.QueryResult(
        ("n", "name", "amount", "day", "empty"),
        tuple((i, f"name{i}", Decimal(i) / 4, dt.date(2024, 1, 1 + i % 28), None) for i in range(5_000)),
    )

    subject.load_rows(connection, "staged", result)

    loaded = connection.execute('SELECT * FROM "staged"').fetchall()
    assert loaded[:2] == [(0, "name0", 0.0, dt.date(2024, 1, 1), None), (1, "name1", 0.25, dt.date(2024, 1, 2), None)]
    assert [row[0] for row in loaded] == list(range(5_000))


def test_a_column_of_mixed_kinds_does_not_load() -> None:
    connection = subject.new_duckdb_connection()
    with pytest.raises(subject.UnloadableRows, match="mixed"):
        subject.load_rows(connection, "staged", converter.QueryResult(("a",), ((1,), ("x",))))


# ---------------------------------------------------------------- the whole run


@needs_trino
def test_the_run_refreshes_then_calculates(tmp_path: Path) -> None:
    path = build_power_query_workbook(tmp_path, "Nations", section(NATIONS), ["nationkey", "name"])
    output = tmp_path / "output.xlsx"
    run = subject.build_default_run(RecordingTrino(server_client()), FakePowerBIModels())

    (report,) = run.refresh_and_calculate(path, output)

    assert report.to_json()["power_query_tables"] == [{"sheet": SHEET, "table": "Table_ExternalData_1", "status": "refreshed", "reason": None, "rows": 5}]
    front = load_workbook(output, data_only=True)["Front"]
    assert front["A1"].value == sum(key for key, _ in ASIA)
    with zipfile.ZipFile(output) as archive:
        assert any(name.startswith("customXml/") for name in archive.namelist())


# ---------------------------------------------------------------- what a workbook's queries cannot read


@pytest.mark.parametrize(
    "reader",
    [
        'Csv.Document(File.Contents("{path}"))',
        'Json.Document(File.Contents("{path}"))',
        'Table.FromRecords({{Json.Document(File.Contents("{path}"))}})',
        'Excel.Workbook(File.Contents("{path}")){{[Item = "Secret", Kind = "Sheet"]}}[Data]',
    ],
)
def test_a_file_on_the_function_app_s_disk_is_never_read(tmp_path: Path, reader: str) -> None:
    secret = tmp_path / "secret.csv"
    secret.write_text('a\n"the secret"\n', encoding="utf-8")
    text = section(f"shared Files = {reader.format(path=secret.as_posix())};")
    path = build_power_query_workbook(tmp_path, "Files", text, ["a"])

    outcome = refresh(path, RecordingTrino(), FakePowerBIModels())

    assert only_table(outcome).status is power_bi.RefreshStatus.LEFT_AS_IT_WAS
    assert "the secret" not in str(table_rows(outcome.workbook))


def test_duckdb_reads_no_files_or_addresses(tmp_path: Path) -> None:
    secret = tmp_path / "secret.csv"
    secret.write_text("a\n1\n", encoding="utf-8")
    connection = subject.new_duckdb_connection()

    with pytest.raises(duckdb.Error):
        connection.execute(f"SELECT * FROM read_csv('{secret.as_posix()}')")
