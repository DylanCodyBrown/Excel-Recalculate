#!/usr/bin/env python3
"""Refresh a workbook's Power Query tables from Trino and Power BI, then calculate it.

A Power Query table is an Excel query table whose connection reads one of the
workbook's queries (Provider=Microsoft.Mashup.OleDb.1, command SELECT * FROM
[name]). The queries themselves are the workbook's Data Mashup (Section1.m).
This script runs each loaded query and writes its rows into the table, for the
workbook and every workbook it links to, far end of the chain first. Linked
workbooks are saved in place. Then recalculate_workbook.py calculates the
formulas, so lookups and sums on the front sheets read the fresh rows.

    python refresh_trino_power_query.py INPUT.xlsx OUTPUT.xlsx --trino-host trino.example.com --trino-user refresh \\
        [--tenant-id ... --client-id ...]

Where each query runs:
  * Every ODBC source is a Trino connection. A query that reads Trino alone is
    converted to one Trino statement (convert_power_query_to_trino.py) and Trino
    runs all of it: filters, joins, grouping.
  * A query that also reads a Power BI semantic model
    (AnalysisServices.Database("powerbi://...", "Model", [Query = "EVALUATE ..."]))
    is combined in the function app: the queries it names that read Trino alone
    still run in Trino, the Power BI query runs through Execute Queries, and
    duckpq (SwissArmyBench, MIT) runs the combining steps in an in-memory DuckDB.
  * Trino is only ever sent SELECT statements; nothing is written to it.

Never a guess: a table is left as it was, with the reason in the report, when a
query reads a source other than Trino or Power BI (files, web addresses, this
workbook's own tables), when a step is not one the converters run, when a
source fails, or when the rows do not fit the table (see
refresh_power_bi_tables.py: changed columns, cells in the way, calculated
columns). A workbook's queries cannot read the function app's files or the
internet: those sources are refused, and DuckDB runs with external access off.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from collections.abc import Callable, Iterator, Mapping, Sequence
from dataclasses import dataclass
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from typing import Any, Protocol
from zipfile import BadZipFile, ZipFile

import duckdb

import convert_power_query_to_trino as converter
import duckpq
import recalculate_workbook as calculator
import refresh_power_bi_tables as shared

SOURCE_NAME = "Power Query"
MASHUP_PROVIDER = re.compile(r"Provider=Microsoft\.Mashup\.OleDb\.1\b", re.IGNORECASE)
WHOLE_QUERY_COMMAND = re.compile(r"^\s*SELECT \* FROM \[((?:[^\]]|\]\])*)\]\s*$", re.IGNORECASE)
POWER_BI_ADDRESS = re.compile(r"^powerbi://api\.powerbi\.com/v[12]\.0/[^/]+/(.+?)/?$", re.IGNORECASE)
NAME_WITH_IDENTIFIER = re.compile(r"^.* - ([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})$")
POWER_BI_GROUPS_ADDRESS = "https://api.powerbi.com/v1.0/myorg/groups"
ODBC_DATA_SOURCE = "Odbc.DataSource"
ODBC_QUERY = "Odbc.Query"
ANALYSIS_SERVICES_DATABASE = "AnalysisServices.Database"
MAXIMUM_COMPILE_ROUNDS = 50
DEFAULT_DUCKDB_MEMORY_LIMIT = "1GB"  # of the Flex Consumption instance's memory; DuckDB spills nothing to disk here
SECONDS_IN_A_DAY = 86_400


# ---------------------------------------------------------------------------
# Power Query tables in the workbook
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class PowerQueryTable:
    place: shared.QueryTablePlace
    query_name: str


def query_name_of_command(command: str) -> str | None:
    """The query a Power Query table loads: its command is SELECT * FROM [name], with a ] in the name doubled."""
    whole = WHOLE_QUERY_COMMAND.match(command)
    return whole.group(1).replace("]]", "]") if whole else None


def find_power_query_tables(workbook: bytes) -> tuple[PowerQueryTable, ...]:
    with ZipFile(BytesIO(workbook)) as archive:
        connections = shared.workbook_connections(archive, calculator.WorkbookPackage.from_archive(archive).workbook_part_path)
    return tuple(_power_query_tables(shared.find_query_tables(workbook), connections))


def _power_query_tables(found: Sequence[tuple[shared.QueryTablePlace, str]], connections: Mapping[str, shared.WorkbookConnection]) -> Iterator[PowerQueryTable]:
    for place, connection_id in found:
        connection = connections.get(connection_id)
        if connection is None or not MASHUP_PROVIDER.search(connection.connection_text):
            continue
        query_name = query_name_of_command(connection.command)
        if query_name is not None:
            yield PowerQueryTable(place, query_name)


# ---------------------------------------------------------------------------
# Power BI semantic models, named as Power Query names them
# ---------------------------------------------------------------------------


class PowerBIModels(Protocol):
    """Runs one Data Analysis Expressions query on a semantic model named by its workspace and its name."""

    def run(self, workspace: str, model: str, query: str) -> shared.QueryResult: ...


class NotPowerBI(ValueError):
    """An Analysis Services server that is not a Power BI workspace."""


def workspace_of(server: str) -> str:
    """The workspace of a Power BI address (powerbi://api.powerbi.com/v1.0/tenant/Workspace, the name URI-encoded)."""
    address = POWER_BI_ADDRESS.match(server.strip())
    if address is None:
        raise NotPowerBI(f"{server} is not a Power BI workspace: only Power BI semantic models (powerbi://api.powerbi.com/...) are read")
    return urllib.parse.unquote(address.group(1))


class PowerBIModelsByName:
    """Finds the model's identifier (Groups - Get Groups, Datasets - Get Datasets In Group), then runs the query on it."""

    def __init__(self, token_source: Callable[[], str], send: shared.Sender = shared.send_request, wait: Callable[[float], None] = time.sleep) -> None:
        self._token_source = token_source
        self._send = send
        self._queries = shared.PowerBIExecuteQueries(token_source, send, wait)

    def run(self, workspace: str, model: str, query: str) -> shared.QueryResult:
        return self._queries.run(self._model_id(workspace, model), query)

    def _model_id(self, workspace: str, model: str) -> str:
        models = self._listed(f"{POWER_BI_GROUPS_ADDRESS}/{self._workspace_id(workspace)}/datasets")
        return _identifier_named(models, model, f"the workspace {workspace} has no semantic model named {model}")

    def _workspace_id(self, workspace: str) -> str:
        with_identifier = NAME_WITH_IDENTIFIER.match(workspace)
        if with_identifier:
            return with_identifier.group(1)
        odata_text = workspace.replace("'", "''")
        workspaces = self._listed(f"{POWER_BI_GROUPS_ADDRESS}?$filter=" + urllib.parse.quote(f"name eq '{odata_text}'"))
        return _identifier_named(workspaces, workspace, f"no workspace named {workspace} is shared with the app registration")

    def _listed(self, address: str) -> list[dict[str, Any]]:
        request = urllib.request.Request(address, headers={"Authorization": f"Bearer {shared.signed_in_token(self._token_source)}"})
        try:
            answer = json.loads(self._send(request))
        except urllib.error.HTTPError as error:
            raise shared.QueryFailed(f"Power BI answered {error.code} for {address}") from None
        except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as error:
            raise shared.QueryFailed(f"Power BI could not be reached: {error}") from None
        listed = answer.get("value") if isinstance(answer, dict) else None
        return [item for item in listed if isinstance(item, dict)] if isinstance(listed, list) else []


def _identifier_named(items: Sequence[Mapping[str, Any]], name: str, missing: str) -> str:
    with_identifier = NAME_WITH_IDENTIFIER.match(name)
    wanted = [item for item in items if (with_identifier and item.get("id") == with_identifier.group(1)) or item.get("name") == name]
    if len(wanted) != 1:
        raise shared.QueryFailed(missing if not wanted else f"more than one is named {name}: add its identifier as Name - identifier")
    return str(wanted[0].get("id", ""))


class NoPowerBISignIn:
    """Stands in when no Power BI sign-in was given: every Power BI source is a failure that says so."""

    def run(self, workspace: str, model: str, query: str) -> shared.QueryResult:
        raise shared.QueryFailed("no Power BI sign-in was given: pass --tenant-id and --client-id")


# ---------------------------------------------------------------------------
# Values: what a cell holds, and what DuckDB holds
# ---------------------------------------------------------------------------


def cell_value(value: object) -> shared.CellValue:
    """A value as the table writer takes it; dates as ISO text (written as serial numbers in date columns)."""
    if value is None or isinstance(value, bool | int | float | str):
        return value
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, uuid.UUID):
        return str(value)
    return _time_value(value)


def _time_value(value: object) -> shared.CellValue:
    if isinstance(value, dt.datetime):
        if value.tzinfo is not None:
            raise shared.TableNotRefreshable(f"the result holds a time with a time zone ({value}); an Excel cell holds none")
        return value.isoformat()
    if isinstance(value, dt.date):
        return f"{value.isoformat()}T00:00:00"
    if isinstance(value, dt.time):
        return (value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1_000_000) / SECONDS_IN_A_DAY
    if isinstance(value, dt.timedelta):
        return value.total_seconds() / SECONDS_IN_A_DAY
    raise shared.TableNotRefreshable(f"the result holds a value an Excel cell cannot hold: {type(value).__name__}")


class UnloadableRows(ValueError):
    """Rows DuckDB cannot hold as they are; the message says which column."""


class TabularResult(Protocol):
    @property
    def column_names(self) -> tuple[str, ...]: ...

    @property
    def rows(self) -> tuple[tuple[Any, ...], ...]: ...


DUCKDB_TYPES: tuple[tuple[type, str], ...] = (
    (bool, "BOOLEAN"),
    (int, "BIGINT"),
    (float, "DOUBLE"),
    (Decimal, "DOUBLE"),
    (str, "VARCHAR"),
    (dt.datetime, "TIMESTAMP"),
    (dt.date, "DATE"),
    (dt.time, "TIME"),
    (dt.timedelta, "INTERVAL"),
    (bytes, "BLOB"),
)


def new_duckdb_connection(memory_limit: str = DEFAULT_DUCKDB_MEMORY_LIMIT) -> duckdb.DuckDBPyConnection:
    """An in-memory DuckDB that cannot read files or the network: only the rows loaded into it."""
    return duckdb.connect(":memory:", config={"memory_limit": memory_limit, "enable_external_access": False})


def load_rows(connection: duckdb.DuckDBPyConnection, name: str, result: TabularResult) -> None:
    """The rows as a DuckDB table of that name, in their order: each column bound as one typed list."""
    columns = list(zip(*result.rows, strict=True)) if result.rows else [() for _ in result.column_names]
    types = [_duckdb_type(column_name, values) for column_name, values in zip(result.column_names, columns, strict=True)]
    selected = ", ".join(f"unnest(${index + 1}::{kind}[]) AS {duckpq.q(column_name)}" for index, (column_name, kind) in enumerate(zip(result.column_names, types, strict=True)))
    bound = [[_bound(value, kind) for value in values] for values, kind in zip(columns, types, strict=True)]
    connection.execute(f"CREATE OR REPLACE TEMP TABLE {duckpq.q(name)} AS SELECT {selected}", bound)


def _duckdb_type(column_name: str, values: Sequence[object]) -> str:
    kinds = {_kind_of(column_name, value) for value in values if value is not None}
    if kinds == {"BIGINT", "DOUBLE"}:
        return "DOUBLE"
    if len(kinds) > 1:
        raise UnloadableRows(f"the column {column_name} holds mixed kinds of values ({', '.join(sorted(kinds))})")
    return kinds.pop() if kinds else "VARCHAR"


def _kind_of(column_name: str, value: object) -> str:
    if isinstance(value, dt.datetime) and value.tzinfo is not None:
        return "TIMESTAMPTZ"
    kind = next((kind for python_type, kind in DUCKDB_TYPES if isinstance(value, python_type)), None)
    if kind is None:
        raise UnloadableRows(f"the column {column_name} holds a {type(value).__name__}, which is not loaded")
    return kind


def _bound(value: object, kind: str) -> object:
    if value is None:
        return None
    return float(value) if kind == "DOUBLE" and isinstance(value, int | Decimal) else value


# ---------------------------------------------------------------------------
# Running one query: in Trino alone, or combined in DuckDB
# ---------------------------------------------------------------------------


class QueryNotRun(Exception):
    """The query's rows could not be had; the message is the reason given in the report."""


class SourceRows:
    """Answers duckpq for each source a combined query reads: Trino's rows for an ODBC source, Execute
    Queries' rows for a Power BI model, each loaded into DuckDB under the source's name. Anything else is
    refused, so a workbook's queries cannot read the function app's files or the network."""

    def __init__(self, trino: converter.TrinoClient, power_bi: PowerBIModels, connection: duckdb.DuckDBPyConnection) -> None:
        self._trino = trino
        self._power_bi = power_bi
        self._connection = connection

    def answer(self, context: duckpq.Context, key: tuple[Any, ...]) -> Any:
        try:
            if key[0] == "source":
                return self._source(context.sources[key[1]])
            if key[0] == "probe":
                return [row[0] for row in self._connection.execute(key[1]).fetchall()]
            return duckpq.Failure(f"{key[0]} {key[1]} is not read here: only ODBC (Trino) and Power BI sources are")
        except Exception as error:  # noqa: BLE001 - a source's own failure, whatever its kind, is the reason given
            return duckpq.Failure(str(error).strip().splitlines()[0] if str(error).strip() else type(error).__name__)

    def _source(self, source: duckpq.Source) -> duckpq.Resolved:
        result = self._rows_of(source)
        load_rows(self._connection, source.name, result)
        return duckpq.Resolved(list(result.column_names))

    def _rows_of(self, source: duckpq.Source) -> TabularResult:
        if is_trino_source(source):
            return self._trino_rows(source)
        if is_power_bi_source(source):
            return self._power_bi_rows(source)
        raise QueryNotRun(not_read_here(source))

    def _trino_rows(self, source: duckpq.Source) -> TabularResult:
        connection = odbc_connection_text(source.arguments[0] if source.arguments else "")
        if source.function == ODBC_QUERY:
            native = source.arguments[1] if len(source.arguments) > 1 else None
            relation = "(" + str(native).strip().rstrip(";") + ")"
        else:
            relation = converter.trino_relation(source)
        try:
            return self._trino.run(connection, f"SELECT * FROM {relation}")
        except Exception as error:  # noqa: BLE001 - Trino's own failure, whatever its kind, is the reason given
            raise QueryNotRun(f"Trino could not read {source.words()}: {error}") from None

    def _power_bi_rows(self, source: duckpq.Source) -> TabularResult:
        return self._power_bi.run(*power_bi_query_of(source))


def is_trino_source(source: duckpq.Source) -> bool:
    return source.function in (ODBC_DATA_SOURCE, ODBC_QUERY)


def is_power_bi_source(source: duckpq.Source) -> bool:
    return source.function == ANALYSIS_SERVICES_DATABASE


def not_read_here(source: duckpq.Source) -> str:
    return f"{source.words()} is not read here: only ODBC (read through Trino) and Power BI semantic models are"


def power_bi_query_of(source: duckpq.Source) -> tuple[str, str, str]:
    """The workspace, model and Data Analysis Expressions query of an AnalysisServices.Database source;
    QueryNotRun when it has no Query option, NotPowerBI when its server is not a Power BI workspace."""
    server, model, options = (list(source.arguments) + [None, None, None])[:3]
    query = options.get("Query") if isinstance(options, dict) else None
    if not isinstance(query, str) or not isinstance(model, str):
        raise QueryNotRun(
            f"{source.words()} is read only through a Data Analysis Expressions query in its Query option: navigating the model's cubes is not converted"
        )
    return workspace_of(str(server)), model, query


def odbc_connection_text(argument: object) -> str:
    """An ODBC connection as one text: as written, or a record of its parts joined as key=value;key=value."""
    if isinstance(argument, dict):
        return converter.joined_connection(argument)
    return str(argument)


class PowerQueryEvaluator:
    """The rows of a workbook's queries, each run where it can be: a query that reads Trino alone is one Trino
    statement; any other is compiled by duckpq and run in DuckDB, with the Trino-alone queries it names run in
    Trino first and staged as tables."""

    def __init__(self, section: str, trino: converter.TrinoClient, power_bi: PowerBIModels, connection: duckdb.DuckDBPyConnection) -> None:
        self._section = section
        self._trino = trino
        self._connection = connection
        self._sources = SourceRows(trino, power_bi, connection)
        self._conversion = converter.convert(section, trino)
        self._staged: dict[str, duckpq.Table] = {}

    def result(self, name: str) -> TabularResult:
        trino_query = next((query for query in self._conversion.queries if query.name == name), None)
        if trino_query is not None:
            return self._run_in_trino(trino_query)
        return self._run_in_duckdb(name)

    def _run_in_trino(self, query: converter.TrinoQuery) -> TabularResult:
        try:
            return self._trino.run(query.connection or "", query.sql)
        except Exception as error:  # noqa: BLE001 - Trino's own failure, whatever its kind, is the reason given
            raise QueryNotRun(f"Trino could not run {query.name}: {error}") from None

    def _run_in_duckdb(self, name: str) -> TabularResult:
        compiled = self._compiled(name)
        query = next((query for query in compiled.queries if query.name == name), None)
        if query is None:
            raise QueryNotRun(f"the workbook has no query named {name}")
        if query.problem is not None:
            raise QueryNotRun(query.problem.message)
        if query.kind != "table" or query.sql is None:
            raise QueryNotRun(f"{name} is not a table: it is a {query.kind}")
        cursor = self._connection.execute(query.sql)
        names = tuple(str(column[0]) for column in cursor.description or ())
        return converter.QueryResult(names, tuple(tuple(row) for row in cursor.fetchall()))

    def _compiled(self, name: str) -> duckpq.Compiled:
        context = duckpq.Context(parameters=self._staged_queries(name))
        compiled = duckpq.compile(self._section, "Query", context)
        for _ in range(MAXIMUM_COMPILE_ROUNDS):
            if compiled.complete:
                break
            for key in list(context.missing):
                context.resolved[key] = self._sources.answer(context, key)
            compiled = duckpq.compile(self._section, "Query", context)
        return compiled

    def _staged_queries(self, name: str) -> dict[str, Any]:
        """The Trino-alone queries this one names (directly or through others), run in Trino and loaded."""
        for needed in self._named_by(name):
            trino_query = next((query for query in self._conversion.queries if query.name == needed), None)
            if trino_query is not None and needed not in self._staged:
                staged_name = f"trino_query_{len(self._staged)}"
                result = self._run_in_trino(trino_query)
                load_rows(self._connection, staged_name, result)
                self._staged[needed] = duckpq.Table(duckpq.cols(result.column_names), base=duckpq.q(staged_name))
        return dict(self._staged)

    def _named_by(self, name: str) -> set[str]:
        depends = {query.name: query.depends for query in duckpq.compile(self._section, "Query", duckpq.Context()).queries}
        named: set[str] = set()
        waiting = list(depends.get(name, ()))
        while waiting:
            next_name = waiting.pop()
            if next_name not in named:
                named.add(next_name)
                waiting.extend(depends.get(next_name, ()))
        return named


# ---------------------------------------------------------------------------
# Refreshing a workbook's Power Query tables
# ---------------------------------------------------------------------------

REFRESH_FAILURES = (shared.TableNotRefreshable, shared.QueryFailed, QueryNotRun, UnloadableRows, duckdb.Error)


class PowerQueryRefresher:
    def __init__(self, trino: converter.TrinoClient, power_bi: PowerBIModels, duckdb_memory_limit: str = DEFAULT_DUCKDB_MEMORY_LIMIT) -> None:
        self._trino = trino
        self._power_bi = power_bi
        self._duckdb_memory_limit = duckdb_memory_limit

    def refresh(self, workbook: bytes) -> shared.RefreshOutcome:
        tables = find_power_query_tables(workbook)
        if not tables:
            return shared.RefreshOutcome(workbook, (), (), SOURCE_NAME)
        try:
            section = converter.read_power_query(workbook)
        except (converter.UnreadablePowerQuery, BadZipFile) as error:
            return self._all_left(workbook, tables, str(error))
        if section is None:
            return self._all_left(workbook, tables, "the workbook holds no Power Query")
        return self._refresh_tables(workbook, tables, section)

    def _refresh_tables(self, workbook: bytes, tables: Sequence[PowerQueryTable], section: str) -> shared.RefreshOutcome:
        connection = new_duckdb_connection(self._duckdb_memory_limit)
        try:
            evaluator = PowerQueryEvaluator(section, self._trino, self._power_bi, connection)
            results: list[shared.TableRefresh] = []
            for table in tables:
                workbook, refreshed = self._refresh_table(workbook, table, evaluator)
                results.append(refreshed)
            return shared.RefreshOutcome(workbook, tuple(results), (), SOURCE_NAME)
        finally:
            connection.close()

    @staticmethod
    def _refresh_table(workbook: bytes, table: PowerQueryTable, evaluator: PowerQueryEvaluator) -> tuple[bytes, shared.TableRefresh]:
        place = table.place
        try:
            if place.unsupported_layout is not None:
                raise shared.TableNotRefreshable(place.unsupported_layout)
            workbook, row_count = shared.write_query_result(workbook, place, cell_rows(evaluator.result(table.query_name)))
        except REFRESH_FAILURES as reason:
            return workbook, shared.TableRefresh(place.sheet_name, place.table_name, shared.RefreshStatus.LEFT_AS_IT_WAS, str(reason))
        return workbook, shared.TableRefresh(place.sheet_name, place.table_name, shared.RefreshStatus.REFRESHED, row_count=row_count)

    @staticmethod
    def _all_left(workbook: bytes, tables: Sequence[PowerQueryTable], reason: str) -> shared.RefreshOutcome:
        left = tuple(shared.TableRefresh(table.place.sheet_name, table.place.table_name, shared.RefreshStatus.LEFT_AS_IT_WAS, reason) for table in tables)
        return shared.RefreshOutcome(workbook, left, (), SOURCE_NAME)


def cell_rows(result: TabularResult) -> shared.QueryResult:
    return shared.QueryResult(result.column_names, tuple(tuple(cell_value(value) for value in row) for row in result.rows))


def build_default_run(
    trino: converter.TrinoClient,
    power_bi: PowerBIModels,
    search_folders: tuple[Path, ...] = (),
    maximum_linked_workbooks: int = calculator.DEFAULT_MAXIMUM_LINKED_WORKBOOKS,
    maximum_unpacked_megabytes: float = calculator.DEFAULT_MAXIMUM_UNPACKED_MEGABYTES,
    duckdb_memory_limit: str = DEFAULT_DUCKDB_MEMORY_LIMIT,
) -> shared.RefreshAndCalculateRun:
    recalculator = calculator.build_default_recalculator(search_folders, maximum_linked_workbooks, maximum_unpacked_megabytes)
    return shared.RefreshAndCalculateRun(PowerQueryRefresher(trino, power_bi, duckdb_memory_limit), recalculator)


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------


def parse_arguments(arguments: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Refresh Power Query tables (ODBC read as Trino, and Power BI) in a workbook and the workbooks it links to, then calculate.")
    parser.add_argument("input", type=Path, help="workbook to read (.xlsx or .xlsm)")
    parser.add_argument("output", type=Path, help="where to write the refreshed and calculated workbook (may equal input)")
    parser.add_argument("--trino-host", required=True, help="the Trino server every ODBC source is read from")
    parser.add_argument("--trino-port", type=int, default=443)
    parser.add_argument("--trino-user", required=True)
    parser.add_argument("--trino-http-scheme", default="https", choices=("https", "http"))
    parser.add_argument("--tenant-id", help="Power BI: the directory (tenant) of the app registration")
    parser.add_argument("--client-id", help="Power BI: the app registration that trusts the managed identity")
    parser.add_argument("--managed-identity-client-id", help="Power BI: a user-assigned managed identity's client id; leave out for the system-assigned one")
    parser.add_argument("--duckdb-memory-limit", default=DEFAULT_DUCKDB_MEMORY_LIMIT, help="memory DuckDB may use for combined queries (default 1GB)")
    parser.add_argument("--report", type=Path, help="also write the report to this JSON file")
    parser.add_argument("--search-folder", type=Path, action="append", default=[], help="folder to look in for linked workbooks by file name (repeatable)")
    parser.add_argument("--maximum-linked-workbooks", type=int, default=calculator.DEFAULT_MAXIMUM_LINKED_WORKBOOKS)
    parser.add_argument("--maximum-unpacked-megabytes", type=float, default=calculator.DEFAULT_MAXIMUM_UNPACKED_MEGABYTES)
    return parser.parse_args(arguments)


def power_bi_models(options: argparse.Namespace) -> PowerBIModels:
    if not (options.tenant_id and options.client_id):
        return NoPowerBISignIn()
    return PowerBIModelsByName(shared.managed_identity_token_source(options.tenant_id, options.client_id, options.managed_identity_client_id))


def main(arguments: list[str]) -> int:
    options = parse_arguments(arguments)
    trino = converter.trino_package_client(options.trino_host, options.trino_port, options.trino_user, options.trino_http_scheme)
    run = build_default_run(
        trino, power_bi_models(options), tuple(options.search_folder), options.maximum_linked_workbooks, options.maximum_unpacked_megabytes, options.duckdb_memory_limit
    )
    try:
        reports = run.refresh_and_calculate(options.input, options.output)
    except calculator.UNREADABLE_WORKBOOK_ERRORS as error:
        print(f"cannot refresh {options.input}: {type(error).__name__}: {error}", file=sys.stderr)
        return calculator.EXIT_CODE_UNREADABLE_WORKBOOK
    for report in reports:
        shared.print_run_summary(report)
    if options.report:
        options.report.write_text(json.dumps([report.to_json() for report in reports], indent=2), encoding="utf-8")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
