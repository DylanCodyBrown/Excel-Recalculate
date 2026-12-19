#!/usr/bin/env python3
"""Refresh a workbook's Power BI connected tables, then calculate it.

A connected table (inserted with the Power BI add-in's Insert Table, or by
"Export with live connection") is an Excel query table whose connection holds a
query written in Data Analysis Expressions against a Power BI semantic model.
This script runs that query through the Power BI Execute Queries REST endpoint
(Microsoft: "Datasets - Execute Queries") and writes the rows into the table,
for the workbook and every workbook it links to, far end of the chain first.
Linked workbooks are saved in place. Then recalculate_workbook.py calculates
the formulas, so lookups and sums on the front sheets read the fresh rows.

    python refresh_power_bi_tables.py INPUT.xlsx OUTPUT.xlsx --tenant-id ... --client-id ...

Never a guess: a table is left as it was, with the reason in the report, when
the query fails or is cut off, when its columns no longer match the table's,
when it would grow into cells that are in use (nothing else on the sheet is
moved), or when the table has columns the query does not fill. Connected
PivotTables and CUBE formulas are listed and left for Excel to refresh.

Sign-in (Microsoft: "Replace service principal profiles with service principals",
the managed identity and federated credentials pattern): the Function App's
managed identity gets a token for api://AzureADTokenExchange; the app
registration, which trusts that identity through a federated credential, trades
it for a Power BI token (https://analysis.windows.net/powerbi/api). No secret is
stored. Power BI tenant settings "Dataset Execute Queries REST API" and "Allow
service principals to use Power BI APIs" must be on, and the app registration
needs Read and Build permission on each semantic model.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
import tempfile
import time
import urllib.error
import urllib.request
import zipfile
from collections.abc import Callable, Iterator, Mapping, Sequence
from dataclasses import dataclass, replace
from datetime import datetime
from enum import Enum
from io import BytesIO
from pathlib import Path
from typing import Protocol
from xml.etree import ElementTree
from xml.sax.saxutils import escape

from openpyxl.utils.cell import (
    column_index_from_string,
    coordinate_from_string,
    get_column_letter,
    range_boundaries,
)

import recalculate_workbook as calculator

CellValue = str | int | float | bool | None
POWER_BI_RESOURCE_SCOPE = "https://analysis.windows.net/powerbi/api/.default"
TOKEN_EXCHANGE_SCOPE = "api://AzureADTokenExchange/.default"
EXECUTE_QUERIES_ADDRESS = "https://api.powerbi.com/v1.0/myorg/datasets/{model_id}/executeQueries"
EXCEL_ROW_LIMIT = 1_048_576  # Microsoft: "Excel specifications and limits", rows on a worksheet
EXCEL_CELL_TEXT_LIMIT = 32_767  # Microsoft: "Excel specifications and limits", characters in a cell
CUBE_FUNCTIONS = ("CUBEVALUE", "CUBEMEMBER", "CUBESET", "CUBESETCOUNT", "CUBERANKEDMEMBER", "CUBEMEMBERPROPERTY", "CUBEKPIMEMBER")


# ---------------------------------------------------------------------------
# Domain
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class QueryResult:
    column_names: tuple[str, ...]
    rows: tuple[tuple[CellValue, ...], ...]


class QueryFailed(Exception):
    """Power BI gave no complete result; the message says why."""


class SemanticModelQueries(Protocol):
    def run(self, model_id: str, query: str) -> QueryResult: ...


class RefreshStatus(Enum):
    REFRESHED = "refreshed"
    LEFT_AS_IT_WAS = "left as it was"


@dataclass(frozen=True)
class TableRefresh:
    sheet_name: str
    table_name: str
    status: RefreshStatus
    reason: str | None = None
    row_count: int = 0

    def to_json(self) -> dict[str, object]:
        return {"sheet": self.sheet_name, "table": self.table_name, "status": self.status.value, "reason": self.reason, "rows": self.row_count}


@dataclass(frozen=True)
class RefreshOutcome:
    workbook: bytes
    tables: tuple[TableRefresh, ...]
    left_for_excel: tuple[str, ...]
    source_name: str = "Power BI"  # what the tables were refreshed from, as the report names it


class WorkbookRefresher(Protocol):
    def refresh(self, workbook: bytes) -> RefreshOutcome: ...


@dataclass(frozen=True)
class QueryTablePlace:
    """Where a query table sits in the workbook's parts: what any refresh needs to write its rows."""

    sheet_name: str
    sheet_index: int
    sheet_part: str
    table_part: str
    table_name: str
    reference: str
    column_names: tuple[str, ...]
    query_table_name: str
    unsupported_layout: str | None  # why the table cannot be refreshed here, when it cannot

    @property
    def header_row(self) -> int:
        return bounds_of(self.reference)[1]

    @property
    def first_column(self) -> int:
        return bounds_of(self.reference)[0]

    @property
    def last_column(self) -> int:
        return bounds_of(self.reference)[2]

    @property
    def last_row(self) -> int:
        return bounds_of(self.reference)[3]


@dataclass(frozen=True)
class ConnectedTable(QueryTablePlace):
    """A query table bound to a Power BI connection, as found in the workbook's parts."""

    model_id: str
    query: str


@dataclass(frozen=True)
class WorkbookConnection:
    """One connection of the workbook's connections part: its connection string and command, as Excel wrote them."""

    connection_text: str
    command: str


def bounds_of(reference: str) -> tuple[int, int, int, int]:
    """First column, first row, last column, last row of a range such as A3:B21."""
    first_column, first_row, last_column, last_row = range_boundaries(reference)
    if first_column is None or first_row is None or last_column is None or last_row is None:
        raise TableNotRefreshable(f"the table's range {reference} is not a block of cells")
    return first_column, first_row, last_column, last_row


class TableNotRefreshable(Exception):
    """The table stays as it was; the message is the reason given in the report."""


# ---------------------------------------------------------------------------
# Reading the Execute Queries response
# ---------------------------------------------------------------------------


def query_result_of(response: Mapping[str, object]) -> QueryResult:
    """The one table of a response; QueryFailed for an error anywhere, including a cut-off result (Microsoft: limitations)."""
    _fail_on_error(response)
    results = response.get("results")
    if not isinstance(results, list) or len(results) != 1 or not isinstance(results[0], dict):
        raise QueryFailed("Power BI returned no result")
    _fail_on_error(results[0])
    tables = results[0].get("tables")
    if not isinstance(tables, list) or len(tables) != 1 or not isinstance(tables[0], dict):
        raise QueryFailed("the query must return exactly one table")
    _fail_on_error(tables[0])
    return _rows_of(tables[0].get("rows"))


def _fail_on_error(part: Mapping[str, object]) -> None:
    error = part.get("error")
    if error:
        raise QueryFailed(_error_message(error))


def _error_message(error: object) -> str:
    if isinstance(error, dict):
        details = error.get("pbi.error")
        if isinstance(details, dict) and details.get("details"):
            return json.dumps(details["details"])[:500]
        return str(error.get("message") or error.get("code") or error)
    return str(error)


def _rows_of(rows: object) -> QueryResult:
    if not isinstance(rows, list) or not rows:
        return QueryResult((), ())
    if not all(isinstance(row, dict) for row in rows):
        raise QueryFailed("the result's rows are not in the documented form")
    column_names = tuple(str(name) for name in rows[0])
    if any(tuple(row) != column_names for row in rows):
        raise QueryFailed("the result's rows do not all have the same columns")
    return QueryResult(column_names, tuple(tuple(_plain_value(row[name]) for name in column_names) for row in rows))


def _plain_value(value: object) -> CellValue:
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    raise QueryFailed(f"the result holds a value Excel cannot store in a cell: {value!r}")


# ---------------------------------------------------------------------------
# Power BI client
# ---------------------------------------------------------------------------

MODEL_ID_PATTERN = re.compile(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")
RETRIED_STATUS_CODES = frozenset({429, 503})
Sender = Callable[[urllib.request.Request], bytes]


def send_request(request: urllib.request.Request) -> bytes:
    with urllib.request.urlopen(request, timeout=300) as response:  # the address is fixed to api.powerbi.com
        body: bytes = response.read()
        return body


class PowerBIExecuteQueries:
    """Runs one query per call against the Execute Queries endpoint, waiting and retrying when Power BI asks to slow down."""

    def __init__(self, token_source: Callable[[], str], send: Sender = send_request, wait: Callable[[float], None] = time.sleep, attempts: int = 4) -> None:
        self._token_source = token_source
        self._send = send
        self._wait = wait
        self._attempts = attempts

    def run(self, model_id: str, query: str) -> QueryResult:
        if not MODEL_ID_PATTERN.match(model_id):
            raise QueryFailed(f"the workbook names a semantic model that is not an identifier: {model_id!r}")
        for attempt in range(1, self._attempts + 1):
            try:
                return query_result_of(json.loads(self._send(self._request(model_id, query))))
            except urllib.error.HTTPError as error:
                if error.code not in RETRIED_STATUS_CODES or attempt == self._attempts:
                    raise QueryFailed(f"Power BI answered {error.code}: {_http_error_message(error)}") from None
                self._wait(_retry_delay(error))
            except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as error:
                raise QueryFailed(f"Power BI could not be reached: {error}") from None
        raise QueryFailed("Power BI asked to slow down on every attempt")

    def _request(self, model_id: str, query: str) -> urllib.request.Request:
        body = json.dumps({"queries": [{"query": query}], "serializerSettings": {"includeNulls": True}}).encode("utf-8")
        headers = {"Authorization": f"Bearer {self._token()}", "Content-Type": "application/json"}
        return urllib.request.Request(EXECUTE_QUERIES_ADDRESS.format(model_id=model_id), data=body, headers=headers, method="POST")

    def _token(self) -> str:
        return signed_in_token(self._token_source)


def signed_in_token(token_source: Callable[[], str]) -> str:
    try:
        return token_source()
    except Exception as error:  # noqa: BLE001 (the identity library raises several kinds; each table reports it)
        raise QueryFailed(f"could not sign in to Power BI: {error}") from None


def _http_error_message(error: urllib.error.HTTPError) -> str:
    try:
        answer = json.loads(error.read())
    except (ValueError, OSError):
        return str(error.reason)
    return _error_message(answer.get("error", answer)) if isinstance(answer, dict) else str(answer)


def _retry_delay(error: urllib.error.HTTPError) -> float:
    retry_after = error.headers.get("Retry-After", "") if error.headers else ""
    return min(float(retry_after), 120.0) if retry_after.isdigit() else 30.0


def managed_identity_token_source(tenant_id: str, client_id: str, managed_identity_client_id: str | None = None) -> Callable[[], str]:
    """A Power BI token for the app registration, obtained with the managed identity as its credential (no secret)."""
    from azure.identity import ClientAssertionCredential, ManagedIdentityCredential

    managed_identity = ManagedIdentityCredential(client_id=managed_identity_client_id)

    def managed_identity_assertion() -> str:
        token: str = managed_identity.get_token(TOKEN_EXCHANGE_SCOPE).token
        return token

    app_registration = ClientAssertionCredential(tenant_id, client_id, managed_identity_assertion)
    def power_bi_token() -> str:
        token: str = app_registration.get_token(POWER_BI_RESOURCE_SCOPE).token
        return token

    return power_bi_token


# ---------------------------------------------------------------------------
# Finding connected tables
# ---------------------------------------------------------------------------

POWER_BI_MODEL = re.compile(r"Initial Catalog=sobe_wowvirtualserver-([0-9a-fA-F-]{36})")
POWER_BI_SOURCE = re.compile(r"pbiazure://|analysis\.windows\.net/powerbi|powerbi://", re.IGNORECASE)
QUERY_START = re.compile(r"^\s*(?:(?://|--)[^\n]*\n\s*|/\*.*?\*/\s*)*(?:EVALUATE|DEFINE)\b", re.IGNORECASE | re.DOTALL)
EXCEL_CHARACTER_ESCAPE = re.compile(r"_x([0-9A-Fa-f]{4})_")


@dataclass(frozen=True)
class PowerBIConnection:
    model_id: str
    command: str


def decode_excel_text(text: str) -> str:
    """Office Open XML writes characters such as line breaks as _xHHHH_ (ST_Xstring)."""
    return EXCEL_CHARACTER_ESCAPE.sub(lambda match: chr(int(match.group(1), 16)), text)


def workbook_connections(archive: zipfile.ZipFile, workbook_part: str) -> dict[str, WorkbookConnection]:
    """Every database connection of the workbook (those with a dbPr), by connection id."""
    part = _related_part(archive, workbook_part, "/connections")
    if part is None:
        return {}
    found: dict[str, WorkbookConnection] = {}
    for connection in calculator.descendants_named(ElementTree.fromstring(archive.read(part)), "connection"):
        properties = next(calculator.descendants_named(connection, "dbPr"), None)
        if properties is not None:
            found[connection.get("id", "")] = WorkbookConnection(properties.get("connection", ""), decode_excel_text(properties.get("command", "")))
    return found


def power_bi_connections(archive: zipfile.ZipFile, workbook_part: str) -> dict[str, PowerBIConnection]:
    """Connections that point at a Power BI semantic model, by connection id."""
    found: dict[str, PowerBIConnection] = {}
    for identifier, connection in workbook_connections(archive, workbook_part).items():
        model = POWER_BI_MODEL.search(connection.connection_text)
        if model and POWER_BI_SOURCE.search(connection.connection_text):
            found[identifier] = PowerBIConnection(model.group(1), connection.command)
    return found


def _related_part(archive: zipfile.ZipFile, source_part: str, type_suffix: str) -> str | None:
    return next((path for kind, path in calculator._relationship_targets(archive, source_part).values() if kind.endswith(type_suffix)), None)


def _related_parts(archive: zipfile.ZipFile, source_part: str, type_suffix: str) -> list[str]:
    return [path for kind, path in calculator._relationship_targets(archive, source_part).values() if kind.endswith(type_suffix)]


def find_connected_tables(workbook: bytes) -> tuple[ConnectedTable, ...]:
    return tuple(
        _connected_table(place, connection)
        for place, connection in _query_tables_with_power_bi(workbook)
        if QUERY_START.match(connection.command)
    )


def _query_tables_with_power_bi(workbook: bytes) -> Iterator[tuple[QueryTablePlace, PowerBIConnection]]:
    with zipfile.ZipFile(BytesIO(workbook)) as archive:
        connections = power_bi_connections(archive, calculator.WorkbookPackage.from_archive(archive).workbook_part_path)
    for place, connection_id in find_query_tables(workbook):
        if connection_id in connections:
            yield place, connections[connection_id]


def _connected_table(place: QueryTablePlace, connection: PowerBIConnection) -> ConnectedTable:
    return ConnectedTable(
        sheet_name=place.sheet_name,
        sheet_index=place.sheet_index,
        sheet_part=place.sheet_part,
        table_part=place.table_part,
        table_name=place.table_name,
        reference=place.reference,
        column_names=place.column_names,
        query_table_name=place.query_table_name,
        unsupported_layout=place.unsupported_layout,
        model_id=connection.model_id,
        query=connection.command,
    )


def find_query_tables(workbook: bytes) -> tuple[tuple[QueryTablePlace, str], ...]:
    """Every query table of the workbook (a table of type queryTable), with the id of the connection it is bound to."""
    with zipfile.ZipFile(BytesIO(workbook)) as archive:
        package = calculator.WorkbookPackage.from_archive(archive)
        sheet_indexes = _sheet_indexes(archive, package.workbook_part_path)
        return tuple(
            found
            for sheet_name, sheet_part in package.sheet_part_paths.items()
            for table_part in _related_parts(archive, sheet_part, "/table")
            if (found := _query_table(archive, sheet_name, sheet_indexes[sheet_name], sheet_part, table_part)) is not None
        )


def _sheet_indexes(archive: zipfile.ZipFile, workbook_part: str) -> dict[str, int]:
    """Each sheet's position among all sheets, as localSheetId counts them."""
    sheets = calculator.descendants_named(ElementTree.fromstring(archive.read(workbook_part)), "sheet")
    return {sheet.get("name", ""): index for index, sheet in enumerate(sheets)}


def _query_table(archive: zipfile.ZipFile, sheet_name: str, sheet_index: int, sheet_part: str, table_part: str) -> tuple[QueryTablePlace, str] | None:
    table = ElementTree.fromstring(archive.read(table_part))
    query_table_part = _related_part(archive, table_part, "/queryTable")
    if table.get("tableType") != "queryTable" or query_table_part is None:
        return None
    query_table = ElementTree.fromstring(archive.read(query_table_part))
    columns = list(calculator.descendants_named(table, "tableColumn"))
    place = QueryTablePlace(
        sheet_name=sheet_name,
        sheet_index=sheet_index,
        sheet_part=sheet_part,
        table_part=table_part,
        table_name=table.get("displayName") or table.get("name", ""),
        reference=table.get("ref", ""),
        column_names=tuple(column.get("name", "") for column in columns),
        query_table_name=query_table.get("name", ""),
        unsupported_layout=_unsupported_layout(table, columns, query_table),
    )
    return place, query_table.get("connectionId", "")


def _unsupported_layout(table: ElementTree.Element, columns: Sequence[ElementTree.Element], query_table: ElementTree.Element) -> str | None:
    if table.get("headerRowCount", "1") != "1":
        return "the table has no header row"
    if table.get("totalsRowCount", "0") != "0":
        return "the table has a totals row"
    if any(column.get("queryTableFieldId") is None for column in columns):
        return "the table has columns the query does not fill (calculated columns)"
    if any(field.get("dataBound") == "0" for field in calculator.descendants_named(query_table, "queryTableField")):
        return "the table has columns the query does not fill"
    return None


# ---------------------------------------------------------------------------
# What is left for Excel
# ---------------------------------------------------------------------------

CUBE_FORMULA = re.compile(r"<(?:\w+:)?f\b[^>]*>[^<]*?\b(" + "|".join(CUBE_FUNCTIONS) + r")\s*\(", re.IGNORECASE)
CELL_WITH_REFERENCE = re.compile(r'<(?:\w+:)?c\b[^>]*?\br="([A-Z]+\d+)"[^>]*>(.*?)</(?:\w+:)?c>', re.DOTALL)


def objects_left_for_excel(workbook: bytes) -> tuple[str, ...]:
    """Connected PivotTables and CUBE formulas: Excel refreshes them on open; this script does not."""
    with zipfile.ZipFile(BytesIO(workbook)) as archive:
        package = calculator.WorkbookPackage.from_archive(archive)
        connections = power_bi_connections(archive, package.workbook_part_path)
        found: list[str] = []
        for sheet_name, sheet_part in package.sheet_part_paths.items():
            found.extend(_connected_pivot_tables(archive, connections, sheet_name, sheet_part))
            found.extend(_cube_formulas(archive.read(sheet_part).decode("utf-8"), sheet_name))
        return tuple(found)


def _connected_pivot_tables(archive: zipfile.ZipFile, connections: Mapping[str, PowerBIConnection], sheet_name: str, sheet_part: str) -> Iterator[str]:
    for pivot_part in _related_parts(archive, sheet_part, "/pivotTable"):
        cache_part = _related_part(archive, pivot_part, "/pivotCacheDefinition")
        if cache_part is None:
            continue
        source = next(calculator.descendants_named(ElementTree.fromstring(archive.read(cache_part)), "cacheSource"), None)
        if source is not None and source.get("connectionId", "") in connections:
            name = ElementTree.fromstring(archive.read(pivot_part)).get("name", "")
            yield f"{sheet_name}: connected PivotTable {name}"


def _cube_formulas(sheet_text: str, sheet_name: str) -> Iterator[str]:
    """One line per sheet: how many CUBE formulas, which functions, and where the first one is."""
    found = [(cell.group(1), cube.group(1).upper()) for cell in CELL_WITH_REFERENCE.finditer(sheet_text) if (cube := CUBE_FORMULA.search(cell.group(2)))]
    if found:
        functions = ", ".join(sorted({function for _, function in found}))
        plural = "" if len(found) == 1 else "s"
        yield f"{sheet_name}: {len(found)} CUBE formula{plural} ({functions}), first at {found[0][0]}"


# ---------------------------------------------------------------------------
# Writing rows into a sheet
# ---------------------------------------------------------------------------

ROW_ELEMENT = re.compile(r"<(?:\w+:)?row\b[^>]*?(?:/>|>.*?</(?:\w+:)?row>)", re.DOTALL)
CELL_ELEMENT = re.compile(r"<(?:\w+:)?c\b[^>]*?(?:/>|>.*?</(?:\w+:)?c>)", re.DOTALL)
SHEET_DATA = re.compile(r"<((?:\w+:)?)sheetData\b[^>]*?(?:/>|>(.*?)</(?:\w+:)?sheetData>)", re.DOTALL)
ISO_DATE_TIME = re.compile(r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?$")
CONTROL_CHARACTER = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]|_(?=x[0-9A-Fa-f]{4}_)")


def _attribute(element: str, name: str) -> str | None:
    match = re.search(rf'\s{name}="([^"]*)"', element.split(">", 1)[0])
    return match.group(1) if match else None


def _has_content(cell: str) -> bool:
    return re.search(r"<(?:\w+:)?(?:v|f|is)\b", cell) is not None


@dataclass
class SheetRows:
    """The rows of one worksheet's sheetData, cell elements kept as Excel wrote them."""

    prefix: str
    rows: dict[int, tuple[str, dict[int, str]]]  # row number -> (row start tag, column -> cell element)

    @classmethod
    def parse(cls, sheet_text: str) -> SheetRows:
        sheet_data = SHEET_DATA.search(sheet_text)
        if sheet_data is None:
            raise TableNotRefreshable("the sheet has no cell data part")
        rows: dict[int, tuple[str, dict[int, str]]] = {}
        for row in ROW_ELEMENT.finditer(sheet_data.group(2) or ""):
            number = _attribute(row.group(0), "r")
            if number is None:
                raise TableNotRefreshable("the sheet has rows without numbers")
            rows[int(number)] = (_start_tag(row.group(0)), _cells_by_column(row.group(0)))
        return cls(sheet_data.group(1), rows)

    def cell(self, row: int, column: int) -> str | None:
        return self.rows.get(row, ("", {}))[1].get(column)

    def used_cell_in(self, first_row: int, last_row: int, first_column: int, last_column: int) -> str | None:
        for row in range(first_row, last_row + 1):
            for column in range(first_column, last_column + 1):
                cell = self.cell(row, column)
                if cell is not None and _has_content(cell):
                    return f"{get_column_letter(column)}{row}"
        return None

    def put(self, row: int, column: int, cell: str | None) -> None:
        start_tag, cells = self.rows.get(row, (f'<{self.prefix}row r="{row}">', {}))
        if cell is None:
            cells.pop(column, None)
        else:
            cells[column] = cell
        self.rows[row] = (re.sub(r'\sspans="[^"]*"', "", start_tag), cells)

    def xml(self) -> str:
        return "".join(self._row_xml(number) for number in sorted(self.rows))

    def _row_xml(self, number: int) -> str:
        start_tag, cells = self.rows[number]
        if not cells and start_tag == f'<{self.prefix}row r="{number}">':
            return ""
        body = "".join(cells[column] for column in sorted(cells))
        return f"{start_tag}{body}</{self.prefix}row>" if body else start_tag[:-1] + "/>"


def _start_tag(row_element: str) -> str:
    start = row_element.split(">", 1)[0]
    return start[:-1] + ">" if start.endswith("/") else start + ">"


def _cells_by_column(row_element: str) -> dict[int, str]:
    cells: dict[int, str] = {}
    for cell in CELL_ELEMENT.finditer(row_element):
        reference = _attribute(cell.group(0), "r")
        if reference is None:
            raise TableNotRefreshable("the sheet has cells without references")
        cells[column_index_from_string(coordinate_from_string(reference)[0])] = cell.group(0)
    return cells


def excel_text(value: str) -> str:
    """Text for a cell: XML-escaped, with characters XML cannot hold written as _xHHHH_ (and a literal _xHHHH_ protected)."""
    protected = CONTROL_CHARACTER.sub(lambda match: f"_x{ord(match.group(0)):04X}_", value)
    return escape(protected)


@dataclass(frozen=True)
class ColumnFormat:
    style: str | None
    holds_numbers: bool


def cell_element(prefix: str, coordinate: str, value: CellValue, column: ColumnFormat, date_base: datetime) -> str | None:
    style = f' s="{column.style}"' if column.style is not None else ""
    tag = f"{prefix}c"
    if value is None:
        return f'<{tag} r="{coordinate}"{style}/>' if style else None
    if isinstance(value, bool):
        return f'<{tag} r="{coordinate}"{style} t="b"><{prefix}v>{int(value)}</{prefix}v></{tag}>'
    if isinstance(value, (int, float)):
        return f'<{tag} r="{coordinate}"{style}><{prefix}v>{_number_text(value)}</{prefix}v></{tag}>'
    if column.holds_numbers and ISO_DATE_TIME.match(value):
        return f'<{tag} r="{coordinate}"{style}><{prefix}v>{_number_text(date_serial(value, date_base))}</{prefix}v></{tag}>'
    if len(value) > EXCEL_CELL_TEXT_LIMIT:
        raise TableNotRefreshable(f"a value is longer than the {EXCEL_CELL_TEXT_LIMIT:,} characters a cell can hold")
    return f'<{tag} r="{coordinate}"{style} t="inlineStr"><{prefix}is><{prefix}t xml:space="preserve">{excel_text(value)}</{prefix}t></{prefix}is></{tag}>'


def _number_text(value: float) -> str:
    if isinstance(value, float) and not math.isfinite(value):
        raise TableNotRefreshable("the result holds a number Excel cannot store")
    return repr(value) if isinstance(value, float) else str(value)


def date_serial(text: str, date_base: datetime) -> float | int:
    serial = (datetime.fromisoformat(text) - date_base).total_seconds() / 86_400
    return int(serial) if serial == int(serial) else serial


# Excel's dates carry no time zone, and Power BI returns them without one.
EXCEL_1900_DATE_BASE = datetime(1899, 12, 30)  # noqa: DTZ001 (serial 1 is 1900-01-01 once Excel's 1900 leap day is counted)
EXCEL_1904_DATE_BASE = datetime(1904, 1, 1)  # noqa: DTZ001


# ---------------------------------------------------------------------------
# Refreshing tables
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class TableWrite:
    """What changes in the workbook's parts when one table is refreshed."""

    sheet_part: str
    sheet_text: str
    table_text: str
    workbook_text: str
    row_count: int


class TableRefresher:
    def __init__(self, queries: SemanticModelQueries) -> None:
        self._queries = queries

    def refresh(self, workbook: bytes) -> RefreshOutcome:
        tables = find_connected_tables(workbook)
        results: list[TableRefresh] = []
        for table in tables:
            try:
                workbook, row_count = self._refresh_table(workbook, table)
                results.append(TableRefresh(table.sheet_name, table.table_name, RefreshStatus.REFRESHED, row_count=row_count))
            except (TableNotRefreshable, QueryFailed) as reason:
                results.append(TableRefresh(table.sheet_name, table.table_name, RefreshStatus.LEFT_AS_IT_WAS, str(reason)))
        return RefreshOutcome(workbook, tuple(results), objects_left_for_excel(workbook))

    def _refresh_table(self, workbook: bytes, table: ConnectedTable) -> tuple[bytes, int]:
        if table.unsupported_layout is not None:
            raise TableNotRefreshable(table.unsupported_layout)
        return write_query_result(workbook, table, self._queries.run(table.model_id, table.query))


def write_query_result(workbook: bytes, table: QueryTablePlace, result: QueryResult) -> tuple[bytes, int]:
    """The workbook with the result in the table's rows (the table, its filter and its hidden name resized), and the row count."""
    order = column_order(table.column_names, result)
    with zipfile.ZipFile(BytesIO(workbook)) as archive:
        change = TableWriter(archive, table).write(result, order)
        replacements = {
            change.sheet_part: change.sheet_text.encode("utf-8"),
            table.table_part: change.table_text.encode("utf-8"),
            calculator.WorkbookPackage.from_archive(archive).workbook_part_path: change.workbook_text.encode("utf-8"),
        }
        return calculator.copy_archive(archive, replacements), change.row_count


def column_order(table_columns: Sequence[str], result: QueryResult) -> tuple[int, ...]:
    """For each table column, the position of the result column of the same name."""
    if not result.rows:
        return ()
    if sorted(result.column_names) != sorted(table_columns):
        raise TableNotRefreshable(f"the query now returns columns {', '.join(result.column_names)}; the table has {', '.join(table_columns)}")
    return tuple(result.column_names.index(name) for name in table_columns)


class TableWriter:
    """Puts a result into one table's rows and resizes the table, its filter and its hidden name."""

    def __init__(self, archive: zipfile.ZipFile, table: QueryTablePlace) -> None:
        self._archive = archive
        self._table = table
        self._package = calculator.WorkbookPackage.from_archive(archive)

    def write(self, result: QueryResult, order: tuple[int, ...]) -> TableWrite:
        table = self._table
        sheet_text = self._archive.read(table.sheet_part).decode("utf-8")
        rows = SheetRows.parse(sheet_text)
        new_last_row = table.header_row + max(len(result.rows), 1)
        self._check_room(rows, new_last_row)
        formats = self._column_formats(rows)
        self._put_rows(rows, result, order, formats, new_last_row)
        new_reference = f"{get_column_letter(table.first_column)}{table.header_row}:{get_column_letter(table.last_column)}{new_last_row}"
        return TableWrite(
            sheet_part=table.sheet_part,
            sheet_text=_with_dimension(_with_sheet_data(sheet_text, rows), new_last_row, table.last_column),
            table_text=self._resized_table(new_reference),
            workbook_text=self._resized_name(new_reference),
            row_count=len(result.rows),
        )

    def _check_room(self, rows: SheetRows, new_last_row: int) -> None:
        table = self._table
        if new_last_row > EXCEL_ROW_LIMIT:
            raise TableNotRefreshable(f"the result needs rows down to {new_last_row:,}, past the {EXCEL_ROW_LIMIT:,} rows a sheet has")
        if new_last_row <= table.last_row:
            return
        used = rows.used_cell_in(table.last_row + 1, new_last_row, table.first_column, table.last_column)
        if used is not None:
            raise TableNotRefreshable(f"the result needs rows down to {new_last_row}, but {table.sheet_name}!{used} is in use; nothing on the sheet is moved")
        if self._overlaps_other_parts(new_last_row):
            raise TableNotRefreshable(f"the result needs rows down to {new_last_row}, which another table or merged cells already cover")

    def _overlaps_other_parts(self, new_last_row: int) -> bool:
        table = self._table
        grown = (table.first_column, table.last_row + 1, table.last_column, new_last_row)
        sheet_text = self._archive.read(table.sheet_part).decode("utf-8")
        merged = re.findall(r'<(?:\w+:)?mergeCell\b[^>]*\bref="([^"]+)"', sheet_text)
        others = [
            ElementTree.fromstring(self._archive.read(part)).get("ref", "")
            for part in _related_parts(self._archive, table.sheet_part, "/table")
            if part != table.table_part
        ]
        return any(_ranges_overlap(grown, range_boundaries(reference)) for reference in [*merged, *others] if reference)

    def _column_formats(self, rows: SheetRows) -> dict[int, ColumnFormat]:
        """Each column's style and kind, from its first data cell as Excel left it."""
        table = self._table
        formats: dict[int, ColumnFormat] = {}
        for column in range(table.first_column, table.last_column + 1):
            cell = rows.cell(table.header_row + 1, column) or ""
            kind = _attribute(cell, "t")
            holds_numbers = "<" in cell and re.search(r"<(?:\w+:)?v>", cell) is not None and kind in (None, "n")
            formats[column] = ColumnFormat(_attribute(cell, "s"), holds_numbers)
        return formats

    def _put_rows(self, rows: SheetRows, result: QueryResult, order: tuple[int, ...], formats: Mapping[int, ColumnFormat], new_last_row: int) -> None:
        table = self._table
        date_base = EXCEL_1904_DATE_BASE if self._package.uses_1904_date_system else EXCEL_1900_DATE_BASE
        for row in range(table.header_row + 1, max(table.last_row, new_last_row) + 1):
            values = self._values_for(result, order, row - table.header_row - 1)
            for offset, column in enumerate(range(table.first_column, table.last_column + 1)):
                value = values[offset] if row <= new_last_row and values else None
                coordinate = f"{get_column_letter(column)}{row}"
                cell = cell_element(rows.prefix, coordinate, value, formats[column], date_base) if row <= new_last_row else None
                rows.put(row, column, cell)

    @staticmethod
    def _values_for(result: QueryResult, order: tuple[int, ...], index: int) -> tuple[CellValue, ...]:
        if index >= len(result.rows):
            return ()
        return tuple(result.rows[index][position] for position in order)

    def _resized_table(self, new_reference: str) -> str:
        table = self._table
        text = self._archive.read(table.table_part).decode("utf-8")
        old_data = _data_reference(table.reference)
        text = text.replace(f'ref="{table.reference}"', f'ref="{new_reference}"')
        return text.replace(f'ref="{old_data}"', f'ref="{_data_reference(new_reference)}"')

    def _resized_name(self, new_reference: str) -> str:
        table = self._table
        text = self._archive.read(self._package.workbook_part_path).decode("utf-8")
        first, last = new_reference.split(":")
        target = f"{_quoted_sheet(table.sheet_name)}!{_absolute(first)}:{_absolute(last)}"
        name = re.compile(
            rf'(<(?:\w+:)?definedName\b(?=[^>]*\bname="{re.escape(table.query_table_name)}")(?=[^>]*\blocalSheetId="{table.sheet_index}")[^>]*>)[^<]*(</(?:\w+:)?definedName>)'
        )
        return name.sub(lambda match: f"{match.group(1)}{escape(target)}{match.group(2)}", text, count=1)


def _ranges_overlap(first: tuple[int, int, int, int], second: tuple[int | None, ...]) -> bool:
    left, top, right, bottom = (value or 0 for value in second)
    return not (right < first[0] or left > first[2] or bottom < first[1] or top > first[3])


def _data_reference(reference: str) -> str:
    first_column, header_row, last_column, last_row = bounds_of(reference)
    return f"{get_column_letter(first_column)}{header_row + 1}:{get_column_letter(last_column)}{last_row}"


def _absolute(coordinate: str) -> str:
    column, row = coordinate_from_string(coordinate)
    return f"${column}${row}"


def _quoted_sheet(name: str) -> str:
    return "'" + name.replace("'", "''") + "'"


def _with_sheet_data(sheet_text: str, rows: SheetRows) -> str:
    def rebuilt(match: re.Match[str]) -> str:
        return f"<{rows.prefix}sheetData>{rows.xml()}</{rows.prefix}sheetData>"

    return SHEET_DATA.sub(rebuilt, sheet_text, count=1)


def _with_dimension(sheet_text: str, last_row: int, last_column: int) -> str:
    """Widens the sheet's recorded used range when the table now reaches past it."""
    dimension = re.search(r'(<(?:\w+:)?dimension\b[^>]*\bref=")([^"]+)(")', sheet_text)
    if dimension is None:
        return sheet_text
    first_column, first_row, old_last_column, old_last_row = (value or 1 for value in range_boundaries(dimension.group(2)))
    widened = f"{get_column_letter(first_column)}{first_row}:{get_column_letter(max(old_last_column, last_column))}{max(old_last_row, last_row)}"
    return sheet_text[: dimension.start(2)] + widened + sheet_text[dimension.end(2) :]


# ---------------------------------------------------------------------------
# The whole run: refresh, then calculate, far end of the chain first
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class WorkbookRunReport:
    path: Path
    tables: tuple[TableRefresh, ...]
    left_for_excel: tuple[str, ...]
    calculation: calculator.RecalculationReport
    source_name: str = "Power BI"

    def to_json(self) -> dict[str, object]:
        return {
            "workbook": str(self.path),
            f"{self.source_name.lower().replace(' ', '_')}_tables": [table.to_json() for table in self.tables],
            "left_for_excel": list(self.left_for_excel),
            "calculation": self.calculation.to_json(),
        }


class RefreshAndCalculateRun:
    def __init__(self, refresher: WorkbookRefresher, recalculator: calculator.WorkbookRecalculator) -> None:
        self._refresher = refresher
        self._recalculator = recalculator

    def refresh_and_calculate(self, input_path: Path, output_path: Path) -> list[WorkbookRunReport]:
        """Linked workbooks are refreshed, calculated and saved in place, far end first; then the root goes to output_path."""
        chain = self._recalculator.discover_chain(input_path)
        reports = [self._refresh_in_place(path) for path in chain.upstream_paths_ends_first]
        reports.append(self._refresh_root(input_path, output_path))
        return reports

    def _refresh_in_place(self, path: Path) -> WorkbookRunReport:
        outcome = self._refresher.refresh(path.read_bytes())
        if outcome.workbook != path.read_bytes():
            replace_file(path, outcome.workbook)
        return WorkbookRunReport(path, outcome.tables, outcome.left_for_excel, self._recalculator.recalculate(path, path), outcome.source_name)

    def _refresh_root(self, input_path: Path, output_path: Path) -> WorkbookRunReport:
        outcome = self._refresher.refresh(input_path.read_bytes())
        if outcome.workbook == input_path.read_bytes():
            return WorkbookRunReport(input_path, outcome.tables, outcome.left_for_excel, self._recalculator.recalculate(input_path, output_path), outcome.source_name)
        refreshed = sibling_working_copy(input_path, outcome.workbook)  # beside the input, so its links resolve as they did
        try:
            calculation = self._recalculator.recalculate(refreshed, output_path)
        finally:
            refreshed.unlink(missing_ok=True)
        return WorkbookRunReport(input_path, outcome.tables, outcome.left_for_excel, replace(calculation, input_path=str(input_path)), outcome.source_name)


def replace_file(path: Path, content: bytes) -> None:
    """Write beside the file, then swap, so a failure never leaves half a workbook."""
    handle, temporary = tempfile.mkstemp(prefix=f".{path.stem}.", suffix=path.suffix, dir=path.parent)
    with os.fdopen(handle, "wb") as file:
        file.write(content)
    os.replace(temporary, path)


def sibling_working_copy(path: Path, content: bytes) -> Path:
    handle, temporary = tempfile.mkstemp(prefix=f".{path.stem}.refreshed.", suffix=path.suffix, dir=path.parent)
    with os.fdopen(handle, "wb") as file:
        file.write(content)
    return Path(temporary)


def build_default_run(
    queries: SemanticModelQueries,
    search_folders: tuple[Path, ...] = (),
    maximum_linked_workbooks: int = calculator.DEFAULT_MAXIMUM_LINKED_WORKBOOKS,
    maximum_unpacked_megabytes: float = calculator.DEFAULT_MAXIMUM_UNPACKED_MEGABYTES,
) -> RefreshAndCalculateRun:
    recalculator = calculator.build_default_recalculator(search_folders, maximum_linked_workbooks, maximum_unpacked_megabytes)
    return RefreshAndCalculateRun(TableRefresher(queries), recalculator)


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------


def parse_arguments(arguments: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Refresh Power BI connected tables in a workbook and the workbooks it links to, then calculate.")
    parser.add_argument("input", type=Path, help="workbook to read (.xlsx or .xlsm)")
    parser.add_argument("output", type=Path, help="where to write the refreshed and calculated workbook (may equal input)")
    parser.add_argument("--tenant-id", required=True, help="the directory (tenant) of the app registration")
    parser.add_argument("--client-id", required=True, help="the app registration that trusts the managed identity")
    parser.add_argument("--managed-identity-client-id", help="a user-assigned managed identity's client id; leave out for the system-assigned one")
    parser.add_argument("--report", type=Path, help="also write the report to this JSON file")
    parser.add_argument("--search-folder", type=Path, action="append", default=[], help="folder to look in for linked workbooks by file name (repeatable)")
    parser.add_argument("--maximum-linked-workbooks", type=int, default=calculator.DEFAULT_MAXIMUM_LINKED_WORKBOOKS)
    parser.add_argument("--maximum-unpacked-megabytes", type=float, default=calculator.DEFAULT_MAXIMUM_UNPACKED_MEGABYTES)
    return parser.parse_args(arguments)


def print_run_summary(report: WorkbookRunReport) -> None:
    print(f"{report.path.name}:")
    for table in report.tables:
        detail = f"{table.row_count} rows" if table.status is RefreshStatus.REFRESHED else table.reason
        print(f"  {report.source_name} table {table.sheet_name}!{table.table_name}: {table.status.value} ({detail})")
    for item in report.left_for_excel:
        print(f"  left for Excel to refresh on open: {item}")
    calculator.print_summary(report.calculation)


def main(arguments: list[str]) -> int:
    options = parse_arguments(arguments)
    queries = PowerBIExecuteQueries(managed_identity_token_source(options.tenant_id, options.client_id, options.managed_identity_client_id))
    run = build_default_run(queries, tuple(options.search_folder), options.maximum_linked_workbooks, options.maximum_unpacked_megabytes)
    try:
        reports = run.refresh_and_calculate(options.input, options.output)
    except calculator.UNREADABLE_WORKBOOK_ERRORS as error:
        print(f"cannot refresh {options.input}: {type(error).__name__}: {error}", file=sys.stderr)
        return calculator.EXIT_CODE_UNREADABLE_WORKBOOK
    for report in reports:
        print_run_summary(report)
    if options.report:
        options.report.write_text(json.dumps([report.to_json() for report in reports], indent=2), encoding="utf-8")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
