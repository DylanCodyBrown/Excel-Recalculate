"""The workbook scripts as tools: a file in as base64, the refreshed and calculated workbook out as base64.

One catalog serves every channel: the Model Context Protocol tools and the custom connector's actions in
function_app.py, and any automation that calls WorkbookTools.run directly. Each tool takes a JSON object of
arguments and gives back a JSON object.

Workbook tools take:
    workbook_base64   the workbook (.xlsx or .xlsm), base64
    file_name         its name, which the report uses and the result keeps (default workbook.xlsx)
    linked_workbooks  workbooks its formulas link to: [{"file_name": ..., "workbook_base64": ...}]

and return workbook_base64, file_name, content_type and report. A linked workbook that was not sent is asked
of the LinkedWorkbookFetcher by the location the link stores (a file share helper fills this seam). A link
is matched by its file name only: nothing is read from this server's own disk.

Settings come from the environment: TRINO_HOST, TRINO_PORT, TRINO_USER, TRINO_HTTP_SCHEME, TRINO_PASSWORD
(read when connecting), POWER_BI_TENANT_ID, POWER_BI_CLIENT_ID, MANAGED_IDENTITY_CLIENT_ID,
DUCKDB_MEMORY_LIMIT, MAXIMUM_UNPACKED_MEGABYTES and MAXIMUM_LINKED_WORKBOOKS.
"""

from __future__ import annotations

import base64
import binascii
import json
import re
import shutil
import tempfile
from collections.abc import Callable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path, PureWindowsPath
from typing import Protocol

import check_workbook_compatibility as compatibility
import convert_power_query_to_trino as converter
import extract_power_query as extractor
import recalculate_workbook as calculator
import refresh_power_bi_tables as shared
import refresh_trino_power_query as power_query

# ---------------------------------------------------------------------------
# What can go wrong, by whose doing
# ---------------------------------------------------------------------------


class ToolInputError(ValueError):
    """The caller's arguments are wrong; the message says which one and why."""


class UnknownTool(LookupError):
    """No tool has that name."""


class WorkbookNotProcessed(ValueError):
    """The file was received but cannot be read as what the tool needs."""


class ServiceNotConfigured(RuntimeError):
    """A setting the tool needs is missing or wrong; the message names it."""


# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class ToolSettings:
    trino_host: str | None = None
    trino_port: int = 443
    trino_user: str | None = None
    trino_http_scheme: str = "https"
    power_bi_tenant_id: str | None = None
    power_bi_client_id: str | None = None
    managed_identity_client_id: str | None = None
    duckdb_memory_limit: str = power_query.DEFAULT_DUCKDB_MEMORY_LIMIT
    maximum_unpacked_megabytes: float = calculator.DEFAULT_MAXIMUM_UNPACKED_MEGABYTES
    maximum_linked_workbooks: int = calculator.DEFAULT_MAXIMUM_LINKED_WORKBOOKS

    @classmethod
    def from_environment(cls, environment: Mapping[str, str]) -> ToolSettings:
        setting = EnvironmentSettings(environment)
        return cls(
            trino_host=setting.text("TRINO_HOST"),
            trino_port=setting.whole_number("TRINO_PORT", 443),
            trino_user=setting.text("TRINO_USER"),
            trino_http_scheme=setting.text("TRINO_HTTP_SCHEME") or "https",
            power_bi_tenant_id=setting.text("POWER_BI_TENANT_ID"),
            power_bi_client_id=setting.text("POWER_BI_CLIENT_ID"),
            managed_identity_client_id=setting.text("MANAGED_IDENTITY_CLIENT_ID"),
            duckdb_memory_limit=setting.text("DUCKDB_MEMORY_LIMIT") or power_query.DEFAULT_DUCKDB_MEMORY_LIMIT,
            maximum_unpacked_megabytes=setting.number("MAXIMUM_UNPACKED_MEGABYTES", calculator.DEFAULT_MAXIMUM_UNPACKED_MEGABYTES),
            maximum_linked_workbooks=setting.whole_number("MAXIMUM_LINKED_WORKBOOKS", calculator.DEFAULT_MAXIMUM_LINKED_WORKBOOKS),
        )


class EnvironmentSettings:
    def __init__(self, environment: Mapping[str, str]) -> None:
        self._environment = environment

    def text(self, name: str) -> str | None:
        return self._environment.get(name, "").strip() or None

    def whole_number(self, name: str, default: int) -> int:
        return int(self._parsed(name, default, int))

    def number(self, name: str, default: float) -> float:
        return float(self._parsed(name, default, float))

    def _parsed(self, name: str, default: float, parse: Callable[[str], float]) -> float:
        value = self.text(name)
        if value is None:
            return default
        try:
            return parse(value)
        except ValueError:
            raise ServiceNotConfigured(f"the setting {name} must be a number, not {value!r}") from None


# ---------------------------------------------------------------------------
# The servers a tool may need
# ---------------------------------------------------------------------------


class ServiceConnections(Protocol):
    def trino(self) -> converter.TrinoClient: ...

    def power_bi_queries(self) -> shared.SemanticModelQueries: ...

    def power_bi_models(self) -> power_query.PowerBIModels: ...


POWER_BI_NOT_CONFIGURED = "no Power BI sign-in is configured: set POWER_BI_TENANT_ID and POWER_BI_CLIENT_ID"


class PowerBIQueriesNotConfigured:
    def run(self, model_id: str, query: str) -> shared.QueryResult:
        raise shared.QueryFailed(POWER_BI_NOT_CONFIGURED)


class PowerBIModelsNotConfigured:
    def run(self, workspace: str, model: str, query: str) -> shared.QueryResult:
        raise shared.QueryFailed(POWER_BI_NOT_CONFIGURED)


class ConnectionsFromSettings:
    def __init__(self, settings: ToolSettings) -> None:
        self._settings = settings

    def trino(self) -> converter.TrinoClient:
        settings = self._settings
        if not (settings.trino_host and settings.trino_user):
            raise ServiceNotConfigured("Trino is not configured: set TRINO_HOST and TRINO_USER (and TRINO_PASSWORD when the server asks for one)")
        return converter.trino_package_client(settings.trino_host, settings.trino_port, settings.trino_user, settings.trino_http_scheme)

    def power_bi_queries(self) -> shared.SemanticModelQueries:
        token_source = self._power_bi_token_source()
        return PowerBIQueriesNotConfigured() if token_source is None else shared.PowerBIExecuteQueries(token_source)

    def power_bi_models(self) -> power_query.PowerBIModels:
        token_source = self._power_bi_token_source()
        return PowerBIModelsNotConfigured() if token_source is None else power_query.PowerBIModelsByName(token_source)

    def _power_bi_token_source(self) -> Callable[[], str] | None:
        settings = self._settings
        if not (settings.power_bi_tenant_id and settings.power_bi_client_id):
            return None
        return shared.managed_identity_token_source(settings.power_bi_tenant_id, settings.power_bi_client_id, settings.managed_identity_client_id)


class TrinoWhenConfigured:
    """Connects on the first query, so a workbook with no Trino source refreshes without Trino configured; a
    query that needs it then fails with the setting to add, and its table is left as it was."""

    def __init__(self, connections: ServiceConnections) -> None:
        self._connections = connections
        self._client: converter.TrinoClient | None = None

    def run(self, connection: str, sql: str) -> converter.QueryResult:
        return self._connected().run(connection, sql)

    def _connected(self) -> converter.TrinoClient:
        if self._client is None:
            try:
                self._client = self._connections.trino()
            except ServiceNotConfigured as error:
                raise shared.QueryFailed(str(error)) from None
        return self._client


# ---------------------------------------------------------------------------
# Linked workbooks that were not sent
# ---------------------------------------------------------------------------


class LinkedWorkbookFetcher(Protocol):
    """Fetches a linked workbook that was not sent. link_target is the location exactly as the linking workbook
    stores it (often a share path such as \\\\server\\share\\Book.xlsx, or a file: or https: address). Returns
    the workbook's bytes, or None when it is not there."""

    def fetch(self, link_target: str) -> bytes | None: ...


class NoLinkedWorkbookFetcher:
    def fetch(self, link_target: str) -> bytes | None:
        return None


# ---------------------------------------------------------------------------
# Base64 and file names
# ---------------------------------------------------------------------------

DATA_URL_PREFIX = re.compile(r"^data:[^,]*;base64,", re.IGNORECASE)
WORKBOOK_CONTENT_TYPES = {
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".xlsm": "application/vnd.ms-excel.sheet.macroEnabled.12",
}
DEFAULT_WORKBOOK_FILE_NAME = "workbook.xlsx"


def decoded_base64(value: object, argument_name: str) -> bytes:
    """Strict base64; line breaks and a data: prefix (as some flows send) are allowed."""
    if not isinstance(value, str):
        raise ToolInputError(f"{argument_name} must be text (base64)")
    text = "".join(DATA_URL_PREFIX.sub("", value.strip(), count=1).split())
    try:
        return base64.b64decode(text, validate=True)
    except (binascii.Error, ValueError):
        raise ToolInputError(f"{argument_name} is not base64") from None


def encoded_base64(content: bytes) -> str:
    return base64.b64encode(content).decode("ascii")


def last_part_of(name: str) -> str:
    """The file name alone, whether the path uses / or \\, so a name can never place a file elsewhere."""
    return PureWindowsPath(name.strip()).name


def plain_file_name(value: object, argument_name: str) -> str:
    if not isinstance(value, str):
        raise ToolInputError(f"{argument_name} must be text")
    name = last_part_of(value)
    if not name or any(ord(character) < 32 for character in name):
        raise ToolInputError(f"{argument_name} {value!r} is not a file name")
    return name


def workbook_file_name(value: object, argument_name: str = "file_name") -> str:
    if value is None or value == "":
        return DEFAULT_WORKBOOK_FILE_NAME
    name = plain_file_name(value, argument_name)
    if Path(name).suffix.lower() not in WORKBOOK_CONTENT_TYPES:
        raise ToolInputError(f"{argument_name} {name!r} must end with {' or '.join(WORKBOOK_CONTENT_TYPES)}")
    return name


# ---------------------------------------------------------------------------
# Arguments
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class NamedWorkbook:
    file_name: str
    content: bytes


class ToolArguments:
    def __init__(self, values: object) -> None:
        if not isinstance(values, Mapping):
            raise ToolInputError("the arguments must be a JSON object")
        self._values: Mapping[str, object] = values

    def given(self, name: str) -> bool:
        return self._values.get(name) not in (None, "")

    def optional(self, name: str) -> object:
        return self._values.get(name)

    def required(self, name: str) -> object:
        if not self.given(name):
            raise ToolInputError(f"{name} is required")
        return self._values[name]

    def optional_text(self, name: str) -> str | None:
        value = self.optional(name)
        if value in (None, ""):
            return None
        if not isinstance(value, str):
            raise ToolInputError(f"{name} must be text")
        return value

    def workbook(self) -> NamedWorkbook:
        return NamedWorkbook(workbook_file_name(self.optional("file_name")), decoded_base64(self.required("workbook_base64"), "workbook_base64"))

    def linked_workbooks(self) -> tuple[NamedWorkbook, ...]:
        return tuple(linked_workbook(item, f"linked_workbooks[{index}]") for index, item in enumerate(self._linked_items()))

    def _linked_items(self) -> list[object]:
        value = self.optional("linked_workbooks")
        if value in (None, ""):
            return []
        if isinstance(value, str) and value.lstrip().startswith("["):
            value = json.loads(value)  # some agents send an array as its JSON text
        if not isinstance(value, list):
            raise ToolInputError("linked_workbooks must be a list of {file_name, workbook_base64}")
        return value


def linked_workbook(item: object, place: str) -> NamedWorkbook:
    if not isinstance(item, Mapping):
        raise ToolInputError(f"{place} must be an object with file_name and workbook_base64")
    for name in ("file_name", "workbook_base64"):
        if item.get(name) in (None, ""):
            raise ToolInputError(f"{place}.{name} is required")
    return NamedWorkbook(workbook_file_name(item["file_name"], f"{place}.file_name"), decoded_base64(item["workbook_base64"], f"{place}.workbook_base64"))


# ---------------------------------------------------------------------------
# Staging: the workbooks sent and fetched, in a private folder for one call
# ---------------------------------------------------------------------------


class Staging:
    def __init__(self, folder: Path, root_file_name: str) -> None:
        self.folder = folder
        self.workbooks_folder = folder / "workbooks"
        self.root_path = self.workbooks_folder / root_file_name
        self.output_path = folder / "output" / root_file_name
        self.workbooks_folder.mkdir()
        self.output_path.parent.mkdir()

    def place(self, workbooks: Sequence[NamedWorkbook]) -> None:
        for workbook in workbooks:
            path = self.workbooks_folder / workbook.file_name
            if path.exists():
                raise ToolInputError(f"{workbook.file_name} is sent twice: each workbook's file name must be different")
            path.write_bytes(workbook.content)

    def fetch_missing_links(self, fetcher: LinkedWorkbookFetcher, maximum_linked_workbooks: int) -> None:
        """Breadth first from the root, so a fetched workbook's own links are fetched too, up to the limit."""
        waiting = [self.root_path]
        while waiting:
            for target in link_targets(waiting.pop(0).read_bytes()):
                fetched = self._fetch(target, fetcher, maximum_linked_workbooks)
                if fetched is not None:
                    waiting.append(fetched)

    def _fetch(self, target: str, fetcher: LinkedWorkbookFetcher, maximum_linked_workbooks: int) -> Path | None:
        name = link_file_name(target)
        if name is None or (self.workbooks_folder / name).exists() or self._linked_count() >= maximum_linked_workbooks:
            return None
        content = fetcher.fetch(target)
        if content is None:
            return None
        path = self.workbooks_folder / name
        path.write_bytes(content)
        return path

    def _linked_count(self) -> int:
        return sum(1 for _ in self.workbooks_folder.iterdir()) - 1

    def without_folder(self, value: object) -> object:
        """The report as the caller knows the files: by name, without this call's private folder."""
        if isinstance(value, str):
            for prefix in (f"{self.workbooks_folder}/", f"{self.output_path.parent}/", f"{self.folder}/"):
                value = value.replace(prefix, "")
            return value
        if isinstance(value, Mapping):
            return {key: self.without_folder(item) for key, item in value.items()}
        if isinstance(value, list | tuple):
            return [self.without_folder(item) for item in value]
        return value

    def workbook_result(self, report: object) -> dict[str, object]:
        name = self.root_path.name
        return {
            "file_name": name,
            "content_type": WORKBOOK_CONTENT_TYPES[Path(name).suffix.lower()],
            "workbook_base64": encoded_base64(self.output_path.read_bytes()),
            "report": self.without_folder(report),
        }


def link_targets(workbook: bytes) -> tuple[str, ...]:
    """Where the workbook's links point, as stored; none when it cannot be read (the calculation reports that)."""
    try:
        return tuple(link.target for link in calculator.WorkbookPackage.from_bytes(workbook).external_links)
    except calculator.UNREADABLE_WORKBOOK_ERRORS:
        return ()


def link_file_name(target: str) -> str | None:
    """The file name a link is matched by, as the calculator matches it; None for anything not a workbook."""
    name = last_part_of(calculator.clean_link_target(target))
    return name if name and Path(name).suffix.lower() in calculator.WORKBOOK_FILE_SUFFIXES else None


@contextmanager
def staged(root: NamedWorkbook, linked: Sequence[NamedWorkbook], fetcher: LinkedWorkbookFetcher, maximum_linked_workbooks: int) -> Iterator[Staging]:
    folder = Path(tempfile.mkdtemp(prefix="workbook-tools-")).resolve()
    try:
        staging = Staging(folder, root.file_name)
        staging.place((root, *linked))
        staging.fetch_missing_links(fetcher, maximum_linked_workbooks)
        yield staging
    finally:
        shutil.rmtree(folder, ignore_errors=True)


@contextmanager
def readable(file_name: str) -> Iterator[None]:
    """A workbook that cannot be read is the caller's file, not this service, failing."""
    try:
        yield
    except calculator.UNREADABLE_WORKBOOK_ERRORS as error:
        raise WorkbookNotProcessed(f"{file_name} cannot be read: {type(error).__name__}: {error}") from error


# ---------------------------------------------------------------------------
# Refreshing from more than one source
# ---------------------------------------------------------------------------


class RefreshersInTurn:
    """Each refresher gets the workbook the one before it wrote; every table each refreshed is kept."""

    def __init__(self, refreshers: Sequence[shared.WorkbookRefresher]) -> None:
        self._refreshers = refreshers

    def refresh(self, workbook: bytes) -> shared.RefreshOutcome:
        tables: list[shared.TableRefresh] = []
        left_for_excel: list[str] = []
        source_names: list[str] = []
        for refresher in self._refreshers:
            outcome = refresher.refresh(workbook)
            workbook = outcome.workbook
            tables.extend(outcome.tables)
            left_for_excel.extend(outcome.left_for_excel)
            source_names.append(outcome.source_name)
        return shared.RefreshOutcome(workbook, tuple(tables), tuple(left_for_excel), " and ".join(source_names))


# ---------------------------------------------------------------------------
# Power Query text
# ---------------------------------------------------------------------------

PLAIN_QUERY_NAME = re.compile(r"[A-Za-z_][A-Za-z0-9_.]*")


def section_text(extracted: extractor.ExtractedPowerQuery) -> str:
    """The file's section as kept; for queries kept only in a Power BI data model, one section made of them."""
    if extracted.section is not None:
        return extracted.section
    members = (f"shared {quoted_query_name(query.name)} = {query.expression};" for query in extracted.queries)
    return "\r\n\r\n".join(("section Section1;", *members))


def quoted_query_name(name: str) -> str:
    return name if PLAIN_QUERY_NAME.fullmatch(name) else '#"' + name.replace('"', '""') + '"'


def conversion_json(conversion: converter.Conversion) -> dict[str, object]:
    return {
        "queries": [{"name": query.name, "sql": query.sql, "columns": list(query.columns), "connection": query.connection} for query in conversion.queries],
        "left_untouched": [{"name": left.name, "reason": left.reason} for left in conversion.left_untouched],
    }


# ---------------------------------------------------------------------------
# The catalog
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class ToolProperty:
    name: str
    kind: str  # string, number, integer, boolean or object, as the Model Context Protocol extension names them
    description: str
    required: bool = False
    is_array: bool = False

    def to_mcp(self) -> dict[str, object]:
        return {"propertyName": self.name, "propertyType": self.kind, "description": self.description, "isRequired": self.required, "isArray": self.is_array}


@dataclass(frozen=True)
class Tool:
    name: str
    description: str
    properties: tuple[ToolProperty, ...]
    run: Callable[[ToolArguments], dict[str, object]]
    returns_workbook: bool

    def mcp_tool_properties(self) -> str:
        return json.dumps([tool_property.to_mcp() for tool_property in self.properties])


WORKBOOK_PROPERTIES = (
    ToolProperty("workbook_base64", "string", "The workbook (.xlsx or .xlsm) as base64.", required=True),
    ToolProperty("file_name", "string", "The workbook's file name, such as Sales.xlsx; the result keeps it. Default workbook.xlsx."),
    ToolProperty(
        "linked_workbooks",
        "object",
        "Workbooks its formulas link to, each {file_name, workbook_base64}; a link is matched by file name. Ones not sent are fetched when the service can.",
        is_array=True,
    ),
)
FILE_PROPERTIES = (
    ToolProperty("file_base64", "string", "The Excel workbook (.xlsx, .xlsm) or Power BI file (.pbix, .pbit) as base64.", required=True),
    ToolProperty("file_name", "string", "The file's name; its ending says what kind of file it is.", required=True),
)
CONVERT_PROPERTIES = (
    ToolProperty("m_code", "string", "Power Query (M) code: a whole section, or one query's let expression. Send this or file_base64."),
    ToolProperty("file_base64", "string", "An Excel workbook or Power BI file whose Power Query to convert, as base64. Send this or m_code."),
    ToolProperty("file_name", "string", "The file's name, needed with file_base64."),
    ToolProperty("query_name", "string", "The name to give m_code when it is one query's expression rather than a section. Default Query."),
)

WORKBOOK_RESULT_NOTE = " Returns workbook_base64 (formulas kept, values cached), file_name, content_type and a report."


class WorkbookTools:
    def __init__(self, settings: ToolSettings, connections: ServiceConnections, fetcher: LinkedWorkbookFetcher) -> None:
        self._settings = settings
        self._connections = connections
        self._fetcher = fetcher
        self.catalog = self._catalog()

    def tool(self, name: str) -> Tool:
        found = next((tool for tool in self.catalog if tool.name == name), None)
        if found is None:
            raise UnknownTool(f"there is no tool named {name}; the tools are {', '.join(tool.name for tool in self.catalog)}")
        return found

    def run(self, name: str, arguments: object) -> dict[str, object]:
        tool = self.tool(name)
        return tool.run(ToolArguments(arguments))

    def _catalog(self) -> tuple[Tool, ...]:
        return (
            Tool(
                "recalculate_workbook",
                "Calculate every formula in an Excel workbook and save the results as cached values, without Excel." + WORKBOOK_RESULT_NOTE,
                WORKBOOK_PROPERTIES,
                self._recalculate,
                returns_workbook=True,
            ),
            Tool(
                "refresh_power_bi_tables",
                "Refresh the workbook's tables connected to Power BI semantic models, then calculate every formula." + WORKBOOK_RESULT_NOTE,
                WORKBOOK_PROPERTIES,
                lambda arguments: self._refresh(arguments, self._power_bi_refresher()),
                returns_workbook=True,
            ),
            Tool(
                "refresh_power_query_tables",
                "Refresh the workbook's Power Query tables (ODBC sources read from Trino, Power BI sources from Power BI), then calculate every formula."
                + WORKBOOK_RESULT_NOTE,
                WORKBOOK_PROPERTIES,
                lambda arguments: self._refresh(arguments, self._power_query_refresher()),
                returns_workbook=True,
            ),
            Tool(
                "refresh_and_recalculate_workbook",
                "Refresh every table the service can (Power Query, then Power BI connected tables), then calculate every formula." + WORKBOOK_RESULT_NOTE,
                WORKBOOK_PROPERTIES,
                lambda arguments: self._refresh(arguments, RefreshersInTurn((self._power_query_refresher(), self._power_bi_refresher()))),
                returns_workbook=True,
            ),
            Tool(
                "check_workbook_compatibility",
                "Check, without changing it, whether a workbook and the workbooks it links to can be refreshed and calculated here. Returns ready and each finding.",
                WORKBOOK_PROPERTIES,
                self._check,
                returns_workbook=False,
            ),
            Tool(
                "convert_power_query_to_trino",
                "Convert Power Query (M) code, sent as text or read from a workbook or Power BI file, to Trino SQL. Returns each query's SQL and columns, "
                "and each query left untouched with the reason.",
                CONVERT_PROPERTIES,
                self._convert,
                returns_workbook=False,
            ),
            Tool(
                "extract_power_query",
                "Extract the Power Query (M) code from an Excel workbook or Power BI file, without changing it. Returns the section and each query.",
                FILE_PROPERTIES,
                self._extract,
                returns_workbook=False,
            ),
        )

    # --- the tools ---

    def _recalculate(self, arguments: ToolArguments) -> dict[str, object]:
        with self._staged(arguments) as staging, readable(staging.root_path.name):
            report = self._recalculator(staging).recalculate(staging.root_path, staging.output_path)
            return staging.workbook_result(report.to_json())

    def _refresh(self, arguments: ToolArguments, refresher: shared.WorkbookRefresher) -> dict[str, object]:
        with self._staged(arguments) as staging, readable(staging.root_path.name):
            run = shared.RefreshAndCalculateRun(refresher, self._recalculator(staging))
            reports = run.refresh_and_calculate(staging.root_path, staging.output_path)
            return staging.workbook_result([report.to_json() for report in reports])

    def _check(self, arguments: ToolArguments) -> dict[str, object]:
        with self._staged(arguments) as staging, readable(staging.root_path.name):
            checker = compatibility.CompatibilityChecker(
                (staging.workbooks_folder,), self._settings.maximum_linked_workbooks, self._settings.maximum_unpacked_megabytes, self._trino_if_configured(), False
            )
            reports = checker.check(staging.root_path)
            workbooks = [staging.without_folder(report.to_json()) for report in reports]
            return {"ready": all(report.ready for report in reports), "workbooks": workbooks}

    def _convert(self, arguments: ToolArguments) -> dict[str, object]:
        if arguments.given("m_code") == arguments.given("file_base64"):
            raise ToolInputError("send m_code or file_base64 (with file_name), not both and not neither")
        text = arguments.optional_text("m_code") or section_text(self._extracted(arguments))
        return conversion_json(converter.convert(text, self._connections.trino(), arguments.optional_text("query_name") or "Query"))

    def _extract(self, arguments: ToolArguments) -> dict[str, object]:
        return self._extracted(arguments).to_json()

    # --- what the tools share ---

    @contextmanager
    def _staged(self, arguments: ToolArguments) -> Iterator[Staging]:
        root = arguments.workbook()
        with staged(root, arguments.linked_workbooks(), self._fetcher, self._settings.maximum_linked_workbooks) as staging:
            yield staging

    def _recalculator(self, staging: Staging) -> calculator.WorkbookRecalculator:
        settings = self._settings
        return calculator.build_default_recalculator(
            (staging.workbooks_folder,), settings.maximum_linked_workbooks, settings.maximum_unpacked_megabytes, follow_stored_locations=False
        )

    def _power_bi_refresher(self) -> shared.WorkbookRefresher:
        return shared.TableRefresher(self._connections.power_bi_queries())

    def _power_query_refresher(self) -> shared.WorkbookRefresher:
        return power_query.PowerQueryRefresher(TrinoWhenConfigured(self._connections), self._connections.power_bi_models(), self._settings.duckdb_memory_limit)

    def _trino_if_configured(self) -> converter.TrinoClient | None:
        try:
            return self._connections.trino()
        except ServiceNotConfigured:
            return None

    def _extracted(self, arguments: ToolArguments) -> extractor.ExtractedPowerQuery:
        file_name = plain_file_name(arguments.required("file_name"), "file_name")
        content = decoded_base64(arguments.required("file_base64"), "file_base64")
        try:
            return extractor.extract_power_query(content, file_name)
        except extractor.NotAPowerQueryFile as error:
            raise WorkbookNotProcessed(str(error)) from error


def default_tools(environment: Mapping[str, str], fetcher: LinkedWorkbookFetcher | None = None) -> WorkbookTools:
    """The tools as a deployment runs them: settings and servers from the environment."""
    settings = ToolSettings.from_environment(environment)
    return WorkbookTools(settings, ConnectionsFromSettings(settings), fetcher or NoLinkedWorkbookFetcher())
