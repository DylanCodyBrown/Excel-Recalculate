#!/usr/bin/env python3
"""Check whether a workbook, and every workbook it links to, can be refreshed and calculated.

This reads the workbooks and runs nothing: no formula is calculated, no query is
sent anywhere (unless --trino-host is given), nothing is written. It applies the
same rules as the scripts it checks for:

  recalculate_workbook.py         formulas: functions verified against Excel, links,
                                  names, the engine's parser, the size limit
  refresh_trino_power_query.py    Power Query tables: sources (ODBC read as Trino,
                                  Power BI semantic models), each query's steps,
                                  where each query runs, the table's layout
  refresh_power_bi_tables.py      Power BI connected tables, and what is left for Excel

    python check_workbook_compatibility.py INPUT.xlsx [--json] [--trino-host ... --trino-user ...]

Each finding is one of:
  blocks   that part is left as it was: the table is not refreshed, or the
           formulas (and every formula that depends on them) are not calculated
  warning  it works, but slower or not completely (for example, a query that runs
           in the function app and reads whole Trino tables)
  note     what will happen, for the record

A workbook is ready when nothing blocks. Exit code: 0 when every workbook is
ready, 1 when something blocks, 2 when a workbook cannot be read.

Without --trino-host the Power Query check cannot see the columns Trino returns,
so a step that names a column that does not exist is only found with it. With
--trino-host, each query's columns are compared with its table's (Trino is only
asked for column names: SELECT ... LIMIT 0).
"""

from __future__ import annotations

import argparse
import json
import sys
from collections.abc import Iterable, Iterator, Mapping, Sequence
from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from typing import Any
from zipfile import BadZipFile

import convert_power_query_to_trino as converter
import duckpq
import recalculate_workbook as calculator
import refresh_power_bi_tables as power_bi
import refresh_trino_power_query as power_query

SIZE_WARNING_SHARE = 0.8  # refreshing adds rows: a chain this close to the limit may pass it afterwards
CELLS_SHOWN = 3
EXIT_CODE_READY = 0
EXIT_CODE_SOMETHING_BLOCKS = 1
SOURCE_FUNCTIONS_READ = frozenset({power_query.ODBC_DATA_SOURCE, power_query.ODBC_QUERY, power_query.ANALYSIS_SERVICES_DATABASE})


class Severity(Enum):
    BLOCKS = "blocks"
    WARNING = "warning"
    NOTE = "note"


@dataclass(frozen=True)
class Finding:
    severity: Severity
    area: str  # formulas, links, size, power query, power query functions, power bi
    where: str
    message: str

    def to_json(self) -> dict[str, str]:
        return {"severity": self.severity.value, "area": self.area, "where": self.where, "message": self.message}


@dataclass(frozen=True)
class WorkbookCompatibility:
    path: Path
    findings: tuple[Finding, ...]

    @property
    def ready(self) -> bool:
        return not any(finding.severity is Severity.BLOCKS for finding in self.findings)

    def to_json(self) -> dict[str, object]:
        return {"workbook": str(self.path), "ready": self.ready, "findings": [finding.to_json() for finding in self.findings]}


# ---------------------------------------------------------------------------
# Formulas: what recalculate_workbook.py will not calculate
# ---------------------------------------------------------------------------


def formula_findings(workbook: bytes, available_link_numbers: frozenset[int]) -> list[Finding]:
    contents = calculator.OpenpyxlWorkbookReader().read(workbook)
    checker = calculator.FormulaCoverageChecker(calculator.VerifiedFunctionCatalog(calculator.TRUSTED_FUNCTIONS))
    unsupported = checker.find_statically_unsupported(contents, available_link_numbers)
    _add_unparsable(contents, unsupported)
    findings = list(_grouped_by_reason(unsupported))
    if findings:
        findings.append(Finding(Severity.NOTE, "formulas", "", "every formula that depends on these is not calculated either; each keeps the value it had"))
    return findings


def _add_unparsable(contents: calculator.WorkbookContents, unsupported: calculator.CoverageAccumulator) -> None:
    texts = {address: text for address, text in calculator.engine_formula_texts(contents).items() if address not in unsupported.reasons}
    unparsable = calculator.FormulasEngineCalculator().find_unparsable(texts.values())
    for address, text in texts.items():
        if text in unparsable:
            unsupported.add(address, calculator.UnsupportedReason.ENGINE_CANNOT_PARSE_FORMULA)


def _grouped_by_reason(unsupported: calculator.CoverageAccumulator) -> Iterator[Finding]:
    cells_by_reason: dict[calculator.UnsupportedReason, list[calculator.CellAddress]] = {}
    names_by_reason: dict[calculator.UnsupportedReason, set[str]] = {}
    for address, reasons in unsupported.reasons.items():
        for reason in reasons:
            cells_by_reason.setdefault(reason, []).append(address)
            names_by_reason.setdefault(reason, set()).update(unsupported.offending_names.get(address, set()))
    for reason in sorted(cells_by_reason, key=lambda reason: reason.value):
        cells = cells_by_reason[reason]
        names = names_by_reason[reason]
        message = f"{_count(len(cells), 'formula')}: {reason.value}" + (f": {', '.join(sorted(names))}" if names else "")
        yield Finding(Severity.BLOCKS, "formulas", _cells_shown(cells), message)


def _count(number: int, noun: str) -> str:
    return f"{number:,} {noun}" + ("" if number == 1 else "s")


def _cells_shown(cells: Sequence[calculator.CellAddress]) -> str:
    shown = ", ".join(str(cell) for cell in cells[:CELLS_SHOWN])
    return shown + (", ..." if len(cells) > CELLS_SHOWN else "")


def link_findings(member: calculator.ChainMember) -> list[Finding]:
    return [
        Finding(Severity.BLOCKS, "links", f"link [{link.number}]", f"the linked workbook {link.target} {link.problem}: formulas that read it are not calculated")
        for link in member.links
        if link.resolved_path is None
    ]


def size_findings(paths: Iterable[Path], maximum_unpacked_megabytes: float) -> list[Finding]:
    unpacked = sum(calculator.unpacked_megabytes(path) for path in paths)
    limit = f"{unpacked:,.1f} of the {maximum_unpacked_megabytes:,.0f} megabytes the calculator allows (--maximum-unpacked-megabytes)"
    if unpacked > maximum_unpacked_megabytes:
        return [Finding(Severity.BLOCKS, "size", "", f"the workbooks unpack to {limit}: nothing is calculated")]
    if unpacked > maximum_unpacked_megabytes * SIZE_WARNING_SHARE:
        return [Finding(Severity.WARNING, "size", "", f"the workbooks unpack to {limit}; refreshing adds rows and may pass the limit")]
    return []


# ---------------------------------------------------------------------------
# Power Query: what refresh_trino_power_query.py will not refresh
# ---------------------------------------------------------------------------


class PowerQueryCheck:
    """One workbook's queries, compiled once without reading any source (and with Trino's columns when a client is given)."""

    def __init__(self, section: str, trino: converter.TrinoClient | None) -> None:
        self._document = duckpq.parse(section)
        self._context = duckpq.Context()
        self._compiled = {query.name: query for query in duckpq.compile(section, "Query", self._context).queries}
        self._trino_problems = {problem.query: problem for problem in converter.check(section)}
        self._conversion = converter.convert(section, trino) if trino is not None else None

    def findings_for(self, table: power_query.PowerQueryTable) -> list[Finding]:
        where = f"{table.place.sheet_name}!{table.place.table_name} ({table.query_name})"
        if table.place.unsupported_layout is not None:
            return [Finding(Severity.BLOCKS, "power query", where, table.place.unsupported_layout)]
        query = self._compiled.get(table.query_name)
        if query is None:
            return [Finding(Severity.BLOCKS, "power query", where, f"the workbook has no query named {table.query_name}")]
        refusals = list(self._source_refusals(query))
        if query.problem is not None:
            refusals.append(_problem_text(query.problem))
        if refusals:
            return [Finding(Severity.BLOCKS, "power query", where, refusal) for refusal in refusals]
        return self._where_it_runs(query, where) + self._trino_answers(table, where)

    def _sources_of(self, query: duckpq.Query) -> list[duckpq.Source]:
        return [self._context.sources[name] for name in query.sources if name in self._context.sources]

    def _source_refusals(self, query: duckpq.Query) -> Iterator[str]:
        for source in self._sources_of(query):
            if power_query.is_power_bi_source(source):
                try:
                    power_query.power_bi_query_of(source)
                except (power_query.QueryNotRun, power_query.NotPowerBI) as refusal:
                    yield str(refusal)
            elif not power_query.is_trino_source(source):
                yield power_query.not_read_here(source)

    def _where_it_runs(self, query: duckpq.Query, where: str) -> list[Finding]:
        if any(power_query.is_power_bi_source(source) for source in self._sources_of(query)):
            message = "combined in the function app: the Trino-alone queries it names run in Trino, Power BI through Execute Queries, the combining steps in DuckDB"
            return [Finding(Severity.NOTE, "power query", where, message)]
        trino_problem = self._trino_problems.get(query.name)
        if trino_problem is not None:
            message = f"{_problem_text(trino_problem)}; so it runs in the function app's DuckDB, reading the Trino tables it names whole (their filters are not sent to Trino)"
            return [Finding(Severity.WARNING, "power query", where, message)]
        return [Finding(Severity.NOTE, "power query", where, "runs in Trino as one Trino statement")]

    def _trino_answers(self, table: power_query.PowerQueryTable, where: str) -> list[Finding]:
        if self._conversion is None:
            return []
        converted = next((query for query in self._conversion.queries if query.name == table.query_name), None)
        if converted is not None and sorted(converted.columns) != sorted(table.place.column_names):
            message = f"the query now returns columns {', '.join(converted.columns)}; the table has {', '.join(table.place.column_names)}"
            return [Finding(Severity.BLOCKS, "power query", where, message)]
        left = next((left for left in self._conversion.left_untouched if left.name == table.query_name), None)
        if left is not None and "Trino could not read" in left.reason:
            return [Finding(Severity.BLOCKS, "power query", where, left.reason)]
        return []

    def functions_not_run(self, query_names: Iterable[str]) -> list[str]:
        """Every library function the queries call, directly or through the queries they name, that is not run here."""
        members = {member.name: member.body for member in self._document.members}
        covered = set(duckpq.functions()) | SOURCE_FUNCTIONS_READ
        called: set[str] = set()
        for name in _with_named_queries(query_names, members):
            called.update(name for name in _names_in(members[name]) if "." in name)
        return sorted(name for name in called - covered if name not in members)


def _problem_text(problem: duckpq.Problem | converter.Problem) -> str:
    return f"{problem.message} (line {problem.line}, column {problem.column})"


def _with_named_queries(query_names: Iterable[str], members: Mapping[str, duckpq.Node]) -> set[str]:
    """The queries and every query they name, read from the text itself (a query that stops early still names them)."""
    found: set[str] = set()
    waiting = [name for name in query_names if name in members]
    while waiting:
        name = waiting.pop()
        if name not in found:
            found.add(name)
            waiting.extend(named for named in _names_in(members[name]) if named in members)
    return found


def _names_in(node: duckpq.Node) -> Iterator[str]:
    """Every name the expression uses: steps, queries, and library functions (called, or passed as Text.Proper is)."""
    if node.kind == "name":
        yield node["name"]
    for part in node.parts.values():
        yield from _names_in_part(part)


def _names_in_part(part: Any) -> Iterator[str]:
    if isinstance(part, duckpq.Node):
        yield from _names_in(part)
    elif isinstance(part, list | tuple):
        for item in part:
            yield from _names_in_part(item)


def power_query_findings(workbook: bytes, trino: converter.TrinoClient | None) -> list[Finding]:
    tables = power_query.find_power_query_tables(workbook)
    if not tables:
        return []
    try:
        section = converter.read_power_query(workbook)
    except converter.UnreadablePowerQuery as error:
        return [Finding(Severity.BLOCKS, "power query", "", f"the workbook's queries cannot be read: {error}")]
    if section is None:
        return [Finding(Severity.BLOCKS, "power query", "", "the workbook has Power Query tables but holds no queries")]
    try:
        check = PowerQueryCheck(section, trino)
    except duckpq.PowerQueryError as error:
        return [Finding(Severity.BLOCKS, "power query", "", f"the workbook's queries cannot be read: {error}")]
    findings = [finding for table in tables for finding in check.findings_for(table)]
    not_run = check.functions_not_run(table.query_name for table in tables)
    if not_run:
        message = f"the loaded queries use {_count(len(not_run), 'function')} not run here (each stops the query that uses it): {', '.join(not_run)}"
        findings.append(Finding(Severity.WARNING, "power query functions", "", message))
    return findings


# ---------------------------------------------------------------------------
# Power BI connected tables: what refresh_power_bi_tables.py does, and what it leaves for Excel
# ---------------------------------------------------------------------------


def power_bi_findings(workbook: bytes) -> list[Finding]:
    findings = [_connected_table_finding(table) for table in power_bi.find_connected_tables(workbook)]
    findings += [
        Finding(Severity.WARNING, "power bi", item, "left for Excel to refresh when the workbook is opened; no script here refreshes it")
        for item in power_bi.objects_left_for_excel(workbook)
    ]
    return findings


def _connected_table_finding(table: power_bi.ConnectedTable) -> Finding:
    where = f"{table.sheet_name}!{table.table_name}"
    if table.unsupported_layout is not None:
        return Finding(Severity.BLOCKS, "power bi", where, table.unsupported_layout)
    return Finding(Severity.NOTE, "power bi", where, "a Power BI connected table: refreshed by refresh_power_bi_tables.py, not by the Power Query script")


# ---------------------------------------------------------------------------
# The whole chain
# ---------------------------------------------------------------------------


class CompatibilityChecker:
    def __init__(
        self,
        search_folders: tuple[Path, ...] = (),
        maximum_linked_workbooks: int = calculator.DEFAULT_MAXIMUM_LINKED_WORKBOOKS,
        maximum_unpacked_megabytes: float = calculator.DEFAULT_MAXIMUM_UNPACKED_MEGABYTES,
        trino: converter.TrinoClient | None = None,
        follow_stored_locations: bool = True,
    ) -> None:
        locator = calculator.LinkedWorkbookLocator(search_folders, follow_stored_locations)
        self._discoverer = calculator.WorkbookChainDiscoverer(locator, maximum_linked_workbooks)
        self._maximum_unpacked_megabytes = maximum_unpacked_megabytes
        self._trino = trino

    def check(self, root_path: Path) -> tuple[WorkbookCompatibility, ...]:
        """Each workbook in the order the refresh runs them: the far end of the chain first, the root last."""
        chain = self._discoverer.discover(root_path)
        members = {member.path: member for member in chain.members}
        reports = [self._check_member(members[path]) for path in chain.upstream_paths_ends_first]
        root = self._check_member(chain.root)
        size = size_findings(members, self._maximum_unpacked_megabytes)
        return (*reports, WorkbookCompatibility(root.path, tuple(size) + root.findings))

    def _check_member(self, member: calculator.ChainMember) -> WorkbookCompatibility:
        workbook = member.path.read_bytes()
        findings = (
            link_findings(member)
            + formula_findings(workbook, member.available_link_numbers())
            + power_query_findings(workbook, self._trino)
            + power_bi_findings(workbook)
        )
        order = list(Severity)
        return WorkbookCompatibility(member.path, tuple(sorted(findings, key=lambda finding: order.index(finding.severity))))


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------


def parse_arguments(arguments: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Check whether a workbook and the workbooks it links to can be refreshed and calculated, without running anything.")
    parser.add_argument("input", type=Path, help="workbook to check (.xlsx or .xlsm)")
    parser.add_argument("--json", action="store_true", help="print the findings as JSON")
    parser.add_argument("--search-folder", type=Path, action="append", default=[], help="folder to look in for linked workbooks by file name (repeatable)")
    parser.add_argument("--maximum-linked-workbooks", type=int, default=calculator.DEFAULT_MAXIMUM_LINKED_WORKBOOKS)
    parser.add_argument("--maximum-unpacked-megabytes", type=float, default=calculator.DEFAULT_MAXIMUM_UNPACKED_MEGABYTES)
    parser.add_argument("--trino-host", help="also ask Trino for each query's columns (only column names are read)")
    parser.add_argument("--trino-port", type=int, default=443)
    parser.add_argument("--trino-user", help="needed with --trino-host")
    parser.add_argument("--trino-http-scheme", default="https", choices=("https", "http"))
    return parser.parse_args(arguments)


def print_findings(report: WorkbookCompatibility) -> None:
    verdict = "ready" if report.ready else "not ready: the parts marked blocks are left as they were"
    print(f"{report.path.name}: {verdict}")
    for finding in report.findings:
        where = f" {finding.where}" if finding.where else ""
        print(f"  [{finding.severity.value}] {finding.area}{where}: {finding.message}")


def main(arguments: list[str]) -> int:
    options = parse_arguments(arguments)
    trino = converter.trino_package_client(options.trino_host, options.trino_port, options.trino_user or "", options.trino_http_scheme) if options.trino_host else None
    checker = CompatibilityChecker(tuple(options.search_folder), options.maximum_linked_workbooks, options.maximum_unpacked_megabytes, trino)
    try:
        reports = checker.check(options.input)
    except (*calculator.UNREADABLE_WORKBOOK_ERRORS, BadZipFile) as error:
        print(f"cannot check {options.input}: {type(error).__name__}: {error}", file=sys.stderr)
        return calculator.EXIT_CODE_UNREADABLE_WORKBOOK
    if options.json:
        print(json.dumps([report.to_json() for report in reports], indent=2))
    else:
        for report in reports:
            print_findings(report)
    return EXIT_CODE_READY if all(report.ready for report in reports) else EXIT_CODE_SOMETHING_BLOCKS


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))

