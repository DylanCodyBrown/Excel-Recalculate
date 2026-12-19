"""Tests for check_workbook_compatibility.py: what it says a workbook (and its linked workbooks) will and
will not get from the refresh and calculate scripts, without running them."""

from __future__ import annotations

import json
import zipfile
from collections.abc import Sequence
from pathlib import Path

import pytest
from openpyxl import Workbook
from trino_test_server import needs_trino, server_client

import check_workbook_compatibility as subject
import recalculate_workbook as calculator
from tools.link_parts import add_external_link
from tools.power_bi_parts import add_connected_table, attach_power_bi_query
from tools.power_query_parts import add_power_query_table, attach_power_query

NATION = 'Odbc.DataSource("dsn=Trino", [HierarchicalNavigation = true]){[Name = "tpch", Kind = "Database"]}[Data]{[Name = "tiny", Kind = "Schema"]}[Data]{[Name = "nation", Kind = "Table"]}[Data]'
NATIONS = f"shared Nations = let Source = {NATION}, Kept = Table.SelectColumns(Source, {{\"nationkey\", \"name\"}}) in Kept;\n"
TARGETS = 'shared Targets = AnalysisServices.Database("powerbi://api.powerbi.com/v1.0/myorg/Finance", "Budget", [Query = "EVALUATE Targets"]);\n'
WITH_TARGETS = (
    'shared WithTargets = let J = Table.NestedJoin(Nations, {"nationkey"}, Targets, {"Targets[nation]"}, "t", JoinKind.LeftOuter), '
    'E = Table.ExpandTableColumn(J, "t", {"Targets[target]"}, {"target"}) in E;\n'
)


def formula_workbook(folder: Path, formulas: dict[str, str], name: str = "input.xlsx") -> Path:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Front"
    sheet["A1"], sheet["A2"] = 1, 2
    for coordinate, formula in formulas.items():
        sheet[coordinate] = formula
    path = folder / name
    workbook.save(path)
    return path


def power_query_workbook(folder: Path, query_name: str, section_body: str, columns: Sequence[str]) -> Path:
    workbook = Workbook()
    add_power_query_table(workbook, "Data", "A1", columns, [[0] * len(columns)])
    path = folder / "input.xlsx"
    workbook.save(path)
    attach_power_query(path, query_name, "section Section1;\n" + section_body)
    return path


def check(path: Path, **options: object) -> subject.WorkbookCompatibility:
    return subject.CompatibilityChecker(**options).check(path)[-1]  # type: ignore[arg-type]


def messages(report: subject.WorkbookCompatibility, severity: subject.Severity, area: str | None = None) -> list[str]:
    return [finding.message for finding in report.findings if finding.severity is severity and area in (None, finding.area)]


# ---------------------------------------------------------------- formulas


def test_a_workbook_the_scripts_handle_whole_is_ready(tmp_path: Path) -> None:
    report = check(formula_workbook(tmp_path, {"B1": "=SUM(A1:A2)", "B2": "=INDEX(A1:A2, MATCH(2, A1:A2, 0))"}))

    assert report.ready
    assert messages(report, subject.Severity.BLOCKS) == []


def test_formulas_with_the_same_problem_are_one_finding_with_their_count(tmp_path: Path) -> None:
    formulas = {f"C{row}": f"=CUBEVALUE(\"Model\", A{row})" for row in range(1, 6)}

    report = check(formula_workbook(tmp_path, formulas))

    (found,) = [finding for finding in report.findings if finding.area == "formulas" and finding.severity is subject.Severity.BLOCKS]
    assert found.severity is subject.Severity.BLOCKS
    assert found.message.startswith("5 formulas")
    assert "CUBEVALUE" in found.message
    assert found.where.startswith("'Front'!C1")
    assert not report.ready


def table_workbook(folder: Path, formula: str) -> Path:
    from openpyxl.worksheet.table import Table

    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Data"
    for row in (["Region", "Amount"], ["North", 5], ["South", 7]):
        sheet.append(row)
    sheet.add_table(Table(displayName="Sales", ref="A1:B3"))
    workbook.create_sheet("Front")["B1"] = formula
    path = folder / "input.xlsx"
    workbook.save(path)
    return path


def test_an_excel_table_reference_the_calculator_translates_is_ready(tmp_path: Path) -> None:
    report = check(table_workbook(tmp_path, '=SUMIFS(Sales[Amount],Sales[Region],"North")'))

    assert messages(report, subject.Severity.BLOCKS) == []
    assert report.ready


def test_an_excel_table_reference_that_is_not_verified_blocks_with_its_reason(tmp_path: Path) -> None:
    report = check(table_workbook(tmp_path, "=SUM(Sales[Price])"))

    (message,) = messages(report, subject.Severity.BLOCKS, "formulas")
    assert "Excel table reference" in message
    assert "Sales[Price]: table Sales has no column named Price" in message


def test_a_linked_workbook_that_cannot_be_found_is_reported(tmp_path: Path) -> None:
    path = formula_workbook(tmp_path, {"B1": "=[1]Gone!A1"})
    add_external_link(path, "nowhere.xlsx", ["Gone"], {"Gone": {"A1": "7"}})

    report = check(path)

    assert any("nowhere.xlsx" in message for message in messages(report, subject.Severity.BLOCKS, "links"))


def test_each_linked_workbook_is_checked_too(tmp_path: Path) -> None:
    formula_workbook(tmp_path, {"B1": "=CUBEVALUE(\"Model\", A1)"}, name="upstream.xlsx")
    root = formula_workbook(tmp_path, {"B1": "=[1]Front!B1"}, name="root.xlsx")
    add_external_link(root, "upstream.xlsx", ["Front"], {"Front": {"B1": "10"}})

    reports = subject.CompatibilityChecker().check(root)

    assert [report.path.name for report in reports] == ["upstream.xlsx", "root.xlsx"]
    assert not reports[0].ready


# ---------------------------------------------------------------- size


def test_a_chain_past_the_size_limit_is_reported(tmp_path: Path) -> None:
    report = check(formula_workbook(tmp_path, {"B1": "=SUM(A1:A2)"}), maximum_unpacked_megabytes=0.001)

    assert messages(report, subject.Severity.BLOCKS, "size")


def test_a_chain_near_the_size_limit_is_a_warning(tmp_path: Path) -> None:
    path = formula_workbook(tmp_path, {"B1": "=SUM(A1:A2)"})
    limit = calculator.unpacked_megabytes(path) / 0.9

    report = check(path, maximum_unpacked_megabytes=limit)

    assert messages(report, subject.Severity.WARNING, "size")
    assert report.ready


# ---------------------------------------------------------------- Power Query


def test_a_query_that_reads_trino_alone_runs_as_one_trino_statement(tmp_path: Path) -> None:
    report = check(power_query_workbook(tmp_path, "Nations", NATIONS, ["nationkey", "name"]))

    assert report.ready
    assert any("one Trino statement" in message for message in messages(report, subject.Severity.NOTE, "power query"))


def test_a_query_that_reads_trino_and_power_bi_is_combined_in_the_function_app(tmp_path: Path) -> None:
    report = check(power_query_workbook(tmp_path, "WithTargets", NATIONS + TARGETS + WITH_TARGETS, ["nationkey", "name", "target"]))

    assert report.ready
    assert any("combined in the function app" in message for message in messages(report, subject.Severity.NOTE, "power query"))


def test_a_step_neither_converter_runs_blocks_with_its_line(tmp_path: Path) -> None:
    body = f"shared Flipped = let Source = {NATION}, T = Table.Transpose(Source) in T;\n"

    report = check(power_query_workbook(tmp_path, "Flipped", body, ["Column1"]))

    (found,) = messages(report, subject.Severity.BLOCKS, "power query")
    assert "Table.Transpose" in found and "line 2" in found


def test_every_function_a_loaded_query_uses_that_is_not_run_is_listed(tmp_path: Path) -> None:
    body = (
        f"shared Base = let Source = {NATION}, Proper = Table.TransformColumns(Source, {{{{\"name\", Text.Proper}}}}) in Proper;\n"
        "shared Flipped = Table.ReverseRows(Table.Transpose(Base));\n"
        "shared Unused = Table.Profile(Base);\n"
    )

    report = check(power_query_workbook(tmp_path, "Flipped", body, ["Column1"]))

    (inventory,) = [finding for finding in report.findings if finding.area == "power query functions"]
    assert "Table.ReverseRows" in inventory.message and "Table.Transpose" in inventory.message and "Text.Proper" in inventory.message
    assert "Table.Profile" not in inventory.message


def test_a_source_other_than_trino_or_power_bi_blocks(tmp_path: Path) -> None:
    body = 'shared Files = Table.PromoteHeaders(Csv.Document(File.Contents("C:\\data\\a.csv")));\n'

    report = check(power_query_workbook(tmp_path, "Files", body, ["a"]))

    assert any("not read here" in message for message in messages(report, subject.Severity.BLOCKS, "power query"))


@pytest.mark.parametrize(
    ("source", "expected"),
    [
        ('AnalysisServices.Database("powerbi://api.powerbi.com/v1.0/myorg/Finance", "Budget"){[Id = "Model"]}[Data]', "Query option"),
        ('AnalysisServices.Database("asazure://westus.asazure.windows.net/finance", "Budget", [Query = "EVALUATE T"])', "powerbi://"),
    ],
)
def test_a_power_bi_source_that_cannot_be_read_blocks(tmp_path: Path, source: str, expected: str) -> None:
    report = check(power_query_workbook(tmp_path, "Targets", f"shared Targets = {source};\n", ["a"]))

    assert any(expected in message for message in messages(report, subject.Severity.BLOCKS, "power query"))


def test_a_table_whose_query_is_missing_blocks(tmp_path: Path) -> None:
    report = check(power_query_workbook(tmp_path, "Gone", NATIONS, ["nationkey", "name"]))

    assert any("no query named Gone" in message for message in messages(report, subject.Severity.BLOCKS, "power query"))


def test_a_table_with_columns_the_query_does_not_fill_blocks(tmp_path: Path) -> None:
    path = power_query_workbook(tmp_path, "Nations", NATIONS, ["nationkey", "name"])
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["xl/queryTables/queryTable1.xml"] = parts["xl/queryTables/queryTable1.xml"].replace(b'<queryTableField id="2"', b'<queryTableField id="2" dataBound="0"')
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)

    report = check(path)

    assert any("columns the query does not fill" in message for message in messages(report, subject.Severity.BLOCKS, "power query"))


def test_a_step_only_duckdb_runs_is_a_warning_that_whole_tables_are_read(tmp_path: Path) -> None:
    body = f'shared Spread = let Source = {NATION}, S = Table.AddColumn(Source, "s", each List.StandardDeviation({{[nationkey], [regionkey]}})) in S;\n'

    report = check(power_query_workbook(tmp_path, "Spread", body, ["nationkey", "name", "regionkey", "comment", "s"]))

    assert report.ready
    (warning,) = messages(report, subject.Severity.WARNING, "power query")
    assert "List.StandardDeviation" in warning and "whole" in warning


@needs_trino
def test_with_trino_a_query_whose_columns_no_longer_match_the_table_blocks(tmp_path: Path) -> None:
    report = check(power_query_workbook(tmp_path, "Nations", NATIONS, ["nationkey", "nation name"]), trino=server_client())

    assert any("nation name" in message for message in messages(report, subject.Severity.BLOCKS, "power query"))


@needs_trino
def test_with_trino_a_query_whose_columns_match_is_ready(tmp_path: Path) -> None:
    report = check(power_query_workbook(tmp_path, "Nations", NATIONS, ["name", "nationkey"]), trino=server_client())

    assert report.ready


@needs_trino
def test_with_trino_a_table_trino_cannot_read_blocks(tmp_path: Path) -> None:
    body = NATIONS.replace('"nation"', '"nations_gone"')

    report = check(power_query_workbook(tmp_path, "Nations", body, ["nationkey", "name"]), trino=server_client())

    assert any("Trino could not read" in message for message in messages(report, subject.Severity.BLOCKS, "power query"))


# ---------------------------------------------------------------- Power BI connected tables


def test_a_power_bi_connected_table_is_noted_as_refreshed_by_its_own_script(tmp_path: Path) -> None:
    workbook = Workbook()
    add_connected_table(workbook, "Sales", "A3", ["Customer[State]", "[YTD Sales]"], [["WA", 10]])
    path = tmp_path / "input.xlsx"
    workbook.save(path)
    attach_power_bi_query(path, "11111111-2222-3333-4444-555555555555", "EVALUATE T")

    report = check(path)

    assert any("refresh_power_bi_tables.py" in message for message in messages(report, subject.Severity.NOTE, "power bi"))


# ---------------------------------------------------------------- command line


def test_the_command_line_exits_zero_when_ready_and_one_when_not(tmp_path: Path) -> None:
    ready = formula_workbook(tmp_path, {"B1": "=SUM(A1:A2)"}, name="ready.xlsx")
    blocked = formula_workbook(tmp_path, {"B1": "=CUBEVALUE(\"M\", A1)"}, name="blocked.xlsx")

    assert subject.main([str(ready)]) == 0
    assert subject.main([str(blocked)]) == 1


def test_the_json_report_lists_each_workbook_and_its_findings(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    blocked = formula_workbook(tmp_path, {"B1": "=CUBEVALUE(\"M\", A1)"}, name="blocked.xlsx")

    subject.main([str(blocked), "--json"])

    (workbook,) = json.loads(capsys.readouterr().out)
    assert workbook["ready"] is False
    assert workbook["findings"][0]["severity"] == "blocks"


def test_a_file_that_is_not_a_workbook_exits_two(tmp_path: Path) -> None:
    path = tmp_path / "broken.xlsx"
    path.write_bytes(b"not a workbook")

    assert subject.main([str(path)]) == 2
