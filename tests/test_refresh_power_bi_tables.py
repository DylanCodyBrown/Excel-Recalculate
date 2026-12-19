"""Tests for refresh_power_bi_tables.py.

Power BI is replaced by a fake that returns rows set by each test; the workbooks
copy the layout of an Excel-saved connected table (see tools/power_bi_parts.py).
"""

from __future__ import annotations

import email.message
import json
import urllib.error
import urllib.request
import zipfile
from collections.abc import Mapping, Sequence
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

import recalculate_workbook as calculator
import refresh_power_bi_tables as subject
from tools.link_parts import add_external_link
from tools.power_bi_parts import add_connected_table, attach_power_bi_query

MODEL_ID = "11111111-2222-3333-4444-555555555555"
QUERY = 'EVALUATE\nSUMMARIZECOLUMNS(Customer[State], "YTD Sales", [Sales])'
COLUMNS = ("Customer[State]", "[YTD Sales]")
SHEET = "Sales Map"
CellValue = str | int | float | bool | None


class FakeSemanticModels:
    """Answers every query with the result it was given, and remembers what it was asked."""

    def __init__(self, result: subject.QueryResult | Exception) -> None:
        self._result = result
        self.asked: list[tuple[str, str]] = []

    def run(self, model_id: str, query: str) -> subject.QueryResult:
        self.asked.append((model_id, query))
        if isinstance(self._result, Exception):
            raise self._result
        return self._result


def result_of(rows: Sequence[Sequence[CellValue]], columns: Sequence[str] = COLUMNS) -> subject.QueryResult:
    return subject.QueryResult(tuple(columns), tuple(tuple(row) for row in rows))


def build_connected_workbook(
    folder: Path,
    rows: Sequence[Sequence[CellValue]],
    name: str = "input.xlsx",
    below: Mapping[str, CellValue] | None = None,
    front: Mapping[str, CellValue] | None = None,
) -> Path:
    workbook = Workbook()
    front_sheet = workbook.active
    assert front_sheet is not None
    front_sheet.title = "Front"
    for coordinate, value in (front or {}).items():
        front_sheet[coordinate] = value
    add_connected_table(workbook, SHEET, "A3", COLUMNS, rows)
    for coordinate, value in (below or {}).items():
        workbook[SHEET][coordinate] = value
    path = folder / name
    workbook.save(path)
    attach_power_bi_query(path, MODEL_ID, QUERY)
    return path


def refresh(path: Path, models: FakeSemanticModels) -> subject.RefreshOutcome:
    return subject.TableRefresher(models).refresh(path.read_bytes())


def sheet_values(workbook: bytes, sheet_name: str = SHEET) -> dict[str, object]:
    sheet = load_workbook(BytesIO(workbook))[sheet_name]
    return {cell.coordinate: cell.value for row in sheet.iter_rows() for cell in row if cell.value is not None}


def part_text(workbook: bytes, part: str) -> str:
    with zipfile.ZipFile(BytesIO(workbook)) as archive:
        return archive.read(part).decode("utf-8")


def only_table(outcome: subject.RefreshOutcome) -> subject.TableRefresh:
    assert len(outcome.tables) == 1
    return outcome.tables[0]


# ---------------------------------------------------------------- finding connected tables


def test_a_connected_table_is_found_with_its_model_and_query(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10]])

    tables = subject.find_connected_tables(path.read_bytes())

    assert [(table.sheet_name, table.reference, table.model_id) for table in tables] == [(SHEET, "A3:B4", MODEL_ID)]
    assert tables[0].query == QUERY.replace("\n", "\r\n")  # Excel's _x000d__x000a_ escape decoded


def test_a_query_table_from_power_query_is_not_a_power_bi_table(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10]])
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts["xl/connections.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<connection id="1" keepAlive="1" name="Query - Sales" type="5" refreshedVersion="7" background="1" saveData="1">'
        b'<dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Sales;Extended Properties=&quot;&quot;" command="SELECT * FROM [Sales]"/>'
        b"</connection></connections>"
    )
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)

    assert subject.find_connected_tables(path.read_bytes()) == ()


# ---------------------------------------------------------------- refreshing in place


def test_a_refresh_of_the_same_size_replaces_the_rows(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10], ["OR", 5]])
    models = FakeSemanticModels(result_of([["CA", 99.5], ["NV", 1]]))

    outcome = refresh(path, models)

    assert models.asked == [(MODEL_ID, QUERY.replace("\n", "\r\n"))]
    assert only_table(outcome).status is subject.RefreshStatus.REFRESHED
    assert sheet_values(outcome.workbook) == {"A3": "Customer[State]", "B3": "[YTD Sales]", "A4": "CA", "B4": 99.5, "A5": "NV", "B5": 1}


def test_a_larger_result_grows_the_table_into_empty_rows(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10]])

    outcome = refresh(path, FakeSemanticModels(result_of([["CA", 1], ["NV", 2], ["UT", 3]])))

    assert only_table(outcome).row_count == 3
    assert sheet_values(outcome.workbook)["A6"] == "UT"
    table = part_text(outcome.workbook, "xl/tables/table1.xml")
    assert 'ref="A3:B6"' in table and '<autoFilter ref="A3:B6"' in table
    assert "'Sales Map'!$A$3:$B$6</definedName>" in part_text(outcome.workbook, "xl/workbook.xml")


def test_a_table_that_would_grow_into_used_cells_is_left_as_it_was(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10]], below={"B6": "a note"})
    before = path.read_bytes()

    outcome = refresh(path, FakeSemanticModels(result_of([["CA", 1], ["NV", 2], ["UT", 3]])))

    refreshed = only_table(outcome)
    assert refreshed.status is subject.RefreshStatus.LEFT_AS_IT_WAS
    assert refreshed.reason is not None and "B6" in refreshed.reason
    assert outcome.workbook == before


def test_a_smaller_result_clears_the_rows_it_no_longer_needs(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10], ["OR", 5], ["ID", 7]], below={"C5": "beside the table"})

    outcome = refresh(path, FakeSemanticModels(result_of([["CA", 1]])))

    assert sheet_values(outcome.workbook) == {"A3": "Customer[State]", "B3": "[YTD Sales]", "A4": "CA", "B4": 1, "C5": "beside the table"}
    assert 'ref="A3:B4"' in part_text(outcome.workbook, "xl/tables/table1.xml")


def test_an_empty_result_leaves_the_header_and_one_empty_row(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10], ["OR", 5]])

    outcome = refresh(path, FakeSemanticModels(subject.QueryResult((), ())))

    assert only_table(outcome).row_count == 0
    assert sheet_values(outcome.workbook) == {"A3": "Customer[State]", "B3": "[YTD Sales]"}
    assert 'ref="A3:B4"' in part_text(outcome.workbook, "xl/tables/table1.xml")


def test_values_keep_their_types_and_text_is_escaped(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10], ["OR", 5], ["ID", 7]])
    rows: list[list[CellValue]] = [["A & B <c>", 1.25], ["", True], [None, None]]

    outcome = refresh(path, FakeSemanticModels(result_of(rows)))

    values = sheet_values(outcome.workbook)
    assert (values["A4"], values["B4"], values["B5"]) == ("A & B <c>", 1.25, True)
    assert "A6" not in values and "B6" not in values


def test_columns_are_matched_by_name_not_by_position(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10]])

    outcome = refresh(path, FakeSemanticModels(result_of([[3, "CA"]], columns=("[YTD Sales]", "Customer[State]"))))

    assert sheet_values(outcome.workbook)["A4"] == "CA"
    assert sheet_values(outcome.workbook)["B4"] == 3


def test_a_result_whose_columns_no_longer_match_the_table_is_not_written(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10]])

    outcome = refresh(path, FakeSemanticModels(result_of([["CA", 1]], columns=("Customer[Region]", "[YTD Sales]"))))

    refreshed = only_table(outcome)
    assert refreshed.status is subject.RefreshStatus.LEFT_AS_IT_WAS
    assert refreshed.reason is not None and "Customer[Region]" in refreshed.reason
    assert outcome.workbook == path.read_bytes()


def test_a_failed_query_leaves_the_table_as_it_was_with_the_reason(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10]])

    outcome = refresh(path, FakeSemanticModels(subject.QueryFailed("More than 100000 rows in a query result")))

    refreshed = only_table(outcome)
    assert refreshed.status is subject.RefreshStatus.LEFT_AS_IT_WAS
    assert refreshed.reason == "More than 100000 rows in a query result"
    assert outcome.workbook == path.read_bytes()


def test_new_rows_take_the_style_of_the_first_data_row(tmp_path: Path) -> None:
    path = build_styled_workbook(tmp_path)

    outcome = refresh(path, FakeSemanticModels(result_of([["CA", 1], ["NV", 2]])))

    styled = load_workbook(BytesIO(outcome.workbook))[SHEET]
    assert styled["B5"].font.bold is True


def build_styled_workbook(folder: Path) -> Path:
    workbook = Workbook()
    add_connected_table(workbook, SHEET, "A3", COLUMNS, [["WA", 10]])
    workbook[SHEET]["B4"].font = Font(bold=True)
    path = folder / "styled.xlsx"
    workbook.save(path)
    attach_power_bi_query(path, MODEL_ID, QUERY)
    return path


def test_a_date_and_time_becomes_a_serial_number_where_the_column_holds_numbers(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 45000]])

    outcome = refresh(path, FakeSemanticModels(result_of([["2024-01-02T00:00:00", "2024-01-02T12:00:00"]])))

    values = sheet_values(outcome.workbook)
    assert values["A4"] == "2024-01-02T00:00:00"  # a column of text keeps the text
    assert values["B4"] == 45293.5


# ---------------------------------------------------------------- what is not refreshed


def test_cube_formulas_are_reported_as_left_for_excel(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10]], front={"A1": '=CUBEVALUE("Connection","[Measures].[Sales]")'})

    outcome = refresh(path, FakeSemanticModels(result_of([["CA", 1]])))

    assert outcome.left_for_excel == ("Front: 1 CUBE formula (CUBEVALUE), first at A1",)


# ---------------------------------------------------------------- reading the Execute Queries response


def test_a_response_becomes_rows_in_the_order_of_its_columns() -> None:
    response = {"results": [{"tables": [{"rows": [{"Customer[State]": "WA", "[YTD Sales]": 10}, {"Customer[State]": "OR", "[YTD Sales]": None}]}]}]}

    assert subject.query_result_of(response) == result_of([["WA", 10], ["OR", None]])


@pytest.mark.parametrize(
    "response",
    [
        {"error": {"code": "DatasetExecuteQueriesError", "message": "DAX query failure"}},
        {"results": [{"error": {"code": "x", "message": "DAX query failure"}}]},
        {"results": [{"tables": [{"rows": [{"A": 1}], "error": {"code": "x", "message": "More than 100000 rows in a query result"}}]}]},
        {"results": [{"tables": [{"rows": []}, {"rows": []}]}]},
    ],
)
def test_a_response_with_an_error_or_a_cut_off_result_is_a_failure(response: dict[str, object]) -> None:
    with pytest.raises(subject.QueryFailed):
        subject.query_result_of(response)


def test_rows_with_different_columns_are_a_failure() -> None:
    with pytest.raises(subject.QueryFailed):
        subject.query_result_of({"results": [{"tables": [{"rows": [{"A": 1}, {"B": 2}]}]}]})


# ---------------------------------------------------------------- the whole run


def test_refreshed_rows_are_used_by_the_calculation_that_follows(tmp_path: Path) -> None:
    path = build_connected_workbook(tmp_path, [["WA", 10], ["OR", 5]], front={"A1": "=SUMIFS('Sales Map'!B4:B10,'Sales Map'!A4:A10,\"CA\")"})
    output = tmp_path / "output.xlsx"

    run = subject.build_default_run(FakeSemanticModels(result_of([["CA", 7], ["CA", 8], ["NV", 1]])))
    reports = run.refresh_and_calculate(path, output)

    assert reports[-1].calculation.written_cell_count == 1
    assert load_workbook(output, data_only=True)["Front"]["A1"].value == 15
    assert path.read_bytes() != output.read_bytes()


def test_an_upstream_workbook_is_refreshed_and_saved_in_place_before_the_root_is_calculated(tmp_path: Path) -> None:
    upstream = build_connected_workbook(tmp_path, [["WA", 10]], name="upstream.xlsx", front={"A1": "=SUM('Sales Map'!B4:B10)"})
    root_workbook = Workbook()
    root_sheet = root_workbook.active
    assert root_sheet is not None
    root_sheet.title = "Root"
    root_sheet["A1"] = "=[1]Front!A1*2"
    root = tmp_path / "root.xlsx"
    root_workbook.save(root)
    add_external_link(root, "upstream.xlsx", ["Front"], {"Front": {"A1": "10"}})
    output = tmp_path / "output.xlsx"

    run = subject.build_default_run(FakeSemanticModels(result_of([["CA", 40], ["NV", 2]])))
    reports = run.refresh_and_calculate(root, output)

    assert [report.path.name for report in reports] == ["upstream.xlsx", "root.xlsx"]
    assert load_workbook(upstream, data_only=True)["Front"]["A1"].value == 42
    assert load_workbook(output, data_only=True)["Root"]["A1"].value == 84


def test_a_workbook_without_power_bi_tables_is_still_calculated(tmp_path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet["A1"] = 2
    sheet["A2"] = "=A1*3"
    path = tmp_path / "plain.xlsx"
    workbook.save(path)
    output = tmp_path / "output.xlsx"
    models = FakeSemanticModels(result_of([]))

    reports = subject.build_default_run(models).refresh_and_calculate(path, output)

    assert models.asked == []
    assert reports[-1].calculation.status is calculator.RecalculationStatus.COMPLETE
    assert load_workbook(output, data_only=True).active["A2"].value == 6  # type: ignore[index]


# ---------------------------------------------------------------- the Power BI client


class RecordingSender:
    """Plays back answers in order (bytes, or an HTTP status to fail with) and keeps every request."""

    def __init__(self, *answers: bytes | int) -> None:
        self._answers = list(answers)
        self.requests: list[urllib.request.Request] = []

    def __call__(self, request: urllib.request.Request) -> bytes:
        self.requests.append(request)
        answer = self._answers.pop(0)
        if isinstance(answer, int):
            body = BytesIO(json.dumps({"error": {"code": "DatasetExecuteQueriesError", "message": f"answer {answer}"}}).encode("utf-8"))
            raise urllib.error.HTTPError(request.full_url, answer, "refused", email.message.Message(), body)
        return answer


ONE_ROW = json.dumps({"results": [{"tables": [{"rows": [{"Customer[State]": "WA", "[YTD Sales]": 1}]}]}]}).encode("utf-8")


def test_the_client_posts_the_query_to_the_model_with_the_token() -> None:
    sender = RecordingSender(ONE_ROW)

    result = subject.PowerBIExecuteQueries(lambda: "token-1", send=sender).run(MODEL_ID, "EVALUATE T")

    request = sender.requests[0]
    assert request.full_url == f"https://api.powerbi.com/v1.0/myorg/datasets/{MODEL_ID}/executeQueries"
    assert request.get_method() == "POST"
    assert request.get_header("Authorization") == "Bearer token-1"
    assert json.loads(request.data) == {"queries": [{"query": "EVALUATE T"}], "serializerSettings": {"includeNulls": True}}  # type: ignore[arg-type]
    assert result == result_of([["WA", 1]])


def test_the_client_waits_and_retries_when_power_bi_asks_it_to_slow_down() -> None:
    sender = RecordingSender(429, ONE_ROW)
    waits: list[float] = []

    result = subject.PowerBIExecuteQueries(lambda: "token", send=sender, wait=waits.append).run(MODEL_ID, "EVALUATE T")

    assert result == result_of([["WA", 1]])
    assert len(sender.requests) == 2 and waits == [30.0]


def test_a_refused_query_fails_with_power_bi_s_message() -> None:
    sender = RecordingSender(400)

    with pytest.raises(subject.QueryFailed, match="400: answer 400"):
        subject.PowerBIExecuteQueries(lambda: "token", send=sender).run(MODEL_ID, "EVALUATE T")


def test_a_model_identifier_that_is_not_one_is_never_sent() -> None:
    sender = RecordingSender(ONE_ROW)

    with pytest.raises(subject.QueryFailed):
        subject.PowerBIExecuteQueries(lambda: "token", send=sender).run("../../admin/groups", "EVALUATE T")
    assert sender.requests == []


def test_a_failed_sign_in_is_reported_as_a_failed_query() -> None:
    def no_token() -> str:
        raise RuntimeError("the managed identity is not set up")

    with pytest.raises(subject.QueryFailed, match="could not sign in to Power BI: the managed identity is not set up"):
        subject.PowerBIExecuteQueries(no_token, send=RecordingSender(ONE_ROW)).run(MODEL_ID, "EVALUATE T")
