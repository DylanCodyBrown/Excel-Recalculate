"""Tests for extract_power_query.py: the M of workbooks and Power BI files."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook

import extract_power_query as subject
from tools.power_query_parts import (
    add_power_query_table,
    attach_power_query,
    data_mashup_stream,
)

SECTION = """section Section1;

shared Sales = let
    Source = Odbc.DataSource("dsn=Trino", [HierarchicalNavigation=true]),
    // a comment with a ; in it
    Text = "a ; inside text and a "" quote"
in
    Source;

/* a block comment; with a semicolon */
shared #"Sales by Region" = Table.Group(Sales, {"Region"}, {{"Total", each List.Sum([Amount]), type number}});
"""


def power_query_workbook(folder: Path) -> Path:
    workbook = Workbook()
    add_power_query_table(workbook, "Data", "A1", ["Region"], [["North"]])
    path = folder / "queries.xlsx"
    workbook.save(path)
    attach_power_query(path, "Sales", SECTION)
    return path


def power_bi_file(parts: dict[str, bytes]) -> bytes:
    content = io.BytesIO()
    with zipfile.ZipFile(content, "w") as archive:
        for name, part in parts.items():
            archive.writestr(name, part)
    return content.getvalue()


def test_a_workbooks_queries_are_each_named_with_their_m(tmp_path: Path) -> None:
    extracted = subject.extract_power_query(power_query_workbook(tmp_path).read_bytes(), "queries.xlsx")

    assert extracted.file_kind == "Excel workbook"
    assert extracted.section == SECTION
    assert [query.name for query in extracted.queries] == ["Sales", "Sales by Region"]
    assert extracted.queries[0].expression.startswith("let\n    Source = Odbc.DataSource(")
    assert extracted.queries[0].expression.endswith("in\n    Source")
    assert extracted.queries[1].expression == 'Table.Group(Sales, {"Region"}, {{"Total", each List.Sum([Amount]), type number}})'


def test_a_workbook_without_power_query_has_no_queries(tmp_path: Path) -> None:
    path = tmp_path / "plain.xlsx"
    Workbook().save(path)

    extracted = subject.extract_power_query(path.read_bytes(), "plain.xlsx")

    assert (extracted.section, extracted.queries) == (None, ())


def test_a_power_bi_files_data_mashup_is_read_like_a_workbooks() -> None:
    content = power_bi_file({"DataMashup": data_mashup_stream(SECTION), "Version": b"1.28"})

    extracted = subject.extract_power_query(content, "report.pbix")

    assert extracted.file_kind == "Power BI file"
    assert [query.name for query in extracted.queries] == ["Sales", "Sales by Region"]


def test_a_templates_model_schema_gives_its_shared_expressions_and_each_tables_m() -> None:
    schema = {
        "model": {
            "expressions": [{"name": "Server", "kind": "m", "expression": ['"trino.example.com" meta [IsParameterQuery=true]']}],
            "tables": [
                {"name": "Sales", "partitions": [{"name": "Sales-1", "source": {"type": "m", "expression": ["let", "    Source = 1", "in", "    Source"]}}]},
                {"name": "Calendar", "partitions": [{"name": "Calendar", "source": {"type": "calculated", "expression": "CALENDARAUTO()"}}]},
            ],
        }
    }
    content = power_bi_file({"DataModelSchema": json.dumps(schema).encode("utf-16")})

    extracted = subject.extract_power_query(content, "report.pbit")

    assert extracted.file_kind == "Power BI template"
    assert [(query.name, query.table, query.is_shared_query) for query in extracted.queries] == [("Server", None, True), ("Sales", "Sales", False)]
    assert extracted.queries[1].expression == "let\n    Source = 1\nin\n    Source"


def test_a_tables_partition_that_repeats_a_section_query_is_listed_once() -> None:
    schema = {"model": {"tables": [{"name": "Sales", "partitions": [{"source": {"type": "m", "expression": "Sales"}}]}]}}
    content = power_bi_file({"DataMashup": data_mashup_stream(SECTION), "DataModelSchema": json.dumps(schema).encode("utf-8")})

    extracted = subject.extract_power_query(content, "report.pbit")

    assert [query.name for query in extracted.queries] == ["Sales", "Sales by Region"]


@pytest.mark.parametrize(("content", "file_name", "reason"), [(b"not a zip", "book.xlsx", "cannot be read"), (b"", "notes.txt", "is not a workbook")])
def test_a_file_that_cannot_be_read_says_why(content: bytes, file_name: str, reason: str) -> None:
    with pytest.raises(subject.NotAPowerQueryFile, match=reason):
        subject.extract_power_query(content, file_name)


def test_an_unclosed_text_in_the_section_is_refused() -> None:
    with pytest.raises(subject.SectionNotSplit, match="never closed"):
        subject.queries_of_section('section Section1;\nshared A = "open;\n')


def test_the_command_line_prints_json_and_exits_two_for_an_unreadable_file(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    assert subject.main([str(power_query_workbook(tmp_path)), "--json"]) == 0
    assert [query["name"] for query in json.loads(capsys.readouterr().out)["queries"]] == ["Sales", "Sales by Region"]
    broken = tmp_path / "broken.xlsx"
    broken.write_bytes(b"nope")
    assert subject.main([str(broken)]) == subject.EXIT_CODE_UNREADABLE


def test_an_error_without_a_message_is_reported_by_its_kind() -> None:
    assert subject.first_line_of(ValueError()) == "ValueError"
    assert subject.first_line_of(ValueError("first\nsecond")) == "first"
