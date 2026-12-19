"""convert_power_query_to_trino: M's meaning, worked out by a real Trino server.

Most tests here are SwissArmyBench's duckpq tests (tests/test_duckpq_semantics.py and test_duckpq_functions.py,
MIT License, Copyright (c) 2026 Dylan Brown) with the same M and the same expected answers: only the engine
changed, so the answers must not. The tests that are new here cover what Trino does differently from DuckDB
(row order, integer division, number text) and the ODBC sources."""

from __future__ import annotations

import base64
import datetime as dt
import io
import math
import struct
import zipfile
from collections.abc import Sequence
from typing import Any

import pytest
from trino.exceptions import TrinoUserError
from trino_test_server import needs_trino, query_result, query_rows, server_client

import convert_power_query_to_trino as converter

D = dt.date

T = (
    "#table(type table [id = Int64.Type, name = text, amount = number, day = date], {"
    '{1, "ann", 10.5, #date(2024, 1, 3)}, {2, "Bob", 200, #date(2024, 1, 31)}, '
    '{3, "ann", 150, #date(2024, 2, 29)}, {4, null, null, null}})'
)
SEMANTICS = (
    "#table(type table [a = Int64.Type, b = Int64.Type, t = text, x = number], {"
    '{7, 2, "apple", 0.5}, {-7, 2, "Banana", 1.5}, {null, null, null, 2.5}, {1, 0, "banana", -2.5}})'
)
TRIED = (
    "#table(type table [s = text, u = text, n = Int64.Type], {"
    '{"12", "1", 1}, {"x", "7", 2}, {null, "3", 3}, {"2.5", "4", 0}, {"y", "z", 5}})'
)
ODBC = 'Odbc.DataSource("dsn=Trino", [HierarchicalNavigation=true])'
NATION = f'{ODBC}{{[Name="tpch",Kind="Database"]}}[Data]{{[Name="tiny",Kind="Schema"]}}[Data]{{[Name="nation",Kind="Table"]}}[Data]'


def rows(expression: str) -> list[tuple[Any, ...]]:
    return query_rows(f"let T = {T} in {expression}")


def names(expression: str) -> list[str]:
    return list(query_result(f"let T = {T} in {expression}").column_names)


def value(expression: str) -> Any:
    """One value worked out per row, on a one-row table."""
    return query_rows(f'Table.AddColumn(#table({{"x"}}, {{{{1}}}}), "v", each {expression})')[0][1]


def column(expression: str) -> list[Any]:
    return [r[4] for r in query_rows(f'Table.AddColumn({SEMANTICS}, "v", each {expression})')]


def kept(test: str) -> list[Any]:
    return [r[0] for r in query_rows(f"Table.SelectRows({SEMANTICS}, each {test})")]


def tried(expression: str) -> list[Any]:
    return [r[3] for r in query_rows(f'Table.AddColumn({TRIED}, "v", each {expression})')]


def compiled_sql(text: str) -> str:
    query = converter.compile(text).query("Query")
    assert query.sql is not None, query.problem
    return query.sql


# ----- where M differs from SQL: the same answers as duckpq's own tests -----


@needs_trino
def test_null_equals_null() -> None:
    assert column("[a] = null") == [False, False, True, False]
    assert column("[a] = [b]") == [False, False, True, False]
    assert column("[a] <> null") == [True, True, False, True]
    assert kept("[a] = null") == [None]
    assert kept("[a] <> 7") == [-7, None, 1]


@needs_trino
def test_a_comparison_with_null_is_null_and_filters_the_row_out() -> None:
    assert column("[a] > 0") == [True, False, None, True]
    assert kept("[a] > 0") == [7, 1]


@needs_trino
def test_text_compares_by_code_point_and_by_case() -> None:
    assert column('[t] < "apple"') == [False, True, None, False]
    assert column('[t] = "banana"') == [False, False, False, True]
    assert [r[2] for r in query_rows(f'Table.Sort({SEMANTICS}, "t")')] == [None, "Banana", "apple", "banana"]


@needs_trino
def test_a_sort_puts_null_first_going_up_and_last_going_down() -> None:
    up = query_rows(f'Table.Sort({SEMANTICS}, {{"a", Order.Ascending}})')
    down = query_rows(f'Table.Sort({SEMANTICS}, {{"a", Order.Descending}})')
    assert [r[0] for r in up] == [None, -7, 1, 7]
    assert [r[0] for r in down] == [7, 1, -7, None]


@needs_trino
def test_text_contains_is_case_sensitive() -> None:
    assert column('Text.Contains([t], "b")') == [False, False, None, True]
    assert column('Text.Contains([t], "b", Comparer.OrdinalIgnoreCase)') == [False, True, None, True]
    assert column('Text.StartsWith([t], "B")') == [False, True, None, False]


@needs_trino
def test_division_is_never_integer_division() -> None:
    """7 / 2 is 3.5 in M even between whole numbers; Trino's own / between integers would give 3."""
    got = column("[a] / [b]")
    assert got[:3] == [3.5, -3.5, None] and math.isinf(got[3])
    assert column("Number.IntegerDivide([a], 2)") == [3, -3, None, 0]


@needs_trino
def test_number_round_rounds_halves_to_even() -> None:
    assert column("Number.Round([x])") == [0, 2, 2, -2]
    assert column("Number.Round([x], 0, RoundingMode.AwayFromZero)") == [1, 2, 3, -3]
    assert column("Int64.From([x])") == [0, 2, 2, -2]


@needs_trino
def test_positions_count_from_zero() -> None:
    assert column("Text.Middle([t], 1, 3)") == ["ppl", "ana", None, "ana"]
    assert column('Text.PositionOf([t], "a")') == [0, 1, None, 1]
    assert column("Text.At([t], 0)") == ["a", "B", None, "b"]
    assert query_rows(f'Table.AddColumn(#table({{"k"}}, {{{{1}}}}), "v", each {SEMANTICS}{{0}}[t])') == [(1, "apple")]
    assert query_rows('#table({"v"}, {{ {10, 20, 30}{0} }})') == [(10,)]


@needs_trino
def test_text_concatenation_with_null_is_null() -> None:
    assert column('[t] & "!"') == ["apple!", "Banana!", None, "banana!"]


@needs_trino
def test_list_count_counts_nulls_and_list_sum_skips_them() -> None:
    made = query_rows(
        f'Table.Group({SEMANTICS}, {{}}, {{{{"count", each List.Count([a])}}, {{"filled", each List.NonNullCount([a])}}, '
        '{"sum", each List.Sum([a])}})'
    )
    assert made == [(4, 3, 1)]


@needs_trino
def test_list_contains_never_answers_null() -> None:
    assert column("List.Contains({7, 1}, [a])") == [True, False, False, True]
    assert column("List.Contains({7, null}, [a])") == [True, False, True, False]


@needs_trino
def test_a_number_as_text_reads_as_m_writes_it() -> None:
    """M writes 1.5 and 2 where Trino's own CAST writes 1.5E0 and 2.0E0."""
    numbers = '#table(type table [x = number], {{1.5}, {2}, {12345678}, {0.1}, {null}})'
    assert [r[1] for r in query_rows(f'Table.AddColumn({numbers}, "v", each Text.From([x]))')] == ["1.5", "2", "12345678", "0.1", None]
    assert [r[0] for r in query_rows(f'Table.TransformColumnTypes({numbers}, {{{{"x", type text}}}})')] == ["1.5", "2", "12345678", "0.1", None]
    assert [r[1] for r in query_rows(f'Table.AddColumn({numbers}, "v", each Number.ToText([x]) & "!")')][:2] == ["1.5!", "2!"]


# ----- try ... otherwise per row -----


@needs_trino
def test_try_otherwise_an_error_row_takes_the_otherwise_value_and_a_good_row_keeps_its_own() -> None:
    assert tried("try Number.From([s]) otherwise 0")[:2] == [12.0, 0.0]
    assert tried("try Number.From([s]) otherwise 0")[3:] == [2.5, 0.0]
    assert tried("try Number.From([s]) * 2 otherwise -1")[:2] == [24.0, -1.0]
    assert tried("try Date.From([s]) otherwise #date(2000, 1, 1)")[1].isoformat() == "2000-01-01"


@needs_trino
def test_try_otherwise_a_null_that_is_no_error_stays_null_as_in_m() -> None:
    assert tried("try Number.From([s]) otherwise 0")[2] is None
    assert tried("try Number.From([s]) * 2 otherwise -1")[2] is None
    assert tried("try Number.From([s]) otherwise [n]") == [12.0, 2.0, None, 2.5, 5.0]


def test_try_otherwise_how_it_compiles() -> None:
    cast = compiled_sql(f'Table.AddColumn({TRIED}, "v", each try Number.From([s]) otherwise 0)')
    assert 'CASE WHEN "s" IS NULL THEN NULL ELSE COALESCE(TRY_CAST("s" AS DOUBLE), 0) END' in cast
    other = compiled_sql(f'Table.AddColumn({TRIED}, "v", each try Number.From([s]) * 2 otherwise -1)')
    assert "CASE WHEN try(ARRAY[" in other and "IS NULL THEN -1 ELSE element_at(try(ARRAY[" in other


@needs_trino
def test_try_catches_a_part_that_appears_twice_in_the_step() -> None:
    assert tried("try Number.From([s]) + Number.From([s]) otherwise -1") == [24.0, -1.0, None, 5.0, -1.0]
    assert tried("try Number.From([s]) + Number.From([s]) otherwise null") == [24.0, None, None, 5.0, None]
    two = "(try Number.From([s]) + 1 otherwise 0) + (try Number.From([s]) * 2 otherwise 0)"
    assert tried(two) == [37.0, 0.0, None, 8.5, 0.0]


@needs_trino
def test_try_otherwise_nested() -> None:
    inner = "try Number.From([s]) otherwise Number.From([u])"
    assert tried(f"try ({inner}) otherwise -5") == [12.0, 7.0, None, 2.5, -5.0]
    assert tried(f"try ({inner}) + Number.From([u]) otherwise -5") == [13.0, 14.0, None, 6.5, -5.0]


@needs_trino
def test_try_otherwise_in_a_filter_and_in_a_column_transform() -> None:
    assert [r[0] for r in query_rows(f"Table.SelectRows({TRIED}, each (try Number.From([s]) otherwise 0) > 2)")] == ["12", "2.5"]
    made = query_rows(f'Table.TransformColumns({TRIED}, {{{{"s", each try Number.From(_) otherwise -1}}}})')
    assert [r[0] for r in made] == [12.0, -1.0, None, 2.5, -1.0]


def test_try_with_no_otherwise_per_row_is_refused_with_its_line() -> None:
    (problem,) = converter.check(f'Table.AddColumn({TRIED},\n "v", each try Number.From([s]))')
    assert (problem.line, problem.column, problem.name) == (2, 12, "try")
    assert "otherwise" in problem.message


def test_try_refuses_an_error_of_the_query_s_own_with_its_line() -> None:
    (raised,) = converter.check(f'Table.AddColumn({TRIED}, "v", each try (if [n] > 2 then error "big" else [n]) otherwise 0)')
    assert raised.name == "try" and "error" in raised.message and raised.line == 1


def test_what_cannot_be_compiled_is_refused_even_inside_try() -> None:
    (problem,) = converter.check(f'Table.AddColumn({TRIED},\n "v", each try Text.Frobnicate([s]) otherwise 0)')
    assert (problem.line, problem.column, problem.name) == (2, 16, "Text.Frobnicate")


@needs_trino
def test_try_still_takes_its_otherwise_for_an_error_that_is_m_s_own() -> None:
    plain = {
        'try Number.From("x") otherwise 5': 5,
        'try 1 + "a" otherwise 5': 5,
        "try {1, 2}{5} otherwise 5": 5,
        'try error "no" otherwise 5': 5,
        "try 7 otherwise 5": 7,
    }
    for text, answer in plain.items():
        assert query_rows(f'#table({{"v"}}, {{{{{text}}}}})') == [(answer,)], text


@needs_trino
def test_plain_values_follow_the_same_rules() -> None:
    made = query_rows(
        'let a = null = null, b = "B" < "a", c = 7 / 2, d = Number.Round(2.5), e = 1 / 0 > 1000 in '
        '#table({"a", "b", "c", "d", "e"}, {{a, b, c, d, e}})'
    )
    assert made == [(True, True, 3.5, 2, True)]


# ----- the functions -----


@needs_trino
def test_select_rows() -> None:
    assert [r[0] for r in rows("Table.SelectRows(T, each [amount] > 100)")] == [2, 3]
    assert [r[0] for r in rows('Table.SelectRows(T, each [name] = "ann" and [amount] < 100)')] == [1]


@needs_trino
def test_select_remove_rename_reorder_columns() -> None:
    assert names('Table.SelectColumns(T, {"name", "id"})') == ["name", "id"]
    assert names('Table.SelectColumns(T, {"id", "zz"}, MissingField.Ignore)') == ["id"]
    assert rows('Table.SelectColumns(T, {"id", "zz"}, MissingField.UseNull)')[0] == (1, None)
    assert names('Table.RemoveColumns(T, {"day", "amount"})') == ["id", "name"]
    assert names('Table.RenameColumns(T, {{"id", "key"}, {"name", "who"}})') == ["key", "who", "amount", "day"]
    assert names("T[[name], [id]]") == ["name", "id"]
    assert names('Table.ReorderColumns(T, {"amount", "id"})') == ["amount", "name", "id", "day"]


@needs_trino
def test_transform_column_types() -> None:
    made = rows('Table.TransformColumnTypes(T, {{"id", type text}, {"amount", Int64.Type}})')
    assert made[0][0] == "1" and made[1][2] == 200 and isinstance(made[1][2], int)


@needs_trino
def test_add_duplicate_and_transform_columns() -> None:
    assert rows('Table.AddColumn(T, "double", each [amount] * 2, type number)')[0][4] == 21.0
    assert names('Table.DuplicateColumn(T, "name", "copy")')[-1] == "copy"
    assert [r[1] for r in rows('Table.TransformColumns(T, {{"name", Text.Upper, type text}})')] == ["ANN", "BOB", "ANN", None]
    assert [r[1] for r in rows('Table.TransformColumns(T, {"name", each Text.Start(_, 1)})')][:2] == ["a", "B"]


@needs_trino
def test_replace_value() -> None:
    assert [r[1] for r in rows('Table.ReplaceValue(T, null, "nobody", Replacer.ReplaceValue, {"name"})')] == ["ann", "Bob", "ann", "nobody"]
    assert [r[1] for r in rows('Table.ReplaceValue(T, "an", "AN", Replacer.ReplaceText, {"name"})')] == ["ANn", "Bob", "ANn", None]


@needs_trino
def test_fill_down_and_up() -> None:
    gaps = '#table({"a", "b"}, {{1, "x"}, {null, null}, {3, null}, {null, "y"}})'
    assert query_rows(f'Table.FillDown({gaps}, {{"a", "b"}})') == [(1, "x"), (1, "x"), (3, "x"), (3, "y")]
    assert query_rows(f'Table.FillUp({gaps}, {{"a"}})') == [(1, "x"), (3, None), (3, None), (None, "y")]


@needs_trino
def test_distinct() -> None:
    twice = '#table({"a", "b"}, {{1, "x"}, {1, "x"}, {1, "y"}, {2, "x"}})'
    assert query_rows(f"Table.Distinct({twice})") == [(1, "x"), (1, "y"), (2, "x")]
    assert query_rows(f'Table.Distinct({twice}, {{"a"}})') == [(1, "x"), (2, "x")]


@needs_trino
def test_sort_first_n_skip_range() -> None:
    assert [r[0] for r in rows('Table.Sort(T, {{"amount", Order.Descending}})')] == [2, 3, 1, 4]
    assert [r[0] for r in rows('Table.Sort(T, {{"name", Order.Ascending}, {"id", Order.Descending}})')] == [4, 2, 3, 1]
    assert [r[0] for r in rows('Table.FirstN(Table.Sort(T, "id"), 2)')] == [1, 2]
    assert [r[0] for r in rows("Table.Skip(T, 3)")] == [4]
    assert [r[0] for r in rows("Table.Range(T, 1, 2)")] == [2, 3]


@needs_trino
def test_group_with_each_aggregate() -> None:
    made = rows(
        'Table.Sort(Table.Group(T, {"name"}, {{"total", each List.Sum([amount]), type number}, '
        '{"n", each Table.RowCount(_), Int64.Type}, {"avg", each List.Average([amount])}, '
        '{"low", each List.Min([amount])}, {"high", each List.Max([amount])}, '
        '{"count", each List.Count([amount])}}), "name")'
    )
    assert made == [
        (None, None, 1, None, None, None, 1),
        ("Bob", 200.0, 1, 200.0, 200.0, 200.0, 1),
        ("ann", 160.5, 2, 80.25, 10.5, 150.0, 2),
    ]
    assert rows('Table.Group(T, {}, {{"n", each Table.RowCount(_)}})') == [(4,)]


@needs_trino
def test_group_first_last_median_product_and_combine_follow_the_rows_order() -> None:
    """Each group comes where its first row came (ann, Bob, then null), and List.First is its first row."""
    made = rows(
        'Table.Group(T, {"name"}, {{"first", each List.First([id])}, {"last", each List.Last([id])}, '
        '{"median", each List.Median([amount])}, {"product", each List.Product([amount])}, '
        '{"names", each Text.Combine([name], "|")}})'
    )
    assert made == [("ann", 1, 3, 80.25, 1575.0, "ann|ann"), ("Bob", 2, 2, 200.0, 200.0, "Bob"), (None, 4, 4, None, None, "")]


@needs_trino
def test_nested_join_then_expand_and_join() -> None:
    regions = '#table({"who", "region"}, {{"ann", "North"}, {"zed", "West"}})'
    joined = rows(f'Table.ExpandTableColumn(Table.NestedJoin(T, {{"name"}}, {regions}, {{"who"}}, "r", JoinKind.LeftOuter), "r", {{"region"}}, {{"Region"}})')
    assert [(r[0], r[4]) for r in joined] == [(1, "North"), (2, None), (3, "North"), (4, None)]
    inner = rows(f'Table.Join(T, "name", {regions}, "who", JoinKind.Inner)')
    assert sorted(r[0] for r in inner) == [1, 3] and len(inner[0]) == 6
    anti = rows(f'Table.RemoveColumns(Table.NestedJoin(T, "name", {regions}, "who", "r", JoinKind.LeftAnti), "r")')
    assert [r[0] for r in anti] == [2, 4]
    assert len(rows(f'Table.Join(T, "name", {regions}, "who", JoinKind.FullOuter)')) == 5


@needs_trino
def test_a_join_matches_null_with_null_as_m_does() -> None:
    joined = rows('Table.Join(T, "name", #table({"who", "note"}, {{null, "no name"}}), "who")')
    assert [(r[0], r[5]) for r in joined] == [(4, "no name")]


@needs_trino
def test_combine_by_column_name_keeps_each_table_s_rows_in_turn() -> None:
    made = query_result('Table.Combine({#table({"a", "b"}, {{1, "x"}, {3, "z"}}), #table({"b", "c"}, {{"y", true}})})')
    assert made.column_names == ("a", "b", "c") and made.rows == ((1, "x", None), (3, "z", None), (None, "y", True))
    assert query_rows('#table({"a"}, {{1}}) & #table({"a"}, {{2}})') == [(1,), (2,)]


@needs_trino
def test_promote_headers_on_a_literal() -> None:
    made = query_result('Table.PromoteHeaders(#table({"Column1", "Column2"}, {{"id", "name"}, {1, "ann"}}))')
    assert made.column_names == ("id", "name") and made.rows == ((1, "ann"),)


@needs_trino
def test_unpivot_and_pivot() -> None:
    wide = '#table({"id", "jan", "feb"}, {{1, 10, 20}, {2, null, 5}})'
    long = query_result(f'Table.UnpivotOtherColumns({wide}, {{"id"}}, "month", "value")')
    assert long.column_names == ("id", "month", "value")
    assert long.rows == ((1, "jan", 10), (1, "feb", 20), (2, "feb", 5))
    assert query_result(f'Table.Unpivot({wide}, {{"jan", "feb"}}, "month", "value")').rows == long.rows
    back = query_result(
        f'let L = Table.UnpivotOtherColumns({wide}, {{"id"}}, "month", "value") in '
        'Table.Sort(Table.Pivot(L, List.Distinct(L[month]), "month", "value", List.Sum), "id")'
    )
    assert back.column_names == ("id", "jan", "feb") and back.rows == ((1, 10, 20), (2, None, 5))


@needs_trino
def test_split_column_by_a_delimiter() -> None:
    made = query_result(
        'Table.SplitColumn(#table({"id", "code"}, {{1, "a-b"}, {2, "c"}}), "code", '
        'Splitter.SplitTextByDelimiter("-", QuoteStyle.Csv), {"left", "right"})'
    )
    assert made.column_names == ("id", "left", "right") and made.rows == ((1, "a", "b"), (2, "c", None))


@needs_trino
def test_buffer_index_and_the_small_ones() -> None:
    assert rows("Table.Buffer(T)") == rows("T")
    assert [r[4] for r in rows('Table.AddIndexColumn(T, "i", 1, 1)')] == [1, 2, 3, 4]
    assert value(f"Table.RowCount({T})") == 4
    assert value(f"List.Sum({T}[amount])") == 360.5
    assert value(f"{T}{{1}}[name]") == "Bob"
    assert value(f"{T}{{[id = 3]}}[amount]") == 150


SCALARS: Sequence[tuple[str, Any]] = [
    ('Text.Upper("aBc")', "ABC"),
    ('Text.Lower("aBc")', "abc"),
    ('Text.Trim("  a b \t")', "a b"),
    ('Text.Start("abcdef", 2)', "ab"),
    ('Text.End("abcdef", 2)', "ef"),
    ('Text.Middle("abcdef", 2, 3)', "cde"),
    ('Text.Contains("Hello", "ell")', True),
    ('Text.Contains("Hello", "ELL", Comparer.OrdinalIgnoreCase)', True),
    ('Text.StartsWith("Hello", "He")', True),
    ('Text.EndsWith("Hello", "lo")', True),
    ('Text.Replace("a-b-c", "-", "+")', "a+b+c"),
    ('Text.Length("héllo")', 5),
    ("Text.From(12)", "12"),
    ("Text.From(true)", "true"),
    ('Text.PositionOf("abc", "c")', 2),
    ('Text.Combine({"a", null, "b"}, "-")', "a-b"),
    ('Text.BeforeDelimiter("a@b", "@")', "a"),
    ('Text.AfterDelimiter("a@b", "@")', "b"),
    ('Text.PadStart("7", 3, "0")', "007"),
    ("Number.Round(2.345, 2)", 2.35),
    ("Number.RoundDown(2.9)", 2),
    ("Number.RoundUp(2.1)", 3),
    ('Number.From("12.5")', 12.5),
    ("Number.Abs(-3)", 3),
    ("Number.Mod(7, 3)", 1),
    ("Number.IntegerDivide(7, 2)", 3),
    ("Number.Power(2, 10)", 1024),
    ('Int64.From("42")', 42),
    ("Date.Year(#date(2024, 2, 29))", 2024),
    ("Date.Month(#date(2024, 2, 29))", 2),
    ("Date.Day(#date(2024, 2, 29))", 29),
    ('Date.From("2024-02-29")', D(2024, 2, 29)),
    ("Date.From(#datetime(2024, 2, 29, 13, 0, 0))", D(2024, 2, 29)),
    ("Date.StartOfMonth(#date(2024, 2, 29))", D(2024, 2, 1)),
    ("Date.EndOfMonth(#date(2024, 2, 3))", D(2024, 2, 29)),
    ("Date.AddDays(#date(2024, 2, 28), 2)", D(2024, 3, 1)),
    ("Date.AddMonths(#date(2024, 1, 31), 1)", D(2024, 2, 29)),
    ("Date.QuarterOfYear(#date(2024, 5, 1))", 2),
    ("List.Sum({1, 2, 3.5})", 6.5),
    ("List.Count({1, null, 3})", 3),
    ("List.Max({1, 9, 3})", 9),
    ("List.Min({4, 2, 8})", 2),
    ("List.Count(List.Distinct({1, 1, 2}))", 2),
    ("List.Contains({1, 2}, 2)", True),
    ('List.Contains({"a", "b"}, "c")', False),
    ('Logical.From("true")', True),
    ("Logical.From(0)", False),
    ("Value.Is(1, type number)", True),
    ('Value.Is("a", type number)', False),
    ("if 1 > 2 then 1 else 2", 2),
    ('try Number.From("x") otherwise null', None),
    ("null ?? 5", 5),
]


@needs_trino
@pytest.mark.parametrize(("expression", "expected"), SCALARS)
def test_each_scalar_function_on_a_row(expression: str, expected: Any) -> None:
    got = value(expression)
    assert got == (pytest.approx(expected) if isinstance(expected, float) else expected)


ROW_EXPRESSIONS: Sequence[tuple[str, Any]] = [
    ("Text.Upper([t])", "ABC"),
    ("Text.Start([t], 2)", "ab"),
    ("Text.End([t], 2)", "bc"),
    ("Text.End([t], 9)", "abc"),
    ('Text.Contains([t], "B")', False),
    ('Text.EndsWith([t], "bc")', True),
    ('Text.EndsWith([t], "abcd")', False),
    ("Text.PadStart([t], 5)", "  abc"),
    ("Text.PadStart([t], 2)", "abc"),
    ("Text.Repeat([t], 2)", "abcabc"),
    ('Text.Trim("xxabcxx", "x")', "abc"),
    ("Text.Length([t])", 3),
    ("[n] + 1", 8),
    ("[n] / 2", 3.5),
    ("Number.Round([n] / 2)", 4),
    ("Number.Round(2.5 + [n] - 7)", 2),
    ("Number.Round([n] + 0.125, 2)", 7.12),
    ("Number.Power([n], 2)", 49),
    ("Number.Sqrt([n] * 7)", 7),
    ("Number.IsNaN([n] / 1)", False),
    ("List.Contains({7, 8}, [n])", True),
    ("List.Max({[n], null, 3})", 7),
    ("List.Sum({[n], null, 3})", 10),
    ("List.Average({[n], 3})", 5),
    ("Value.Is([t], type text)", True),
    ("Value.Is([n], type text)", False),
    ("Value.Is([n], type number)", True),
    ('if [n] > 5 then "big" else "small"', "big"),
    ('[t] & "!"', "abc!"),
    ("not ([n] = 7)", False),
    ("Date.Year(#date(2024, 2, [n]))", 2024),
    ("Date.DayOfYear(#date(2024, 2, [n]))", 38),
    ('Date.MonthName(#date(2024, 2, [n]))', "February"),
    ('Date.DayOfWeekName(#date(2024, 2, [n]))', "Wednesday"),
    ("Date.DaysInMonth(#date(2024, 2, [n]))", 29),
    ("Date.IsLeapYear(#date(2024, 2, [n]))", True),
    ("Date.EndOfYear(#date(2024, 2, [n]))", D(2024, 12, 31)),
    ("Date.AddYears(#date(2024, 2, [n]), 1)", D(2025, 2, 7)),
    ("Date.AddQuarters(#date(2024, 2, [n]), 1)", D(2024, 5, 7)),
    ("Time.Hour(#datetime(2024, 2, 7, [n], 30, 0))", 7),
    ("#duration([n], 0, 0, 0) = #duration(7, 0, 0, 0)", True),
    ("Character.ToNumber([t])", 97),
    ("Character.FromNumber([n] + 90)", "a"),
]


@needs_trino
@pytest.mark.parametrize(("expression", "expected"), ROW_EXPRESSIONS)
def test_a_row_expression_over_columns(expression: str, expected: Any) -> None:
    table = '#table(type table [t = text, n = Int64.Type], {{"abc", 7}})'
    got = query_rows(f'Table.AddColumn({table}, "v", each {expression})')[0][2]
    assert got == (pytest.approx(expected) if isinstance(expected, float) else expected)


@needs_trino
@pytest.mark.parametrize("expression", ["#date(2024, 2, [n])", "#datetime(2024, 2, 7, 1, 2, [n])"])
def test_a_date_with_a_null_part_is_null(expression: str) -> None:
    table = '#table(type table [t = text, n = Int64.Type], {{"abc", null}})'
    assert query_rows(f'Table.AddColumn({table}, "v", each {expression})')[0][2] is None


@needs_trino
def test_a_datetime_with_seconds_out_of_range_raises_as_in_power_query() -> None:
    table = '#table(type table [t = text, n = Int64.Type], {{"abc", 1239}})'
    with pytest.raises(TrinoUserError, match="cannot be cast to timestamp"):
        query_rows(f'Table.AddColumn({table}, "v", each #datetime(2024, 2, 7, 1, 2, [n]))')


@needs_trino
def test_a_function_written_in_the_file_runs_per_row() -> None:
    made = query_rows(
        'let Double = (v) => v * 2, Label = (v as number) => if v > 100 then "big" else "small" in '
        f'Table.AddColumn(Table.AddColumn({T}, "d", each Double([amount])), "l", each Label([amount]))'
    )
    assert [(r[4], r[5]) for r in made[:2]] == [(21.0, "small"), (400.0, "big")]


def test_functions_lists_what_runs() -> None:
    listed = converter.functions()
    for name in ("Table.SelectRows", "Table.Group", "Text.Upper", "Number.Round", "Date.AddDays", "List.Sum", "Odbc.DataSource", "Odbc.Query"):
        assert name in listed


def test_the_sql_is_trino_s_and_names_nothing_of_duckdb() -> None:
    sql = compiled_sql(
        f'let T = {T}, S = Table.Sort(T, "name"), D = Table.Distinct(S, {{"name"}}), F = Table.FillDown(D, {{"amount"}}) in '
        'Table.AddColumn(F, "v", each Text.End([name], 1) & Text.Repeat("x", 2) & Text.From(Number.Round([amount])))'
    )
    for duckdb_only in ("QUALIFY", "list_extract", "list_transform", "lambda", "string_split", "round_even", "instr(", "left(", "right("):
        assert duckdb_only not in sql


# ----- row order: Trino keeps no order through a subquery, M does -----


@needs_trino
def test_a_sort_then_first_n_keeps_the_top_rows() -> None:
    """Trino drops a subquery's ORDER BY: the order is carried to the LIMIT and to the end instead."""
    made = query_rows(f'let S = Table.Sort({NATION}, {{{{"nationkey", Order.Descending}}}}) in Table.FirstN(S, 3)')
    assert [r[0] for r in made] == [24, 23, 22]


@needs_trino
def test_a_sort_is_kept_through_the_steps_after_it() -> None:
    made = query_rows(
        f'let S = Table.Sort({NATION}, {{{{"name", Order.Descending}}}}), '
        'A = Table.AddColumn(S, "code", each Text.Start([name], 3)), '
        'R = Table.RenameColumns(A, {{"name", "country"}}), '
        'C = Table.SelectColumns(R, {"code", "country"}), '
        'F = Table.SelectRows(C, each [country] <> "VIETNAM"), '
        'T = Table.TransformColumnTypes(F, {{"country", type text}}) in T'
    )
    assert [r[1] for r in made[:3]] == ["UNITED STATES", "UNITED KINGDOM", "SAUDI ARABIA"]
    assert [r[1] for r in made] == sorted((r[1] for r in made), reverse=True)


@needs_trino
def test_an_index_after_a_sort_numbers_the_sorted_rows() -> None:
    made = query_rows(f'let S = Table.Sort({NATION}, "name") in Table.AddIndexColumn(Table.SelectColumns(S, {{"name"}}), "i", 1)')
    assert made[:2] == [("ALGERIA", 1), ("ARGENTINA", 2)] and made[-1] == ("VIETNAM", 25)


@needs_trino
def test_a_group_after_a_sort_takes_its_rows_in_the_sorted_order() -> None:
    made = query_rows(
        f'let S = Table.Sort({NATION}, {{{{"nationkey", Order.Descending}}}}), '
        'G = Table.Group(S, {"regionkey"}, {{"first", each List.First([name])}, {"names", each Text.Combine([name], ",")}}) in G'
    )
    assert made[0][0] == 1 and made[0][1] == "UNITED STATES"
    assert made[0][2].startswith("UNITED STATES,PERU,CANADA")


@needs_trino
def test_a_sort_breaks_ties_by_the_order_before_it() -> None:
    made = query_rows(f'let S = Table.Sort({NATION}, "name"), R = Table.Sort(S, "regionkey") in Table.SelectColumns(R, {{"regionkey", "name"}})')
    assert made[:5] == [(0, "ALGERIA"), (0, "ETHIOPIA"), (0, "KENYA"), (0, "MOROCCO"), (0, "MOZAMBIQUE")]


# ----- ODBC sources: every one is Trino -----


def test_odbc_navigation_names_the_trino_table() -> None:
    source = converter.Source("m_source_0", "Odbc.DataSource", ("dsn=Trino",), ({"Name": "tpch", "Kind": "Database"}, {"Name": "tiny", "Kind": "Schema"}, {"Name": "nation", "Kind": "Table"}))
    assert converter.trino_relation(source) == '"tpch"."tiny"."nation"'
    two = converter.Source("m_source_0", "Odbc.DataSource", ("dsn=Trino",), ({"Name": "tiny"}, {"Name": "nation"}))
    assert converter.trino_relation(two) == '"tiny"."nation"'
    native = converter.Source("m_source_0", "Odbc.DataSource", ("dsn=Trino",), (), "select 1 as a;\n")
    assert converter.trino_relation(native) == "(select 1 as a)"
    with pytest.raises(converter.NotTrinoSql):
        converter.trino_relation(converter.Source("m_source_0", "Odbc.DataSource", ("dsn=Trino",), ({"Name": "a"}, {"Name": "b"}, {"Name": "c"}, {"Name": "d"})))
    with pytest.raises(converter.NotTrinoSql):
        converter.trino_relation(converter.Source("m_source_0", "Odbc.DataSource", ("dsn=Trino",), ({"Name": "tpch", "Kind": "Database"},), "select 1"))


@needs_trino
def test_an_odbc_table_is_read_by_its_columns_and_composed_into_one_query() -> None:
    conversion = converter.convert(
        f'section Section1;\nshared Nations = let\n  Source = {NATION},\n'
        '  Asia = Table.SelectRows(Source, each [regionkey] = 2),\n'
        '  Named = Table.SelectColumns(Asia, {"name"})\nin Named;',
        server_client(),
    )
    query = conversion.query("Nations")
    assert query.connection == "dsn=Trino" and query.columns == ("name",)
    assert '"tpch"."tiny"."nation"' in query.sql
    assert sorted(r[0] for r in server_client().run("dsn=Trino", query.sql).rows) == ["CHINA", "INDIA", "INDONESIA", "JAPAN", "VIETNAM"]


@needs_trino
def test_odbc_query_and_value_native_query_run_their_sql_on_trino() -> None:
    native = query_rows('let S = Odbc.Query("dsn=Trino", "select name, regionkey from tpch.tiny.nation where nationkey < 3") in Table.Sort(S, "name")')
    assert native == [("ALGERIA", 0), ("ARGENTINA", 1), ("BRAZIL", 1)]
    through = query_rows(f'let S = Value.NativeQuery({ODBC}, "select count(*) as n from tpch.tiny.region") in S')
    assert through == [(5,)]


@needs_trino
def test_a_connection_record_is_the_connection_string() -> None:
    conversion = converter.convert('let S = Odbc.DataSource([dsn="Trino", catalog="tpch"]){[Name="tpch"]}[Data]{[Name="tiny"]}[Data]{[Name="region"]}[Data] in S', server_client())
    assert conversion.query("Query").connection == "dsn=Trino;catalog=tpch"


@needs_trino
def test_a_query_that_names_another_reads_it_inline() -> None:
    conversion = converter.convert(
        f"section Section1;\nshared Base = {NATION};\nshared Counted = Table.Group(Base, {{\"regionkey\"}}, {{{{\"n\", each Table.RowCount(_), Int64.Type}}}});",
        server_client(),
    )
    counted = conversion.query("Counted")
    assert sorted(server_client().run("", counted.sql).rows) == [(0, 5), (1, 5), (2, 5), (3, 5), (4, 5)]
    assert [q.name for q in conversion.queries] == ["Base", "Counted"]


@needs_trino
def test_a_pivot_reads_the_column_s_values_from_trino_first() -> None:
    made = query_result(
        f'let S = Table.SelectColumns(Table.SelectRows({NATION}, each [nationkey] < 4), {{"name", "regionkey"}}) in '
        'Table.Pivot(S, List.Distinct(S[name]), "name", "regionkey", List.Sum)'
    )
    assert made.column_names == ("ALGERIA", "ARGENTINA", "BRAZIL", "CANADA") and made.rows == ((0, 1, 1, 1),)


@needs_trino
def test_what_is_not_odbc_is_left_with_its_reason() -> None:
    conversion = converter.convert(
        'section Section1;\nshared Files = Csv.Document(File.Contents("C:\\\\data\\\\orders.csv"));\n'
        'shared Server = Sql.Database("srv", "db"){[Schema="dbo", Item="orders"]}[Data];\n'
        "shared Broken = Table.Frobnicate(1);\n"
        f"shared Good = {NATION};",
        server_client(),
    )
    assert [q.name for q in conversion.queries] == ["Good"]
    reasons = {u.name: u.reason for u in conversion.left_untouched}
    assert "only ODBC sources are read through Trino" in reasons["Files"]
    assert "only ODBC sources are read through Trino" in reasons["Server"]
    assert "Table.Frobnicate" in reasons["Broken"]


@needs_trino
def test_a_table_trino_does_not_have_is_left_with_trino_s_answer() -> None:
    missing = f'{ODBC}{{[Name="tpch",Kind="Database"]}}[Data]{{[Name="tiny",Kind="Schema"]}}[Data]{{[Name="nowhere",Kind="Table"]}}[Data]'
    conversion = converter.convert(missing, server_client())
    (left,) = conversion.left_untouched
    assert "nowhere" in left.reason and not conversion.queries


def test_a_query_reading_no_odbc_source_has_no_connection() -> None:
    class NoServer:
        def run(self, connection: str, sql: str) -> converter.QueryResult:
            raise AssertionError("nothing should be asked of Trino")

    conversion = converter.convert('#table({"a"}, {{1}})', NoServer())
    assert conversion.query("Query").connection is None


def test_queries_reading_two_different_connections_are_left() -> None:
    class Columns:
        def run(self, connection: str, sql: str) -> converter.QueryResult:
            return converter.QueryResult(("a",), ())

    one = 'Odbc.DataSource("dsn=One"){[Name="a"]}[Data]'
    two = 'Odbc.DataSource("dsn=Two"){[Name="a"]}[Data]'
    conversion = converter.convert(f"Table.Combine({{{one}, {two}}})", Columns())
    (left,) = conversion.left_untouched
    assert "dsn=One" in left.reason and "dsn=Two" in left.reason


# ----- the workbook's Power Query -----


def data_mashup_workbook(section: str) -> bytes:
    """A workbook holding a Data Mashup as Excel writes one ([MS-QDEFF]): base64 in customXml, UTF-16."""
    package = io.BytesIO()
    with zipfile.ZipFile(package, "w") as inner:
        inner.writestr("[Content_Types].xml", "<Types/>")
        inner.writestr("Formulas/Section1.m", "\ufeff" + section)
    fields = (package.getvalue(), b"<Permissions/>", b"<Metadata/>", b"")
    stream = struct.pack("<I", 0) + b"".join(struct.pack("<I", len(f)) + f for f in fields)
    item = f'<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">{base64.b64encode(stream).decode()}</DataMashup>'
    workbook = io.BytesIO()
    with zipfile.ZipFile(workbook, "w") as outer:
        outer.writestr("xl/workbook.xml", "<workbook/>")
        outer.writestr("customXml/item1.xml", b"\xff\xfe" + item.encode("utf-16-le"))
    return workbook.getvalue()


def test_the_power_query_is_read_out_of_the_workbook() -> None:
    section = 'section Section1;\r\n\r\nshared Orders = let Source = 1 in Source;'
    assert converter.read_power_query(data_mashup_workbook(section)) == section


def test_a_workbook_with_no_power_query_reads_as_none() -> None:
    workbook = io.BytesIO()
    with zipfile.ZipFile(workbook, "w") as outer:
        outer.writestr("xl/workbook.xml", "<workbook/>")
    assert converter.read_power_query(workbook.getvalue()) is None
