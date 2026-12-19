"""Runs the same M through SwissArmyBench's duckpq (DuckDB) and through convert_power_query_to_trino (a real
Trino), and lists every expression whose rows differ. A difference is a question, not an answer: either side
may be the one that departs from M.

    python tools/differential/power_query_duckdb_versus_trino.py /path/to/swissarmybench/src [host:port]
"""

from __future__ import annotations

import datetime as dt
import importlib
import math
import sys
from collections.abc import Callable, Sequence
from decimal import Decimal
from functools import partial
from pathlib import Path
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

import convert_power_query_to_trino as converter

ROWS = (
    "#table(type table [n = Int64.Type, x = number, t = text, d = date, s = text, b = logical], {"
    '{7, 2.5, "Apple pie", #date(2024, 2, 29), "12", true}, '
    '{-3, -0.5, "  padded  ", #date(2023, 12, 31), "x", false}, '
    '{0, 1234.5678, "", #date(2024, 1, 1), "2.5", null}, '
    "{null, null, null, null, null, null}})"
)

EXPRESSIONS: Sequence[str] = (
    # text
    "Text.Upper([t])", "Text.Lower([t])", "Text.Trim([t])", "Text.TrimStart([t])", "Text.TrimEnd([t])",
    'Text.Trim([t], "A")', "Text.Start([t], 3)", "Text.Start([t], 0)", "Text.End([t], 3)", "Text.End([t], 20)",
    "Text.Middle([t], 2)", "Text.Middle([t], 2, 3)", "Text.Range([t], 1, 2)", "Text.At([t], 1)", "Text.Length([t])",
    'Text.Replace([t], "p", "P")', "Text.From([n])", "Text.From([x])", "Text.From([b])", "Text.From([d])",
    "Text.Reverse([t])", "Text.Repeat([t], 2)", 'Text.PadStart([s], 4, "0")', 'Text.PadEnd([s], 4, "-")',
    'Text.PadStart([t], 3)', 'Text.PositionOf([t], "p")', 'Text.Contains([t], "pie")', 'Text.Contains([t], "PIE", Comparer.OrdinalIgnoreCase)',
    'Text.StartsWith([t], "App")', 'Text.EndsWith([t], "pie")', 'Text.EndsWith([t], "")', 'Text.BeforeDelimiter([t], " ")',
    'Text.AfterDelimiter([t], " ")', 'Text.Combine({[t], "!"}, "-")', '[t] & "|"', "Number.ToText([x])",
    # numbers
    "Number.From([s])", "Number.FromText([s])", "Number.Abs([x])", "Number.Sign([x])", "Number.Sqrt(Number.Abs([x]))",
    "Number.Power([n], 2)", "Number.Mod([n], 4)", "Number.IntegerDivide([n], 2)", "Number.RoundDown([x])", "Number.RoundUp([x])",
    "Number.IsEven([n])", "Number.IsOdd([n])", "Number.Round([x])", "Number.Round([x], 1)", "Number.Round([x], 2)",
    "Number.Round([x], 0, RoundingMode.AwayFromZero)", "Int64.From([x])", "Int32.From([x])", "Double.From([n])",
    "Currency.From([x])", "[n] / 2", "[x] * [n]", "[n] - [x]", "-[n]", "[n] / 0",
    # logical and comparisons
    "Logical.From([n])", "[n] = null", "[n] <> 7", "[t] < \"B\"", "[b] and true", "[b] or false", "not [b]",
    "[n] ?? 99", 'if [n] > 0 then "plus" else "not"', "Value.Is([n], type number)", "Value.Is([t], type text)",
    "Value.Is([d], type date)", "[n] is number", "[t] is text", "[d] is date", "[n] is nullable number",
    "List.Contains({7, 0}, [n])", "List.Contains({7, null}, [n])", "List.Max({[n], [x]})", "List.Min({[n], [x], null})",
    "List.Sum({[n], [x]})", "List.Average({[n], [x]})", "List.Count({[n], null})", "List.NonNullCount({[n], null})",
    "List.First({[n], [x]})", "List.Last({[n], [x]})", "List.Median({[n], [x], 1})", "List.Product({[n], [x]})",
    # dates
    "Date.Year([d])", "Date.Month([d])", "Date.Day([d])", "Date.QuarterOfYear([d])", "Date.DayOfYear([d])",
    "Date.MonthName([d])", "Date.DayOfWeekName([d])", "Date.DaysInMonth([d])", "Date.StartOfMonth([d])",
    "Date.StartOfQuarter([d])", "Date.StartOfYear([d])", "Date.EndOfMonth([d])", "Date.EndOfYear([d])",
    "Date.AddDays([d], 1)", "Date.AddWeeks([d], 1)", "Date.AddMonths([d], 1)", "Date.AddQuarters([d], 1)",
    "Date.AddYears([d], 1)", "Date.IsLeapYear([d])", "Date.From([d])", "DateTime.From([d])",
    "#date(2024, 1, [n] + 4)", "#datetime(2024, 1, 2, 3, 4, [x] + 5)", "#duration(1, 2, 3, [x])",
    "[d] + #duration(1, 0, 0, 0)", "Date.From(\"2024-03-01\")", "Time.Hour(#datetime(2024, 1, 2, 13, 4, 5))",
    # try
    "try Number.From([s]) otherwise -1", "try Number.From([s]) * 2 otherwise -1", "try Date.From([s]) otherwise null",
)

TABLE_QUERIES: Sequence[str] = (
    'Table.Sort(T, {{"x", Order.Descending}})', 'Table.Sort(T, "t")', 'Table.FirstN(Table.Sort(T, "x"), 2)',
    "Table.Skip(T, 1)", "Table.Range(T, 1, 2)", 'Table.Distinct(Table.SelectColumns(T, {"b"}))',
    'Table.Distinct(T, {"b"})', 'Table.FillDown(T, {"n", "t"})', 'Table.FillUp(T, {"b"})',
    'Table.AddIndexColumn(Table.Sort(T, "n"), "i", 0, 1)', 'Table.Group(T, {"b"}, {{"c", each Table.RowCount(_)}, {"s", each List.Sum([x])}})',
    'Table.Group(T, {"b"}, {{"f", each List.First([n])}, {"l", each List.Last([t])}, {"m", each List.Median([x])}})',
    'Table.UnpivotOtherColumns(Table.SelectColumns(T, {"n", "t", "s"}), {"n"}, "a", "v")',
    'Table.ReplaceValue(T, null, 0, Replacer.ReplaceValue, {"n"})', 'Table.TransformColumnTypes(T, {{"x", type text}, {"n", type number}})',
    'Table.Combine({T, Table.FirstN(T, 1)})', 'Table.Join(T, "n", #table({"k", "w"}, {{7, "seven"}, {null, "none"}}), "k", JoinKind.LeftOuter)',
    'T{1}[t]', 'Table.SelectRows(T, each [x] > 0)', 'Table.PromoteHeaders(#table({"A", "B"}, {{"h1", "h2"}, {1, 2}}))',
)


def normalized(value: Any) -> Any:
    if isinstance(value, float) and math.isnan(value):
        return "NaN"
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, float) and value == int(value) and abs(value) < 2**53:
        return int(value)
    if isinstance(value, dt.timedelta):
        return value.total_seconds()
    if isinstance(value, (list, tuple)):
        return tuple(normalized(v) for v in value)
    return value


def duckdb_rows(duckpq: Any, text: str) -> Any:
    return [normalized(row) for row in duckpq.run(text)["Query"].fetchall()]


def trino_rows(client: converter.DatabaseApiClient, text: str) -> Any:
    query = converter.convert(text, client).query("Query")
    return [normalized(row) for row in client.run(query.connection or "", query.sql).rows]


def outcome(run: Callable[[], Any]) -> Any:
    try:
        return run()
    except Exception as error:  # noqa: BLE001 - a failure on either side is an outcome to compare, not a crash
        return f"ERROR {type(error).__name__}: {str(error).splitlines()[0][:160]}"


def main(arguments: list[str]) -> int:
    sys.path.insert(0, arguments[0])
    import trino

    duckpq = importlib.import_module("duckpq")
    open_trino: Callable[..., converter.DatabaseConnection] = trino.dbapi.connect
    host, _, port = (arguments[1] if len(arguments) > 1 else "localhost:8080").partition(":")
    client = converter.DatabaseApiClient(lambda _: open_trino(host=host, port=int(port or "8080"), user="differential"))
    texts = [f'Table.AddColumn({ROWS}, "v", each {expression})' for expression in EXPRESSIONS]
    texts += [f"let T = {ROWS} in {query}" for query in TABLE_QUERIES]
    differences = 0
    for text in texts:
        duck = outcome(partial(duckdb_rows, duckpq, text))
        trino_side = outcome(partial(trino_rows, client, text))
        if duck != trino_side:
            differences += 1
            shown = text.replace(ROWS, "ROWS")
            print(f"--- {shown}\n  duckdb: {duck}\n  trino:  {trino_side}")
    print(f"{len(texts)} queries, {differences} differ")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
