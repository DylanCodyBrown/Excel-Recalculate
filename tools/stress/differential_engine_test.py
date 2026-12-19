"""Check that the engine corrections change speed, not answers, for lookups and criteria functions.

Builds random workbooks full of INDEX, MATCH, VLOOKUP, HLOOKUP, LOOKUP, XLOOKUP,
XMATCH, SUMIF(S), COUNTIF(S), AVERAGEIF(S), MAXIFS and MINIFS formulas, calculates each with the engine as shipped and with the corrections
in recalculate_workbook.py, and reports every cell whose value differs.

    python tools/stress/differential_engine_test.py WORK_FOLDER [--workbooks 40] [--seed 1]
"""

from __future__ import annotations

import argparse
import logging
import random
import sys
from collections.abc import Mapping
from contextlib import AbstractContextManager, nullcontext
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
import recalculate_workbook as subject  # noqa: E402

LOOKUP_VALUES: tuple[str | int | float | bool, ...] = ("apple", "Apple", "APPLE", "banana", "b*", "?pple", "~*", "cherry", 1, 2, 2.5, 3, 10, 0, True, False, "", "1")
CONDITIONS: tuple[str, ...] = (
    '"apple"', '"APPLE"', '"a*"', '"?pple"', '"~*"', '"*"', '">2"', '">=2.5"', '"<10"', '"<>apple"', '"<>"', '"="', '""',
    '"1"', '">b"', '"<=banana"', "TRUE", "FALSE", "2", "2.5", '"#N/A"', '"=#DIV/0!"', "Data!$A$1", '"*an*"', '"<>*a*"',
)
RANGE_VALUES: tuple[str | int | float | bool | None, ...] = ("apple", "Apple", "banana", "Banana", "cherry", "date", "*", 1, 2, 2.5, 3, 7, 10, -1, True, False, None, "=1/0", "=NA()", "1")


def random_workbook(path: Path, generator: random.Random) -> None:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Data"
    rows = generator.randint(1, 12)
    for row in range(1, rows + 1):
        for column in "ABC":
            value = generator.choice(RANGE_VALUES)
            if value is not None:
                sheet[f"{column}{row}"] = value
    sorted_numbers = sorted(generator.sample(range(-5, 40), rows))
    for row, number in enumerate(sorted_numbers, start=1):
        sheet[f"D{row}"] = number
    front = workbook.create_sheet("Front")
    for row in range(1, 61):
        front[f"A{row}"] = random_formula(generator, rows)
    workbook.save(path)


def random_formula(generator: random.Random, rows: int) -> str:
    value = generator.choice(LOOKUP_VALUES)
    literal = f'"{value}"' if isinstance(value, str) else str(value).upper()
    table = f"Data!$A$1:$D${rows}"
    column = f"Data!${generator.choice('ABCD')}$1:${generator.choice('ABCD')}${rows}".replace("$A$1:$B", "$A$1:$A")
    position = generator.choice([0, 1, 2, 3, rows, rows + 1, -1, 1.5, '"2"', "TRUE"])
    match_type = generator.choice([0, 1, -1, 2, ""])
    choices = [
        f"=INDEX({table},{position},{generator.choice([1, 2, 4, 5, 0])})",
        f"=INDEX(Data!$A$1:$A${rows},{position})",
        f"=INDEX(Data!$A$1:$D$1,{position})",
        f"=MATCH({literal},Data!$A$1:$A${rows},{match_type})",
        f"=MATCH({literal},Data!$D$1:$D${rows})",
        f"=MATCH({literal},Data!$A$1:$D$1,0)",
        f"=VLOOKUP({literal},{table},{generator.choice([1, 2, 4, 5, 0])},{generator.choice(['FALSE', 'TRUE', '0', ''])})",
        f"=HLOOKUP({literal},{table},{generator.choice([1, 2, rows, rows + 1])},FALSE)",
        f"=LOOKUP({literal},Data!$D$1:$D${rows},Data!$A$1:$A${rows})",
        f"=XLOOKUP({literal},Data!$A$1:$A${rows},Data!$B$1:$B${rows},\"none\",{generator.choice([0, -1, 1, 2])})",
        f"=XMATCH({literal},Data!$A$1:$A${rows},{generator.choice([0, -1, 1, 2])})",
        f"=IFERROR(INDEX({column},MATCH({literal},Data!$A$1:$A${rows},0)),\"missing\")",
        f"=INDEX(Data!$B$1:$B${rows},MATCH({literal},Data!$A$1:$A${rows},0))&\"|\"&VLOOKUP({literal},{table},2,FALSE)",
        *criteria_formulas(generator, rows),
    ]
    return generator.choice(choices)


def criteria_formulas(generator: random.Random, rows: int) -> list[str]:
    def criteria_range() -> str:
        column = generator.choice("ABCD")
        return f"Data!${column}$1:${column}${rows}"

    def condition() -> str:
        return generator.choice(CONDITIONS)

    sum_range = f"Data!$D$1:$D${rows}"
    return [
        f"=SUMIF({criteria_range()},{condition()})",
        f"=SUMIF({criteria_range()},{condition()},{sum_range})",
        f"=COUNTIF({criteria_range()},{condition()})",
        f"=AVERAGEIF({criteria_range()},{condition()},{sum_range})",
        f"=SUMIFS({sum_range},{criteria_range()},{condition()},{criteria_range()},{condition()})",
        f"=COUNTIFS({criteria_range()},{condition()},{criteria_range()},{condition()})",
        f"=AVERAGEIFS({sum_range},{criteria_range()},{condition()})",
        f"=MAXIFS({sum_range},{criteria_range()},{condition()})",
        f"=MINIFS({sum_range},{criteria_range()},{condition()},{criteria_range()},{condition()})",
        f"=SUMIFS({sum_range},{criteria_range()},Data!A1:A3)",
    ]


def values_with(workbook: Path, corrections: AbstractContextManager[None]) -> Mapping[str, str]:
    import formulas  # type: ignore[import-untyped]

    with subject._engine_progress_bars_disabled(), corrections:
        solution = formulas.ExcelModel().loads(str(workbook)).finish().calculate()
    return {str(key): repr(getattr(value, "value", value).tolist() if hasattr(getattr(value, "value", value), "tolist") else value) for key, value in solution.items() if "!" in str(key)}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("work_folder", type=Path)
    parser.add_argument("--workbooks", type=int, default=40)
    parser.add_argument("--seed", type=int, default=1)
    options = parser.parse_args()
    options.work_folder.mkdir(parents=True, exist_ok=True)
    logging.disable(logging.CRITICAL)
    generator = random.Random(options.seed)
    compared = differing = 0
    for number in range(options.workbooks):
        path = options.work_folder / f"lookups-{number}.xlsx"
        random_workbook(path, generator)
        expected = values_with(path, nullcontext())
        actual = values_with(path, subject._engine_corrections())
        for key in sorted(set(expected) | set(actual)):
            compared += 1
            if expected.get(key) != actual.get(key):
                differing += 1
                if differing <= 15:
                    print(f"DIFFERENT {path.name} {key}: engine {expected.get(key)} corrected {actual.get(key)}")
    print(f"{options.workbooks} workbooks, {compared} values compared, {differing} different")
    return 1 if differing else 0


if __name__ == "__main__":
    sys.exit(main())
