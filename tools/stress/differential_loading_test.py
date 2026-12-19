"""Check that loading only what the formulas reach changes speed, not answers.

The shipped calculator starts from the root workbook's formulas and loads a range
of constants as one block (FormulasEngineCalculator, efficient_engine_model). This
compares its results with the engine's full loader, which compiles every cell of
every sheet, for every formula cell. It runs on random workbooks and on any
workbooks given on the command line.

    python tools/stress/differential_loading_test.py WORK_FOLDER [--workbooks 40] [--seed 1] [WORKBOOK ...]
"""

from __future__ import annotations

import argparse
import logging
import random
import shutil
import sys
from collections.abc import Mapping
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
import recalculate_workbook as subject  # noqa: E402

STAGED_NAME = "workbook-1.xlsx"
DATA_VALUES: tuple[str | int | float | bool, ...] = (1, 2.5, 0.1 + 0.2, 1e-17, 123456.789012345678, -3, "a", "B", "", "x y", True, False)
DATA_FORMULAS = ("=1/0", "=A1*2", "=NA()")


def random_workbook(path: Path, generator: random.Random) -> None:
    workbook = Workbook()
    data = workbook.active
    assert data is not None
    data.title = "Data"
    rows = generator.randint(2, 30)
    pool: list[str | int | float | bool | None] = [*DATA_VALUES, None, None]
    if generator.random() < 0.4:
        pool.extend(DATA_FORMULAS)
    for row in range(1, rows + 1):
        for column in "ABCD":
            value = generator.choice(pool)
            if value is not None:
                data[f"{column}{row}"] = value
    if generator.random() < 0.3:
        data["F1"] = ArrayFormula("F1:F3", "=A1:A3*2")
    front = workbook.create_sheet("Front")
    for row in range(1, 25):
        front[f"A{row}"] = generator.choice(front_formulas(generator, rows))
    workbook.save(path)


def front_formulas(generator: random.Random, rows: int) -> tuple[str, ...]:
    return (
        f"=SUM(Data!A1:D{rows})",
        f"=COUNTA(Data!A1:A{rows})",
        f'=SUMIFS(Data!A1:A{rows},Data!B1:B{rows},">0")',
        f"=INDEX(Data!A1:D{rows},{generator.randint(1, rows)},{generator.randint(1, 4)})",
        f'=MATCH("a",Data!A1:A{rows},0)',
        f'=VLOOKUP("B",Data!A1:D{rows},2,FALSE)',
        "=SUM(Data!A:A)",
        '=COUNTIF(Data!B:B,"a")',
        f"=Data!A{generator.randint(1, rows)}",
        "=SUM(Data!F1:F3)",
        f"=AVERAGE(Data!A1:B{rows})",
        f"=COUNTBLANK(Data!A1:D{rows})",
        f"=SUMPRODUCT(Data!A1:A{rows},Data!B1:B{rows})",
        f"=CONCAT(Data!A1:B{min(rows, 5)})",
        f"=MAX(Data!C2:C{rows})",
        f"=Data!A1+Data!A1:A{rows}",
        "=Front!A1",
    )


def request_for(staged: Path) -> subject.CalculationRequest:
    contents = subject.OpenpyxlWorkbookReader().read(staged.read_bytes())
    cells = tuple(subject.WorkbookCell(STAGED_NAME, cell.address) for cell in contents.formula_cells)
    covered = frozenset(subject.WorkbookCell(STAGED_NAME, address) for cell in contents.formula_cells for address in cell.covered_addresses())
    return subject.CalculationRequest(staged, {STAGED_NAME: contents.sheet_names}, cells, covered)


def values_with_full_loader(request: subject.CalculationRequest) -> Mapping[subject.WorkbookCell, subject.EngineValue] | str:
    import formulas  # type: ignore[import-untyped]

    try:
        with subject._engine_progress_bars_disabled(), subject._engine_corrections():
            model = formulas.ExcelModel().loads(str(request.root_path)).finish()
            solution = model.calculate()
    except Exception as error:  # the comparison reports failures instead of stopping
        return f"failed: {type(error).__name__}"
    translator = subject.EngineKeyTranslator.for_workbooks(request.sheet_names_by_workbook, request.wanted_cells)
    return subject.FormulasEngineCalculator()._values_from(ranges_first(solution), translator)


def ranges_first(solution: Mapping[object, object]) -> dict[object, object]:
    """The full loader also loads the value Excel last stored in each cell of an array formula.

    That stored value is a constant, not a calculation, so the array formula's own
    result (a range key) is read first and wins.
    """
    return dict(sorted(solution.items(), key=lambda item: ":" not in str(item[0])))


def values_with_shipped_loader(request: subject.CalculationRequest) -> Mapping[subject.WorkbookCell, subject.EngineValue] | str:
    try:
        return subject.FormulasEngineCalculator().calculate(request).values
    except subject.WorkbookNotCalculable as error:
        return f"failed: {type(error).__name__}"


def compare(workbook: Path, work_folder: Path) -> tuple[int, int]:
    staged = work_folder / STAGED_NAME
    shutil.copyfile(workbook, staged)
    request = request_for(staged)
    expected = values_with_full_loader(request)
    actual = values_with_shipped_loader(request)
    if isinstance(expected, str) or isinstance(actual, str):
        same = isinstance(expected, str) and isinstance(actual, str)
        if not same:
            print(f"DIFFERENT {workbook.name}: full loader {describe(expected)}, shipped loader {describe(actual)}")
        return 1, 0 if same else 1
    differing = 0
    for cell in request.wanted_cells:
        if not same_value(expected.get(cell), actual.get(cell)):
            differing += 1
            if differing <= 15:
                print(f"DIFFERENT {workbook.name} {cell.address.sheet_name}!{cell.address.coordinate}: full {expected.get(cell)!r} shipped {actual.get(cell)!r}")
    return len(request.wanted_cells), differing


def describe(outcome: object) -> str:
    return outcome if isinstance(outcome, str) else f"{len(outcome) if isinstance(outcome, Mapping) else 0} values"


def same_value(first: object, second: object) -> bool:
    if isinstance(first, float) and isinstance(second, float):
        return first == second or (first != first and second != second)
    return first == second and type(first) is type(second)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("work_folder", type=Path)
    parser.add_argument("workbooks", type=Path, nargs="*")
    parser.add_argument("--random-workbooks", type=int, default=40)
    parser.add_argument("--seed", type=int, default=1)
    options = parser.parse_args()
    options.work_folder.mkdir(parents=True, exist_ok=True)
    logging.disable(logging.CRITICAL)
    generator = random.Random(options.seed)
    random_paths = []
    for number in range(options.random_workbooks):
        path = options.work_folder / f"random-{options.seed}-{number}.xlsx"
        random_workbook(path, generator)
        random_paths.append(path)
    compared = differing = 0
    for workbook in [*random_paths, *options.workbooks]:
        checked, different = compare(workbook, options.work_folder)
        compared += checked
        differing += different
    print(f"{len(random_paths) + len(options.workbooks)} workbooks, {compared} formula cells compared, {differing} different")
    return 1 if differing else 0


if __name__ == "__main__":
    sys.exit(main())
