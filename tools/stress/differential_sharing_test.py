"""Check that sharing one compiled graph between formulas of the same shape changes memory, not answers.

Builds workbooks of formulas filled down a column, the way automations and
people write them, including formulas that depend on where they stand (ROW,
COLUMN, OFFSET, INDIRECT, ADDRESS, growing ranges). Each workbook is calculated
twice by the shipped calculator, once with sharing and once with sharing turned
off, and every formula cell is compared.

    python tools/stress/differential_sharing_test.py WORK_FOLDER [--workbooks 20] [--seed 1] [--rows 40]
"""

from __future__ import annotations

import argparse
import logging
import random
import sys
from collections.abc import Callable, Iterator, Mapping
from contextlib import contextmanager
from pathlib import Path

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

sys.path.insert(0, str(Path(__file__).resolve().parents[1].parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import recalculate_workbook as subject
from tools.stress.differential_loading_test import STAGED_NAME, request_for, same_value

DATA_ROWS = 50
DATA_VALUES: tuple[str | int | float | bool, ...] = (1, 2, 3, 2.5, -4, 0, "a", "b", "", True, 1e-9, 1234567.891)


def filled_down_formulas(row: int) -> tuple[str, ...]:
    """One formula per column, as it reads in the given row of the front sheet."""
    return (
        f"=A{row}*2+B{row}",
        f"=$A$1+A{row}",
        f"=A$1*B{row}",
        "=ROW()",
        "=COLUMN()+ROW()*2",
        f"=ROW(A{row})",
        "=OFFSET(A$1,ROW()-1,1)",
        '=INDIRECT("A"&ROW())',
        "=ADDRESS(ROW(),2)",
        "=INDEX(Data!$A$1:$D$50,ROW(),2)",
        f"=MATCH(A{row},Data!$A$1:$A$50,0)",
        f"=SUMIFS(Data!$B$1:$B$50,Data!$A$1:$A$50,A{row})",
        f"=VLOOKUP(A{row},Data!$A$1:$D$50,3,FALSE)",
        f'=IFERROR(1/(A{row}-3),"none")',
        f"=SUM(A$1:A{row})",
        f'=A{row}&"-"&B{row}',
        f'=TEXT(A{row},"0.00")',
        f"=A{row}*Rate",
        f"=SUM(A{row}:B{row})",
        f"=A{row - 1}+B{row + 1}",
        f"=Data!A{row}+Data!B{row}",
        f"=COUNTIF(A$1:A$40,A{row})",
        f"=ROWS(A$1:A{row})",
        f"=A{row}+A{row}",
        "=INDEX(A:A,ROW())",
        f"=SUMPRODUCT((Data!$A$1:$A$50=A{row})*Data!$B$1:$B$50)",
        f'=IF(A{row}>B{row},"first","second")',
        f"=MAX(A{row},B{row},$Z$1)",
        f"=Data!$C${row}",
        f"=AVERAGE(A{row}:B{row + 1})",
    )


def random_workbook(path: Path, generator: random.Random, front_rows: int) -> None:
    workbook = Workbook()
    data = workbook.active
    assert data is not None
    data.title = "Data"
    for row in range(1, DATA_ROWS + 1):
        for column in "ABCD":
            data[f"{column}{row}"] = generator.choice(DATA_VALUES)
    front = workbook.create_sheet("Front")
    front["Z1"] = generator.choice((1.5, 3, -2))
    workbook.defined_names["Rate"] = DefinedName("Rate", attr_text="Front!$Z$1")
    for row in range(1, front_rows + 2):
        front[f"A{row}"] = generator.choice(DATA_VALUES)
        front[f"B{row}"] = generator.choice(DATA_VALUES)
    for row in range(2, front_rows + 1):
        for offset, formula in enumerate(filled_down_formulas(row)):
            front.cell(row=row, column=3 + offset, value=formula)
    workbook.save(path)


@contextmanager
def sharing_turned_off() -> Iterator[None]:
    original: Callable[..., None] = subject.FormulaShapes.share
    subject.FormulaShapes.share = lambda *arguments: None  # type: ignore[method-assign]
    try:
        yield
    finally:
        subject.FormulaShapes.share = original  # type: ignore[method-assign]


@contextmanager
def shared_counted(counts: list[int]) -> Iterator[None]:
    original = subject.FormulaShapes._run_on_template

    def counting(shapes: subject.FormulaShapes, *arguments: object) -> None:
        original(shapes, *arguments)  # type: ignore[arg-type]
        counts.append(1)

    subject.FormulaShapes._run_on_template = counting  # type: ignore[method-assign, assignment]
    try:
        yield
    finally:
        subject.FormulaShapes._run_on_template = original  # type: ignore[method-assign]


def calculated(request: subject.CalculationRequest) -> Mapping[subject.WorkbookCell, subject.EngineValue]:
    return subject.FormulasEngineCalculator().calculate(request).values


def compare(path: Path, work_folder: Path) -> tuple[int, int, int]:
    staged = work_folder / STAGED_NAME
    staged.write_bytes(path.read_bytes())
    request = request_for(staged)
    counts: list[int] = []
    with shared_counted(counts):
        shared = calculated(request)
    with sharing_turned_off():
        unshared = calculated(request)
    differing = 0
    for cell in sorted(request.wanted_cells, key=str):
        if not same_value(unshared.get(cell), shared.get(cell)):
            differing += 1
            if differing <= 15:
                print(f"DIFFERENT {path.name} {cell.address.sheet_name}!{cell.address.coordinate}: unshared {unshared.get(cell)!r} shared {shared.get(cell)!r}")
    return len(request.wanted_cells), differing, len(counts)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("work_folder", type=Path)
    parser.add_argument("--workbooks", type=int, default=20)
    parser.add_argument("--seed", type=int, default=1)
    parser.add_argument("--rows", type=int, default=40)
    options = parser.parse_args()
    options.work_folder.mkdir(parents=True, exist_ok=True)
    logging.disable(logging.CRITICAL)
    generator = random.Random(options.seed)
    compared = differing = shared = 0
    for number in range(options.workbooks):
        path = options.work_folder / f"filled-{options.seed}-{number}.xlsx"
        random_workbook(path, generator, options.rows)
        checked, different, shared_here = compare(path, options.work_folder)
        compared += checked
        differing += different
        shared += shared_here
    print(f"{options.workbooks} workbooks, {compared} formula cells compared, {shared} ran on a shared graph, {differing} different")
    return 1 if differing else 0


if __name__ == "__main__":
    sys.exit(main())
