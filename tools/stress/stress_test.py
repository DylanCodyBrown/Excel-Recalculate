"""Try to break recalculate_workbook.py with volume, big numbers and hostile inputs.

Every case builds a workbook, runs the shipped command line in its own process
under the resources of a Flex Consumption instance with 4,096 megabytes, and
checks the answers against values worked out here in Python.

    python tools/stress/stress_test.py WORK_FOLDER [--only NAME ...] [--memory-megabytes 4096]

Resource emulation (Microsoft Learn, "Azure Functions Flex Consumption plan hosting",
instance sizes: 4,096 megabytes comes with 2 cores; default timeout 30 minutes):
    - the process is pinned to 2 processor cores;
    - its address space is capped at the instance memory. This is stricter than the
      platform, which counts memory in use, not memory reserved;
    - it is stopped after 30 minutes.
"""

from __future__ import annotations

import argparse
import json
import os
import random
import re
import resource
import subprocess
import sys
import time
import zipfile
from collections import Counter
from collections.abc import Callable, Iterator
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils.cell import coordinate_to_tuple

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from tools.link_parts import add_external_link  # noqa: E402

REPOSITORY = Path(__file__).resolve().parents[2]
DEFAULT_TOOL = REPOSITORY / "recalculate_workbook.py"
FLEX_DEFAULT_TIMEOUT_SECONDS = 30 * 60
FLEX_CORES_AT_4096_MEGABYTES = 2

Expected = dict[tuple[str, str], object]  # (sheet, cell) -> value Excel would show


@dataclass(frozen=True)
class BuiltCase:
    inputs: Path
    expected: Expected
    expect_failure: bool = False
    extra_arguments: tuple[str, ...] = ()


@dataclass
class CaseResult:
    name: str
    file_megabytes: float
    formulas: int = 0
    written: int = 0
    untouched: int = 0
    seconds: float = 0.0
    peak_megabytes: float = 0.0
    exit_code: int = 0
    checked: int = 0
    not_written: int = 0
    wrong: list[str] = field(default_factory=list)
    note: str = ""

    def verdict(self, expect_failure: bool) -> str:
        if expect_failure:
            return "PASS (refused cleanly)" if self.exit_code != 0 and not self.wrong else "FAIL"
        if self.exit_code != 0 and "WorkbookTooLarge" in self.note and not self.wrong:
            return "REFUSED (too large)"  # refused in under a second instead of running out of memory
        if self.exit_code != 0 or self.wrong:
            return "FAIL"
        if self.formulas and not self.written:
            return "LEFT UNTOUCHED"  # nothing wrong was written; the note says why
        return "PASS"


# ---------------------------------------------------------------------------
# Workbook builders
# ---------------------------------------------------------------------------

REGIONS = ("North", "South", "East", "West", "Central")
PRODUCTS = ("Bolts", "Nuts", "Screws", "Washers", "Rivets", "Pins", "Clips")


@dataclass(frozen=True)
class DataRow:
    identifier: str
    region: str
    product: str
    amount: float
    quantity: int


def data_rows(count: int) -> list[DataRow]:
    """Back-sheet rows; amounts are quarters so every sum is exact in binary floating point."""
    return [
        DataRow(f"ID{index:07d}", REGIONS[index % 5], PRODUCTS[index % 7], (index * 37 % 1000) / 4, index % 13)
        for index in range(1, count + 1)
    ]


def write_data_sheet(workbook: Workbook, rows: list[DataRow]) -> None:
    sheet = workbook.create_sheet("Data")
    sheet.append(["Identifier", "Region", "Product", "Amount", "Quantity"])
    for row in rows:
        sheet.append([row.identifier, row.region, row.product, row.amount, row.quantity])


def lookup_report(folder: Path, row_count: int, report_count: int, whole_columns: bool) -> BuiltCase:
    """The user's shape: a header-and-rows table on a back sheet, INDEX/MATCH, SUMIFS and friends in front."""
    rows = data_rows(row_count)
    last = row_count + 1
    workbook = Workbook(write_only=True)
    write_data_sheet(workbook, rows)
    front = workbook.create_sheet("Report")
    front.append(["Identifier", "Amount", "Region total", "Region count", "Quantity", "Missing", "Average"])

    def column(letter: str) -> str:
        return f"Data!${letter}:${letter}" if whole_columns else f"Data!${letter}$2:${letter}${last}"

    expected: Expected = {}
    generator = random.Random(20261219)
    totals: dict[tuple[str, str], tuple[float, int]] = {}
    for row in rows:
        total, count = totals.get((row.region, row.product), (0.0, 0))
        totals[(row.region, row.product)] = (total + row.amount, count + 1)
    for report_row in range(2, report_count + 2):
        chosen = rows[generator.randrange(row_count)]
        front.append([
            chosen.identifier,
            f"=INDEX({column('D')},MATCH(A{report_row},{column('A')},0))",
            f'=SUMIFS({column("D")},{column("B")},"{chosen.region}",{column("C")},"{chosen.product}")',
            f'=COUNTIFS({column("B")},"{chosen.region}",{column("C")},"{chosen.product}")',
            f"=VLOOKUP(A{report_row},Data!$A$2:$E${last},5,FALSE)",
            f'=IFERROR(INDEX({column("D")},MATCH("absent",{column("A")},0)),"none")',
            f'=AVERAGEIFS({column("D")},{column("B")},"{chosen.region}")',
        ])
        total, count = totals[(chosen.region, chosen.product)]
        region_amounts = [row.amount for row in rows if row.region == chosen.region] if report_row < 12 else None
        expected[("Report", f"B{report_row}")] = chosen.amount
        expected[("Report", f"C{report_row}")] = total
        expected[("Report", f"D{report_row}")] = count
        expected[("Report", f"E{report_row}")] = chosen.quantity
        expected[("Report", f"F{report_row}")] = "none"
        if region_amounts is not None:
            expected[("Report", f"G{report_row}")] = sum(region_amounts) / len(region_amounts)
    path = folder / "input.xlsx"
    workbook.save(path)
    return BuiltCase(path, expected)


def many_small_formulas(folder: Path, formula_count: int) -> BuiltCase:
    """Volume of formulas rather than data: each row multiplies and adds its neighbours."""
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet("Grid")
    expected: Expected = {}
    for row in range(1, formula_count // 4 + 1):
        sheet.append([row, row * 2, f"=A{row}*B{row}", f"=C{row}+A{row}", f"=D{row}-B{row}", f"=IF(E{row}>100,E{row},0)"])
        if row % 997 == 1:
            product = row * row * 2
            expected[("Grid", f"C{row}")] = product
            expected[("Grid", f"F{row}")] = product + row - row * 2 if product + row - row * 2 > 100 else 0
    path = folder / "input.xlsx"
    workbook.save(path)
    return BuiltCase(path, expected)


def deep_chain(folder: Path, depth: int) -> BuiltCase:
    """Each cell depends on the one above it: calculation order must be followed exactly."""
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet("Chain")
    sheet.append([1])
    for row in range(2, depth + 1):
        sheet.append([f"=A{row - 1}+1"])
    path = folder / "input.xlsx"
    workbook.save(path)
    return BuiltCase(path, {("Chain", f"A{depth}"): depth, ("Chain", "A2"): 2})


def wide_fan_in(folder: Path, cell_count: int) -> BuiltCase:
    """One SUM over a very tall column plus a whole-column SUM."""
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet("Tall")
    sheet.append([1, f"=SUM(A1:A{cell_count})", "=SUM(A:A)", "=COUNT(A:A)", "=MAX(A:A)"])
    for row in range(2, cell_count + 1):
        sheet.append([row])
    path = folder / "input.xlsx"
    workbook.save(path)
    total = cell_count * (cell_count + 1) // 2
    return BuiltCase(path, {("Tall", "B1"): total, ("Tall", "C1"): total, ("Tall", "D1"): cell_count, ("Tall", "E1"): cell_count})


def extreme_numbers(folder: Path) -> BuiltCase:
    """Edges of IEEE 754 double precision and of Excel's number limits."""
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Numbers"
    cases: list[tuple[float, str, object]] = [
        (1.5e308, "=A{r}*1", 1.5e308),
        (1.7976931348623157e308, "=A{r}*10", "#NUM!"),
        (-1.7976931348623157e308, "=A{r}*10", "#NUM!"),
        (2.2250738585072014e-308, "=A{r}/1", 2.2250738585072014e-308),
        (9007199254740993, "=A{r}+0", 9007199254740992),
        (999999999999999, "=A{r}+1", 1000000000000000),
        (0.1, "=A{r}+0.2", 0.30000000000000004),
        (1e15, "=A{r}*1", 1e15),
        (-0.0, "=A{r}*1", 0),
        (10, "=A{r}^308", 1e308),
        (10, "=A{r}^309", "#NUM!"),
        (0, "=1/A{r}", "#DIV/0!"),
        (-1, "=SQRT(A{r})", "#NUM!"),
        (1e300, "=A{r}*A{r}", "#NUM!"),
        (4, "=FACT(170)", 7.257415615307994e306),
        (4, "=FACT(171)", "#NUM!"),
        (2, "=POWER(A{r},1023)*2", "#NUM!"),
        (123456789012345678, "=A{r}*1", 1.2345678901234568e17),
    ]
    expected: Expected = {}
    for row, (value, formula, answer) in enumerate(cases, start=1):
        sheet[f"A{row}"] = value
        sheet[f"B{row}"] = formula.format(r=row)
        expected[("Numbers", f"B{row}")] = answer
    path = folder / "input.xlsx"
    workbook.save(path)
    return BuiltCase(path, expected)


def hostile_text(folder: Path) -> BuiltCase:
    """Long text, markup characters, control characters, look-alike escapes and characters outside the basic plane."""
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Text"
    long_text = "x" * 32000
    texts = [long_text, "<tag> & \"quotes\" 'single'", "_x0041_ literal", "emoji \U0001F600 and \u00e9\u4e2d", "]]> end of character data", "  leading and trailing  "]
    expected: Expected = {}
    for row, text in enumerate(texts, start=1):
        sheet[f"A{row}"] = text
        sheet[f"B{row}"] = f"=A{row}&\"\""
        sheet[f"C{row}"] = f"=LEN(A{row})"
        expected[("Text", f"B{row}")] = text
        # The workbook holds an emoji, so every LEN is left untouched (the engine counts it as 1, Excel as 2).
        expected[("Text", f"C{row}")] = None
    sheet["D1"] = '=CHAR(9)&"tab"&CHAR(10)&"line"&CHAR(13)'
    expected[("Text", "D1")] = "\ttab\nline\r"
    sheet["D2"] = '=A1&A1'
    expected[("Text", "D2")] = None  # 64,000 characters: longer than a cell can hold, so left untouched
    path = folder / "input.xlsx"
    workbook.save(path)
    return BuiltCase(path, expected)


def many_sheets_and_odd_names(folder: Path, sheet_count: int) -> BuiltCase:
    workbook = Workbook()
    first = workbook.active
    assert first is not None
    first.title = "Summary"
    odd_names = ["O'Brien's data", "Space Name", "Ünïcödé 中文", "a-b+c", "Sheet (2)", "1234", "TRUE", "A1", "x" * 31]
    names = odd_names + [f"Part {index}" for index in range(sheet_count - len(odd_names))]
    expected: Expected = {}
    terms = []
    for index, name in enumerate(names, start=1):
        sheet = workbook.create_sheet(name)
        sheet["A1"] = index
        sheet["B1"] = "=A1*2"
        quoted = "'" + name.replace("'", "''") + "'"
        terms.append(f"{quoted}!B1")
        expected[(name, "B1")] = index * 2
    first["A1"] = "=" + "+".join(terms[:200])
    expected[("Summary", "A1")] = sum(index * 2 for index in range(1, min(len(names), 200) + 1))
    path = folder / "input.xlsx"
    workbook.save(path)
    return BuiltCase(path, expected)


def many_defined_names(folder: Path, name_count: int) -> BuiltCase:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Names"
    expected: Expected = {}
    for index in range(1, name_count + 1):
        sheet[f"A{index}"] = index
        workbook.defined_names[f"value_{index}"] = DefinedName(f"value_{index}", attr_text=f"Names!$A${index}")
        sheet[f"B{index}"] = f"=value_{index}*3"
        expected[("Names", f"B{index}")] = index * 3
    path = folder / "input.xlsx"
    workbook.save(path)
    return BuiltCase(path, expected)


def circular_reference(folder: Path) -> BuiltCase:
    """Excel would show a warning and 0; we must not write a guess and must not hang."""
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet["A1"] = "=B1+1"
    sheet["B1"] = "=A1+1"
    sheet["C1"] = 5
    sheet["D1"] = "=C1*2"
    path = folder / "input.xlsx"
    workbook.save(path)
    return BuiltCase(path, {("Sheet", "D1"): 10, ("Sheet", "A1"): None, ("Sheet", "B1"): None})


def long_link_chain(folder: Path, length: int, rows_per_workbook: int) -> BuiltCase:
    """root -> 1 -> 2 -> ... -> length; each passes a lookup result down the chain."""
    for position in range(length, 0, -1):
        workbook = Workbook()
        sheet = workbook.active
        assert sheet is not None
        sheet.title = "Data"
        for row in range(1, rows_per_workbook + 1):
            sheet[f"A{row}"] = row
        if position == length:
            sheet["B1"] = f"=SUM(A1:A{rows_per_workbook})"
        else:
            sheet["B1"] = f"=[1]Data!B1+SUM(A1:A{rows_per_workbook})"
        path = folder / f"link-{position}.xlsx"
        workbook.save(path)
        if position != length:
            add_external_link(path, f"link-{position + 1}.xlsx", ["Data"], {"Data": {"B1": "0"}})
    root = Workbook()
    sheet = root.active
    assert sheet is not None
    sheet.title = "Front"
    sheet["A1"] = "=[1]Data!B1"
    path = folder / "input.xlsx"
    root.save(path)
    add_external_link(path, "link-1.xlsx", ["Data"], {"Data": {"B1": "0"}})
    per_workbook = rows_per_workbook * (rows_per_workbook + 1) // 2
    return BuiltCase(path, {("Front", "A1"): per_workbook * length}, extra_arguments=("--maximum-linked-workbooks", str(length + 1)))


def corrupt_input(folder: Path, kind: str) -> BuiltCase:
    path = folder / "input.xlsx"
    if kind == "not a zip":
        path.write_bytes(b"this is not a workbook" * 100)
    elif kind == "truncated":
        healthy = folder / "healthy.xlsx"
        deep_chain(folder, 2000)
        (folder / "input.xlsx").rename(healthy)
        content = healthy.read_bytes()
        path.write_bytes(content[: len(content) // 2])
    elif kind == "empty file":
        path.write_bytes(b"")
    elif kind == "zip without workbook":
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr("hello.txt", "no workbook here")
    elif kind == "legacy xls renamed":
        path.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\x00" * 4096)
    return BuiltCase(path, {}, expect_failure=True)


def zip_bomb(folder: Path) -> BuiltCase:
    """A sheet part that inflates to about 1.2 gigabytes of blank-cell markup."""
    path = folder / "input.xlsx"
    deep_chain(folder, 10)
    healthy = folder / "input.xlsx"
    with zipfile.ZipFile(healthy) as source:
        entries = {name: source.read(name) for name in source.namelist()}
    sheet = entries["xl/worksheets/sheet1.xml"].decode()
    padding_row = '<row r="{r}"><c r="B{r}"/></row>'
    body_start = sheet.index("<sheetData>") + len("<sheetData>")
    rows_needed = 30_000_000
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target:
        for name, content in entries.items():
            if name != "xl/worksheets/sheet1.xml":
                target.writestr(name, content)
        with target.open("xl/worksheets/sheet1.xml", "w", force_zip64=True) as stream:
            stream.write(sheet[:body_start].encode())
            stream.write(sheet[body_start:sheet.index("</sheetData>")].encode())
            for row in range(100, 100 + rows_needed):
                stream.write(padding_row.format(r=row).encode())
            stream.write(sheet[sheet.index("</sheetData>"):].encode())
    return BuiltCase(path, {}, expect_failure=True)  # over the default size limit: refused before reading


# ---------------------------------------------------------------------------
# Running one case under Flex Consumption limits
# ---------------------------------------------------------------------------


def limit_resources(memory_megabytes: int) -> Callable[[], None]:
    def apply() -> None:
        limit = memory_megabytes * 1024 * 1024
        resource.setrlimit(resource.RLIMIT_AS, (limit, limit))
        os.sched_setaffinity(0, set(range(FLEX_CORES_AT_4096_MEGABYTES)))

    return apply


def run_tool(tool: Path, built: BuiltCase, folder: Path, memory_megabytes: int) -> tuple[int, float, float, str]:
    output = folder / "output.xlsx"
    report = folder / "report.json"
    command = [sys.executable, str(tool), str(built.inputs), str(output), "--report", str(report), *built.extra_arguments]
    environment = {**os.environ, "OPENBLAS_NUM_THREADS": "1", "OMP_NUM_THREADS": "1"}
    started = time.monotonic()
    process = subprocess.Popen(command, stdout=subprocess.PIPE, stderr=subprocess.PIPE, preexec_fn=limit_resources(memory_megabytes), env=environment)
    _, status, usage = wait_with_timeout(process)
    seconds = time.monotonic() - started
    error_text = process.stderr.read().decode(errors="replace") if process.stderr else ""
    exit_code = os.waitstatus_to_exitcode(status) if status != -1 else -9
    return exit_code, seconds, usage.ru_maxrss / 1024, error_text.strip().splitlines()[-1] if error_text.strip() else ""


def wait_with_timeout(process: subprocess.Popen[bytes]) -> tuple[int, int, resource.struct_rusage]:
    deadline = time.monotonic() + FLEX_DEFAULT_TIMEOUT_SECONDS
    while True:
        process_id, status, usage = os.wait4(process.pid, os.WNOHANG)
        if process_id != 0:
            process.returncode = os.waitstatus_to_exitcode(status)
            return process_id, status, usage
        if time.monotonic() > deadline:
            process.kill()
            process_id, status, usage = os.wait4(process.pid, 0)
            process.returncode = -9
            return process_id, -1, usage
        time.sleep(0.2)


def read_values(path: Path, wanted: Expected) -> dict[tuple[str, str], object]:
    loaded = load_workbook(path, read_only=True, data_only=True)
    try:
        found: dict[tuple[str, str], object] = {}
        for sheet_name in {sheet for sheet, _ in wanted}:
            coordinates = {coordinate for sheet, coordinate in wanted if sheet == sheet_name}
            last_row = max(coordinate_to_tuple(coordinate)[0] for coordinate in coordinates)
            for row in loaded[sheet_name].iter_rows(max_row=last_row):  # one pass: read-only sheets rescan on random access
                for cell in row:
                    coordinate = getattr(cell, "coordinate", None)
                    if coordinate in coordinates:
                        found[(sheet_name, coordinate)] = cell.value
        return found
    finally:
        loaded.close()


EXCEL_ESCAPE = re.compile(r"_x([0-9A-Fa-f]{4})_")


def decode_excel_text(text: str) -> str:
    """Excel shows _xHHHH_ as the character it encodes; openpyxl leaves it as stored."""
    return EXCEL_ESCAPE.sub(lambda match: chr(int(match.group(1), 16)), text)


def values_agree(expected: object, actual: object) -> bool:
    if expected is None:
        return actual is None
    if isinstance(actual, str):
        actual = decode_excel_text(actual)
    if isinstance(expected, (int, float)) and not isinstance(expected, bool) and isinstance(actual, (int, float)):
        return actual == expected or abs(float(actual) - float(expected)) <= 1e-9 * max(1.0, abs(float(expected)))
    return expected == actual


def check_values(built: BuiltCase, output: Path) -> tuple[int, int, list[str]]:
    """Count cells checked and cells left without a value; list written values that are wrong."""
    if not built.expected or not output.exists():
        return 0, 0, []
    actual = read_values(output, built.expected)
    not_written = sum(1 for key, expected in built.expected.items() if expected is not None and actual.get(key) is None)
    wrong = [
        f"{sheet}!{coordinate}: expected {short(expected)} got {short(actual.get((sheet, coordinate)))}"
        for (sheet, coordinate), expected in built.expected.items()
        if actual.get((sheet, coordinate)) is not None or expected is None
        if not values_agree(expected, actual.get((sheet, coordinate)))
    ]
    return len(built.expected), not_written, wrong


def short(value: object) -> str:
    text = repr(value)
    return text if len(text) <= 60 else f"{text[:40]}... ({len(text)} characters)"


def most_common_reason(report: dict[str, Any]) -> str:
    reasons = Counter(reason for item in report.get("unsupported_formulas", []) for reason in item.get("reasons", []))
    return reasons.most_common(1)[0][0] if reasons else ""


def run_case(tool: Path, name: str, build: Callable[[Path], BuiltCase], work_folder: Path, memory_megabytes: int) -> tuple[CaseResult, bool]:
    folder = work_folder / name.replace(" ", "-")
    folder.mkdir(parents=True, exist_ok=True)
    built = build(folder)
    original = built.inputs.read_bytes()
    result = CaseResult(name, built.inputs.stat().st_size / 1_000_000)
    result.exit_code, result.seconds, result.peak_megabytes, result.note = run_tool(tool, built, folder, memory_megabytes)
    report_path = folder / "report.json"
    if report_path.exists():
        report = json.loads(report_path.read_text())
        result.formulas, result.written, result.untouched = report["formula_count"], report["written_cell_count"], report["unsupported_formula_count"]
        result.note = result.note or most_common_reason(report)
    output = folder / "output.xlsx"
    result.checked, result.not_written, result.wrong = check_values(built, output) if result.exit_code == 0 else (0, 0, [])
    if built.inputs.read_bytes() != original:
        result.wrong.append("the input file was modified")
    if built.expect_failure and output.exists():
        result.wrong.append("a failed run left an output file")
    return result, built.expect_failure


def cases() -> Iterator[tuple[str, Callable[[Path], BuiltCase]]]:
    yield "lookup 5 megabytes", lambda folder: lookup_report(folder, 120_000, 2_000, whole_columns=False)
    yield "lookup 15 megabytes", lambda folder: lookup_report(folder, 360_000, 3_000, whole_columns=False)
    yield "lookup 25 megabytes", lambda folder: lookup_report(folder, 600_000, 4_000, whole_columns=False)
    yield "lookup 20 megabytes", lambda folder: lookup_report(folder, 800_000, 4_000, whole_columns=False)
    yield "lookup 40 megabytes", lambda folder: lookup_report(folder, 1_000_000, 5_000, whole_columns=False)
    yield "lookup whole columns", lambda folder: lookup_report(folder, 120_000, 2_000, whole_columns=True)
    yield "50,000 formulas", lambda folder: many_small_formulas(folder, 50_000)
    yield "80,000 formulas", lambda folder: many_small_formulas(folder, 80_000)
    yield "100,000 formulas", lambda folder: many_small_formulas(folder, 100_000)
    yield "200,000 formulas", lambda folder: many_small_formulas(folder, 200_000)
    yield "1,000,000 formulas", lambda folder: many_small_formulas(folder, 1_000_000)
    yield "chain 20,000 deep", lambda folder: deep_chain(folder, 20_000)
    yield "chain 100,000 deep", lambda folder: deep_chain(folder, 100_000)
    yield "sum over 1,000,000 cells", lambda folder: wide_fan_in(folder, 1_000_000)
    yield "extreme numbers", extreme_numbers
    yield "hostile text", hostile_text
    yield "250 sheets odd names", lambda folder: many_sheets_and_odd_names(folder, 250)
    yield "5,000 defined names", lambda folder: many_defined_names(folder, 5_000)
    yield "circular reference", circular_reference
    yield "linked chain of 25", lambda folder: long_link_chain(folder, 25, 20_000)
    yield "corrupt not a zip", lambda folder: corrupt_input(folder, "not a zip")
    yield "corrupt truncated", lambda folder: corrupt_input(folder, "truncated")
    yield "corrupt empty file", lambda folder: corrupt_input(folder, "empty file")
    yield "corrupt no workbook", lambda folder: corrupt_input(folder, "zip without workbook")
    yield "corrupt legacy xls", lambda folder: corrupt_input(folder, "legacy xls renamed")
    yield "inflates to 1.2 gigabytes", zip_bomb


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("work_folder", type=Path)
    parser.add_argument("--only", action="append", default=[])
    parser.add_argument("--memory-megabytes", type=int, default=4096)
    parser.add_argument("--tool", type=Path, default=DEFAULT_TOOL, help="the recalculate_workbook.py to test")
    options = parser.parse_args()
    results = []
    for name, build in cases():
        if options.only and not any(part in name for part in options.only):
            continue
        result, expect_failure = run_case(options.tool, name, build, options.work_folder, options.memory_megabytes)
        results.append({**result.__dict__, "verdict": result.verdict(expect_failure)})
        print(
            f"{result.verdict(expect_failure):24} {name:28} {result.file_megabytes:7.1f} MB  formulas={result.formulas:8}"
            f" written={result.written:8} untouched={result.untouched:6} {result.seconds:8.1f} s  peak={result.peak_megabytes:7.0f} MB"
            f"  checked={result.checked} not-written={result.not_written} wrong={len(result.wrong)} exit={result.exit_code} {result.note[:120]}",
            flush=True,
        )
        for problem in result.wrong[:5]:
            print(f"      {problem}", flush=True)
    (options.work_folder / "stress-results.json").write_text(json.dumps(results, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
