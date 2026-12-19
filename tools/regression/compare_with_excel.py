"""Compare recalculate_workbook.py against values that desktop Excel saved.

Development tool only. For each workbook last saved by Microsoft Excel:
  1. read every formula cell's cached value straight from the sheet parts
     (this is Excel's own answer),
  2. remove all cached values, as an openpyxl save does,
  3. run the recalculation pipeline with every engine function trusted,
  4. compare each value written against Excel's answer.

A mismatch is blamed on the functions of its own formula only when none of the
cell's precedents also mismatched (otherwise the error came from upstream).
A function is verified when it appears in at least one compared cell and in no
blamed cell.

Usage:
    python tools/regression/compare_with_excel.py SAMPLES_FOLDER RESULTS.json [--timeout SECONDS]
"""

from __future__ import annotations

import argparse
import json
import math
import re
import signal
import sys
import tempfile
import zipfile
from collections import Counter
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from types import FrameType

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

import recalculate_workbook as subject  # noqa: E402

MINIMUM_CELLS_FOR_VERIFICATION = 3
# Functions whose result spills into neighbouring cells; spilling is not supported.
DYNAMIC_ARRAY_FUNCTIONS = frozenset({
    "ANCHORARRAY", "BYCOL", "BYROW", "CHOOSECOLS", "CHOOSEROWS", "DROP", "EXPAND", "FILTER", "HSTACK",
    "MAKEARRAY", "MAP", "RANDARRAY", "REDUCE", "SCAN", "SEQUENCE", "SORT", "SORTBY", "TAKE", "TOCOL",
    "TEXTSPLIT", "TOROW", "TRIMRANGE", "UNIQUE", "VSTACK", "WRAPCOLS", "WRAPROWS", "LAMBDA", "LET", "GROUPBY", "PIVOTBY",
})
VOLATILE_FUNCTIONS = frozenset({"NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY", "INFO", "CELL"})
CELL_WITH_FORMULA = re.compile(
    r"<(?P<prefix>(?:[\w.-]+:)?)c(?=[\s/>])(?P<attributes>[^>]*?)(?<!/)>(?P<body>(?:(?!</(?P=prefix)c>).)*?<(?P=prefix)f[\s/>].*?)</(?P=prefix)c>",
    re.DOTALL,
)
VALUE_ELEMENT = re.compile(r"<(?:[\w.-]+:)?v(?:\s[^>]*)?>(.*?)</(?:[\w.-]+:)?v>", re.DOTALL)
TYPE_VALUE = re.compile(r"""\st\s*=\s*["']([^"']*)["']""")
REFERENCE_VALUE = re.compile(r"""\sr\s*=\s*["']([^"']+)["']""")
SHARED_STRING = re.compile(r"<(?:[\w.-]+:)?si>(.*?)</(?:[\w.-]+:)?si>", re.DOTALL)
TEXT_RUN = re.compile(r"<(?:[\w.-]+:)?t(?:\s[^>]*)?>(.*?)</(?:[\w.-]+:)?t>", re.DOTALL)


@dataclass(frozen=True)
class StoredCell:
    type_code: str
    text: str | None


class TrustEveryFunction:
    def is_verified(self, function_name: str) -> bool:
        return True


class Timeout(Exception):
    pass


def raise_timeout(signal_number: int, frame: FrameType | None) -> None:
    raise Timeout()


def unescape(text: str) -> str:
    """Decode XML entities and line endings the way an XML parser would."""
    return text.replace("\r\n", "\n").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&")


def shared_strings(archive: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []
    text = archive.read("xl/sharedStrings.xml").decode("utf-8")
    return [unescape("".join(TEXT_RUN.findall(item))) for item in SHARED_STRING.findall(text)]


def stored_formula_cells(workbook: bytes) -> dict[subject.CellAddress, StoredCell]:
    cells: dict[subject.CellAddress, StoredCell] = {}
    with zipfile.ZipFile(BytesIO(workbook)) as archive:
        package = subject.WorkbookPackage.from_archive(archive)
        strings = shared_strings(archive)
        for sheet_name, part_path in package.sheet_part_paths.items():
            for match in CELL_WITH_FORMULA.finditer(archive.read(part_path).decode("utf-8")):
                reference = REFERENCE_VALUE.search(match["attributes"])
                if reference is None:
                    continue
                type_match = TYPE_VALUE.search(match["attributes"])
                type_code = type_match.group(1) if type_match else "n"
                value = VALUE_ELEMENT.search(match["body"])
                text = unescape(value.group(1)) if value else None
                if type_code == "s" and text is not None:
                    type_code, text = "str", strings[int(text)]
                cells[subject.CellAddress(sheet_name, reference.group(1))] = StoredCell(type_code, text)
    return cells


def remove_cached_values(workbook: bytes) -> bytes:
    def strip(match: re.Match[str]) -> str:
        return VALUE_ELEMENT.sub("", match.group(0))

    output = BytesIO()
    with zipfile.ZipFile(BytesIO(workbook)) as source, zipfile.ZipFile(output, "w") as target:
        sheet_parts = set(subject.WorkbookPackage.from_archive(source).sheet_part_paths.values())
        for entry in source.infolist():
            content = source.read(entry.filename)
            if entry.filename in sheet_parts:
                content = CELL_WITH_FORMULA.sub(strip, content.decode("utf-8")).encode("utf-8")
            target.writestr(entry, content)
    return output.getvalue()


def values_agree(expected: StoredCell, actual: StoredCell) -> bool:
    if expected.text is None:
        return actual.text in (None, "", "0")
    if actual.text is None:
        return False
    if expected.type_code in ("n", "") and actual.type_code in ("n", ""):
        return math.isclose(float(expected.text), float(actual.text), rel_tol=1e-9, abs_tol=1e-9)
    if expected.type_code == "str" and actual.type_code == "str":
        return expected.text == actual.text
    return expected.type_code == actual.type_code and expected.text.strip() == actual.text.strip()


@dataclass
class WorkbookComparison:
    file: str
    compared: int = 0
    matched: int = 0
    not_written: int = 0
    skipped_volatile: int = 0
    error: str = ""


def compare_one(path: Path, function_cells: Counter[str], blamed: Counter[str], root_mismatches: list[dict[str, object]]) -> WorkbookComparison:
    comparison = WorkbookComparison(file=str(path))
    original = path.read_bytes()
    expected = stored_formula_cells(original)
    with tempfile.TemporaryDirectory() as folder:
        stripped = Path(folder) / path.name
        stripped.write_bytes(remove_cached_values(original))
        calculator = RecordingCalculator()
        recalculator = subject.WorkbookRecalculator(
            subject.OpenpyxlWorkbookReader(),
            subject.FormulaCoverageChecker(TrustEveryFunction()),
            calculator,
            subject.WorkbookChainDiscoverer(subject.LinkedWorkbookLocator(), 1),
            subject.CachedValueWriter(),
            subject.CalculationLogWriter(),
        )
        output = Path(folder) / f"calculated-{path.name}"
        recalculator.recalculate(stripped, output)
        actual = stored_formula_cells(output.read_bytes())
    formulas = {cell.address: cell.formula_text for cell in subject.OpenpyxlWorkbookReader().read(original).formula_cells}
    mismatched: set[subject.CellAddress] = set()
    for address, expected_cell in expected.items():
        functions = subject.analyze_formula_text(formulas.get(address, "")).function_names
        if functions & VOLATILE_FUNCTIONS:
            comparison.skipped_volatile += 1
            continue
        actual_cell = actual.get(address, StoredCell("n", None))
        if actual_cell.text is None and expected_cell.text is not None:
            comparison.not_written += 1
            continue
        comparison.compared += 1
        function_cells.update(functions)
        if values_agree(expected_cell, actual_cell):
            comparison.matched += 1
        else:
            mismatched.add(address)
    book = "workbook-1.xlsx"
    inherited_cells = calculator.graph.dependents_of(subject.WorkbookCell(book, address) for address in mismatched) if calculator.graph else frozenset()
    inherited = {cell.address for cell in inherited_cells if cell.workbook == book}
    for address in sorted(mismatched - inherited):
        functions = subject.analyze_formula_text(formulas.get(address, "")).function_names
        blamed.update(functions)
        root_mismatches.append({
            "file": path.name, "cell": str(address), "formula": formulas.get(address, ""),
            "excel": expected[address].text, "ours": actual.get(address, StoredCell("n", None)).text,
            "functions": sorted(functions),
        })
    return comparison


class RecordingCalculator:
    """Wraps the engine calculator and keeps its dependency graph for blame analysis."""

    def __init__(self) -> None:
        self.graph: subject.DependencyGraph | None = None

    def calculate(self, root_path: Path, sheet_names_by_workbook: Mapping[str, tuple[str, ...]]) -> subject.CalculationOutcome:
        outcome = subject.FormulasEngineCalculator().calculate(root_path, sheet_names_by_workbook)
        self.graph = outcome.dependency_graph
        return outcome

    def find_unparsable(self, formula_texts: Iterable[str]) -> frozenset[str]:
        return subject.FormulasEngineCalculator().find_unparsable(formula_texts)


def saved_by_microsoft_excel(path: Path) -> bool:
    with zipfile.ZipFile(path) as archive:
        if "docProps/app.xml" not in archive.namelist():
            return False
        return b"<Application>Microsoft" in archive.read("docProps/app.xml")


def engine_function_names() -> frozenset[str]:
    from formulas.functions import get_functions, not_implemented  # type: ignore[import-untyped]

    registry: dict[str, object] = dict(get_functions())
    return frozenset(subject.normalize_function_name(name) for name, function in registry.items() if function is not not_implemented)


def verified_functions(function_cells: Counter[str], blamed: Counter[str]) -> list[str]:
    known = engine_function_names()
    return sorted(
        name
        for name, cells in function_cells.items()
        if cells >= MINIMUM_CELLS_FOR_VERIFICATION
        and blamed[name] == 0
        and name in known
        and name not in DYNAMIC_ARRAY_FUNCTIONS
    )


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("samples", type=Path)
    parser.add_argument("results", type=Path)
    parser.add_argument("--timeout", type=int, default=600)
    options = parser.parse_args()
    signal.signal(signal.SIGALRM, raise_timeout)
    function_cells: Counter[str] = Counter()
    blamed: Counter[str] = Counter()
    root_mismatches: list[dict[str, object]] = []
    comparisons: list[WorkbookComparison] = []
    for path in sorted(p for p in options.samples.rglob("*.xls[xm]") if ".git" not in p.parts and saved_by_microsoft_excel(p)):
        signal.alarm(options.timeout)
        try:
            comparison = compare_one(path, function_cells, blamed, root_mismatches)
        except Exception as error:
            comparison = WorkbookComparison(file=str(path), error=f"{type(error).__name__}: {str(error)[:120]}")
        finally:
            signal.alarm(0)
        comparisons.append(comparison)
        print(f"{path.name[:40]:40} compared={comparison.compared:6} matched={comparison.matched:6} "
              f"not_written={comparison.not_written:5} volatile={comparison.skipped_volatile:3} {comparison.error}", flush=True)
    verified = verified_functions(function_cells, blamed)
    options.results.write_text(json.dumps({
        "verified_functions": verified,
        "blamed_functions": dict(sorted(blamed.items())),
        "function_cells": dict(sorted(function_cells.items())),
        "root_mismatches": root_mismatches,
        "workbooks": [vars(item) for item in comparisons],
    }, indent=1))
    total = sum(item.compared for item in comparisons)
    matched = sum(item.matched for item in comparisons)
    print(f"\ncompared {total} cells, matched {matched}; verified {len(verified)} functions; blamed {len(blamed)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
