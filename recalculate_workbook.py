#!/usr/bin/env python3
"""Calculate every formula in an Excel workbook and store the results as cached values.

Usage:
    python recalculate_workbook.py INPUT.xlsx OUTPUT.xlsx [--report REPORT.json]

What it does:
    1. Reads every formula cell (openpyxl, read-only).
    2. Decides which formulas can be calculated reliably: only functions verified
       against workbooks saved by desktop Excel, no links to other workbooks, no
       Excel table references, no names scoped to one sheet.
    3. Calculates the workbook with the `formulas` engine, which orders the
       calculation by following cell dependencies (as Excel does).
    4. Excludes any cell that depends, directly or indirectly, on a cell that
       could not be calculated reliably. We never write a guess.
    5. Writes the results into the cached value of each formula cell by editing
       only that cell in the sheet part of the archive. Formulas, styles, charts,
       pivot tables and every other part keep their content unchanged.
    6. Sets the workbook to fully recalculate when Excel opens it.
    7. Writes OUTPUT atomically (temporary file, then replace) and prints a
       coverage report listing every formula that was left untouched and why.

Running it twice on the same input gives byte-identical output.
"""

from __future__ import annotations

import argparse
import json
import logging
import math
import os
import posixpath
import re
import sys
import tempfile
import zipfile
from collections import Counter
from collections.abc import Iterable, Iterator, Mapping
from dataclasses import dataclass, field
from enum import Enum
from io import BytesIO
from pathlib import Path
from typing import Protocol
from xml.etree import ElementTree
from xml.sax.saxutils import escape

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

# ---------------------------------------------------------------------------
# Domain
# ---------------------------------------------------------------------------


@dataclass(frozen=True, order=True)
class CellAddress:
    sheet_name: str
    coordinate: str

    def __str__(self) -> str:
        return f"'{self.sheet_name}'!{self.coordinate}"


class ErrorValue(Enum):
    DIVIDE_BY_ZERO = "#DIV/0!"
    NOT_AVAILABLE = "#N/A"
    NAME = "#NAME?"
    NULL = "#NULL!"
    NUMBER = "#NUM!"
    REFERENCE = "#REF!"
    VALUE = "#VALUE!"


CellValue = float | str | bool | ErrorValue


class FormulaKind(Enum):
    ORDINARY = "ordinary"
    ARRAY = "array"
    WHAT_IF_DATA_TABLE = "what-if data table"


@dataclass(frozen=True)
class FormulaCell:
    address: CellAddress
    formula_text: str
    kind: FormulaKind
    array_range: str | None = None

    def covered_addresses(self) -> tuple[CellAddress, ...]:
        if self.array_range is None:
            return (self.address,)
        return tuple(
            CellAddress(self.address.sheet_name, coordinate)
            for coordinate in coordinates_in_range(self.array_range)
        )


@dataclass(frozen=True)
class DefinedName:
    name: str
    formula_text: str
    scoped_to_one_sheet: bool


@dataclass(frozen=True)
class WorkbookContents:
    sheet_names: tuple[str, ...]
    formula_cells: tuple[FormulaCell, ...]
    defined_names: tuple[DefinedName, ...]
    uses_1904_date_system: bool


class UnsupportedReason(Enum):
    UNVERIFIED_FUNCTION = "uses a function not verified against Excel"
    EXTERNAL_WORKBOOK_REFERENCE = "refers to another workbook"
    EXCEL_TABLE_REFERENCE = "uses an Excel table reference"
    SHEET_SCOPED_NAME = "uses a name defined for one sheet only"
    UNDEFINED_NAME = "uses a name the workbook does not define"
    DOUBLE_NEGATION = "uses -- (the engine does not convert TRUE/FALSE to 1/0 there)"
    EMPTY_FORMULA = "formula element has no text and belongs to no array formula"
    WHAT_IF_DATA_TABLE = "is a what-if data table"
    DATE_SYSTEM_1904 = "workbook uses the 1904 date system"
    ENGINE_COULD_NOT_LOAD_WORKBOOK = "the calculation engine could not load the workbook"
    CALCULATION_FAILED = "the calculation engine produced no usable result"
    DEPENDS_ON_UNSUPPORTED_CELL = "depends on a cell that could not be calculated reliably"
    CELL_NOT_FOUND_IN_SHEET = "cell element not found in the sheet part"


@dataclass(frozen=True)
class UnsupportedFormula:
    cell: FormulaCell
    reasons: frozenset[UnsupportedReason]
    offending_names: frozenset[str]

    def to_json(self) -> dict[str, object]:
        return {
            "cell": str(self.cell.address),
            "formula": self.cell.formula_text,
            "reasons": sorted(reason.value for reason in self.reasons),
            "names": sorted(self.offending_names),
        }


class RecalculationStatus(Enum):
    COMPLETE = "complete"
    PARTIAL = "partial"


@dataclass(frozen=True)
class RecalculationReport:
    input_path: str
    output_path: str
    status: RecalculationStatus
    formula_count: int
    written_cell_count: int
    unsupported_formulas: tuple[UnsupportedFormula, ...]
    functions_used: Mapping[str, int]

    def to_json(self) -> dict[str, object]:
        return {
            "input": self.input_path,
            "output": self.output_path,
            "status": self.status.value,
            "formula_count": self.formula_count,
            "written_cell_count": self.written_cell_count,
            "unsupported_formula_count": len(self.unsupported_formulas),
            "functions_used": dict(sorted(self.functions_used.items())),
            "unsupported_formulas": [item.to_json() for item in self.unsupported_formulas],
        }


class WorkbookNotCalculable(Exception):
    """The calculation engine could not load the workbook at all."""


def coordinates_in_range(cell_range: str) -> tuple[str, ...]:
    first_column, first_row, last_column, last_row = range_boundaries(cell_range.replace("$", ""))
    if first_column is None or first_row is None or last_column is None or last_row is None:
        return ()
    return tuple(
        f"{get_column_letter(column)}{row}"
        for row in range(first_row, last_row + 1)
        for column in range(first_column, last_column + 1)
    )


# ---------------------------------------------------------------------------
# Verified function catalog
# ---------------------------------------------------------------------------

# Generated by tools/regression/compare_with_excel.py on 2026-12-19 from 69 workbooks
# saved by desktop Excel (23,240 formula cells compared). A function is listed
# only if it appeared in at least 3 compared cells and no wrong answer was blamed
# on it. Functions the engine claims to support but that gave wrong answers
# (LOOKUP, OFFSET, INDIRECT, TEXT, N, ISNUMBER, YEAR, TREND, LINEST, YEARFRAC, VDB,
# DEC2BIN, DEC2OCT, DEC2HEX, SWITCH, TIMEVALUE, ...) are deliberately absent, as
# are dynamic array functions whose spill size can change. Regenerate with the
# regression tool rather than editing by hand.
VERIFIED_FUNCTIONS: frozenset[str] = frozenset({
    "ABS", "ACCRINT", "ACCRINTM", "ACOS", "ACOSH", "ACOT", "ACOTH", "ADDRESS", "AMORDEGRC",
    "AMORLINC", "AND", "ARABIC", "AREAS", "ARRAYTOTEXT", "ASC", "ASIN", "ASINH", "ATAN",
    "ATAN2", "ATANH", "AVEDEV", "AVERAGE", "AVERAGEA", "AVERAGEIF", "AVERAGEIFS", "BESSELK",
    "BETA.DIST", "BETA.INV", "BETADIST", "BETAINV", "BIN2DEC", "BIN2HEX", "BIN2OCT",
    "BINOM.DIST", "BINOM.DIST.RANGE", "BINOM.INV", "BINOMDIST", "BITAND", "BITLSHIFT", "BITOR",
    "BITRSHIFT", "BITXOR", "CEILING", "CEILING.MATH", "CEILING.PRECISE", "CHAR", "CHIDIST",
    "CHIINV", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST",
    "CHITEST", "CHOOSE", "CLEAN", "CODE", "COLUMN", "COLUMNS", "COMPLEX", "CONCAT",
    "CONCATENATE", "CONFIDENCE", "CONFIDENCE.NORM", "CONFIDENCE.T", "CONVERT", "CORREL", "COS",
    "COSH", "COT", "COTH", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS", "COUPDAYBS",
    "COUPDAYS", "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD", "COVAR", "COVARIANCE.P",
    "COVARIANCE.S", "CRITBINOM", "CSC", "CSCH", "DATE", "DATEDIF", "DATEVALUE", "DAY", "DAYS",
    "DAYS360", "DB", "DDB", "DECIMAL", "DEGREES", "DELTA", "DEVSQ", "DISC", "DOLLARDE",
    "DURATION", "EDATE", "EFFECT", "EOMONTH", "ERF", "ERF.PRECISE", "ERFC", "ERFC.PRECISE",
    "ERROR.TYPE", "EVEN", "EXACT", "EXP", "EXPON.DIST", "EXPONDIST", "F.DIST", "F.DIST.RT",
    "F.INV", "F.INV.RT", "F.TEST", "FACT", "FACTDOUBLE", "FDIST", "FIND", "FINDB", "FINV",
    "FISHER", "FISHERINV", "FIXED", "FLOOR", "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST",
    "FORECAST.LINEAR", "FTEST", "FV", "FVSCHEDULE", "GAMMA", "GAMMA.DIST", "GAMMA.INV",
    "GAMMADIST", "GAMMAINV", "GAMMALN", "GAMMALN.PRECISE", "GAUSS", "GCD", "GEOMEAN", "GESTEP",
    "GROWTH", "HARMEAN", "HEX2BIN", "HEX2OCT", "HLOOKUP", "HOUR", "HYPGEOM.DIST", "HYPGEOMDIST",
    "IF", "IFERROR", "IFNA", "IFS", "IMABS", "IMAGINARY", "IMCONJUGATE", "IMREAL", "IMSUB",
    "IMSUM", "INDEX", "INT", "INTERCEPT", "INTRATE", "IPMT", "ISBLANK", "ISERR", "ISERROR",
    "ISEVEN", "ISFORMULA", "ISLOGICAL", "ISNA", "ISNONTEXT", "ISO.CEILING", "ISODD",
    "ISOWEEKNUM", "ISPMT", "ISREF", "ISTEXT", "KURT", "LARGE", "LCM", "LEFT", "LEFTB", "LEN",
    "LENB", "LN", "LOG", "LOG10", "LOGEST", "LOGINV", "LOGNORM.DIST", "LOGNORM.INV",
    "LOGNORMDIST", "LOWER", "MATCH", "MAX", "MAXA", "MAXIFS", "MDETERM", "MDURATION", "MEDIAN",
    "MID", "MIDB", "MIN", "MINA", "MINIFS", "MINUTE", "MINVERSE", "MIRR", "MMULT", "MOD",
    "MODE", "MODE.MULT", "MODE.SNGL", "MONTH", "MROUND", "MULTINOMIAL", "MUNIT", "NA",
    "NEGBINOM.DIST", "NEGBINOMDIST", "NETWORKDAYS", "NETWORKDAYS.INTL", "NOMINAL", "NORM.DIST",
    "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "NORMDIST", "NORMINV", "NORMSDIST", "NORMSINV",
    "NOT", "NPER", "NPV", "NUMBERVALUE", "OCT2BIN", "OCT2DEC", "OCT2HEX", "ODD", "ODDFPRICE",
    "ODDFYIELD", "ODDLPRICE", "ODDLYIELD", "OR", "PDURATION", "PEARSON", "PERCENTILE",
    "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTOF", "PERCENTRANK", "PERCENTRANK.EXC",
    "PERCENTRANK.INC", "PERMUT", "PERMUTATIONA", "PHI", "PI", "PMT", "POISSON", "POISSON.DIST",
    "POWER", "PRICE", "PRICEDISC", "PRICEMAT", "PROB", "PRODUCT", "PROPER", "PV", "QUARTILE",
    "QUARTILE.EXC", "QUARTILE.INC", "RADIANS", "RANK", "RANK.AVG", "RANK.EQ", "RATE",
    "RECEIVED", "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST", "REPLACE", "REPLACEB", "REPT",
    "RIGHT", "RIGHTB", "ROMAN", "ROUND", "ROUNDDOWN", "ROUNDUP", "ROW", "ROWS", "RRI", "RSQ",
    "SEARCH", "SEARCHB", "SEC", "SECH", "SECOND", "SIGN", "SIN", "SINH", "SKEW", "SKEW.P",
    "SLN", "SLOPE", "SMALL", "SQRT", "SQRTPI", "STANDARDIZE", "STDEV", "STDEV.P", "STDEV.S",
    "STDEVA", "STDEVP", "STDEVPA", "STEYX", "SUBSTITUTE", "SUM", "SUMIF", "SUMIFS",
    "SUMPRODUCT", "SUMSQ", "SUMX2MY2", "SUMX2PY2", "SUMXMY2", "SYD", "T", "T.DIST", "T.DIST.2T",
    "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "TAN", "TANH", "TBILLEQ", "TBILLPRICE",
    "TBILLYIELD", "TDIST", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TIME", "TINV", "TRANSPOSE",
    "TRIM", "TRIMMEAN", "TRUNC", "TTEST", "TYPE", "UNICHAR", "UNICODE", "UPPER", "VALUE",
    "VALUETOTEXT", "VAR", "VAR.P", "VAR.S", "VARA", "VARP", "VARPA", "VLOOKUP", "WEEKDAY",
    "WEEKNUM", "WEIBULL", "WEIBULL.DIST", "WORKDAY", "WORKDAY.INTL", "XLOOKUP", "XMATCH",
    "XNPV", "XOR", "YIELD", "YIELDDISC", "YIELDMAT", "Z.TEST", "ZTEST",
})


class FunctionCatalog(Protocol):
    def is_verified(self, function_name: str) -> bool: ...


@dataclass(frozen=True)
class VerifiedFunctionCatalog:
    verified_functions: frozenset[str]

    def is_verified(self, function_name: str) -> bool:
        return function_name in self.verified_functions


# ---------------------------------------------------------------------------
# Formula text analysis
# ---------------------------------------------------------------------------

STRING_LITERAL = re.compile(r'"(?:[^"]|"")*"')
ERROR_LITERAL = re.compile(r"#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!)", re.IGNORECASE)
QUOTED_SHEET_NAME = re.compile(r"'(?:[^']|'')*'")
EXTERNAL_WORKBOOK_MARKER = re.compile(r"(?<![\w\]])\[(?:\d+|[^\[\]]*\.xl[a-z]{1,2})\]", re.IGNORECASE)
FUNCTION_CALL = re.compile(r"(?<![\w.])([A-Za-z_][\w.]*)\s*\(")
IDENTIFIER = re.compile(r"(?<![\w.$:#])([A-Za-z_\\][\w.]*)(?![\w.(!:$])")
CELL_REFERENCE = re.compile(r"^[A-Z]{1,3}[0-9]{1,7}$")
BOOLEAN_LITERALS = frozenset({"TRUE", "FALSE"})
DOUBLE_NEGATION = re.compile(r"-\s*-")
FUNCTION_NAME_PREFIXES = ("_XLFN._XLWS.", "_XLFN.", "_XLWS.")


@dataclass(frozen=True)
class FormulaFindings:
    function_names: frozenset[str]
    names_used: frozenset[str]
    refers_to_external_workbook: bool
    uses_excel_table_reference: bool
    uses_double_negation: bool


def analyze_formula_text(formula_text: str) -> FormulaFindings:
    without_strings = ERROR_LITERAL.sub("0", STRING_LITERAL.sub('""', formula_text))
    refers_to_external_workbook = _contains_external_workbook_marker(without_strings)
    without_sheet_names = QUOTED_SHEET_NAME.sub("Sheet", without_strings)
    without_external_markers = EXTERNAL_WORKBOOK_MARKER.sub("", without_sheet_names)
    return FormulaFindings(
        function_names=frozenset(_function_names(without_external_markers)),
        names_used=frozenset(_names_used(without_external_markers)),
        refers_to_external_workbook=refers_to_external_workbook,
        uses_excel_table_reference="[" in without_external_markers,
        uses_double_negation=DOUBLE_NEGATION.search(without_strings) is not None,
    )


def _names_used(formula_text: str) -> Iterable[str]:
    """Words that can only be defined names: not functions, cell references or TRUE/FALSE."""
    for word in IDENTIFIER.findall(formula_text):
        upper_word = word.upper()
        if upper_word not in BOOLEAN_LITERALS and not CELL_REFERENCE.match(upper_word):
            yield upper_word


def _contains_external_workbook_marker(formula_without_strings: str) -> bool:
    if EXTERNAL_WORKBOOK_MARKER.search(formula_without_strings):
        return True
    return any(name.startswith("'[") for name in QUOTED_SHEET_NAME.findall(formula_without_strings))


def _function_names(formula_text: str) -> Iterable[str]:
    for raw_name in FUNCTION_CALL.findall(formula_text):
        yield normalize_function_name(raw_name)


def normalize_function_name(raw_name: str) -> str:
    name = raw_name.upper()
    for prefix in FUNCTION_NAME_PREFIXES:
        if name.startswith(prefix):
            return name[len(prefix):]
    return name


# ---------------------------------------------------------------------------
# Workbook package structure (archive parts), shared by reader and writer
# ---------------------------------------------------------------------------

OFFICE_DOCUMENT_RELATIONSHIP = "/officeDocument"
WORKSHEET_RELATIONSHIP = "/worksheet"
RELATIONSHIP_ID_ATTRIBUTE = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
STRICT_RELATIONSHIP_ID_ATTRIBUTE = "{http://purl.oclc.org/ooxml/officeDocument/relationships}id"


@dataclass(frozen=True)
class WorkbookPackage:
    workbook_part_path: str
    sheet_part_paths: Mapping[str, str]
    defined_names: tuple[DefinedName, ...]
    uses_1904_date_system: bool

    @classmethod
    def from_archive(cls, archive: zipfile.ZipFile) -> WorkbookPackage:
        workbook_part_path = _target_of_relationship(archive, "_rels/.rels", "", OFFICE_DOCUMENT_RELATIONSHIP)
        workbook_root = ElementTree.fromstring(archive.read(workbook_part_path))
        relationship_targets = _relationship_targets(archive, workbook_part_path)
        return cls(
            workbook_part_path=workbook_part_path,
            sheet_part_paths=_sheet_part_paths(workbook_root, relationship_targets),
            defined_names=_defined_names(workbook_root),
            uses_1904_date_system=_uses_1904_date_system(workbook_root),
        )


def descendants_named(root: ElementTree.Element, local_name: str) -> Iterator[ElementTree.Element]:
    """Elements with this local name in any namespace (transitional or strict files)."""
    return root.iterfind(f".//{{*}}{local_name}")


def _relationships_part_path(part_path: str) -> str:
    folder, name = posixpath.split(part_path)
    return posixpath.join(folder, "_rels", f"{name}.rels")


def _relationship_targets(archive: zipfile.ZipFile, source_part_path: str) -> dict[str, tuple[str, str]]:
    """Map relationship identifier to (relationship type, resolved part path)."""
    root = ElementTree.fromstring(archive.read(_relationships_part_path(source_part_path)))
    source_folder = posixpath.dirname(source_part_path)
    targets: dict[str, tuple[str, str]] = {}
    for relationship in descendants_named(root, "Relationship"):
        if relationship.get("TargetMode") == "External":
            continue
        target = relationship.get("Target", "")
        resolved = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(source_folder, target))
        targets[relationship.get("Id", "")] = (relationship.get("Type", ""), resolved)
    return targets


def _target_of_relationship(archive: zipfile.ZipFile, relationships_path: str, source_folder: str, type_suffix: str) -> str:
    root = ElementTree.fromstring(archive.read(relationships_path))
    for relationship in descendants_named(root, "Relationship"):
        if relationship.get("Type", "").endswith(type_suffix):
            return posixpath.normpath(posixpath.join(source_folder, relationship.get("Target", "").lstrip("/")))
    raise WorkbookNotCalculable("the archive has no workbook part")


def _sheet_part_paths(workbook_root: ElementTree.Element, relationship_targets: Mapping[str, tuple[str, str]]) -> dict[str, str]:
    paths: dict[str, str] = {}
    for sheet in descendants_named(workbook_root, "sheet"):
        relationship_id = sheet.get(RELATIONSHIP_ID_ATTRIBUTE) or sheet.get(STRICT_RELATIONSHIP_ID_ATTRIBUTE) or ""
        relationship_type, part_path = relationship_targets.get(relationship_id, ("", ""))
        if relationship_type.endswith(WORKSHEET_RELATIONSHIP):
            paths[sheet.get("name", "")] = part_path
    return paths


def _defined_names(workbook_root: ElementTree.Element) -> tuple[DefinedName, ...]:
    return tuple(
        DefinedName(
            name=element.get("name", ""),
            formula_text=element.text or "",
            scoped_to_one_sheet=element.get("localSheetId") is not None,
        )
        for element in descendants_named(workbook_root, "definedName")
    )


def _uses_1904_date_system(workbook_root: ElementTree.Element) -> bool:
    properties = next(descendants_named(workbook_root, "workbookPr"), None)
    return properties is not None and properties.get("date1904", "0").lower() in ("1", "true")


# ---------------------------------------------------------------------------
# Reader (openpyxl, read-only)
# ---------------------------------------------------------------------------


class OpenpyxlWorkbookReader:
    def read(self, workbook: bytes) -> WorkbookContents:
        with zipfile.ZipFile(BytesIO(workbook)) as archive:
            package = WorkbookPackage.from_archive(archive)
        loaded = load_workbook(BytesIO(workbook), read_only=True, data_only=False, keep_links=True)
        try:
            formula_cells = tuple(
                cell
                for worksheet in loaded.worksheets
                for cell in self._formula_cells_of(worksheet.title, worksheet.iter_rows())
            )
            sheet_names = tuple(worksheet.title for worksheet in loaded.worksheets)
        finally:
            loaded.close()
        return WorkbookContents(
            sheet_names=sheet_names,
            formula_cells=without_array_members(formula_cells),
            defined_names=package.defined_names,
            uses_1904_date_system=package.uses_1904_date_system,
        )

    def _formula_cells_of(self, sheet_name: str, rows: Iterable[tuple[object, ...]]) -> Iterable[FormulaCell]:
        for row in rows:
            for cell in row:
                formula_cell = self._to_formula_cell(sheet_name, cell)
                if formula_cell is not None:
                    yield formula_cell

    def _to_formula_cell(self, sheet_name: str, cell: object) -> FormulaCell | None:
        value = getattr(cell, "value", None)
        coordinate = getattr(cell, "coordinate", None)
        if not isinstance(coordinate, str):
            return None
        address = CellAddress(sheet_name, coordinate)
        if isinstance(value, ArrayFormula):
            return FormulaCell(address, value.text or "", FormulaKind.ARRAY, value.ref)
        if isinstance(value, DataTableFormula):
            return FormulaCell(address, "", FormulaKind.WHAT_IF_DATA_TABLE)
        if isinstance(value, str) and value.startswith("="):
            return FormulaCell(address, value, FormulaKind.ORDINARY)
        return None


def without_array_members(formula_cells: tuple[FormulaCell, ...]) -> tuple[FormulaCell, ...]:
    """Cells inside an array formula's range belong to its anchor cell, not to themselves."""
    members = {
        address
        for cell in formula_cells
        if cell.kind is FormulaKind.ARRAY
        for address in cell.covered_addresses()
        if address != cell.address
    }
    return tuple(cell for cell in formula_cells if cell.address not in members)


# ---------------------------------------------------------------------------
# Calculator (the `formulas` engine)
# ---------------------------------------------------------------------------

ENGINE_KEY = re.compile(
    r"^'\[(?P<book>[^\]]+)\](?P<sheet>(?:[^']|'')*)'!(?P<reference>\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$"
)


class DependencyGraph(Protocol):
    def dependents_of(self, addresses: Iterable[CellAddress]) -> frozenset[CellAddress]: ...


@dataclass(frozen=True)
class CalculationOutcome:
    values: Mapping[CellAddress, CellValue]
    dependency_graph: DependencyGraph


class Calculator(Protocol):
    def calculate(self, workbook_path: Path, sheet_names: Iterable[str]) -> CalculationOutcome: ...


@dataclass(frozen=True)
class EngineKeyTranslator:
    """Engine keys look like '[book.xlsx]SHEET'!A1 with the sheet name upper-cased."""

    book_name: str
    sheet_name_by_upper_case: Mapping[str, str]

    def addresses_of(self, engine_key: object) -> tuple[CellAddress, ...]:
        match = ENGINE_KEY.match(str(engine_key))
        if match is None or match["book"].upper() != self.book_name.upper():
            return ()
        sheet_name = self.sheet_name_by_upper_case.get(match["sheet"].replace("''", "'"))
        if sheet_name is None:
            return ()
        return tuple(CellAddress(sheet_name, coordinate) for coordinate in coordinates_in_range(match["reference"]))


@dataclass(frozen=True)
class EngineDependencyGraph:
    successors: Mapping[object, Mapping[object, object]]
    node_by_address: Mapping[CellAddress, object]
    translator: EngineKeyTranslator

    def dependents_of(self, addresses: Iterable[CellAddress]) -> frozenset[CellAddress]:
        start = [self.node_by_address[address] for address in addresses if address in self.node_by_address]
        reached_nodes = self._reachable_from(start)
        return frozenset(address for node in reached_nodes for address in self.translator.addresses_of(node))

    def _reachable_from(self, start: list[object]) -> set[object]:
        reached: set[object] = set()
        pending = list(start)
        while pending:
            for successor in self.successors.get(pending.pop(), {}):
                if successor not in reached:
                    reached.add(successor)
                    pending.append(successor)
        return reached


class FormulasEngineCalculator:
    def calculate(self, workbook_path: Path, sheet_names: Iterable[str]) -> CalculationOutcome:
        import formulas  # type: ignore[import-untyped]

        _silence_engine_logging()
        try:
            model = formulas.ExcelModel().loads(str(workbook_path)).finish()
            solution = model.calculate()
        except Exception as error:  # the engine raises many unrelated types
            raise WorkbookNotCalculable(f"{type(error).__name__}: {error}") from error
        translator = EngineKeyTranslator(workbook_path.name, {name.upper(): name for name in sheet_names})
        return CalculationOutcome(
            values=self._values_from(solution, translator),
            dependency_graph=self._dependency_graph_from(model.dsp.dmap.succ, translator),
        )

    def _values_from(self, solution: Mapping[object, object], translator: EngineKeyTranslator) -> dict[CellAddress, CellValue]:
        values: dict[CellAddress, CellValue] = {}
        for engine_key, engine_value in solution.items():
            addresses = translator.addresses_of(engine_key)
            for address, raw_value in zip(addresses, _flatten(engine_value)):
                converted = convert_engine_value(raw_value)
                if converted is not None:
                    values.setdefault(address, converted)
        return values

    def _dependency_graph_from(self, successors: Mapping[object, Mapping[object, object]], translator: EngineKeyTranslator) -> EngineDependencyGraph:
        node_by_address = {
            addresses[0]: node
            for node in successors
            if len(addresses := translator.addresses_of(node)) == 1
        }
        return EngineDependencyGraph(successors, node_by_address, translator)


def _silence_engine_logging() -> None:
    for logger_name in ("formulas", "schedula"):
        logging.getLogger(logger_name).setLevel(logging.CRITICAL)


def _flatten(engine_value: object) -> list[object]:
    import numpy

    array = numpy.asarray(getattr(engine_value, "value", engine_value), dtype=object)
    flattened: list[object] = array.ravel().tolist()
    return flattened


def convert_engine_value(raw_value: object) -> CellValue | None:
    """Translate one engine value to a cell value; None means no usable result."""
    import numpy
    from formulas.tokens.operand import XlError  # type: ignore[import-untyped]
    from schedula import EMPTY  # type: ignore[import-untyped]

    if isinstance(raw_value, XlError):
        return _error_value_from_text(str(raw_value))
    if raw_value is EMPTY:
        return 0.0  # a formula that points at an empty cell shows 0 in Excel
    if isinstance(raw_value, (bool, numpy.bool_)):
        return bool(raw_value)
    if isinstance(raw_value, (int, float, numpy.integer, numpy.floating)):
        number = float(raw_value)
        return number if math.isfinite(number) else ErrorValue.NUMBER
    if isinstance(raw_value, str):
        return raw_value
    return None


def _error_value_from_text(text: str) -> ErrorValue | None:
    for error in ErrorValue:
        if error.value == text:
            return error
    return None


# ---------------------------------------------------------------------------
# Coverage checker
# ---------------------------------------------------------------------------


@dataclass
class CoverageAccumulator:
    reasons: dict[CellAddress, set[UnsupportedReason]] = field(default_factory=dict)
    offending_names: dict[CellAddress, set[str]] = field(default_factory=dict)

    def add(self, address: CellAddress, reason: UnsupportedReason, names: Iterable[str] = ()) -> None:
        self.reasons.setdefault(address, set()).add(reason)
        self.offending_names.setdefault(address, set()).update(names)

    def unsupported_addresses(self) -> frozenset[CellAddress]:
        return frozenset(self.reasons)


@dataclass(frozen=True)
class NameProblems:
    reasons: frozenset[UnsupportedReason]
    offending_names: frozenset[str]


def defined_name_keys(defined_names: Iterable[DefinedName]) -> frozenset[str]:
    return frozenset(name.name.upper() for name in defined_names)


class FormulaCoverageChecker:
    def __init__(self, catalog: FunctionCatalog) -> None:
        self._catalog = catalog

    def find_statically_unsupported(self, contents: WorkbookContents) -> CoverageAccumulator:
        accumulator = CoverageAccumulator()
        name_problems = self._problems_of_defined_names(contents.defined_names)
        for cell in contents.formula_cells:
            self._check_cell(cell, contents, name_problems, accumulator)
        return accumulator

    def _check_cell(
        self,
        cell: FormulaCell,
        contents: WorkbookContents,
        name_problems: Mapping[str, NameProblems],
        accumulator: CoverageAccumulator,
    ) -> None:
        if cell.kind is FormulaKind.WHAT_IF_DATA_TABLE:
            accumulator.add(cell.address, UnsupportedReason.WHAT_IF_DATA_TABLE)
            return
        if contents.uses_1904_date_system:
            accumulator.add(cell.address, UnsupportedReason.DATE_SYSTEM_1904)
        if cell.formula_text.strip() == "=":
            accumulator.add(cell.address, UnsupportedReason.EMPTY_FORMULA)
            return
        findings = analyze_formula_text(cell.formula_text)
        for reason, names in self._problems_of_findings(findings, name_problems):
            accumulator.add(cell.address, reason, names)
        undefined = findings.names_used - defined_name_keys(contents.defined_names)
        if undefined:
            accumulator.add(cell.address, UnsupportedReason.UNDEFINED_NAME, undefined)

    def _problems_of_findings(
        self, findings: FormulaFindings, name_problems: Mapping[str, NameProblems]
    ) -> Iterable[tuple[UnsupportedReason, frozenset[str]]]:
        unverified = frozenset(name for name in findings.function_names if not self._catalog.is_verified(name))
        if unverified:
            yield UnsupportedReason.UNVERIFIED_FUNCTION, unverified
        if findings.refers_to_external_workbook:
            yield UnsupportedReason.EXTERNAL_WORKBOOK_REFERENCE, frozenset()
        if findings.uses_excel_table_reference:
            yield UnsupportedReason.EXCEL_TABLE_REFERENCE, frozenset()
        if findings.uses_double_negation:
            yield UnsupportedReason.DOUBLE_NEGATION, frozenset()
        for identifier in findings.names_used & name_problems.keys():
            for reason in name_problems[identifier].reasons:
                yield reason, name_problems[identifier].offending_names | {identifier}

    def _problems_of_defined_names(self, defined_names: Iterable[DefinedName]) -> dict[str, NameProblems]:
        """Problems of each name, following names that refer to other names."""
        by_name = {name.name.upper(): name for name in defined_names if not name.name.startswith("_xlnm.")}
        problems: dict[str, NameProblems] = {}
        for upper_name in by_name:
            problems[upper_name] = self._problems_of_name(upper_name, by_name, frozenset())
        return {name: found for name, found in problems.items() if found.reasons}

    def _problems_of_name(self, upper_name: str, by_name: Mapping[str, DefinedName], visiting: frozenset[str]) -> NameProblems:
        defined = by_name[upper_name]
        if defined.scoped_to_one_sheet:
            return NameProblems(frozenset({UnsupportedReason.SHEET_SCOPED_NAME}), frozenset({defined.name}))
        findings = analyze_formula_text(defined.formula_text)
        reasons: set[UnsupportedReason] = set()
        names: set[str] = set()
        for reason, offending in self._problems_of_findings(findings, {}):
            reasons.add(reason)
            names.update(offending)
        for referenced in (findings.names_used & by_name.keys()) - visiting - {upper_name}:
            nested = self._problems_of_name(referenced, by_name, visiting | {upper_name})
            reasons.update(nested.reasons)
            names.update(nested.offending_names)
        return NameProblems(frozenset(reasons), frozenset(names))


# ---------------------------------------------------------------------------
# Cached value writer (edits only the value of each target cell)
# ---------------------------------------------------------------------------

CELL_ELEMENT = re.compile(
    r"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?)c(?=[\s/>])(?P<attributes>[^>]*?)(?:/>|(?<!/)>(?P<body>.*?)</(?P=prefix)c>)",
    re.DOTALL,
)
REFERENCE_ATTRIBUTE = re.compile(r"""\sr\s*=\s*["']([^"']+)["']""")
TYPE_ATTRIBUTE = re.compile(r"""\st\s*=\s*["'][^"']*["']""")
# Characters XML cannot carry (or would normalize) are stored as _xHHHH_ (ISO/IEC 29500 ST_Xstring).
CHARACTERS_NEEDING_EXCEL_ESCAPE = re.compile("[\x00-\x08\x0b\x0c\x0d\x0e-\x1f\ufffe\uffff]")
LITERAL_ESCAPE_LOOKALIKE = re.compile(r"_(x[0-9A-Fa-f]{4}_)")
# Elements allowed after calcPr inside the workbook element (ISO/IEC 29500, CT_Workbook).
ELEMENTS_AFTER_CALCULATION_PROPERTIES = (
    "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes",
    "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst",
)


@dataclass(frozen=True)
class WriteOutcome:
    workbook: bytes
    written: frozenset[CellAddress]


def format_number(number: float) -> str:
    if number.is_integer() and abs(number) < 1e15:
        return str(int(number))
    return repr(number)


@dataclass(frozen=True)
class StoredValue:
    """The type attribute and value text that store one result in a cell element."""

    type_code: str | None
    text: str

    @classmethod
    def of(cls, value: CellValue) -> StoredValue:
        if isinstance(value, ErrorValue):
            return cls("e", value.value)
        if isinstance(value, bool):
            return cls("b", "1" if value else "0")
        if isinstance(value, str):
            return cls("str", escape(encode_excel_text(value)))
        return cls(None, format_number(value))


def encode_excel_text(text: str) -> str:
    protected = LITERAL_ESCAPE_LOOKALIKE.sub(r"_x005F_\1", text)
    return CHARACTERS_NEEDING_EXCEL_ESCAPE.sub(lambda match: f"_x{ord(match.group(0)):04X}_", protected)


class CachedValueWriter:
    def write(self, workbook: bytes, values: Mapping[CellAddress, CellValue]) -> WriteOutcome:
        with zipfile.ZipFile(BytesIO(workbook)) as source:
            package = WorkbookPackage.from_archive(source)
            replacements, written = self._new_part_contents(source, package, values)
            return WriteOutcome(self._copy_archive(source, replacements), frozenset(written))

    def _new_part_contents(
        self, source: zipfile.ZipFile, package: WorkbookPackage, values: Mapping[CellAddress, CellValue]
    ) -> tuple[dict[str, bytes], set[CellAddress]]:
        replacements: dict[str, bytes] = {}
        written: set[CellAddress] = set()
        for sheet_name, part_path in package.sheet_part_paths.items():
            sheet_values = {address.coordinate: value for address, value in values.items() if address.sheet_name == sheet_name}
            if not sheet_values:
                continue
            new_text, written_coordinates = SheetValueEditor(sheet_values).edit(source.read(part_path).decode("utf-8"))
            replacements[part_path] = new_text.encode("utf-8")
            written.update(CellAddress(sheet_name, coordinate) for coordinate in written_coordinates)
        workbook_text = source.read(package.workbook_part_path).decode("utf-8")
        replacements[package.workbook_part_path] = request_full_calculation_on_load(workbook_text).encode("utf-8")
        return replacements, written

    def _copy_archive(self, source: zipfile.ZipFile, replacements: Mapping[str, bytes]) -> bytes:
        output = BytesIO()
        with zipfile.ZipFile(output, "w") as target:
            target.comment = source.comment
            for entry in source.infolist():
                target.writestr(entry, replacements.get(entry.filename, source.read(entry.filename)))
        return output.getvalue()


class SheetValueEditor:
    """Rewrites the cached value of chosen cells in one sheet part; nothing else changes."""

    def __init__(self, values_by_coordinate: Mapping[str, CellValue]) -> None:
        self._values = values_by_coordinate
        self._written: set[str] = set()

    def edit(self, sheet_text: str) -> tuple[str, frozenset[str]]:
        edited = CELL_ELEMENT.sub(self._rewrite_cell_if_targeted, sheet_text)
        return edited, frozenset(self._written)

    def _rewrite_cell_if_targeted(self, cell: re.Match[str]) -> str:
        reference = REFERENCE_ATTRIBUTE.search(cell["attributes"])
        coordinate = reference.group(1).replace("$", "").upper() if reference else None
        if coordinate is None or coordinate not in self._values:
            return cell.group(0)
        self._written.add(coordinate)
        return rewrite_cell_element(cell["prefix"], cell["attributes"], cell["body"] or "", StoredValue.of(self._values[coordinate]))


def rewrite_cell_element(prefix: str, attributes: str, body: str, stored: StoredValue) -> str:
    attributes_without_type = TYPE_ATTRIBUTE.sub("", attributes).rstrip()
    type_attribute = f' t="{stored.type_code}"' if stored.type_code else ""
    value_element = f"<{prefix}v>{stored.text}</{prefix}v>"
    return f"<{prefix}c{attributes_without_type}{type_attribute}>{insert_value_element(prefix, body, value_element)}</{prefix}c>"


def insert_value_element(prefix: str, body: str, value_element: str) -> str:
    """Replace any existing value element; place the new one right after the formula element."""
    escaped_prefix = re.escape(prefix)
    without_value = re.sub(rf"<{escaped_prefix}v(?:\s[^>]*)?(?:/>|>.*?</{escaped_prefix}v>)", "", body, flags=re.DOTALL)
    formula = re.search(rf"<{escaped_prefix}f(?:\s[^>]*)?(?:/>|>.*?</{escaped_prefix}f>)", without_value, flags=re.DOTALL)
    insert_at = formula.end() if formula else 0
    return without_value[:insert_at] + value_element + without_value[insert_at:]


def request_full_calculation_on_load(workbook_text: str) -> str:
    existing = re.search(r"<(?P<prefix>(?:[\w.-]+:)?)calcPr(?=[\s/>])(?P<attributes>[^>]*?)(?P<end>/?>)", workbook_text)
    if existing:
        return _set_full_calculation_attribute(workbook_text, existing)
    return _insert_calculation_properties(workbook_text)


def _set_full_calculation_attribute(workbook_text: str, existing: re.Match[str]) -> str:
    attributes = re.sub(r"""\sfullCalcOnLoad\s*=\s*["'][^"']*["']""", "", existing["attributes"]).rstrip()
    element = f'<{existing["prefix"]}calcPr{attributes} fullCalcOnLoad="1"{existing["end"]}'
    return workbook_text[: existing.start()] + element + workbook_text[existing.end():]


def _insert_calculation_properties(workbook_text: str) -> str:
    root = re.search(r"<(?P<prefix>(?:[\w.-]+:)?)workbook(?=[\s>])", workbook_text)
    prefix = root["prefix"] if root else ""
    element = f'<{prefix}calcPr fullCalcOnLoad="1"/>'
    for following in ELEMENTS_AFTER_CALCULATION_PROPERTIES:
        position = workbook_text.find(f"<{prefix}{following}")
        if position != -1:
            return workbook_text[:position] + element + workbook_text[position:]
    closing = workbook_text.rfind(f"</{prefix}workbook>")
    return workbook_text[:closing] + element + workbook_text[closing:]


# ---------------------------------------------------------------------------
# Pipeline
# ---------------------------------------------------------------------------


class WorkbookRecalculator:
    def __init__(self, reader: OpenpyxlWorkbookReader, checker: FormulaCoverageChecker, calculator: Calculator, writer: CachedValueWriter) -> None:
        self._reader = reader
        self._checker = checker
        self._calculator = calculator
        self._writer = writer

    def recalculate(self, input_path: Path, output_path: Path) -> RecalculationReport:
        workbook = input_path.read_bytes()
        contents = self._reader.read(workbook)
        unsupported = self._checker.find_statically_unsupported(contents)
        values = self._calculate_reliable_values(input_path, contents, unsupported)
        outcome = self._writer.write(workbook, values)
        self._mark_cells_not_written(contents, values, outcome.written, unsupported)
        save_atomically(output_path, outcome.workbook)
        return build_report(input_path, output_path, contents, outcome.written, unsupported)

    def _calculate_reliable_values(
        self, input_path: Path, contents: WorkbookContents, unsupported: CoverageAccumulator
    ) -> dict[CellAddress, CellValue]:
        try:
            calculation = self._calculator.calculate(input_path, contents.sheet_names)
        except WorkbookNotCalculable as error:
            for cell in contents.formula_cells:
                unsupported.add(cell.address, UnsupportedReason.ENGINE_COULD_NOT_LOAD_WORKBOOK, {str(error)[:200]})
            return {}
        self._mark_cells_without_result(contents, calculation.values, unsupported)
        self._mark_dependents_of_unsupported(contents, calculation.dependency_graph, unsupported)
        excluded = unsupported.unsupported_addresses()
        return {
            address: calculation.values[address]
            for cell in contents.formula_cells
            if cell.address not in excluded
            for address in cell.covered_addresses()
            if address in calculation.values
        }

    def _mark_cells_without_result(
        self, contents: WorkbookContents, values: Mapping[CellAddress, CellValue], unsupported: CoverageAccumulator
    ) -> None:
        for cell in contents.formula_cells:
            if cell.address not in values:
                unsupported.add(cell.address, UnsupportedReason.CALCULATION_FAILED)

    def _mark_dependents_of_unsupported(
        self, contents: WorkbookContents, graph: DependencyGraph, unsupported: CoverageAccumulator
    ) -> None:
        anchor_by_address = {address: cell.address for cell in contents.formula_cells for address in cell.covered_addresses()}
        sources = {address for cell in contents.formula_cells if cell.address in unsupported.reasons for address in cell.covered_addresses()}
        for dependent in graph.dependents_of(sources):
            anchor = anchor_by_address.get(dependent)
            if anchor is not None and anchor not in unsupported.reasons:
                unsupported.add(anchor, UnsupportedReason.DEPENDS_ON_UNSUPPORTED_CELL)

    def _mark_cells_not_written(
        self,
        contents: WorkbookContents,
        values: Mapping[CellAddress, CellValue],
        written: frozenset[CellAddress],
        unsupported: CoverageAccumulator,
    ) -> None:
        for cell in contents.formula_cells:
            if cell.address in values and cell.address not in written:
                unsupported.add(cell.address, UnsupportedReason.CELL_NOT_FOUND_IN_SHEET)


def build_report(
    input_path: Path,
    output_path: Path,
    contents: WorkbookContents,
    written: frozenset[CellAddress],
    unsupported: CoverageAccumulator,
) -> RecalculationReport:
    cells_by_address = {cell.address: cell for cell in contents.formula_cells}
    unsupported_formulas = tuple(
        UnsupportedFormula(cells_by_address[address], frozenset(reasons), frozenset(unsupported.offending_names.get(address, set())))
        for address, reasons in sorted(unsupported.reasons.items())
    )
    return RecalculationReport(
        input_path=str(input_path),
        output_path=str(output_path),
        status=RecalculationStatus.PARTIAL if unsupported_formulas else RecalculationStatus.COMPLETE,
        formula_count=len(contents.formula_cells),
        written_cell_count=len(written),
        unsupported_formulas=unsupported_formulas,
        functions_used=count_functions_used(contents.formula_cells),
    )


def count_functions_used(formula_cells: Iterable[FormulaCell]) -> Counter[str]:
    counts: Counter[str] = Counter()
    for cell in formula_cells:
        counts.update(analyze_formula_text(cell.formula_text).function_names)
    return counts


def save_atomically(path: Path, content: bytes) -> None:
    file_descriptor, temporary_name = tempfile.mkstemp(dir=path.resolve().parent, prefix=f".{path.name}.", suffix=".tmp")
    try:
        with os.fdopen(file_descriptor, "wb") as temporary_file:
            temporary_file.write(content)
            temporary_file.flush()
            os.fsync(temporary_file.fileno())
        os.replace(temporary_name, path)
    except BaseException:
        Path(temporary_name).unlink(missing_ok=True)
        raise


def build_default_recalculator() -> WorkbookRecalculator:
    return WorkbookRecalculator(
        reader=OpenpyxlWorkbookReader(),
        checker=FormulaCoverageChecker(VerifiedFunctionCatalog(VERIFIED_FUNCTIONS)),
        calculator=FormulasEngineCalculator(),
        writer=CachedValueWriter(),
    )


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------


def parse_arguments(arguments: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Calculate every formula in a workbook and store the results as cached values.")
    parser.add_argument("input", type=Path, help="workbook to read (.xlsx or .xlsm)")
    parser.add_argument("output", type=Path, help="where to write the calculated workbook (may equal input)")
    parser.add_argument("--report", type=Path, help="also write the coverage report to this JSON file")
    return parser.parse_args(arguments)


def print_summary(report: RecalculationReport) -> None:
    print(f"{report.status.value}: wrote {report.written_cell_count} cached values for {report.formula_count} formulas")
    for item in report.unsupported_formulas[:20]:
        reasons = "; ".join(sorted(reason.value for reason in item.reasons))
        names = f" [{', '.join(sorted(item.offending_names))}]" if item.offending_names else ""
        print(f"  left untouched {item.cell.address}: {reasons}{names}")
    if len(report.unsupported_formulas) > 20:
        print(f"  ... and {len(report.unsupported_formulas) - 20} more (see the report file)")


def main(arguments: list[str]) -> int:
    options = parse_arguments(arguments)
    report = build_default_recalculator().recalculate(options.input, options.output)
    if options.report:
        options.report.write_text(json.dumps(report.to_json(), indent=2), encoding="utf-8")
    print_summary(report)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
