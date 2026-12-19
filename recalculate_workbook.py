#!/usr/bin/env python3
"""Calculate every formula in an Excel workbook and store the results as cached values.

Usage:
    python recalculate_workbook.py INPUT.xlsx OUTPUT.xlsx [--report REPORT.json]
        [--search-folder FOLDER ...] [--save-linked-workbooks]

What it does:
    1. Follows links to other workbooks ("ping"): reads the workbook's external
       link parts in Excel's [1], [2] ... order, finds each linked file, and
       repeats for the files those link to, until the chain ends.
    2. Copies the chain into a temporary folder with every link pointing at its
       copy, so the calculation engine can follow it on any operating system.
       The original files are only read.
    3. Checks every formula in every workbook of the chain: only functions
       verified against workbooks saved by desktop Excel, no Excel table
       references, no names scoped to one sheet, no double negation, and so on.
    4. Calculates ("pong") with the `formulas` engine. It builds one dependency
       graph across the chain from the cells that are actually referenced, so
       the ends of the chain are calculated first and only the cells needed
       downstream are compiled.
    5. Leaves untouched any formula that depends, directly or through other
       cells or workbooks, on a cell that could not be calculated reliably.
       We never write a guess.
    6. Writes the results into the cached value of each formula cell, refreshes
       the workbook's stored copy of linked values, sets the workbook to fully
       recalculate when Excel opens it, and writes a hidden "_CalculationLog"
       sheet (always the last sheet) listing every formula left untouched or
       calculated to an error, and why. Formulas, styles, charts, pivot tables
       and every other part keep their content unchanged.
    7. Writes OUTPUT atomically (temporary file, then replace). With
       --save-linked-workbooks it also writes each linked workbook in place,
       ends of the chain first.

Running it twice on the same input gives byte-identical output.
"""

from __future__ import annotations

import argparse
import dataclasses
import functools
import gc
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
from collections.abc import Callable, Iterable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from dataclasses import dataclass, field
from enum import Enum
from io import BytesIO
from pathlib import Path, PureWindowsPath
from typing import TYPE_CHECKING, Any, Protocol, cast
from urllib.parse import unquote
from xml.etree import ElementTree
from xml.sax.saxutils import escape

from openpyxl import load_workbook

if TYPE_CHECKING:
    import numpy
    import numpy.typing
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter, range_boundaries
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


@dataclass(frozen=True, order=True)
class WorkbookCell:
    """A cell in one workbook of a linked chain; `workbook` is its staged file name."""

    workbook: str
    address: CellAddress


class ErrorValue(Enum):
    DIVIDE_BY_ZERO = "#DIV/0!"
    NOT_AVAILABLE = "#N/A"
    NAME = "#NAME?"
    NULL = "#NULL!"
    NUMBER = "#NUM!"
    REFERENCE = "#REF!"
    VALUE = "#VALUE!"


class EmptyCell(Enum):
    EMPTY = "empty"


CellValue = float | str | bool | ErrorValue
EngineValue = CellValue | EmptyCell


def as_formula_result(value: EngineValue) -> CellValue:
    """A formula that points at an empty cell shows 0 in Excel."""
    return 0.0 if isinstance(value, EmptyCell) else value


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
    contains_supplementary_characters: bool = False
    excel_tables: tuple[ExcelTable, ...] = ()


class UnsupportedReason(Enum):
    UNVERIFIED_FUNCTION = "uses a function not verified against Excel"
    EXTERNAL_WORKBOOK_REFERENCE = "refers to a linked workbook that could not be found or read"
    EXCEL_TABLE_REFERENCE = "uses an Excel table reference"
    SHEET_SCOPED_NAME = "uses a name defined for one sheet only"
    UNDEFINED_NAME = "uses a name the workbook does not define"
    DOUBLE_NEGATION = "uses -- (the engine does not convert TRUE/FALSE to 1/0 there)"
    EMPTY_FORMULA = "formula element has no text and belongs to no array formula"
    WHAT_IF_DATA_TABLE = "is a what-if data table"
    DATE_SYSTEM_1904 = "workbook uses the 1904 date system"
    ENGINE_COULD_NOT_LOAD_WORKBOOK = "the calculation engine could not load the workbook"
    NOT_ENOUGH_MEMORY = "the workbook needs more memory than this process may use"
    CALCULATION_FAILED = "the calculation engine produced no usable result"
    ENGINE_CANNOT_PARSE_FORMULA = "the calculation engine cannot parse this formula"
    SHEET_NAME_WITH_APOSTROPHE = "is on, or refers to, a sheet whose name contains an apostrophe (the engine cannot read such sheets)"
    TEXT_POSITION_WITH_SUPPLEMENTARY_CHARACTERS = (
        "counts text positions in a workbook holding characters outside the Basic Multilingual Plane"
        " (Excel counts each as two, the engine as one)"
    )
    RESULT_TOO_LONG_FOR_A_CELL = "the result is longer than Excel's limit of 32,767 characters in a cell"
    DEPENDS_ON_UNSUPPORTED_CELL = "depends on a cell that could not be calculated reliably"
    DEPENDS_ON_UNSUPPORTED_LINKED_CELL = "depends on a cell in a linked workbook that could not be calculated reliably"
    CELL_NOT_FOUND_IN_SHEET = "cell element not found in the sheet part"


@dataclass(frozen=True)
class UnsupportedFormula:
    cell: FormulaCell
    reasons: frozenset[UnsupportedReason]
    offending_names: frozenset[str]

    def reasons_text(self) -> str:
        return "; ".join(sorted(reason.value for reason in self.reasons))

    def to_json(self) -> dict[str, object]:
        return {
            "cell": str(self.cell.address),
            "formula": self.cell.formula_text,
            "reasons": sorted(reason.value for reason in self.reasons),
            "names": sorted(self.offending_names),
        }


@dataclass(frozen=True)
class ErrorResult:
    cell: FormulaCell
    error: ErrorValue


@dataclass(frozen=True)
class LinkedWorkbook:
    number: int  # the N in [N]Sheet!A1
    target: str  # the location exactly as the workbook stores it
    resolved_path: Path | None
    problem: str | None

    def to_json(self) -> dict[str, object]:
        return {"number": self.number, "target": self.target, "found": self.resolved_path is not None, "problem": self.problem}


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
    error_results: tuple[ErrorResult, ...]
    linked_workbooks: tuple[LinkedWorkbook, ...]
    functions_used: Mapping[str, int]

    def to_json(self) -> dict[str, object]:
        return {
            "input": self.input_path,
            "output": self.output_path,
            "status": self.status.value,
            "formula_count": self.formula_count,
            "written_cell_count": self.written_cell_count,
            "unsupported_formula_count": len(self.unsupported_formulas),
            "error_result_count": len(self.error_results),
            "linked_workbooks": [link.to_json() for link in self.linked_workbooks],
            "functions_used": dict(sorted(self.functions_used.items())),
            "unsupported_formulas": [item.to_json() for item in self.unsupported_formulas],
            "error_results": [{"cell": str(item.cell.address), "error": item.error.value} for item in self.error_results],
        }


class WorkbookNotCalculable(Exception):
    """The calculation engine could not load the workbook at all."""


class FormulaNotParsable(WorkbookNotCalculable):
    """The engine stopped loading because it could not parse a formula."""


class NotEnoughMemory(WorkbookNotCalculable):
    """The engine needed more memory than the process may use."""


class WorkbookTooLarge(NotEnoughMemory):
    """The workbooks unpack to more than the size limit, so they are not calculated at all."""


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


# Verified on the samples, then found wrong by tools/stress/stress_test.py on large integers:
# the engine computes them in 64-bit integers, which wrap around silently
# (FACTDOUBLE(40) gives 8.6E+18 instead of 2.6E+24).
FUNCTIONS_FAILING_STRESS_TESTS = frozenset({"FACTDOUBLE", "LCM"})

# Verified with numpy 1.26, then wrong with numpy 2 (the version Python 3.13 needs) when
# tools/regression/compare_with_excel.py was run again: 766 cells of one sample workbook.
FUNCTIONS_FAILING_WITH_NUMPY_2 = frozenset({"BIN2HEX", "BIN2OCT", "HEX2BIN", "HEX2OCT", "OCT2BIN", "OCT2HEX"})
TRUSTED_FUNCTIONS = VERIFIED_FUNCTIONS - FUNCTIONS_FAILING_STRESS_TESTS - FUNCTIONS_FAILING_WITH_NUMPY_2

# Functions that count characters: Excel counts a character outside the Basic Multilingual
# Plane (most emoji) as two, the engine counts it as one.
TEXT_POSITION_FUNCTIONS = frozenset({
    "LEN", "LENB", "LEFT", "LEFTB", "RIGHT", "RIGHTB", "MID", "MIDB", "FIND", "FINDB",
    "SEARCH", "SEARCHB", "REPLACE", "REPLACEB", "CODE", "UNICODE", "TEXTBEFORE", "TEXTAFTER",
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
ERROR_LITERAL = re.compile(
    r"#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!)",
    re.IGNORECASE,
)
QUOTED_SHEET_NAME = re.compile(r"'(?:[^']|'')*'")
EXTERNAL_WORKBOOK_MARKER = re.compile(r"(?<![\w\]])\[(\d+|[^\[\]]*\.xl[a-z]{1,2})\]", re.IGNORECASE)
LINK_NUMBER_IN_QUOTED_SHEET = re.compile(r"^'\[(\d+)\]")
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
    linked_workbook_numbers: frozenset[int]
    refers_to_unnumbered_workbook: bool
    uses_excel_table_reference: bool
    uses_double_negation: bool


def analyze_formula_text(formula_text: str) -> FormulaFindings:
    without_strings = ERROR_LITERAL.sub("0", STRING_LITERAL.sub('""', formula_text))
    link_markers = _link_markers(without_strings)
    without_sheet_names = QUOTED_SHEET_NAME.sub("Sheet", without_strings)
    without_external_markers = EXTERNAL_WORKBOOK_MARKER.sub("", without_sheet_names)
    return FormulaFindings(
        function_names=frozenset(_function_names(without_external_markers)),
        names_used=frozenset(_names_used(without_external_markers)),
        linked_workbook_numbers=frozenset(int(marker) for marker in link_markers if marker.isdigit()),
        refers_to_unnumbered_workbook=any(not marker.isdigit() for marker in link_markers),
        uses_excel_table_reference="[" in without_external_markers,
        uses_double_negation=DOUBLE_NEGATION.search(without_strings) is not None,
    )


def _link_markers(formula_without_strings: str) -> list[str]:
    """Text inside [..] that names a linked workbook: a link number or a file name."""
    quoted_sheet_names = QUOTED_SHEET_NAME.findall(formula_without_strings)
    markers = EXTERNAL_WORKBOOK_MARKER.findall(QUOTED_SHEET_NAME.sub("Sheet", formula_without_strings))
    for quoted in quoted_sheet_names:
        if quoted.startswith("'["):
            numbered = LINK_NUMBER_IN_QUOTED_SHEET.match(quoted)
            markers.append(numbered.group(1) if numbered else quoted)
    return markers


def _names_used(formula_text: str) -> Iterable[str]:
    """Words that can only be defined names: not functions, cell references or TRUE/FALSE."""
    for word in IDENTIFIER.findall(formula_text):
        upper_word = word.upper()
        if upper_word not in BOOLEAN_LITERALS and not CELL_REFERENCE.match(upper_word):
            yield upper_word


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
# Excel tables: structured references become the plain ranges they stand for
# ---------------------------------------------------------------------------
#
# The rules follow Microsoft's "Using structured references with Excel tables":
# a table name alone is the data rows; #All, #Data, #Headers and #Totals name
# parts of the table; #This Row is the formula's own row and combines with no
# other item; ' escapes [ ] # ' @ in a column name. Excel saves #This Row in
# the file, never its @ shorthand. Anything else is refused, never guessed.

THIS_ROW = "#This Row"
SPECIAL_ITEMS = frozenset({"#All", "#Data", "#Headers", "#Totals", THIS_ROW})
SPANNED_ITEMS: Mapping[frozenset[str], tuple[str, str]] = {
    frozenset(): ("#Data", "#Data"),
    frozenset({"#Data"}): ("#Data", "#Data"),
    frozenset({"#All"}): ("#All", "#All"),
    frozenset({"#Headers"}): ("#Headers", "#Headers"),
    frozenset({"#Totals"}): ("#Totals", "#Totals"),
    frozenset({"#Headers", "#Data"}): ("#Headers", "#Data"),
    frozenset({"#Data", "#Totals"}): ("#Data", "#Totals"),
}
TABLE_NAME_BEFORE_BRACKET = re.compile(r"[A-Za-z_\\][\w.\\]*(?=\[)")
WORD_CHARACTER = re.compile(r"[\w.\\]")
ESCAPED_CHARACTER_IN_SAVED_TEXT = re.compile(r"_x[0-9A-Fa-f]{4}_")
ESCAPE_IN_COLUMN_NAME = re.compile(r"'(.)", re.DOTALL)


class TableReferenceNotTranslatable(Exception):
    """A structured reference whose meaning is not verified; the formula is left untouched."""


@dataclass(frozen=True)
class RowSpan:
    top: int
    bottom: int
    follows_formula_row: bool = False  # #This Row: a relative row, so shared copies move with their own row


@dataclass(frozen=True)
class ExcelTable:
    """An Excel table as its table part saves it; first_row to last_row covers headers, data and totals."""

    name: str
    sheet_name: str
    first_row: int
    last_row: int
    first_column: int
    last_column: int
    header_row_count: int
    totals_row_count: int
    column_names: tuple[str, ...]

    def rows_of(self, items: frozenset[str], formula_row: int) -> RowSpan:
        if items == {THIS_ROW}:
            return self._this_row(formula_row)
        if items not in SPANNED_ITEMS:
            raise TableReferenceNotTranslatable(f"the special items {', '.join(sorted(items))} cannot be combined")
        top_item, bottom_item = SPANNED_ITEMS[items]
        return RowSpan(self._top_of(top_item), self._bottom_of(bottom_item))

    def columns_between(self, first_name: str | None, last_name: str | None) -> tuple[int, int]:
        if first_name is None or last_name is None:
            return self.first_column, self.last_column
        positions = sorted((self._column_of(first_name), self._column_of(last_name)))
        return positions[0], positions[1]

    def _this_row(self, formula_row: int) -> RowSpan:
        if not self._first_data_row() <= formula_row <= self._last_data_row():
            raise TableReferenceNotTranslatable(f"#This Row in row {formula_row} is outside the data rows (Excel gives #VALUE!)")
        return RowSpan(formula_row, formula_row, follows_formula_row=True)

    def _top_of(self, item: str) -> int:
        if item in ("#Headers", "#Totals"):
            return self._checked_row(item)
        return self.first_row if item == "#All" else self._first_data_row()

    def _bottom_of(self, item: str) -> int:
        if item in ("#Headers", "#Totals"):
            return self._checked_row(item)
        return self.last_row if item == "#All" else self._last_data_row()

    def _checked_row(self, item: str) -> int:
        """The single header or totals row; Excel gives #REF! when the table has none."""
        if item == "#Headers" and self.header_row_count != 1:
            raise TableReferenceNotTranslatable(f"table {self.name} has no header row (Excel gives #REF!)")
        if item == "#Totals" and self.totals_row_count != 1:
            raise TableReferenceNotTranslatable(f"table {self.name} has no totals row (Excel gives #REF!)")
        return self._header_row() if item == "#Headers" else self._totals_row()

    def _header_row(self) -> int:
        return self.first_row

    def _totals_row(self) -> int:
        return self.last_row

    def _first_data_row(self) -> int:
        return self.first_row + self.header_row_count

    def _last_data_row(self) -> int:
        return self.last_row - self.totals_row_count

    def _column_of(self, column_name: str) -> int:
        if column_name not in self.column_names:
            raise TableReferenceNotTranslatable(f"table {self.name} has no column named {column_name}")
        if ESCAPED_CHARACTER_IN_SAVED_TEXT.search(column_name):
            raise TableReferenceNotTranslatable(f"column {column_name} is saved with an escaped character")
        return self.first_column + self.column_names.index(column_name)


@dataclass(frozen=True)
class TableSpecifier:
    """What follows the table name: special items and an optional span of columns."""

    items: frozenset[str]
    first_column: str | None = None
    last_column: str | None = None


def parse_table_specifier(content: str) -> TableSpecifier:
    """Parse the text between a table name's outer brackets."""
    if content.lstrip(" ").startswith("["):
        return _specifier_of_list(_elements_of_list(content))
    if content == "":
        raise TableReferenceNotTranslatable("an empty specifier is not documented")
    if content.startswith("#"):
        return TableSpecifier(frozenset({_special_item(content)}))
    name = unescape_column_name(content)
    return TableSpecifier(frozenset(), name, name)


def _elements_of_list(content: str) -> list[tuple[str, ...]]:
    """Comma-separated elements; each is one bracketed part, or two joined by the range operator."""
    elements: list[tuple[str, ...]] = []
    current: list[str] = []
    position = 0
    while True:
        part, position = _bracketed_part(content, _after_spaces(content, position))
        current.append(part)
        position = _after_spaces(content, position)
        if position == len(content):
            elements.append(tuple(current))
            return elements
        separator = content[position]
        position += 1
        if separator == ",":
            elements.append(tuple(current))
            current = []
        elif separator != ":":
            raise TableReferenceNotTranslatable(f"unexpected {separator!r} between specifiers")


def _bracketed_part(content: str, position: int) -> tuple[str, int]:
    if position >= len(content) or content[position] != "[":
        raise TableReferenceNotTranslatable("a specifier inside brackets was expected")
    end = closing_bracket(content, position)
    return content[position + 1 : end], end + 1


def _after_spaces(content: str, position: int) -> int:
    while position < len(content) and content[position] == " ":
        position += 1
    return position


def _specifier_of_list(elements: list[tuple[str, ...]]) -> TableSpecifier:
    items = frozenset(_special_item(element[0]) for element in elements if len(element) == 1 and element[0].startswith("#"))
    columns = [element for element in elements if not (len(element) == 1 and element[0].startswith("#"))]
    if len(columns) > 1 or any(len(column) > 2 for column in columns):
        raise TableReferenceNotTranslatable("more than one span of columns is not documented")
    if not columns:
        return TableSpecifier(items)
    names = [unescape_column_name(part) for part in columns[0]]
    return TableSpecifier(items, names[0], names[-1])


def _special_item(text: str) -> str:
    if text not in SPECIAL_ITEMS:
        raise TableReferenceNotTranslatable(f"{text} is not a special item Excel saves")
    return text


def unescape_column_name(text: str) -> str:
    return ESCAPE_IN_COLUMN_NAME.sub(r"\1", text)


def closing_bracket(text: str, open_position: int) -> int:
    """Position of the ] matching the [ at open_position; ' makes the next character plain."""
    depth = 0
    position = open_position
    while position < len(text):
        character = text[position]
        if character == "'":
            position += 2
            continue
        if character == "[":
            depth += 1
        elif character == "]":
            depth -= 1
            if depth == 0:
                return position
        position += 1
    raise TableReferenceNotTranslatable("a structured reference has an unclosed [")


def quoted_end(text: str, start: int) -> int:
    """Position just past a quoted text or sheet name starting at start; a doubled quote stays inside."""
    quote = text[start]
    position = start + 1
    while position < len(text):
        if text[position] == quote and text[position + 1 : position + 2] != quote:
            return position + 1
        position += 2 if text[position] == quote else 1
    return len(text)


@dataclass(frozen=True)
class TableReferenceFound:
    """A table name and its bracketed specifier, as found in a formula."""

    name: str
    content: str
    character_before: str
    character_after: str

    def text(self) -> str:
        return f"{self.name}[{self.content}]"


def replace_table_references(formula_text: str, replace: Callable[[TableReferenceFound], str]) -> str:
    """Replace every Table[...] outside quoted text and quoted sheet names."""
    pieces: list[str] = []
    position = 0
    while position < len(formula_text):
        if formula_text[position] in "\"'":
            end = quoted_end(formula_text, position)
            pieces.append(formula_text[position:end])
            position = end
            continue
        name = _table_name_at(formula_text, position)
        if name is None:
            pieces.append(formula_text[position])
            position += 1
            continue
        end = closing_bracket(formula_text, name.end()) + 1
        before = formula_text[position - 1] if position else ""
        after = formula_text[end : end + 1]
        pieces.append(replace(TableReferenceFound(name.group(0), formula_text[name.end() + 1 : end - 1], before, after)))
        position = end
    return "".join(pieces)


def _table_name_at(formula_text: str, position: int) -> re.Match[str] | None:
    if position and WORD_CHARACTER.match(formula_text[position - 1]):
        return None
    return TABLE_NAME_BEFORE_BRACKET.match(formula_text, position)


class StructuredReferenceTranslator:
    """Writes each structured reference as the absolute range it stands for (#This Row as a relative row)."""

    def __init__(self, tables: Iterable[ExcelTable]) -> None:
        self._tables = {table.name.upper(): table for table in tables}

    def translate(self, formula_text: str, position: CellAddress) -> str:
        formula_row = coordinate_to_tuple(position.coordinate.replace("$", ""))[0]
        return replace_table_references(formula_text, lambda found: self._range_for(found, formula_row))

    def without_table_references(self, formula_text: str) -> str:
        """The formula with every structured reference replaced by 0, to check the rest of it."""
        try:
            return replace_table_references(formula_text, lambda _found: "0")
        except TableReferenceNotTranslatable:
            return formula_text

    def _range_for(self, found: TableReferenceFound, formula_row: int) -> str:
        try:
            return self._checked_range_for(found, formula_row)
        except TableReferenceNotTranslatable as error:
            raise TableReferenceNotTranslatable(f"{found.text()}: {error}") from error

    def _checked_range_for(self, found: TableReferenceFound, formula_row: int) -> str:
        if found.character_before in ("!", "]"):
            raise TableReferenceNotTranslatable("a table in another workbook is not read")
        if ":" in (found.character_before, found.character_after):
            raise TableReferenceNotTranslatable("a structured reference next to a range operator is not verified")
        table = self._table_named(found.name)
        specifier = parse_table_specifier(found.content)
        rows = table.rows_of(specifier.items, formula_row)
        first_column, last_column = table.columns_between(specifier.first_column, specifier.last_column)
        return f"'{table.sheet_name}'!{cell_range_text(first_column, last_column, rows)}"

    def _table_named(self, name: str) -> ExcelTable:
        table = self._tables.get(name.upper())
        if table is None:
            raise TableReferenceNotTranslatable(f"the workbook has no table named {name}")
        if "'" in table.sheet_name:
            raise TableReferenceNotTranslatable("the table's sheet name holds an apostrophe")
        return table


def cell_range_text(first_column: int, last_column: int, rows: RowSpan) -> str:
    row_marker = "" if rows.follows_formula_row else "$"
    top_left = f"${get_column_letter(first_column)}{row_marker}{rows.top}"
    bottom_right = f"${get_column_letter(last_column)}{row_marker}{rows.bottom}"
    return top_left if top_left == bottom_right else f"{top_left}:{bottom_right}"


UNSIGNED_EXPONENT = re.compile(r"(?<![\w.$])((?:\d+\.?\d*|\.\d+)[eE])(\d)")


def with_signed_exponents(formula_text: str) -> str:
    """Write 1E5 as 1E+5 outside text literals: the same number, in the form Excel saves and the engine parses."""
    pieces = re.split(r'("(?:[^"]|"")*")', formula_text)
    return "".join(piece if piece.startswith('"') else UNSIGNED_EXPONENT.sub(r"\1+\2", piece) for piece in pieces)


def has_unsigned_exponent(formula_text: str) -> bool:
    return with_signed_exponents(formula_text) != formula_text


# ---------------------------------------------------------------------------
# Workbook package structure (archive parts), shared by reader and writers
# ---------------------------------------------------------------------------

OFFICE_DOCUMENT_RELATIONSHIP = "/officeDocument"
WORKSHEET_RELATIONSHIP = "/worksheet"
TABLE_RELATIONSHIP = "/table"
EXTERNAL_LINK_RELATIONSHIP = "/externalLink"
RELATIONSHIP_ID_ATTRIBUTE = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
STRICT_RELATIONSHIP_ID_ATTRIBUTE = "{http://purl.oclc.org/ooxml/officeDocument/relationships}id"
WORKBOOK_FILE_SUFFIXES = (".xlsx", ".xlsm")


@dataclass(frozen=True)
class ExternalLinkPart:
    number: int
    part_path: str
    target: str


@dataclass(frozen=True)
class WorkbookPackage:
    workbook_part_path: str
    sheet_part_paths: Mapping[str, str]
    external_links: tuple[ExternalLinkPart, ...]
    defined_names: tuple[DefinedName, ...]
    uses_1904_date_system: bool
    excel_tables: tuple[ExcelTable, ...] = ()

    @classmethod
    def from_archive(cls, archive: zipfile.ZipFile) -> WorkbookPackage:
        workbook_part_path = _target_of_relationship(archive, "_rels/.rels", OFFICE_DOCUMENT_RELATIONSHIP)
        workbook_root = ElementTree.fromstring(archive.read(workbook_part_path))
        relationship_targets = _relationship_targets(archive, workbook_part_path)
        sheet_part_paths = _sheet_part_paths(workbook_root, relationship_targets)
        return cls(
            workbook_part_path=workbook_part_path,
            sheet_part_paths=sheet_part_paths,
            external_links=_external_links(archive, workbook_root, relationship_targets),
            defined_names=_defined_names(workbook_root),
            uses_1904_date_system=_uses_1904_date_system(workbook_root),
            excel_tables=_excel_tables(archive, sheet_part_paths),
        )

    @classmethod
    def from_bytes(cls, workbook: bytes) -> WorkbookPackage:
        with zipfile.ZipFile(BytesIO(workbook)) as archive:
            return cls.from_archive(archive)


def descendants_named(root: ElementTree.Element, local_name: str) -> Iterator[ElementTree.Element]:
    """Elements with this local name in any namespace (transitional or strict files)."""
    return root.iterfind(f".//{{*}}{local_name}")


def relationships_part_path(part_path: str) -> str:
    folder, name = posixpath.split(part_path)
    return posixpath.join(folder, "_rels", f"{name}.rels")


def _relationship_elements(archive: zipfile.ZipFile, relationships_path: str) -> Iterator[ElementTree.Element]:
    if relationships_path not in archive.namelist():
        return iter(())
    return descendants_named(ElementTree.fromstring(archive.read(relationships_path)), "Relationship")


def _relationship_targets(archive: zipfile.ZipFile, source_part_path: str) -> dict[str, tuple[str, str]]:
    """Map relationship identifier to (relationship type, resolved part path) for internal parts."""
    source_folder = posixpath.dirname(source_part_path)
    targets: dict[str, tuple[str, str]] = {}
    for relationship in _relationship_elements(archive, relationships_part_path(source_part_path)):
        if relationship.get("TargetMode") == "External":
            continue
        target = relationship.get("Target", "")
        resolved = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(source_folder, target))
        targets[relationship.get("Id", "")] = (relationship.get("Type", ""), resolved)
    return targets


def _target_of_relationship(archive: zipfile.ZipFile, relationships_path: str, type_suffix: str) -> str:
    for relationship in _relationship_elements(archive, relationships_path):
        if relationship.get("Type", "").endswith(type_suffix):
            return posixpath.normpath(relationship.get("Target", "").lstrip("/"))
    raise WorkbookNotCalculable("the archive has no workbook part")


def _relationship_id(element: ElementTree.Element) -> str:
    return element.get(RELATIONSHIP_ID_ATTRIBUTE) or element.get(STRICT_RELATIONSHIP_ID_ATTRIBUTE) or ""


def _sheet_part_paths(workbook_root: ElementTree.Element, relationship_targets: Mapping[str, tuple[str, str]]) -> dict[str, str]:
    paths: dict[str, str] = {}
    for sheet in descendants_named(workbook_root, "sheet"):
        relationship_type, part_path = relationship_targets.get(_relationship_id(sheet), ("", ""))
        if relationship_type.endswith(WORKSHEET_RELATIONSHIP):
            paths[sheet.get("name", "")] = part_path
    return paths


def _external_links(
    archive: zipfile.ZipFile, workbook_root: ElementTree.Element, relationship_targets: Mapping[str, tuple[str, str]]
) -> tuple[ExternalLinkPart, ...]:
    """Links in Excel's numbering: the Nth externalReference element is [N]."""
    links: list[ExternalLinkPart] = []
    for number, reference in enumerate(descendants_named(workbook_root, "externalReference"), start=1):
        relationship_type, part_path = relationship_targets.get(_relationship_id(reference), ("", ""))
        if relationship_type.endswith(EXTERNAL_LINK_RELATIONSHIP):
            links.append(ExternalLinkPart(number, part_path, _external_target_of(archive, part_path)))
    return tuple(links)


def _external_target_of(archive: zipfile.ZipFile, link_part_path: str) -> str:
    for relationship in _relationship_elements(archive, relationships_part_path(link_part_path)):
        if relationship.get("TargetMode") == "External":
            return relationship.get("Target", "")
    return ""


def _defined_names(workbook_root: ElementTree.Element) -> tuple[DefinedName, ...]:
    return tuple(
        DefinedName(
            name=element.get("name", ""),
            formula_text=element.text or "",
            scoped_to_one_sheet=element.get("localSheetId") is not None,
        )
        for element in descendants_named(workbook_root, "definedName")
    )


def _excel_tables(archive: zipfile.ZipFile, sheet_part_paths: Mapping[str, str]) -> tuple[ExcelTable, ...]:
    return tuple(
        _excel_table(ElementTree.fromstring(archive.read(table_part_path)), sheet_name)
        for sheet_name, sheet_part_path in sheet_part_paths.items()
        for relationship_type, table_part_path in _relationship_targets(archive, sheet_part_path).values()
        if relationship_type.endswith(TABLE_RELATIONSHIP)
    )


def _excel_table(table_root: ElementTree.Element, sheet_name: str) -> ExcelTable:
    """A table part's place; the file format's defaults are one header row and no totals row."""
    first_column, first_row, last_column, last_row = range_boundaries(table_root.get("ref", ""))
    if first_column is None or first_row is None or last_column is None or last_row is None:
        raise WorkbookNotCalculable(f"table {table_root.get('displayName')} has no cell range")
    return ExcelTable(
        name=table_root.get("displayName") or table_root.get("name", ""),
        sheet_name=sheet_name,
        first_row=first_row,
        last_row=last_row,
        first_column=first_column,
        last_column=last_column,
        header_row_count=int(table_root.get("headerRowCount", "1")),
        totals_row_count=int(table_root.get("totalsRowCount", "0")),
        column_names=tuple(column.get("name", "") for column in descendants_named(table_root, "tableColumn")),
    )


def _uses_1904_date_system(workbook_root: ElementTree.Element) -> bool:
    properties = next(descendants_named(workbook_root, "workbookPr"), None)
    return properties is not None and properties.get("date1904", "0").lower() in ("1", "true")


# ---------------------------------------------------------------------------
# Reader (openpyxl, read-only)
# ---------------------------------------------------------------------------


def formula_text_for_engine(cell: FormulaCell, table_references: StructuredReferenceTranslator) -> str:
    """The formula with its structured references written as plain ranges; raises when one is not verified."""
    if cell.kind is FormulaKind.ARRAY and THIS_ROW in cell.formula_text and _spans_rows(cell.array_range):
        raise TableReferenceNotTranslatable("#This Row in an array formula over several rows is not verified")
    return table_references.translate(cell.formula_text, cell.address)


def _spans_rows(cell_range: str | None) -> bool:
    if cell_range is None:
        return False
    _, first_row, _, last_row = range_boundaries(cell_range.replace("$", ""))
    return first_row != last_row


class OpenpyxlWorkbookReader:
    def read(self, workbook: bytes) -> WorkbookContents:
        package = WorkbookPackage.from_bytes(workbook)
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
            contains_supplementary_characters=contains_supplementary_characters(workbook),
            excel_tables=package.excel_tables,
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


FOUR_BYTE_UTF8_LEAD = re.compile(rb"[\xf0-\xf4]")


def contains_supplementary_characters(workbook: bytes) -> bool:
    """True when any text part holds a character outside the Basic Multilingual Plane (four bytes in UTF-8)."""
    with zipfile.ZipFile(BytesIO(workbook)) as archive:
        return any(
            FOUR_BYTE_UTF8_LEAD.search(archive.read(name))
            for name in archive.namelist()
            if name.startswith("xl/") and name.endswith(".xml")
        )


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
# Linked workbooks: locate, discover the chain ("ping"), stage for the engine
# ---------------------------------------------------------------------------


def clean_link_target(target: str) -> str:
    """Turn a stored link location (URL-encoded, file:, backslashes) into a plain path text."""
    text = unquote(target).strip()
    if text.lower().startswith("file:"):
        text = re.sub(r"^file:/*", "/", text, flags=re.IGNORECASE)
        if re.match(r"^/[A-Za-z]:", text):
            text = text[1:]
    return text


class LinkedWorkbookLocator:
    """Finds the file a link points at, trying the stored location first, then the file name. A service that
    stages the workbooks it was sent turns the stored location off, so a link finds only what was staged."""

    def __init__(self, search_folders: tuple[Path, ...] = (), follow_stored_locations: bool = True) -> None:
        self._search_folders = search_folders
        self._follow_stored_locations = follow_stored_locations

    def locate(self, target: str, linking_folder: Path) -> Path | None:
        for candidate in self._candidates(clean_link_target(target), linking_folder):
            if candidate.is_file() and candidate.suffix.lower() in WORKBOOK_FILE_SUFFIXES:
                return candidate.resolve()
        return None

    def _candidates(self, location: str, linking_folder: Path) -> Iterator[Path]:
        if not location:
            return
        if self._follow_stored_locations and not _is_windows_specific(location):
            stored = Path(location)
            yield stored if stored.is_absolute() else linking_folder / stored
        file_name = PureWindowsPath(location).name
        for folder in (linking_folder, *self._search_folders):
            yield folder / file_name


def _is_windows_specific(location: str) -> bool:
    return bool(re.match(r"^[A-Za-z]:", location)) or location.startswith("\\\\") or "\\" in location


@dataclass(frozen=True)
class ChainMember:
    path: Path
    staged_name: str
    links: tuple[LinkedWorkbook, ...]

    def available_link_numbers(self) -> frozenset[int]:
        return frozenset(link.number for link in self.links if link.resolved_path is not None)


@dataclass(frozen=True)
class WorkbookChain:
    members: tuple[ChainMember, ...]  # the root workbook first
    upstream_paths_ends_first: tuple[Path, ...]

    @property
    def root(self) -> ChainMember:
        return self.members[0]

    def staged_name_of(self, path: Path) -> str | None:
        return next((member.staged_name for member in self.members if member.path == path), None)


class WorkbookChainDiscoverer:
    """Follows links from the root until every chain ends, visiting each workbook once."""

    def __init__(self, locator: LinkedWorkbookLocator, maximum_workbooks: int) -> None:
        self._locator = locator
        self._maximum_workbooks = maximum_workbooks

    def discover(self, root_path: Path) -> WorkbookChain:
        visit = _ChainVisit(self._locator, self._maximum_workbooks)
        visit.add(root_path.resolve())
        members = tuple(visit.members[path] for path in visit.discovery_order)
        upstream = tuple(path for path in visit.finished_order if path != root_path.resolve())
        return WorkbookChain(members, upstream)


@dataclass
class _ChainVisit:
    locator: LinkedWorkbookLocator
    maximum_workbooks: int
    staged_names: dict[Path, str] = field(default_factory=dict)
    members: dict[Path, ChainMember] = field(default_factory=dict)
    discovery_order: list[Path] = field(default_factory=list)
    finished_order: list[Path] = field(default_factory=list)

    def add(self, path: Path) -> None:
        self.staged_names[path] = f"workbook-{len(self.staged_names) + 1}.xlsx"
        self.discovery_order.append(path)
        link_parts = WorkbookPackage.from_bytes(path.read_bytes()).external_links
        links = tuple(self._follow(link, path.parent) for link in link_parts)
        self.members[path] = ChainMember(path, self.staged_names[path], links)
        self.finished_order.append(path)

    def _follow(self, link: ExternalLinkPart, linking_folder: Path) -> LinkedWorkbook:
        located = self.locator.locate(link.target, linking_folder)
        if located is None:
            return LinkedWorkbook(link.number, link.target, None, "file not found")
        if located not in self.staged_names:
            problem = self._try_to_add(located)
            if problem is not None:
                return LinkedWorkbook(link.number, link.target, None, problem)
        return LinkedWorkbook(link.number, link.target, located, None)

    def _try_to_add(self, path: Path) -> str | None:
        if len(self.staged_names) >= self.maximum_workbooks:
            return f"limit of {self.maximum_workbooks} linked workbooks reached"
        try:
            self.add(path)
        except (OSError, zipfile.BadZipFile, KeyError, ElementTree.ParseError, WorkbookNotCalculable) as error:
            self.staged_names.pop(path, None)
            if path in self.discovery_order:
                self.discovery_order.remove(path)
            return f"could not be read ({type(error).__name__})"
        return None


EXTERNAL_RELATIONSHIP_ELEMENT = re.compile(r"<(?:[\w.-]+:)?Relationship\b[^>]*>")
TARGET_ATTRIBUTE = re.compile(r"""(\sTarget\s*=\s*)(["'])[^"']*\2""")


def retarget_links(workbook: bytes, staged_targets: Mapping[int, str]) -> bytes:
    """Point each numbered link at a staged file name; only link relationship parts change."""
    package = WorkbookPackage.from_bytes(workbook)
    replacements: dict[str, bytes] = {}
    with zipfile.ZipFile(BytesIO(workbook)) as archive:
        for link in package.external_links:
            path = relationships_part_path(link.part_path)
            new_target = staged_targets.get(link.number, f"missing-link-{link.number}.xlsx")
            text = archive.read(path).decode("utf-8")
            replacements[path] = _with_external_target(text, new_target).encode("utf-8")
        return copy_archive(archive, replacements)


def _with_external_target(relationships_text: str, new_target: str) -> str:
    def retarget(element: re.Match[str]) -> str:
        if "External" not in element.group(0):
            return element.group(0)
        return TARGET_ATTRIBUTE.sub(lambda attribute: f'{attribute.group(1)}"{escape(new_target)}"', element.group(0))

    return EXTERNAL_RELATIONSHIP_ELEMENT.sub(retarget, relationships_text)


@dataclass(frozen=True)
class EnginePreparation:
    """Changes made only to the engine's copy of a workbook; the output never sees them."""

    set_aside: frozenset[CellAddress] = frozenset()  # formulas the engine cannot parse
    repair_exponents: bool = False
    excel_tables: tuple[ExcelTable, ...] = ()  # structured references become plain ranges

    def changes_anything(self) -> bool:
        return bool(self.set_aside) or self.repair_exponents or bool(self.excel_tables)

    def formula_rewriter(self, sheet_name: str) -> Callable[[str, str], str]:
        """Rewrites one formula's text, given its cell's coordinate, as the engine should read it."""
        table_references = StructuredReferenceTranslator(self.excel_tables)

        def rewrite(coordinate: str, formula_text: str) -> str:
            text = translated_or_unchanged(table_references, formula_text, CellAddress(sheet_name, coordinate))
            return with_signed_exponents(text) if self.repair_exponents else text

        return rewrite


def engine_formula_texts(contents: WorkbookContents) -> dict[CellAddress, str]:
    """Each formula as the engine reads it: structured references as ranges, exponents signed."""
    table_references = StructuredReferenceTranslator(contents.excel_tables)
    return {
        cell.address: with_signed_exponents(translated_or_unchanged(table_references, cell.formula_text, cell.address))
        for cell in contents.formula_cells
    }


def translated_or_unchanged(table_references: StructuredReferenceTranslator, formula_text: str, position: CellAddress) -> str:
    """A refused formula keeps its text; the checker has already left it untouched."""
    try:
        return table_references.translate(formula_text, position)
    except TableReferenceNotTranslatable:
        return formula_text


def stage_chain(chain: WorkbookChain, folder: Path, preparations: Mapping[str, EnginePreparation]) -> Path:
    """Copy every workbook of the chain into one folder with links pointing at the copies."""
    staged_by_path = {member.path: member.staged_name for member in chain.members}
    for member in chain.members:
        targets = {
            link.number: staged_by_path[link.resolved_path]
            for link in member.links
            if link.resolved_path is not None and link.resolved_path in staged_by_path
        }
        staged = retarget_links(member.path.read_bytes(), targets)
        preparation = preparations.get(member.staged_name, EnginePreparation())
        if preparation.changes_anything():
            staged = prepare_for_engine(staged, preparation)
        (folder / member.staged_name).write_bytes(staged)
    return folder / chain.root.staged_name


FORMULA_ELEMENT = re.compile(r"<(?P<prefix>(?:[\w.-]+:)?)f(?P<attributes>(?:\s[^>]*?)?)(?:/>|(?<!/)>(?P<text>.*?)</(?P=prefix)f>)", re.DOTALL)
SHARED_INDEX_ATTRIBUTE = re.compile(r"""\ssi\s*=\s*["'](\d+)["']""")
SET_ASIDE_ERROR = ErrorValue.NOT_AVAILABLE


def prepare_for_engine(workbook: bytes, preparation: EnginePreparation) -> bytes:
    package = WorkbookPackage.from_bytes(workbook)
    replacements: dict[str, bytes] = {}
    with zipfile.ZipFile(BytesIO(workbook)) as archive:
        for sheet_name, part_path in package.sheet_part_paths.items():
            set_aside = frozenset(address.coordinate for address in preparation.set_aside if address.sheet_name == sheet_name)
            if not (set_aside or preparation.repair_exponents or preparation.excel_tables):
                continue
            text = archive.read(part_path).decode("utf-8")
            replacements[part_path] = _prepared_sheet(text, set_aside, preparation.formula_rewriter(sheet_name)).encode("utf-8")
        return copy_archive(archive, replacements)


def _prepared_sheet(sheet_text: str, set_aside: frozenset[str], rewrite: Callable[[str, str], str]) -> str:
    """Replace set-aside formulas (and shared formulas that copy them) with #N/A; rewrite the others' text."""
    set_aside_shared_indexes = _shared_indexes_of(sheet_text, set_aside)

    def prepare_cell(cell: re.Match[str]) -> str:
        body = cell["body"] or ""
        formula = FORMULA_ELEMENT.search(body)
        if formula is None:
            return cell.group(0)
        reference = REFERENCE_ATTRIBUTE.search(cell["attributes"])
        coordinate = reference.group(1).replace("$", "").upper() if reference else ""
        shared = SHARED_INDEX_ATTRIBUTE.search(formula["attributes"])
        if coordinate in set_aside or (shared is not None and shared.group(1) in set_aside_shared_indexes):
            return rewrite_cell_element("c", cell["prefix"], cell["attributes"], "", StoredValue.of(SET_ASIDE_ERROR))
        original = unescape_xml_text(formula["text"] or "")
        rewritten = rewrite(coordinate, original)
        if rewritten == original:
            return cell.group(0)
        new_formula = f'<{formula["prefix"]}f{formula["attributes"]}>{escape(rewritten)}</{formula["prefix"]}f>'
        return cell.group(0).replace(formula.group(0), new_formula, 1)

    return SHEET_CELL_ELEMENT.sub(prepare_cell, sheet_text)


def _shared_indexes_of(sheet_text: str, coordinates: frozenset[str]) -> frozenset[str]:
    """Shared formula groups whose anchor cell is among the coordinates."""
    if not coordinates:
        return frozenset()
    indexes: set[str] = set()
    for cell in SHEET_CELL_ELEMENT.finditer(sheet_text):
        reference = REFERENCE_ATTRIBUTE.search(cell["attributes"])
        formula = FORMULA_ELEMENT.search(cell["body"] or "")
        if reference and formula and formula["text"] and reference.group(1).replace("$", "").upper() in coordinates:
            shared = SHARED_INDEX_ATTRIBUTE.search(formula["attributes"])
            if shared is not None:
                indexes.add(shared.group(1))
    return frozenset(indexes)


# ---------------------------------------------------------------------------
# Calculator (the `formulas` engine)
# ---------------------------------------------------------------------------

ENGINE_KEY = re.compile(
    r"^'\[(?P<book>[^\]]+)\](?P<sheet>(?:[^']|'')*)'!(?P<reference>\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$"
)


class DependencyGraph(Protocol):
    def dependents_of(self, cells: Iterable[WorkbookCell]) -> frozenset[WorkbookCell]: ...


@dataclass(frozen=True)
class CalculationOutcome:
    values: Mapping[WorkbookCell, EngineValue]
    dependency_graph: DependencyGraph


@dataclass(frozen=True)
class CalculationRequest:
    """Start from the root's formulas; report values only for the cells the pipeline reads."""

    root_path: Path
    sheet_names_by_workbook: Mapping[str, tuple[str, ...]]
    starting_cells: tuple[WorkbookCell, ...]
    wanted_cells: frozenset[WorkbookCell]


class Calculator(Protocol):
    def calculate(self, request: CalculationRequest) -> CalculationOutcome: ...

    def find_unparsable(self, formula_texts: Iterable[str]) -> frozenset[str]: ...


@dataclass(frozen=True)
class PlacedCell:
    """A cell of an engine range and its row and column offset inside that range."""

    cell: WorkbookCell
    row_offset: int
    column_offset: int


@dataclass(frozen=True)
class WantedCellIndex:
    """The wanted cells by upper-case workbook and sheet, so a large range is never expanded cell by cell."""

    positions: Mapping[tuple[str, str], Mapping[str, tuple[int, int]]]  # coordinate -> (row, column)

    @classmethod
    def of(cls, cells: Iterable[WorkbookCell]) -> WantedCellIndex:
        positions: dict[tuple[str, str], dict[str, tuple[int, int]]] = {}
        for cell in cells:
            coordinate = cell.address.coordinate.replace("$", "").upper()
            row, column = coordinate_to_tuple(coordinate)
            positions.setdefault((cell.workbook.upper(), cell.address.sheet_name.upper()), {})[coordinate] = (row, column)
        return cls(positions)

    def coordinates_within(self, workbook: str, sheet: str, cell_range: str) -> Iterator[tuple[str, int, int]]:
        """Wanted coordinates inside the range, with their row and column offsets."""
        wanted = self.positions.get((workbook, sheet), {})
        first_column, first_row, last_column, last_row = range_boundaries(cell_range.replace("$", ""))
        if first_column is None or first_row is None or last_column is None or last_row is None:
            return
        area = (last_row - first_row + 1) * (last_column - first_column + 1)
        candidates = coordinates_in_range(cell_range) if area <= len(wanted) else tuple(wanted)
        for coordinate in candidates:
            position = wanted.get(coordinate)
            if position is not None and first_row <= position[0] <= last_row and first_column <= position[1] <= last_column:
                yield coordinate, position[0] - first_row, position[1] - first_column


@dataclass(frozen=True)
class EngineKeyTranslator:
    """Engine keys look like '[workbook-1.xlsx]SHEET'!A1 with the sheet name upper-cased."""

    sheet_names_by_workbook: Mapping[str, Mapping[str, str]]  # upper-case workbook -> upper-case sheet -> sheet
    wanted: WantedCellIndex

    @classmethod
    def for_workbooks(cls, sheet_names_by_workbook: Mapping[str, tuple[str, ...]], wanted_cells: Iterable[WorkbookCell]) -> EngineKeyTranslator:
        return cls(
            {workbook.upper(): {name.upper(): name for name in sheet_names} for workbook, sheet_names in sheet_names_by_workbook.items()},
            WantedCellIndex.of(wanted_cells),
        )

    def cells_of(self, engine_key: object) -> tuple[WorkbookCell, ...]:
        return tuple(placed.cell for placed in self.placed_cells_of(engine_key))

    def placed_cells_of(self, engine_key: object) -> tuple[PlacedCell, ...]:
        """The wanted cells an engine key covers; other cells of the range are not reported."""
        match = ENGINE_KEY.match(str(engine_key))
        if match is None:
            return ()
        workbook = match["book"].upper()
        sheet = match["sheet"].replace("''", "'")
        sheet_name = self.sheet_names_by_workbook.get(workbook, {}).get(sheet)
        if sheet_name is None:
            return ()
        return tuple(
            PlacedCell(WorkbookCell(workbook.lower(), CellAddress(sheet_name, coordinate)), row_offset, column_offset)
            for coordinate, row_offset, column_offset in self.wanted.coordinates_within(workbook, sheet, match["reference"])
        )


@dataclass(frozen=True)
class EngineDependencyGraph:
    successors: Mapping[object, Mapping[object, object]]
    node_by_cell: Mapping[WorkbookCell, object]
    translator: EngineKeyTranslator

    def dependents_of(self, cells: Iterable[WorkbookCell]) -> frozenset[WorkbookCell]:
        start = [self.node_by_cell[cell] for cell in cells if cell in self.node_by_cell]
        return frozenset(found for node in self._reachable_from(start) for found in self.translator.cells_of(node))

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
    """Loads only what the root's formulas reach, then calculates.

    The engine's documented from_ranges entry point (formulas package README)
    compiles the named cells and, following their references, every cell they
    depend on, in this or a linked workbook. Cells nothing refers to are never
    loaded. A range holding only constants becomes one node (see
    efficient_engine_model) instead of one node per cell, and formulas of the
    same shape share one compiled graph (FormulaShapes).
    """

    def calculate(self, request: CalculationRequest) -> CalculationOutcome:
        import formulas  # type: ignore[import-untyped]

        _silence_engine_logging()
        try:
            return self._calculate(request)
        except formulas.errors.FormulaError as error:
            raise FormulaNotParsable(f"{type(error).__name__}: {error}") from error
        except MemoryError:
            pass  # raised below, outside this handler, so nothing keeps the half-built model alive
        except Exception as error:  # the engine raises many unrelated types
            raise WorkbookNotCalculable(f"{type(error).__name__}: {error}") from error
        gc.collect()
        raise NotEnoughMemory("the calculation engine ran out of memory")

    def _calculate(self, request: CalculationRequest) -> CalculationOutcome:
        with _engine_progress_bars_disabled(), _engine_corrections():
            model = engine_model_for(request).from_ranges(*engine_names_of(request)).finish(complete=False)
            solution = model.calculate()
        translator = EngineKeyTranslator.for_workbooks(request.sheet_names_by_workbook, request.wanted_cells)
        return CalculationOutcome(
            values=self._values_from(solution, translator),
            dependency_graph=self._dependency_graph_from(model.dsp.dmap.succ, translator),
        )

    def find_unparsable(self, formula_texts: Iterable[str]) -> frozenset[str]:
        import formulas

        unparsable: set[str] = set()
        for text in set(formula_texts):
            try:
                formulas.Parser().ast(text)
            except Exception:  # the parser raises several types for one meaning
                unparsable.add(text)
        return frozenset(unparsable)

    def _values_from(self, solution: Mapping[object, object], translator: EngineKeyTranslator) -> dict[WorkbookCell, EngineValue]:
        values: dict[WorkbookCell, EngineValue] = {}
        for engine_key, engine_value in solution.items():
            placed_cells = translator.placed_cells_of(engine_key)
            if not placed_cells:
                continue
            grid = _as_grid(engine_value)
            rows, columns = grid.shape
            for placed in placed_cells:
                if placed.row_offset < rows and placed.column_offset < columns:
                    converted = convert_engine_value(grid[placed.row_offset, placed.column_offset])
                    if converted is not None:
                        values.setdefault(placed.cell, converted)
        return values

    def _dependency_graph_from(
        self, successors: Mapping[object, Mapping[object, object]], translator: EngineKeyTranslator
    ) -> EngineDependencyGraph:
        node_by_cell = {cells[0]: node for node in successors if len(cells := translator.cells_of(node)) == 1}
        return EngineDependencyGraph(successors, node_by_cell, translator)


def engine_names_of(request: CalculationRequest) -> tuple[str, ...]:
    """Starting cells spelled exactly as the engine spells the references it finds, for example
    '[workbook-1.xlsx]SHEET'!A1 (file name relative to the model's base folder, sheet in upper case).

    The engine remembers which names it has loaded by their spelling. A starting cell
    spelled any other way (with the full path, say) is compiled a second time when a
    formula refers to it: 22,500 compilations instead of 15,000 for 10,000 formulas.
    """
    return tuple(
        "'[%s]%s'!%s" % (cell.workbook, cell.address.sheet_name.upper().replace("'", "''"), cell.address.coordinate)
        for cell in request.starting_cells
    )


def engine_model_for(request: CalculationRequest) -> Any:  # the engine is untyped
    """A model that reads every workbook from the staging folder (ExcelModel.basedir)."""
    model = efficient_engine_model()
    model.basedir = str(request.root_path.parent)
    return model


ENGINE_CONSTANT_DATA_TYPES = frozenset({"n", "s", "b"})  # openpyxl data types: number, text, logical


def efficient_engine_model() -> Any:  # the engine is untyped
    """An engine model that loads constant ranges as one block and shares compiled formulas.

    Constant ranges: the engine adds one node per cell of every range a formula
    reads, so a lookup over 120,000 rows costs 120,000 nodes and their bookkeeping.
    When the engine asks how to load a range (its add_anchor hook) and every cell
    of the range is a constant outside any array formula, this model adds one node
    that returns the whole block. Values are read the way the engine reads them
    (numbers rounded to 15 decimal places, an empty cell is the engine's EMPTY
    token), and the engine's own output filter still shapes the result.

    Shared formulas: the engine compiles every formula into its own small graph,
    about 29 kilobytes each. A formula filled down or across builds the same graph
    with different inputs, so each compiled cell (its _compile_cell hook) is
    offered to FormulaShapes, which lets it run on the first graph of its shape.

    tools/stress/differential_loading_test.py compares this model with the engine's own.
    """
    import formulas
    from formulas.cell import format_output  # type: ignore[import-untyped]
    from formulas.ranges import _shape  # type: ignore[import-untyped]

    recording_cell = reference_recording_cell_type()

    class EfficientModel(formulas.ExcelModel):  # type: ignore[misc]
        def __init__(self) -> None:
            super().__init__()
            self.formula_shapes = FormulaShapes()

        def _compile_cell(self, crd: str, val: object, context: dict[str, object], check_formula: bool, references: object) -> object:
            """The engine's _compile_cell with a cell that remembers its references, then offered for sharing."""
            cell = recording_cell(crd, val, context=context, check_formula=check_formula)
            cell.compile(references=references, context=context)
            self.formula_shapes.share(cell, crd, val, context)
            return cell

        def add_anchor(self, rng: dict[str, object], data_nodes: object = None, context: object = None, set_ref: bool = True) -> bool:
            if super().add_anchor(rng, data_nodes, context, set_ref):
                return True
            if set_ref or context is None:
                return False
            return self._add_constant_range(rng, context)

        def _add_constant_range(self, rng: dict[str, object], context: object) -> bool:
            bounds = RangeBounds.of(rng)
            if bounds.is_one_cell():
                return False
            worksheet, sheet_context = self.add_sheet(rng["sheet"], context)
            if bounds.overlaps_any(self.formula_references(sheet_context).values()):
                return False
            block = constant_block(worksheet, bounds, _shape(**rng))
            if block is None:
                return False
            name = rng["name"]
            self.dsp.add_data(name, filters=(functools.partial(format_output, rng),))
            self.dsp.add_function(function_id=f"=CONSTANT({name})", function=ConstantBlock(block), inputs=None, outputs=[name])
            return True

    return EfficientModel()


@functools.cache
def reference_recording_cell_type() -> Any:  # a subclass of the untyped engine's Cell
    """The engine's Cell, remembering the names of its references in the order the formula writes them.

    The engine's parser returns the formula's tokens in order, but Cell keeps only
    the expression tree. The parser subclass keeps the reference names of the last
    formula it parsed; the cell copies them as soon as its own parse is done.
    """
    from formulas.cell import Cell
    from formulas.parser import Parser  # type: ignore[import-untyped]
    from formulas.tokens.operand import Range  # type: ignore[import-untyped]

    class ReferenceRecordingParser(Parser):  # type: ignore[misc]
        last_reference_names: tuple[str, ...] | None = None

        def ast(self, expression: str, context: object = None) -> tuple[list[object], object]:
            tokens, builder = super().ast(expression, context=context)
            self.last_reference_names = reference_names_in(tokens, Range)
            return tokens, builder

    class ReferenceRecordingCell(Cell):  # type: ignore[misc]
        parser = ReferenceRecordingParser(True)

        def __init__(self, *arguments: object, **keywords: object) -> None:
            self.parser.last_reference_names = None
            super().__init__(*arguments, **keywords)
            self.reference_names: tuple[str, ...] | None = self.parser.last_reference_names

    return ReferenceRecordingCell


def reference_names_in(tokens: Sequence[object], reference_type: type) -> tuple[str, ...] | None:
    """The engine's name of each reference, in formula order; None when any has none.

    LET's parameter names parse as references with no cell behind them, and the
    engine gives them no name; such formulas keep their own graphs.
    """
    references: list[Any] = [token for token in tokens if isinstance(token, reference_type)]
    if any("expr" not in reference.attr for reference in references):
        return None
    return tuple(str(reference.node_id) for reference in references)


FAR_CORNER = "XFD1048576"  # every formula is moved here to compare shapes: the move never leaves the sheet


@dataclass(frozen=True)
class FormulaTemplate:
    compiled: Any  # the engine's compiled formula (a schedula DispatchPipe)
    reference_names: tuple[str, ...]
    input_names: tuple[str, ...]
    baked_constants: tuple[tuple[str, str], ...]

    @classmethod
    def of(cls, cell: Any) -> FormulaTemplate:
        compiled = cell.func.func
        return cls(compiled, cell.reference_names, tuple(compiled.inputs), baked_constants_of(compiled))


class FormulaShapes:
    """Lets formulas of the same shape run on one compiled graph.

    Two formulas have the same shape when openpyxl's formula translator, moving
    each to the far corner of the sheet, gives the same text on the same sheet:
    =A9+A10 in C9 and =A10+A11 in C10 both become =XFB1048576+XFB1048577.
    The engine compiles such formulas into identical graphs except for the names
    of their inputs, and orders inputs by name, not by position in the formula.
    So the n-th reference of one formula is matched with the n-th of the other,
    and a cell shares the first graph only when that match is one to one over
    all inputs. Not shared: array formulas, formulas whose graph holds their
    own position (implicit intersection reads it), and formulas whose values
    worked out while compiling differ (ROW() and COLUMN() are worked out then).
    """

    def __init__(self) -> None:
        self._templates: dict[tuple[object, object, str], FormulaTemplate] = {}
        self.shared_count = 0

    def share(self, cell: Any, coordinate: str, formula_text: object, context: Mapping[str, object]) -> None:
        """Runs the cell on the first graph of its shape, or makes it that graph."""
        if not isinstance(formula_text, str) or not _can_share(cell, coordinate):
            return
        key = _shape_key(formula_text, coordinate, context)
        if key is None:
            return
        template = self._templates.get(key)
        if template is None:
            self._templates[key] = FormulaTemplate.of(cell)
            return
        if baked_constants_of(cell.func.func) != template.baked_constants:
            return
        order = shared_argument_order(template, cell.reference_names, tuple(cell.func.inputs))
        if order is not None:
            self._run_on_template(cell, template, order)

    def _run_on_template(self, cell: Any, template: FormulaTemplate, order: tuple[int, ...]) -> None:
        from formulas.cell import wrap_cell_func

        cell.func = wrap_cell_func(SharedFormula(template.compiled, order, cell.func.inputs, cell.func.__name__), cell._args)
        self.shared_count += 1


def _can_share(cell: Any, coordinate: str) -> bool:
    """A single-cell formula, compiled, with every reference named, and not reading its own position."""
    compiled = getattr(cell.func, "func", None)
    is_array_formula = ":" in coordinate
    return compiled is not None and not is_array_formula and cell.reference_names is not None and not _holds_own_position(compiled)


def baked_constants_of(compiled: Any) -> tuple[tuple[str, str], ...]:
    """Every value the engine worked out while compiling, such as ROW() of the cell itself.

    Two formulas of the same shape differ in these when a part of the formula
    depends on where it stands; such formulas must keep their own graphs.
    """
    return tuple(sorted((str(name), repr(value)) for name, value in compiled.dsp.default_values.items()))


def _holds_own_position(compiled: Any) -> bool:
    from formulas.cell import CELL

    return CELL in compiled.dsp.nodes


def _shape_key(formula_text: str, coordinate: str, context: Mapping[str, object]) -> tuple[object, object, str] | None:
    from openpyxl.formula.translate import Translator

    try:
        moved = Translator(formula_text, origin=coordinate).translate_formula(FAR_CORNER)
    except Exception:  # a formula the translator cannot move is simply not shared
        return None
    return context.get("excel"), context.get("sheet"), moved


def shared_argument_order(template: FormulaTemplate, reference_names: tuple[str, ...], input_names: tuple[str, ...]) -> tuple[int, ...] | None:
    """For each input of the template, the position of the matching input of this cell; None when they do not match one to one."""
    if len(reference_names) != len(template.reference_names) or len(input_names) != len(template.input_names):
        return None
    template_to_cell: dict[str, str] = {}
    cell_to_template: dict[str, str] = {}
    for template_name, cell_name in zip(template.reference_names, reference_names):
        if template_to_cell.setdefault(template_name, cell_name) != cell_name or cell_to_template.setdefault(cell_name, template_name) != template_name:
            return None
    position = {name: index for index, name in enumerate(input_names)}
    order = [position.get(template_to_cell.get(name, ""), -1) for name in template.input_names]
    return None if -1 in order or len(set(order)) != len(order) else tuple(order)


class SharedFormula:
    """A cell's formula run on another cell's compiled graph of the same shape.

    The engine calls a compiled formula with one value per input, in the order of
    its inputs; the values are put in the template's order before the call.
    inputs, outputs, dsp and __name__ are the attributes the engine reads from a
    compiled formula; inputs stay this cell's own.
    """

    def __init__(self, template: Any, order: tuple[int, ...], inputs: Any, name: str) -> None:
        self._template = template
        self._order = order
        self.inputs = inputs
        self.outputs = template.outputs
        self.dsp = template.dsp
        self.__name__ = name

    def __call__(self, *values: object) -> object:
        return self._template(*(values[index] for index in self._order))


@dataclass(frozen=True)
class RangeBounds:
    first_row: int
    last_row: int
    first_column: int
    last_column: int

    @classmethod
    def of(cls, engine_range: Mapping[str, object]) -> RangeBounds:
        return cls(
            int(str(engine_range["r1"])), int(str(engine_range["r2"])), int(str(engine_range["n1"])), int(str(engine_range["n2"]))
        )

    def is_one_cell(self) -> bool:
        return self.first_row == self.last_row and self.first_column == self.last_column

    def overlaps_any(self, cell_ranges: Iterable[str]) -> bool:
        return any(self._overlaps(cell_range) for cell_range in cell_ranges)

    def _overlaps(self, cell_range: str) -> bool:
        first_column, first_row, last_column, last_row = range_boundaries(cell_range.replace("$", ""))
        if first_column is None or first_row is None or last_column is None or last_row is None:
            return True  # an unbounded array formula range: assume the worst
        return not (
            last_row < self.first_row or first_row > self.last_row or last_column < self.first_column or first_column > self.last_column
        )


def constant_block(worksheet: object, bounds: RangeBounds, shape: tuple[int, int]) -> numpy.typing.NDArray[numpy.object_] | None:
    """The range's values, or None when a cell holds anything but a constant."""
    import numpy
    from schedula import EMPTY  # type: ignore[import-untyped]

    block = numpy.empty(shape, dtype=object)
    block.fill(EMPTY)  # numpy.full would turn the EMPTY token into plain text
    last_row = min(bounds.last_row, int(getattr(worksheet, "max_row")))
    last_column = min(bounds.last_column, int(getattr(worksheet, "max_column")))
    rows = getattr(worksheet, "iter_rows")(bounds.first_row, last_row, bounds.first_column, last_column)
    for row in rows if bounds.first_row <= last_row and bounds.first_column <= last_column else ():
        for cell in row:
            value = getattr(cell, "value", None)
            if value is None:
                continue
            if getattr(cell, "data_type", None) not in ENGINE_CONSTANT_DATA_TYPES or not isinstance(value, (bool, int, float, str)):
                return None
            if isinstance(value, float) and not isinstance(value, bool):
                value = round(value, 15)
            block[cell.row - bounds.first_row, cell.column - bounds.first_column] = value
    return block


class ConstantBlock:
    """An engine function with no inputs that returns one block of constants.

    A function is used instead of a default value because the engine copies
    default values on every calculation.
    """

    def __init__(self, block: numpy.typing.NDArray[numpy.object_]) -> None:
        self._block = block

    def __call__(self) -> numpy.typing.NDArray[numpy.object_]:
        return self._block


def _silence_engine_logging() -> None:
    for logger_name in ("formulas", "schedula"):
        logging.getLogger(logger_name).setLevel(logging.CRITICAL)


@contextmanager
def _engine_progress_bars_disabled() -> Iterator[None]:
    """The engine draws progress bars on standard error; a service has no terminal to show them."""
    import formulas.excel  # type: ignore[import-untyped]

    progress_module = formulas.excel.tqdm
    original = progress_module.tqdm
    progress_module.tqdm = functools.partial(original, disable=True)
    try:
        yield
    finally:
        progress_module.tqdm = original


LARGEST_FACTORIAL_BELOW_OVERFLOW = 170  # 171! exceeds the largest double, 1.7976931348623157E+308


@contextmanager
def _engine_corrections() -> Iterator[None]:
    """Correct engine results that tools/stress/stress_test.py found wrong.

    Microsoft documents that Excel shows #NUM! when a result overflows
    ("Floating-point arithmetic may give inaccurate results in Excel").
    - The ^ operator raised an uncaught overflow and gave #VALUE!; it now uses the
      engine's own POWER function, which returns #NUM! on overflow.
    - FACT gave #VALUE! from FACT(21) upward because it handed numpy an integer wider
      than 64 bits; it now returns the factorial as a double, and #NUM! past 170.
    - INDEX on a reference built a reference object for every cell of the range to
      return one (640 milliseconds a call on 20,000 rows). It now builds only the
      selected cell when the position is plain; anything else uses the engine's code.
    - MATCH, XMATCH, LOOKUP, XLOOKUP, VLOOKUP and HLOOKUP classified, copied and
      lower-cased the whole lookup range on every call. That preparation depends only
      on the range, so it is now done once per range and calculation, then reused.
    """
    import formulas.functions.math as engine_math  # type: ignore[import-untyped]
    import numpy
    import formulas.functions.operators as engine_operators  # type: ignore[import-untyped]
    from formulas.functions import Error, wrap_ufunc

    def factorial(number: float) -> object:
        whole = int(number)
        if whole < 0 or whole > LARGEST_FACTORIAL_BELOW_OVERFLOW:
            return Error.errors["#NUM!"]
        return float(math.factorial(whole))

    import formulas.functions.look as engine_lookup  # type: ignore[import-untyped]

    import formulas.functions as engine_functions
    import formulas.functions.stat as engine_statistics  # type: ignore[import-untyped]

    lookup_preparation = PreparedLookupRanges(engine_lookup)
    criteria_preparation = PreparedCriteriaRanges(engine_functions)
    replacements = (
        (engine_operators.OPERATORS, "^", wrap_ufunc(engine_math.xpower)),
        (engine_math.FUNCTIONS, "FACT", wrap_ufunc(factorial)),
        (engine_lookup.FUNCTIONS, "INDEX", single_cell_index_registration(engine_lookup)),
        *lookup_preparation.registrations(),
        (vars(engine_lookup), "args_parser_match_array", lookup_preparation.match_arguments),
        *criteria_preparation.registrations((engine_math.FUNCTIONS, engine_statistics.FUNCTIONS)),
    )
    originals = [(table, key, table[key]) for table, key, _ in replacements]
    for table, key, replacement in replacements:
        table[key] = replacement
    _forget_engine_function_table()
    try:
        with numpy.errstate(over="ignore"):  # overflow becomes #NUM! on purpose
            yield
    finally:
        for table, key, original in originals:
            table[key] = original
        _forget_engine_function_table()


def _forget_engine_function_table() -> None:
    """The engine builds its table of functions once and keeps it (formulas.functions.get_functions
    is wrapped in functools.lru_cache). Without forgetting it, a replacement made after the
    first calculation in a process would never be seen, and the first calculation's
    replacements, with everything they hold, would stay in use after this context ends."""
    from formulas.functions import get_functions

    get_functions.cache_clear()


class PreparedLookupRanges:
    """Prepares each lookup range once per calculation instead of once per formula.

    The engine prepares a lookup range (type of every element, lower-cased copy,
    positions) inside each call. The preparation depends only on the range's
    elements. Every formula that names the same range gets a view of the same
    buffer, so a view is identified by its owning array, start, shape and strides:
    equal identities show the same elements. The owning arrays are held, so no
    identity is reused while the calculation runs.
    """

    def __init__(self, engine_lookup: object) -> None:
        self._engine = engine_lookup
        self._prepared: dict[tuple[object, ...], tuple[object, tuple[object, ...]]] = {}
        self._original_match_arguments = getattr(engine_lookup, "args_parser_match_array")
        self._original_hlookup_arguments = getattr(engine_lookup, "args_parser_hlookup")

    def match_arguments(self, value: object, lookup_range: object, match_type: object = 1, lower: object = None) -> tuple[object, ...]:
        lower = lower if lower is not None else getattr(self._engine, "_lower")
        prepared = self._prepare(lookup_range, (id(lower),), lambda: self._prepare_range(lookup_range, lower))
        return self._value_part(value, lower) + prepared + (_first_value(match_type),)

    def hlookup_arguments(
        self, value: object, table: object, row_number: object, match_type: object = 1, transpose: bool = False
    ) -> tuple[object, ...]:
        import numpy
        from formulas.functions import Error, FoundError, _text2num

        index = int(_text2num(numpy.ravel(as_array_like(row_number))[0]) - 1)
        lower = getattr(self._engine, "_lower")

        def prepare() -> tuple[object, ...]:
            grid = numpy.atleast_2d(as_array_like(table))
            grid = grid.T if transpose else grid
            try:
                result_line = grid[index].ravel()
            except IndexError:
                return ("#REF!",)
            return self._prepare_range(grid[0].ravel(), lower) + (result_line,)

        prepared = self._prepare(table, (int(transpose), index), prepare)
        if len(prepared) == 1:  # the row or column number is outside the table
            raise FoundError(err=Error.errors["#REF!"])
        return self._value_part(value, lower) + prepared[:4] + (bool(match_type),) + prepared[4:]

    def registrations(self) -> tuple[tuple[dict[str, object], str, object], ...]:
        from formulas.functions import get_error, wrap_ufunc

        functions: dict[str, object] = getattr(self._engine, "FUNCTIONS")
        lookup = getattr(self._engine, "xlookup")

        def lookup_registration(transpose: bool) -> object:
            return wrap_ufunc(
                lookup, input_parser=lambda *arguments: arguments,
                args_parser=functools.partial(self.hlookup_arguments, transpose=transpose),
                check_error=lambda *arguments: get_error(arguments[1]), excluded={3, 4, 5, 6, 7, 8},
            )

        match = wrap_ufunc(
            getattr(self._engine, "xmatch"), check_error=lambda *arguments: get_error(arguments[1]), excluded={3, 4, 5, 6, 7},
            args_parser=self.match_arguments, input_parser=lambda *arguments: arguments,
        )
        return ((functions, "MATCH", match), (functions, "HLOOKUP", lookup_registration(False)), (functions, "VLOOKUP", lookup_registration(True)))

    def _prepare(self, array: object, purpose: tuple[int, ...], prepare: Callable[[], tuple[object, ...]]) -> tuple[object, ...]:
        identity = array_view_identity(array)
        if identity is None:
            return prepare()
        owner, key = identity
        found = self._prepared.get(key + purpose)
        if found is None or found[0] is not owner:
            found = (owner, prepare())
            self._prepared[key + purpose] = found
        return found[1]

    def _prepare_range(self, lookup_range: object, lower: object) -> tuple[object, ...]:
        """The range half of the engine's args_parser_match_array, unchanged."""
        import numpy

        classify = getattr(self._engine, "_vect_get_type_id")
        raw = numpy.ravel(as_array_like(lookup_range))
        prepared = raw.copy()
        types = classify(prepared)
        text = types == 1
        if text.any():
            prepared[text] = lower(prepared[text].astype(str))  # type: ignore[operator]
        return numpy.arange(1, prepared.size + 1), types, prepared, raw

    def _value_part(self, value: object, lower: object) -> tuple[object, ...]:
        """The value half of the engine's args_parser_match_array, unchanged."""
        import numpy
        from formulas.functions import replace_empty

        raw = numpy.asarray(replace_empty(value), dtype=object)
        prepared = raw.copy()
        types = getattr(self._engine, "_vect_get_type_id")(prepared)
        text = types == 1
        if text.any():
            prepared[text] = lower(prepared[text].astype(str))  # type: ignore[operator]
        return types, prepared, raw


CRITERIA_FUNCTIONS = ("SUMIF", "SUMIFS", "AVERAGEIF", "AVERAGEIFS", "COUNTIF", "COUNTIFS", "MAXIFS", "_XLFN.MAXIFS", "MINIFS", "_XLFN.MINIFS")


class PreparedCriteriaRanges:
    """Prepares each criteria range of SUMIFS and its relatives once per calculation.

    On every call the engine replaces the empty cells of each criteria range and
    then tests the condition against every cell, one Python call per cell. The
    test of one cell depends only on that cell's value and type, so a range is
    encoded once as its distinct values plus a code per cell. The engine's own
    condition test then runs on the distinct values, and the codes spread the
    answers back over the cells. Views are identified as in PreparedLookupRanges.
    """

    def __init__(self, engine_functions: object) -> None:
        self._engine = engine_functions
        self._original_condition_test = vars(engine_functions)["__xfilter"]
        self._prepared: dict[tuple[object, ...], tuple[object, dict[str, object]]] = {}

    def registrations(self, function_tables: Iterable[dict[str, object]]) -> tuple[tuple[dict[str, object], str, object], ...]:
        """Each criteria function registered as the engine registers it, with the prepared filters."""
        import inspect

        from formulas.functions import wrap_func

        replacements: dict[object, Callable[..., object]] = {
            getattr(self._engine, "xfilter"): self.single_filter,
            getattr(self._engine, "xfilters"): self.multiple_filters,
        }
        found: list[tuple[dict[str, object], str, object]] = []
        for table in function_tables:
            for name in CRITERIA_FUNCTIONS:
                registered = inspect.unwrap(cast(Callable[..., object], table[name])) if name in table else None
                if isinstance(registered, functools.partial) and registered.func in replacements:
                    replacement = functools.partial(replacements[registered.func], *registered.args, **registered.keywords)
                    found.append((table, name, wrap_func(replacement)))
        return (*found, (vars(self._engine), "__xfilter", self.condition_test))

    def single_filter(self, accumulator: object, test_range: object, condition: object, operating_range: object = None) -> object:
        """The engine's xfilter with the criteria range prepared once."""
        operating_range = test_range if operating_range is None else operating_range
        filtered = getattr(self._engine, "_xfilter")(accumulator, operating_range, [self._criteria(test_range)], condition)
        return filtered.view(getattr(self._engine, "Array"))

    def multiple_filters(self, accumulator: object, operating_range: object, test_range: object, condition: object, *pairs: object) -> object:
        """The engine's xfilters with every criteria range prepared once."""
        if len(pairs) % 2:
            raise ValueError("Additional arguments must be supplied in (test_range, condition) pairs.")
        operating_range = test_range if operating_range is None else operating_range
        criteria = [self._criteria(each) for each in (test_range, *pairs[0::2])]
        filtered = getattr(self._engine, "_xfilter")(accumulator, operating_range, criteria, condition, *pairs[1::2])
        return filtered.view(getattr(self._engine, "Array"))

    def condition_test(self, test_range: dict[str, object], condition: object) -> object:
        """The engine's test on the distinct values, spread back over the cells."""
        distinct, codes = test_range.get("distinct"), test_range.get("codes")
        if distinct is None or codes is None:
            return self._original_condition_test(test_range, condition)
        passed = self._original_condition_test(distinct, condition)
        return passed[codes]

    def _criteria(self, test_range: object) -> dict[str, object]:
        identity = array_view_identity(test_range)
        if identity is None:
            return self._encoded(test_range)
        owner, key = identity
        found = self._prepared.get(key)
        if found is None or found[0] is not owner:
            found = (owner, self._encoded(test_range))
            self._prepared[key] = found
        return found[1]

    def _encoded(self, test_range: object) -> dict[str, object]:
        raw = getattr(self._engine, "replace_empty")(test_range, "")
        encoding = distinct_value_encoding(raw)
        if encoding is None:
            return {"raw": raw}
        distinct, codes = encoding
        return {"raw": raw, "distinct": {"raw": distinct}, "codes": codes}


def distinct_value_encoding(
    values: object,
) -> tuple[numpy.typing.NDArray[numpy.object_], numpy.typing.NDArray[numpy.intp]] | None:
    """The distinct values (a value of another type counts as different) and, per cell, its position among them."""
    import numpy

    if not isinstance(values, numpy.ndarray):
        return None
    positions: dict[tuple[type, object], int] = {}
    codes = numpy.empty(values.shape, dtype=numpy.intp)
    try:
        for index, value in numpy.ndenumerate(values):
            codes[index] = positions.setdefault((type(value), value), len(positions))
    except TypeError:  # a value that cannot be compared for equality this way
        return None
    distinct = numpy.empty(len(positions), dtype=object)
    for (_, value), position in positions.items():
        distinct[position] = value
    return distinct, codes


def array_view_identity(value: object) -> tuple[object, tuple[object, ...]] | None:
    """(owning array, key) for a numpy array: same key means the same elements while the owner lives."""
    import numpy

    if not isinstance(value, numpy.ndarray):
        return None
    owner: numpy.typing.NDArray[numpy.generic] = value
    while isinstance(owner.base, numpy.ndarray):
        owner = owner.base
    start = value.__array_interface__["data"][0]
    return owner, (id(owner), start, value.shape, value.strides, value.dtype.str)


def as_array_like(value: object) -> numpy.typing.ArrayLike:
    """Engine values are numbers, text, errors or numpy arrays: all array-like to numpy."""
    return cast("numpy.typing.ArrayLike", value)


def _first_value(value: object) -> object:
    from formulas.functions import flatten

    return next(flatten([value], None))


def single_cell_index_registration(engine_lookup: object) -> object:
    """INDEX registered as the engine registers it, with a fast path for one plain position."""
    import numpy
    from formulas.functions import COMPILING, Array, get_error, parse_ranges, wrap_func, wrap_impure_func
    from formulas.ranges import Ranges
    from formulas.tokens.operand import _index2col

    engine_index = getattr(engine_lookup, "xindex")

    def index(array: object, row_number: object, column_number: object = None, area_number: object = 1) -> object:
        if not isinstance(array, Ranges) or array.is_set or len(array.ranges) != 1:
            return engine_index(array, row_number, column_number, area_number)
        (row, column, area), _ = parse_ranges(row_number, column_number, area_number)
        if all(_is_one_value(argument) for argument in (row, column, area)):
            error = get_error(row, column, area)
            if error:  # the engine returns the first error before it looks at the range
                return numpy.asarray([[error]], object).view(Array)
        position = _single_cell_position(array.ranges[0], row, column, area)
        if position is None:
            return engine_index(array, row_number, column_number, area_number)
        return _reference_to_cell(Ranges, _index2col, array, *position)

    return {"extra_inputs": {COMPILING: False}, "function": wrap_impure_func(wrap_func(index, ranges=True))}


def _is_one_value(argument: object) -> bool:
    import numpy

    return not isinstance(argument, numpy.ndarray) or argument.size == 1


def _single_cell_position(cell_range: Mapping[str, object], row: object, column: object, area: object) -> tuple[int, int] | None:
    """The 1-based (row, column) INDEX selects, or None when the engine's own code must decide."""
    rows = int(str(cell_range["r2"])) - int(str(cell_range["r1"])) + 1
    columns = int(str(cell_range["n2"])) - int(str(cell_range["n1"])) + 1
    row_position, column_position = _plain_position(row), _plain_position(column)
    if column is None:
        if rows != 1 and columns != 1:
            return None
        row_position, column_position = (1, row_position) if rows == 1 else (row_position, 1)
    if row_position is None or column_position is None or _plain_position(area) != 1:
        return None
    if row_position > rows or column_position > columns:
        return None
    return row_position, column_position


def _plain_position(value: object) -> int | None:
    """A whole number of at least 1 given as one number; None for anything else."""
    import numpy
    from formulas.tokens.operand import XlError

    if isinstance(value, numpy.ndarray):
        if value.size != 1:
            return None
        value = value.ravel()[0]
    if isinstance(value, (bool, XlError)) or not isinstance(value, (int, float, numpy.integer, numpy.floating)):
        return None
    return int(value) if value >= 1 else None


def _reference_to_cell(ranges_type: type, column_name: object, array: object, row_position: int, column_position: int) -> object:
    """The one-cell reference the engine's INDEX would have built for this position."""
    cell_range = getattr(array, "ranges")[0]
    values = getattr(array, "values")
    row = int(cell_range["r1"]) + row_position - 1
    column = int(cell_range["n1"]) + column_position - 1
    letters = column_name(column)  # type: ignore[operator]
    reference = f"{letters}{row}"
    sheet_id = cell_range["sheet_id"]
    cell = {
        "r1": row, "r2": row, "c1": letters, "c2": letters, "n1": column, "n2": column,
        "ref": reference, "name": f"{sheet_id}!{reference}" if sheet_id else reference, "sheet_id": sheet_id,
    }
    value = ranges_type((cell_range,), values).value[row_position - 1, column_position - 1]
    return ranges_type(values=dict(values)).set_value(cell, value)


def _as_grid(engine_value: object) -> numpy.typing.NDArray[numpy.object_]:
    """The engine's result as a two-dimensional array; a single value is one row and one column."""
    import numpy

    array = numpy.asarray(getattr(engine_value, "value", engine_value), dtype=object)
    return numpy.atleast_2d(array) if array.ndim <= 2 else array.reshape(1, -1)


def convert_engine_value(raw_value: object) -> EngineValue | None:
    """Translate one engine value; None means no usable result."""
    import numpy
    from formulas.tokens.operand import XlError
    from schedula import EMPTY

    if isinstance(raw_value, XlError):
        return _error_value_from_text(str(raw_value))
    if raw_value is EMPTY:
        return EmptyCell.EMPTY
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


@dataclass(frozen=True)
class NameProblems:
    reasons: frozenset[UnsupportedReason]
    offending_names: frozenset[str]


def defined_name_keys(defined_names: Iterable[DefinedName]) -> frozenset[str]:
    return frozenset(name.name.upper() for name in defined_names)


@dataclass(frozen=True)
class CheckContext:
    """What the checker needs to know about the workbook as a whole."""

    available_link_numbers: frozenset[int]
    apostrophe_sheet_markers: tuple[str, ...]  # upper-case sheet names as formulas write them ('' for ')
    contains_supplementary_characters: bool
    table_references: StructuredReferenceTranslator

    @classmethod
    def of(cls, contents: WorkbookContents, available_link_numbers: frozenset[int]) -> CheckContext:
        return cls(
            available_link_numbers=available_link_numbers,
            apostrophe_sheet_markers=tuple(name.replace("'", "''").upper() for name in contents.sheet_names if "'" in name),
            contains_supplementary_characters=contents.contains_supplementary_characters,
            table_references=StructuredReferenceTranslator(contents.excel_tables),
        )

    def refers_to_apostrophe_sheet(self, formula_text: str) -> bool:
        upper_text = formula_text.upper()
        return any(marker in upper_text for marker in self.apostrophe_sheet_markers)


class FormulaCoverageChecker:
    def __init__(self, catalog: FunctionCatalog) -> None:
        self._catalog = catalog

    def find_statically_unsupported(self, contents: WorkbookContents, available_link_numbers: frozenset[int]) -> CoverageAccumulator:
        accumulator = CoverageAccumulator()
        context = CheckContext.of(contents, available_link_numbers)
        name_problems = self._problems_of_defined_names(contents.defined_names, context)
        for cell in contents.formula_cells:
            self._check_cell(cell, contents, name_problems, context, accumulator)
        return accumulator

    def _check_cell(
        self,
        cell: FormulaCell,
        contents: WorkbookContents,
        name_problems: Mapping[str, NameProblems],
        context: CheckContext,
        accumulator: CoverageAccumulator,
    ) -> None:
        if cell.kind is FormulaKind.WHAT_IF_DATA_TABLE:
            accumulator.add(cell.address, UnsupportedReason.WHAT_IF_DATA_TABLE)
            return
        if cell.formula_text.strip() == "=":
            accumulator.add(cell.address, UnsupportedReason.EMPTY_FORMULA)
            return
        if contents.uses_1904_date_system:
            accumulator.add(cell.address, UnsupportedReason.DATE_SYSTEM_1904)
        if "'" in cell.address.sheet_name:
            accumulator.add(cell.address, UnsupportedReason.SHEET_NAME_WITH_APOSTROPHE)
        formula_text = self._text_to_check(cell, context, accumulator)
        findings = analyze_formula_text(formula_text)
        for reason, names in self._problems_of_formula(formula_text, findings, name_problems, context):
            accumulator.add(cell.address, reason, names)
        undefined = findings.names_used - defined_name_keys(contents.defined_names)
        if undefined:
            accumulator.add(cell.address, UnsupportedReason.UNDEFINED_NAME, undefined)

    def _text_to_check(self, cell: FormulaCell, context: CheckContext, accumulator: CoverageAccumulator) -> str:
        """The formula as the engine will see it; a refused table reference is reported and left out of the rest."""
        try:
            return formula_text_for_engine(cell, context.table_references)
        except TableReferenceNotTranslatable as error:
            accumulator.add(cell.address, UnsupportedReason.EXCEL_TABLE_REFERENCE, {str(error)})
            return context.table_references.without_table_references(cell.formula_text)

    def _problems_of_formula(
        self, formula_text: str, findings: FormulaFindings, name_problems: Mapping[str, NameProblems], context: CheckContext
    ) -> Iterable[tuple[UnsupportedReason, frozenset[str]]]:
        unverified = frozenset(name for name in findings.function_names if not self._catalog.is_verified(name))
        if unverified:
            yield UnsupportedReason.UNVERIFIED_FUNCTION, unverified
        missing_links = findings.linked_workbook_numbers - context.available_link_numbers
        if missing_links or findings.refers_to_unnumbered_workbook:
            yield UnsupportedReason.EXTERNAL_WORKBOOK_REFERENCE, frozenset(f"[{number}]" for number in missing_links)
        if findings.uses_excel_table_reference:
            yield UnsupportedReason.EXCEL_TABLE_REFERENCE, frozenset()
        if findings.uses_double_negation:
            yield UnsupportedReason.DOUBLE_NEGATION, frozenset()
        if context.refers_to_apostrophe_sheet(formula_text):
            yield UnsupportedReason.SHEET_NAME_WITH_APOSTROPHE, frozenset()
        position_functions = findings.function_names & TEXT_POSITION_FUNCTIONS
        if context.contains_supplementary_characters and position_functions:
            yield UnsupportedReason.TEXT_POSITION_WITH_SUPPLEMENTARY_CHARACTERS, position_functions
        for identifier in findings.names_used & name_problems.keys():
            for reason in name_problems[identifier].reasons:
                yield reason, name_problems[identifier].offending_names | {identifier}

    def _problems_of_defined_names(self, defined_names: Iterable[DefinedName], context: CheckContext) -> dict[str, NameProblems]:
        """Problems of each name, following names that refer to other names."""
        by_name = {name.name.upper(): name for name in defined_names if not name.name.startswith("_xlnm.")}
        problems = {upper_name: self._problems_of_name(upper_name, by_name, context, frozenset()) for upper_name in by_name}
        return {name: found for name, found in problems.items() if found.reasons}

    def _problems_of_name(
        self, upper_name: str, by_name: Mapping[str, DefinedName], context: CheckContext, visiting: frozenset[str]
    ) -> NameProblems:
        defined = by_name[upper_name]
        if defined.scoped_to_one_sheet:
            return NameProblems(frozenset({UnsupportedReason.SHEET_SCOPED_NAME}), frozenset({defined.name}))
        findings = analyze_formula_text(defined.formula_text)
        reasons: set[UnsupportedReason] = set()
        names: set[str] = set()
        for reason, offending in self._problems_of_formula(defined.formula_text, findings, {}, context):
            reasons.add(reason)
            names.update(offending)
        for referenced in (findings.names_used & by_name.keys()) - visiting - {upper_name}:
            nested = self._problems_of_name(referenced, by_name, context, visiting | {upper_name})
            reasons.update(nested.reasons)
            names.update(nested.offending_names)
        return NameProblems(frozenset(reasons), frozenset(names))


# ---------------------------------------------------------------------------
# Writing values into the archive (only the value of each target cell changes)
# ---------------------------------------------------------------------------


def cell_element_pattern(local_name: str) -> re.Pattern[str]:
    return re.compile(
        rf"<(?P<prefix>(?:[A-Za-z_][\w.-]*:)?){local_name}(?=[\s/>])(?P<attributes>[^>]*?)"
        rf"(?:/>|(?<!/)>(?P<body>.*?)</(?P=prefix){local_name}>)",
        re.DOTALL,
    )


SHEET_CELL_ELEMENT = cell_element_pattern("c")
LINKED_CACHE_CELL_ELEMENT = cell_element_pattern("cell")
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


def format_number(number: float) -> str:
    if number.is_integer() and abs(number) < 1e15:
        return str(int(number))
    return repr(number)


def encode_excel_text(text: str) -> str:
    protected = LITERAL_ESCAPE_LOOKALIKE.sub(r"_x005F_\1", text)
    return CHARACTERS_NEEDING_EXCEL_ESCAPE.sub(lambda match: f"_x{ord(match.group(0)):04X}_", protected)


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


class CellValueEditor:
    """Rewrites the cached value of chosen cells in one part; nothing else changes."""

    def __init__(self, values_by_coordinate: Mapping[str, CellValue], element_pattern: re.Pattern[str], element_name: str) -> None:
        self._values = values_by_coordinate
        self._pattern = element_pattern
        self._element_name = element_name
        self._written: set[str] = set()

    def edit(self, part_text: str) -> tuple[str, frozenset[str]]:
        edited = self._pattern.sub(self._rewrite_cell_if_targeted, part_text)
        return edited, frozenset(self._written)

    def _rewrite_cell_if_targeted(self, cell: re.Match[str]) -> str:
        reference = REFERENCE_ATTRIBUTE.search(cell["attributes"])
        coordinate = reference.group(1).replace("$", "").upper() if reference else None
        if coordinate is None or coordinate not in self._values:
            return cell.group(0)
        self._written.add(coordinate)
        stored = StoredValue.of(self._values[coordinate])
        return rewrite_cell_element(self._element_name, cell["prefix"], cell["attributes"], cell["body"] or "", stored)


def sheet_value_editor(values_by_coordinate: Mapping[str, CellValue]) -> CellValueEditor:
    return CellValueEditor(values_by_coordinate, SHEET_CELL_ELEMENT, "c")


def rewrite_cell_element(element_name: str, prefix: str, attributes: str, body: str, stored: StoredValue) -> str:
    attributes_without_type = TYPE_ATTRIBUTE.sub("", attributes).rstrip()
    type_attribute = f' t="{stored.type_code}"' if stored.type_code else ""
    value_element = f"<{prefix}v>{stored.text}</{prefix}v>"
    new_body = insert_value_element(prefix, body, value_element)
    return f"<{prefix}{element_name}{attributes_without_type}{type_attribute}>{new_body}</{prefix}{element_name}>"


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


SHEET_NAME_ELEMENT = re.compile(r"""<(?:[\w.-]+:)?sheetName\s+val\s*=\s*(["'])(.*?)\1""")
LINKED_SHEET_DATA = re.compile(
    r"""(?P<open><(?P<prefix>(?:[\w.-]+:)?)sheetData\s[^>]*?sheetId\s*=\s*["'](?P<sheet_index>\d+)["'][^>]*?(?<!/)>)"""
    r"""(?P<body>.*?)(?P<close></(?P=prefix)sheetData>)""",
    re.DOTALL,
)


def unescape_xml_text(text: str) -> str:
    return text.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&")


def cached_addresses_of_link_part(link_part_text: str) -> tuple[CellAddress, ...]:
    """The cells whose values a link part keeps a copy of."""
    sheet_names = [unescape_xml_text(match.group(2)) for match in SHEET_NAME_ELEMENT.finditer(link_part_text)]
    return tuple(
        CellAddress(sheet_names[int(sheet_data["sheet_index"])], reference.group(1).replace("$", "").upper())
        for sheet_data in LINKED_SHEET_DATA.finditer(link_part_text)
        if int(sheet_data["sheet_index"]) < len(sheet_names)
        for cell in LINKED_CACHE_CELL_ELEMENT.finditer(sheet_data["body"])
        if (reference := REFERENCE_ATTRIBUTE.search(cell["attributes"])) is not None
    )


def linked_part_texts_by_number(workbook: bytes) -> dict[int, str]:
    with zipfile.ZipFile(BytesIO(workbook)) as archive:
        package = WorkbookPackage.from_archive(archive)
        return {link.number: archive.read(link.part_path).decode("utf-8") for link in package.external_links}


class LinkedValueCacheEditor:
    """Refreshes the copy of linked values a workbook keeps (Excel recalculates from it when the source is closed)."""

    def __init__(self, values: Mapping[CellAddress, CellValue]) -> None:
        self._values = values

    def edit(self, link_part_text: str) -> str:
        sheet_names = [unescape_xml_text(match.group(2)) for match in SHEET_NAME_ELEMENT.finditer(link_part_text)]
        return LINKED_SHEET_DATA.sub(lambda match: self._edit_sheet(match, sheet_names), link_part_text)

    def _edit_sheet(self, sheet_data: re.Match[str], sheet_names: list[str]) -> str:
        index = int(sheet_data["sheet_index"])
        if index >= len(sheet_names):
            return sheet_data.group(0)
        sheet_values = {
            address.coordinate: value for address, value in self._values.items() if address.sheet_name.upper() == sheet_names[index].upper()
        }
        edited, _ = CellValueEditor(sheet_values, LINKED_CACHE_CELL_ELEMENT, "cell").edit(sheet_data["body"])
        return sheet_data["open"] + edited + sheet_data["close"]


@dataclass(frozen=True)
class WorkbookUpdate:
    formula_values: Mapping[CellAddress, CellValue]
    linked_values_by_link_part: Mapping[str, Mapping[CellAddress, CellValue]]


@dataclass(frozen=True)
class WriteOutcome:
    workbook: bytes
    written: frozenset[CellAddress]


def copy_archive(source: zipfile.ZipFile, replacements: Mapping[str, bytes], additions: Mapping[str, bytes] | None = None) -> bytes:
    """Copy every entry in order with its original settings; replaced entries get new content."""
    output = BytesIO()
    with zipfile.ZipFile(output, "w") as target:
        target.comment = source.comment
        for entry in source.infolist():
            target.writestr(entry, replacements.get(entry.filename, source.read(entry.filename)))
        for name, content in (additions or {}).items():
            target.writestr(zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0)), content, compress_type=zipfile.ZIP_DEFLATED)
    return output.getvalue()


class CachedValueWriter:
    def write(self, workbook: bytes, update: WorkbookUpdate) -> WriteOutcome:
        with zipfile.ZipFile(BytesIO(workbook)) as source:
            package = WorkbookPackage.from_archive(source)
            replacements, written = self._sheet_replacements(source, package, update.formula_values)
            replacements.update(self._linked_cache_replacements(source, update.linked_values_by_link_part))
            workbook_text = source.read(package.workbook_part_path).decode("utf-8")
            replacements[package.workbook_part_path] = request_full_calculation_on_load(workbook_text).encode("utf-8")
            return WriteOutcome(copy_archive(source, replacements), frozenset(written))

    def _sheet_replacements(
        self, source: zipfile.ZipFile, package: WorkbookPackage, values: Mapping[CellAddress, CellValue]
    ) -> tuple[dict[str, bytes], set[CellAddress]]:
        replacements: dict[str, bytes] = {}
        written: set[CellAddress] = set()
        for sheet_name, part_path in package.sheet_part_paths.items():
            sheet_values = {address.coordinate: value for address, value in values.items() if address.sheet_name == sheet_name}
            if not sheet_values:
                continue
            new_text, written_coordinates = sheet_value_editor(sheet_values).edit(source.read(part_path).decode("utf-8"))
            replacements[part_path] = new_text.encode("utf-8")
            written.update(CellAddress(sheet_name, coordinate) for coordinate in written_coordinates)
        return replacements, written

    def _linked_cache_replacements(
        self, source: zipfile.ZipFile, values_by_link_part: Mapping[str, Mapping[CellAddress, CellValue]]
    ) -> dict[str, bytes]:
        return {
            part_path: LinkedValueCacheEditor(values).edit(source.read(part_path).decode("utf-8")).encode("utf-8")
            for part_path, values in values_by_link_part.items()
            if values
        }


# ---------------------------------------------------------------------------
# Hidden calculation log sheet
# ---------------------------------------------------------------------------

CALCULATION_LOG_SHEET_NAME = "_CalculationLog"
WORKSHEET_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
MAXIMUM_CELL_TEXT_LENGTH = 32767
MAXIMUM_LOG_ROWS = 1_000_000
LogCell = str | int


def calculation_log_rows(report: RecalculationReport) -> list[list[LogCell]]:
    rows: list[list[LogCell]] = [
        ["Calculation log written by recalculate_workbook.py"],
        ["Status", report.status.value],
        ["Formulas", report.formula_count],
        ["Cached values written", report.written_cell_count],
        ["Formulas left untouched", len(report.unsupported_formulas)],
        ["Formulas that calculated to an error", len(report.error_results)],
        [],
        ["Linked workbook", "Stored location", "Outcome"],
    ]
    rows += [[f"[{link.number}]", link.target, "found" if link.problem is None else link.problem] for link in report.linked_workbooks]
    rows += [[], ["Sheet", "Cell", "Formula", "Outcome", "Reason", "Details"]]
    rows += [
        [item.cell.address.sheet_name, item.cell.address.coordinate, item.cell.formula_text, "left untouched", item.reasons_text(), ", ".join(sorted(item.offending_names))]
        for item in report.unsupported_formulas
    ]
    rows += [
        [item.cell.address.sheet_name, item.cell.address.coordinate, item.cell.formula_text, "calculated to an error", item.error.value, ""]
        for item in report.error_results
    ]
    return rows if len(rows) <= MAXIMUM_LOG_ROWS else rows[:MAXIMUM_LOG_ROWS] + [["(log truncated)"]]


def calculation_log_sheet_xml(rows: list[list[LogCell]]) -> str:
    row_elements = "".join(_log_row_xml(number, values) for number, values in enumerate(rows, start=1) if values)
    columns = '<cols><col min="1" max="1" width="36" customWidth="1"/><col min="2" max="2" width="16" customWidth="1"/>' \
              '<col min="3" max="3" width="60" customWidth="1"/><col min="4" max="6" width="40" customWidth="1"/></cols>'
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"{columns}<sheetData>{row_elements}</sheetData></worksheet>"
    )


def _log_row_xml(row_number: int, values: list[LogCell]) -> str:
    cells = "".join(
        _log_cell_xml(f"{get_column_letter(column)}{row_number}", value)
        for column, value in enumerate(values, start=1)
        if value != ""
    )
    return f'<row r="{row_number}">{cells}</row>'


def _log_cell_xml(coordinate: str, value: LogCell) -> str:
    if isinstance(value, int):
        return f'<c r="{coordinate}"><v>{value}</v></c>'
    text = escape(encode_excel_text(value[:MAXIMUM_CELL_TEXT_LENGTH]))
    return f'<c r="{coordinate}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


class CalculationLogWriter:
    """Writes the log as a hidden last sheet, replacing the log of an earlier run."""

    def write(self, workbook: bytes, report: RecalculationReport) -> bytes:
        sheet_xml = calculation_log_sheet_xml(calculation_log_rows(report)).encode("utf-8")
        with zipfile.ZipFile(BytesIO(workbook)) as source:
            package = WorkbookPackage.from_archive(source)
            existing = package.sheet_part_paths.get(CALCULATION_LOG_SHEET_NAME)
            if existing is not None:
                return copy_archive(source, {existing: sheet_xml})
            return self._add_sheet(source, package, sheet_xml)

    def _add_sheet(self, source: zipfile.ZipFile, package: WorkbookPackage, sheet_xml: bytes) -> bytes:
        names = set(source.namelist())
        part_path = next(f"xl/worksheets/sheet{number}.xml" for number in range(1, len(names) + 2) if f"xl/worksheets/sheet{number}.xml" not in names)
        workbook_rels_path = relationships_part_path(package.workbook_part_path)
        rels_text = source.read(workbook_rels_path).decode("utf-8")
        relationship_id = _unused_relationship_id(rels_text)
        workbook_text = source.read(package.workbook_part_path).decode("utf-8")
        replacements = {
            package.workbook_part_path: _with_hidden_sheet_entry(workbook_text, relationship_id).encode("utf-8"),
            workbook_rels_path: _with_worksheet_relationship(rels_text, relationship_id, posixpath.relpath(part_path, posixpath.dirname(package.workbook_part_path))).encode("utf-8"),
            "[Content_Types].xml": _with_worksheet_content_type(source.read("[Content_Types].xml").decode("utf-8"), part_path).encode("utf-8"),
        }
        return copy_archive(source, replacements, {part_path: sheet_xml})


def _unused_relationship_id(rels_text: str) -> str:
    used = set(re.findall(r"""\sId\s*=\s*["']([^"']+)["']""", rels_text))
    return next(f"rId{number}" for number in range(1, len(used) + 2) if f"rId{number}" not in used)


def _with_hidden_sheet_entry(workbook_text: str, relationship_id: str) -> str:
    first_sheet = re.search(r"<(?P<prefix>(?:[\w.-]+:)?)sheet\s[^>]*?\s(?P<relationship_prefix>[\w.-]+):id\s*=", workbook_text)
    if first_sheet is None:
        raise WorkbookNotCalculable("the workbook part lists no sheets")
    sheet_ids = [int(found) for found in re.findall(r"""<(?:[\w.-]+:)?sheet\s[^>]*?sheetId\s*=\s*["'](\d+)["']""", workbook_text)]
    prefix = first_sheet["prefix"]
    entry = (
        f'<{prefix}sheet name="{CALCULATION_LOG_SHEET_NAME}" sheetId="{max(sheet_ids, default=0) + 1}" state="hidden" '
        f'{first_sheet["relationship_prefix"]}:id="{relationship_id}"/>'
    )
    closing = workbook_text.find(f"</{prefix}sheets>")
    return workbook_text[:closing] + entry + workbook_text[closing:]


def _with_worksheet_relationship(rels_text: str, relationship_id: str, target: str) -> str:
    worksheet_type = re.search(r"""Type\s*=\s*["']([^"']*/worksheet)["']""", rels_text)
    relationship_type = worksheet_type.group(1) if worksheet_type else "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
    entry = f'<Relationship Id="{relationship_id}" Type="{relationship_type}" Target="{target}"/>'
    closing = rels_text.rfind("</Relationships>")
    return rels_text[:closing] + entry + rels_text[closing:]


def _with_worksheet_content_type(content_types_text: str, part_path: str) -> str:
    entry = f'<Override PartName="/{part_path}" ContentType="{WORKSHEET_CONTENT_TYPE}"/>'
    closing = content_types_text.rfind("</Types>")
    return content_types_text[:closing] + entry + content_types_text[closing:]


# ---------------------------------------------------------------------------
# Pipeline
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class CheckedMember:
    member: ChainMember
    contents: WorkbookContents
    unsupported: CoverageAccumulator

    def engine_preparation(self) -> EnginePreparation:
        return EnginePreparation(
            set_aside=self._refused_table_references(),
            repair_exponents=self._needs_exponent_repair(),
            excel_tables=self.contents.excel_tables,
        )

    def _refused_table_references(self) -> frozenset[CellAddress]:
        """Formulas whose structured references were refused; the engine could not read their text."""
        return frozenset(address for address, reasons in self.unsupported.reasons.items() if UnsupportedReason.EXCEL_TABLE_REFERENCE in reasons)

    def _needs_exponent_repair(self) -> bool:
        return any(has_unsigned_exponent(cell.formula_text) for cell in self.contents.formula_cells)

    def unsupported_cells(self) -> set[WorkbookCell]:
        return {
            WorkbookCell(self.member.staged_name, address)
            for cell in self.contents.formula_cells
            if cell.address in self.unsupported.reasons
            for address in cell.covered_addresses()
        }


@dataclass(frozen=True)
class ReliableResults:
    formula_values: dict[CellAddress, CellValue]
    linked_values_by_link_part: dict[str, dict[CellAddress, CellValue]]


# Measured by tools/stress/stress_test.py under a 4,096 megabyte limit: workbooks that
# unpacked to 157 megabytes peaked at 3,150 megabytes; 261 megabytes ran out of memory.
DEFAULT_MAXIMUM_UNPACKED_MEGABYTES = 200


@dataclass(frozen=True)
class SizeLimit:
    """Refuses workbooks that unpack to more than the process can calculate, before reading them.

    The unpacked size comes from the package's own index, so nothing is unpacked to measure it.
    """

    maximum_unpacked_megabytes: float = DEFAULT_MAXIMUM_UNPACKED_MEGABYTES

    def check(self, workbook_paths: Iterable[Path]) -> None:
        unpacked = sum(unpacked_megabytes(path) for path in workbook_paths)
        if unpacked > self.maximum_unpacked_megabytes:
            raise WorkbookTooLarge(
                f"the workbooks unpack to {unpacked:,.0f} megabytes; the limit is {self.maximum_unpacked_megabytes:,.0f}"
                " (--maximum-unpacked-megabytes; about 50 megabytes per 1,000 megabytes of memory)"
            )


def unpacked_megabytes(workbook_path: Path) -> float:
    with zipfile.ZipFile(workbook_path) as archive:
        return sum(entry.file_size for entry in archive.infolist()) / 1_000_000


class WorkbookRecalculator:
    def __init__(
        self,
        reader: OpenpyxlWorkbookReader,
        checker: FormulaCoverageChecker,
        calculator: Calculator,
        discoverer: WorkbookChainDiscoverer,
        writer: CachedValueWriter,
        log_writer: CalculationLogWriter,
        size_limit: SizeLimit,
    ) -> None:
        self._size_limit = size_limit
        self._reader = reader
        self._checker = checker
        self._calculator = calculator
        self._discoverer = discoverer
        self._writer = writer
        self._log_writer = log_writer

    def discover_chain(self, input_path: Path) -> WorkbookChain:
        return self._discoverer.discover(input_path)

    def recalculate(self, input_path: Path, output_path: Path) -> RecalculationReport:
        self._size_limit.check((input_path,))
        chain = self._discoverer.discover(input_path)
        checked = [self._check(member) for member in chain.members]
        root = checked[0]
        with tempfile.TemporaryDirectory(prefix="recalculate-") as folder:
            calculation = self._calculate_chain(chain, checked, Path(folder))
        results = self._reliable_results(checked, calculation) if calculation is not None else ReliableResults({}, {})
        outcome = self._writer.write(input_path.read_bytes(), WorkbookUpdate(results.formula_values, results.linked_values_by_link_part))
        self._mark_cells_not_written(root.contents, results.formula_values, outcome.written, root.unsupported)
        report = build_report(input_path, output_path, root.contents, outcome.written, results.formula_values, root.unsupported, chain.root.links)
        save_atomically(output_path, self._log_writer.write(outcome.workbook, report))
        return report

    def _check(self, member: ChainMember) -> CheckedMember:
        contents = self._reader.read(member.path.read_bytes())
        return CheckedMember(member, contents, self._checker.find_statically_unsupported(contents, member.available_link_numbers()))

    def _calculate_chain(self, chain: WorkbookChain, checked: list[CheckedMember], folder: Path) -> CalculationOutcome | None:
        """Calculate; if the engine cannot parse a formula, set those formulas aside and try once more."""
        try:
            self._size_limit.check(member.path for member in chain.members)
        except WorkbookTooLarge as error:
            self._give_up(checked[0], error)
            return None
        preparations = {item.member.staged_name: item.engine_preparation() for item in checked}
        try:
            return self._calculator.calculate(self._calculation_request(stage_chain(chain, folder, preparations), checked))
        except FormulaNotParsable:
            preparations = {item.member.staged_name: self._set_aside_unparsable(item, preparations[item.member.staged_name]) for item in checked}
        except WorkbookNotCalculable as error:
            self._give_up(checked[0], error)
            return None
        try:
            return self._calculator.calculate(self._calculation_request(stage_chain(chain, folder, preparations), checked))
        except WorkbookNotCalculable as error:
            self._give_up(checked[0], error)
            return None

    def _calculation_request(self, root_path: Path, checked: list[CheckedMember]) -> CalculationRequest:
        """Start from the root's formulas; read back every member's formulas and the root's copies of linked values."""
        root = checked[0]
        formula_cells = {
            WorkbookCell(item.member.staged_name, address)
            for item in checked
            for cell in item.contents.formula_cells
            for address in cell.covered_addresses()
        }
        return CalculationRequest(
            root_path=root_path,
            sheet_names_by_workbook={item.member.staged_name: item.contents.sheet_names for item in checked},
            starting_cells=tuple(WorkbookCell(root.member.staged_name, cell.address) for cell in root.contents.formula_cells),
            wanted_cells=frozenset(formula_cells | self._cells_with_linked_copies(checked)),
        )

    def _cells_with_linked_copies(self, checked: list[CheckedMember]) -> set[WorkbookCell]:
        """Cells of linked workbooks whose values the root keeps a copy of in its link parts."""
        root = checked[0]
        staged_by_path = {item.member.path: item.member.staged_name for item in checked}
        link_texts = linked_part_texts_by_number(root.member.path.read_bytes())
        return {
            WorkbookCell(staged_by_path[link.resolved_path], address)
            for link in root.member.links
            if link.resolved_path in staged_by_path and link.number in link_texts
            for address in cached_addresses_of_link_part(link_texts[link.number])
        }

    def _set_aside_unparsable(self, item: CheckedMember, preparation: EnginePreparation) -> EnginePreparation:
        texts = engine_formula_texts(item.contents)
        unparsable = self._calculator.find_unparsable(texts.values())
        set_aside = frozenset(address for address, text in texts.items() if text in unparsable)
        for address in set_aside:
            item.unsupported.add(address, UnsupportedReason.ENGINE_CANNOT_PARSE_FORMULA)
        return dataclasses.replace(preparation, set_aside=preparation.set_aside | set_aside)

    def _give_up(self, root: CheckedMember, error: WorkbookNotCalculable) -> None:
        reason = UnsupportedReason.NOT_ENOUGH_MEMORY if isinstance(error, NotEnoughMemory) else UnsupportedReason.ENGINE_COULD_NOT_LOAD_WORKBOOK
        for cell in root.contents.formula_cells:
            root.unsupported.add(cell.address, reason, {str(error)[:200]})

    def _reliable_results(self, checked: list[CheckedMember], calculation: CalculationOutcome) -> ReliableResults:
        root = checked[0]
        root_values = {cell.address: value for cell, value in calculation.values.items() if cell.workbook == root.member.staged_name}
        self._mark_cells_without_result(root.contents, root_values, root.unsupported)
        for item in checked:
            self._mark_results_too_long(item, calculation.values)
        self._mark_dependents(checked, calculation.dependency_graph)
        return ReliableResults(
            formula_values=self._reliable_formula_values(root, root_values),
            linked_values_by_link_part=self._reliable_linked_values(checked, calculation),
        )

    def _mark_cells_without_result(
        self, contents: WorkbookContents, values: Mapping[CellAddress, EngineValue], unsupported: CoverageAccumulator
    ) -> None:
        for cell in contents.formula_cells:
            if cell.address not in values:
                unsupported.add(cell.address, UnsupportedReason.CALCULATION_FAILED)

    def _mark_results_too_long(self, item: CheckedMember, values: Mapping[WorkbookCell, EngineValue]) -> None:
        for cell in item.contents.formula_cells:
            value = values.get(WorkbookCell(item.member.staged_name, cell.address))
            if isinstance(value, str) and len(value) > MAXIMUM_CELL_TEXT_LENGTH:
                item.unsupported.add(cell.address, UnsupportedReason.RESULT_TOO_LONG_FOR_A_CELL)

    def _mark_dependents(self, checked: list[CheckedMember], graph: DependencyGraph) -> None:
        root = checked[0]
        anchor_by_cell = {
            WorkbookCell(root.member.staged_name, address): cell.address
            for cell in root.contents.formula_cells
            for address in cell.covered_addresses()
        }
        dependents_of_root = graph.dependents_of(root.unsupported_cells())
        for upstream in checked[1:]:
            for dependent in graph.dependents_of(upstream.unsupported_cells()):
                anchor = anchor_by_cell.get(dependent)
                if anchor is not None:
                    root.unsupported.add(anchor, UnsupportedReason.DEPENDS_ON_UNSUPPORTED_LINKED_CELL, {upstream.member.path.name})
        for dependent in dependents_of_root:
            anchor = anchor_by_cell.get(dependent)
            if anchor is not None and UnsupportedReason.DEPENDS_ON_UNSUPPORTED_LINKED_CELL not in root.unsupported.reasons.get(anchor, set()):
                if anchor not in root.unsupported.reasons:
                    root.unsupported.add(anchor, UnsupportedReason.DEPENDS_ON_UNSUPPORTED_CELL)

    def _reliable_formula_values(self, root: CheckedMember, values: Mapping[CellAddress, EngineValue]) -> dict[CellAddress, CellValue]:
        return {
            address: as_formula_result(values[address])
            for cell in root.contents.formula_cells
            if cell.address not in root.unsupported.reasons
            for address in cell.covered_addresses()
            if address in values
        }

    def _reliable_linked_values(self, checked: list[CheckedMember], calculation: CalculationOutcome) -> dict[str, dict[CellAddress, CellValue]]:
        """Values of linked cells to store in the root's link parts; unreliable or empty cells are left alone."""
        sources = set().union(*(item.unsupported_cells() for item in checked))
        unreliable = sources | calculation.dependency_graph.dependents_of(sources)
        staged_by_path = {item.member.path: item.member.staged_name for item in checked}
        root = checked[0]
        package = WorkbookPackage.from_bytes(root.member.path.read_bytes())
        link_parts = {link.number: link.part_path for link in package.external_links}
        linked: dict[str, dict[CellAddress, CellValue]] = {}
        for link in root.member.links:
            if link.resolved_path is None or link.number not in link_parts:
                continue
            staged = staged_by_path[link.resolved_path]
            linked[link_parts[link.number]] = {
                cell.address: value
                for cell, value in calculation.values.items()
                if cell.workbook == staged and cell not in unreliable and not isinstance(value, EmptyCell)
            }
        return linked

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
    values: Mapping[CellAddress, CellValue],
    unsupported: CoverageAccumulator,
    linked_workbooks: tuple[LinkedWorkbook, ...],
) -> RecalculationReport:
    cells_by_address = {cell.address: cell for cell in contents.formula_cells}
    unsupported_formulas = tuple(
        UnsupportedFormula(cells_by_address[address], frozenset(reasons), frozenset(unsupported.offending_names.get(address, set())))
        for address, reasons in sorted(unsupported.reasons.items())
    )
    error_results = tuple(
        ErrorResult(cell, value)
        for cell in contents.formula_cells
        if cell.address in written and isinstance(value := values.get(cell.address), ErrorValue)
    )
    return RecalculationReport(
        input_path=str(input_path),
        output_path=str(output_path),
        status=RecalculationStatus.PARTIAL if unsupported_formulas else RecalculationStatus.COMPLETE,
        formula_count=len(contents.formula_cells),
        written_cell_count=len(written),
        unsupported_formulas=unsupported_formulas,
        error_results=error_results,
        linked_workbooks=linked_workbooks,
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


DEFAULT_MAXIMUM_LINKED_WORKBOOKS = 50


def build_default_recalculator(
    search_folders: tuple[Path, ...] = (),
    maximum_linked_workbooks: int = DEFAULT_MAXIMUM_LINKED_WORKBOOKS,
    maximum_unpacked_megabytes: float = DEFAULT_MAXIMUM_UNPACKED_MEGABYTES,
    follow_stored_locations: bool = True,
) -> WorkbookRecalculator:
    return WorkbookRecalculator(
        reader=OpenpyxlWorkbookReader(),
        checker=FormulaCoverageChecker(VerifiedFunctionCatalog(TRUSTED_FUNCTIONS)),
        calculator=FormulasEngineCalculator(),
        discoverer=WorkbookChainDiscoverer(LinkedWorkbookLocator(search_folders, follow_stored_locations), maximum_linked_workbooks),
        writer=CachedValueWriter(),
        log_writer=CalculationLogWriter(),
        size_limit=SizeLimit(maximum_unpacked_megabytes),
    )


def save_linked_workbooks(recalculator: WorkbookRecalculator, input_path: Path) -> list[RecalculationReport]:
    """Write each linked workbook in place, ends of the chain first (each is calculated with its own chain)."""
    chain = recalculator.discover_chain(input_path)
    return [recalculator.recalculate(path, path) for path in chain.upstream_paths_ends_first]


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------


def parse_arguments(arguments: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Calculate every formula in a workbook and store the results as cached values.")
    parser.add_argument("input", type=Path, help="workbook to read (.xlsx or .xlsm)")
    parser.add_argument("output", type=Path, help="where to write the calculated workbook (may equal input)")
    parser.add_argument("--report", type=Path, help="also write the report to this JSON file")
    parser.add_argument("--search-folder", type=Path, action="append", default=[], help="folder to look in for linked workbooks by file name (repeatable)")
    parser.add_argument("--save-linked-workbooks", action="store_true", help="also write each linked workbook in place, ends of the chain first")
    parser.add_argument("--maximum-linked-workbooks", type=int, default=DEFAULT_MAXIMUM_LINKED_WORKBOOKS)
    parser.add_argument(
        "--maximum-unpacked-megabytes", type=float, default=DEFAULT_MAXIMUM_UNPACKED_MEGABYTES,
        help="refuse workbooks (with their linked workbooks) that unpack to more than this; the default suits 4,096 megabytes of memory",
    )
    return parser.parse_args(arguments)


def print_summary(report: RecalculationReport) -> None:
    print(f"{report.status.value}: wrote {report.written_cell_count} cached values for {report.formula_count} formulas in {report.output_path}")
    for link in report.linked_workbooks:
        print(f"  linked workbook [{link.number}] {link.target}: {'found' if link.problem is None else link.problem}")
    for item in report.unsupported_formulas[:20]:
        names = f" [{', '.join(sorted(item.offending_names))}]" if item.offending_names else ""
        print(f"  left untouched {item.cell.address}: {item.reasons_text()}{names}")
    if len(report.unsupported_formulas) > 20:
        print(f"  ... and {len(report.unsupported_formulas) - 20} more (see the {CALCULATION_LOG_SHEET_NAME} sheet or the report file)")


UNREADABLE_WORKBOOK_ERRORS = (zipfile.BadZipFile, WorkbookNotCalculable, KeyError, ElementTree.ParseError, UnicodeDecodeError, OSError)
EXIT_CODE_UNREADABLE_WORKBOOK = 2
EXIT_CODE_NOT_ENOUGH_MEMORY = 3


def main(arguments: list[str]) -> int:
    options = parse_arguments(arguments)
    try:
        return recalculate_from_command_line(options)
    except UNREADABLE_WORKBOOK_ERRORS as error:
        print(f"cannot recalculate {options.input}: {type(error).__name__}: {error}", file=sys.stderr)
        return EXIT_CODE_UNREADABLE_WORKBOOK
    except MemoryError:
        pass  # reported below, outside this handler, so the memory it held is released first
    print(f"cannot recalculate {options.input}: it needs more memory than this process may use; nothing was written", file=sys.stderr)
    return EXIT_CODE_NOT_ENOUGH_MEMORY


def recalculate_from_command_line(options: argparse.Namespace) -> int:
    recalculator = build_default_recalculator(tuple(options.search_folder), options.maximum_linked_workbooks, options.maximum_unpacked_megabytes)
    if options.save_linked_workbooks:
        for linked_report in save_linked_workbooks(recalculator, options.input):
            print_summary(linked_report)
    report = recalculator.recalculate(options.input, options.output)
    if options.report:
        options.report.write_text(json.dumps(report.to_json(), indent=2), encoding="utf-8")
    print_summary(report)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
