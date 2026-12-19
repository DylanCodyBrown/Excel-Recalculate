# Design proposal: Workbook Calculation Service

Status: **for review. Nothing is implemented yet.** It is based on
[research-findings.md](research-findings.md); section numbers in brackets
point there.

## What changed from the original brief, and why

1. **Coverage is decided by a verified allowlist, not by the engine's registry.**
   The engine claims 645 functions, but LOOKUP, OFFSET, INDIRECT and others
   give wrong answers against Excel [5]. A function is "supported" only after
   it matches Excel-saved samples.
2. **Coverage is per formula, not per function name.** Some failures come from
   constructs, not functions: Excel table references, sheet-scoped names,
   external links, dynamic arrays, and circular references [6].
3. **We never save through openpyxl.** openpyxl is what deletes the cached
   values today [1]. We use it to read only.
4. **We do not build our own calculation order.** The engine builds the
   dependency graph, which is how Excel does it [2]. We leave the calculation
   chain part untouched.
5. **Guidance for linked workbooks.** SUMIFS, COUNTIFS, OFFSET, INDIRECT and
   the D-functions return `#VALUE!` against a closed source [4]. Keep them in the
   source workbook; linked workbooks use direct references to the results.

## Pipeline

```
FileStore.read_bytes(path)
  -> WorkbookReader.read(workbook bytes)              -> WorkbookContents
  -> FormulaCoverageChecker.check(contents)           -> CoverageReport
  -> Calculator.calculate(workbook bytes)             -> CalculationResults
  -> CachedValueWriter.write(workbook bytes, results restricted to report.calculable_cells)
                                                      -> new workbook bytes
FileStore.replace_atomically(path, new bytes)
```

The pipeline works on bytes in memory. Only the FileStore adapters touch disk
or the network.

## Domain types (`workbook_calculation/domain.py`, standard library only)

```python
@dataclass(frozen=True)
class CellAddress:
    sheet_name: str          # exact name as it appears in the workbook
    coordinate: str          # "B12"

class ErrorValue(Enum):      # the seven classic Excel errors
    DIVIDE_BY_ZERO = "#DIV/0!"
    NOT_AVAILABLE = "#N/A"
    NAME = "#NAME?"
    NULL = "#NULL!"
    NUMBER = "#NUM!"
    REFERENCE = "#REF!"
    VALUE = "#VALUE!"

CellValue = float | str | bool | ErrorValue | None   # None means empty

@dataclass(frozen=True)
class FormulaCell:
    address: CellAddress
    formula_text: str        # "=SUMIFS(...)"; shared formulas already expanded
    array_range: str | None  # "D1:D3" for a legacy array formula, else None

@dataclass(frozen=True)
class WorkbookContents:
    formula_cells: tuple[FormulaCell, ...]
    defined_names: tuple[DefinedName, ...]       # name, scope sheet or None, text
    has_external_links: bool
    has_excel_tables: bool
    iterative_calculation_enabled: bool

class UnsupportedReason(Enum):
    UNVERIFIED_FUNCTION = "function not on the verified list"
    DYNAMIC_ARRAY_FUNCTION = "dynamic array function"
    EXTERNAL_WORKBOOK_REFERENCE = "refers to another workbook"
    EXCEL_TABLE_REFERENCE = "uses an Excel table reference"
    SHEET_SCOPED_NAME = "uses a name defined for one sheet only"
    DEPENDS_ON_UNSUPPORTED_CELL = "depends on a cell we cannot calculate"
    CIRCULAR_REFERENCE = "part of a circular reference"
    CALCULATION_FAILED = "engine raised an error for this cell"

@dataclass(frozen=True)
class UnsupportedFormula:
    cell: FormulaCell
    reasons: frozenset[UnsupportedReason]
    offending_names: frozenset[str]   # e.g. {"OFFSET"} or {"Table1"}

@dataclass(frozen=True)
class CoverageReport:
    calculable_cells: frozenset[CellAddress]
    unsupported_formulas: tuple[UnsupportedFormula, ...]
    functions_used: Mapping[str, int]  # function name -> number of cells

CalculationResults = Mapping[CellAddress, CellValue]
```

`DEPENDS_ON_UNSUPPORTED_CELL` matters. If `C5 = OFFSET(...)` is skipped and
`D5 = C5 * 2`, then D5 must be skipped too, otherwise D5 would be computed from
a wrong C5. The checker follows references through the workbook to find these.

## Ports (`workbook_calculation/ports.py`)

```python
class FileStore(Protocol):
    def read_bytes(self, path: str) -> bytes: ...
    def replace_atomically(self, path: str, content: bytes) -> None: ...

class WorkbookReader(Protocol):
    def read(self, workbook: bytes) -> WorkbookContents: ...

class Calculator(Protocol):
    def calculate(self, workbook: bytes) -> CalculationResults: ...

class SupportedFunctionCatalog(Protocol):
    def is_verified(self, function_name: str) -> bool: ...
    def is_dynamic_array_function(self, function_name: str) -> bool: ...
```

## Modules and adapters

| Module | Depends on | Notes |
|---|---|---|
| `domain.py` | standard library | Types above. |
| `ports.py` | domain | Protocols above. |
| `formula_text.py` | standard library | Pulls function names, workbook references, table references and defined names out of formula text. Pure functions. |
| `coverage_checker.py` | domain, ports, formula_text | `FormulaCoverageChecker(catalog).check(contents) -> CoverageReport`. |
| `verified_function_catalog.py` | domain | Loads `verified_functions.json`, which is produced by the regression suite. Not hand-edited. |
| `cached_value_writer.py` | domain, standard library `zipfile` | Core piece. See below. |
| `pipeline.py` | ports, domain | `WorkbookCalculationPipeline.recalculate(path) -> CoverageReport`. |
| `adapters/openpyxl_reader.py` | openpyxl | Read-only mode. Only place openpyxl is imported. |
| `adapters/formulas_calculator.py` | formulas | Maps the engine's upper-cased sheet keys back to real names; converts NumPy values and `XlError` to `CellValue`; catches per-cell exceptions. |
| `adapters/local_disk_file_store.py` | standard library | Temp file in the same folder, then `os.replace`. |
| `adapters/server_message_block_file_store.py` | smbprotocol | Temp file on the same share, then `smbclient.replace`. |
| `function_app/function_app.py` | azure-functions | Queue trigger. Thin: build pipeline, run, log report. |

### CachedValueWriter rules

- Copy every archive entry byte for byte, in original order, with original
  compression, except the sheet parts that hold changed cells and the workbook part.
- Inside a sheet part, change only the target `<c>` element's `t` attribute and its
  `<v>` child. Never touch `<f>` (including shared `<f t="shared" si="0"/>`
  children, which carry no text).
- Write the type correctly. A number gets no `t` and a `<v>` holding the number.
  Text gets `t="str"` with the text in `<v>` (no shared-strings entry). A boolean
  gets `t="b"` with `<v>` 1 or 0. An error gets `t="e"` with `<v>` holding the
  error text. An empty result removes `<v>`.
- Cells we did not calculate keep their existing `<v>` untouched (often empty
  after openpyxl, but never a guess).
- Workbook part: ensure `<calcPr fullCalcOnLoad="1">` so Excel still
  recalculates on open.
- Edit by targeted text splicing on the cell element, not by parsing and
  re-serializing the whole sheet, so namespaces, prefixes and attribute order
  stay byte-identical.
- **Idempotent:** writing the same results twice gives identical bytes.

## Policy for unsupported formulas (decided)

Decision: **write what can be verified, leave the rest untouched, log
the report, and mark the run "partial"** so it can be found and alerted on.

## Large workbooks

- One file is one queue message. The engine needs the whole dependency graph
  in memory, so we do not split a single workbook across invocations.
- Before calculating, we check two configured limits: maximum file size and
  maximum formula count. Above either, we report "too large" and leave the file
  unchanged. No partial output.
- Retries are safe because the replace is atomic and the write is idempotent.
- Limits get set after we measure memory and time on your real files.

---

## Where expected values come from (the test oracle)

Every accuracy test needs a workbook that **desktop Excel has already
calculated and saved**. Its cached `<v>` values are Excel's answers, and
we compare against them. We never compare our engine to itself.

| Source of precalculated workbooks | Trust | Use |
|---|---|---|
| Your real workbooks, opened, calculated and saved in desktop Excel | Highest: your formulas, Excel's answers | Regression suite, end-to-end tests 58 and 59 |
| 69 open-source samples saved by Microsoft Excel (see `tools/regression/sample-workbooks.md`) | High: Excel's answers, generic formulas | Builds `verified_functions.json` |
| Samples saved by LibreOffice (8 files) | Medium: LibreOffice can differ from Excel | Excluded from the verified list; comparison only |
| Small hand-built workbooks in unit tests | Values worked out by hand in the test | Writer, reader, and checker mechanics, not engine accuracy |

How a regression test works on one precalculated workbook:
1. Read Excel's cached value for every formula cell (openpyxl `data_only=True`).
2. Make a copy with every `<v>` removed, as openpyxl's save does.
3. Run our full pipeline on the copy.
4. Compare every cell to step 1: numbers within a relative tolerance of 1e-9,
   text exactly, booleans exactly, errors by error type.
5. Any cell the coverage report lists as unsupported must still have no value
   after step 3. That proves we never wrote a guess.

Cells whose value Excel will legitimately change (volatile functions such as
NOW, TODAY, RAND) are excluded from the comparison and listed separately.

## Test list (written before code, grouped by module)

### formula_text
1. Extracts `SUMIFS`, `INDEX`, `MATCH` from a nested formula.
2. Strips the `_xlfn.` and `_xlfn._xlws.` prefixes (`_xlfn.XLOOKUP` → `XLOOKUP`).
3. Ignores function-like words inside string literals (`="SUM(1)"`).
4. Detects an external workbook reference `[1]Sheet1!A1` and `'[Book.xlsx]Data'!A1`.
5. Detects an Excel table reference `Table1[Amount]` and `Table1[[#This Row],[Amount]]`.
6. Finds defined names used in the formula.
7. Finds cell and range references, including quoted sheet names with spaces and apostrophes.

### coverage_checker
8. All functions verified → every cell calculable, empty unsupported list.
9. Unverified function → cell listed with `UNVERIFIED_FUNCTION` and the function name.
10. Dynamic array function (`SORT`, `FILTER`, `UNIQUE`) → `DYNAMIC_ARRAY_FUNCTION`.
11. External reference → `EXTERNAL_WORKBOOK_REFERENCE`.
12. Table reference → `EXCEL_TABLE_REFERENCE`.
13. Sheet-scoped defined name → `SHEET_SCOPED_NAME`; global name is fine.
14. Cell that depends on an unsupported cell, directly or through a chain or another sheet → `DEPENDS_ON_UNSUPPORTED_CELL`.
15. Circular reference → `CIRCULAR_REFERENCE` for every cell in the loop.
16. `functions_used` counts cells per function.

### openpyxl_reader (adapter, small hand-built workbooks)
17. Returns every formula cell with sheet name exactly as written (case kept).
18. Expands a shared formula into per-cell text.
19. Returns a legacy array formula with its range.
20. Reports defined names with their scope.
21. Flags external link parts and Excel table parts.
22. Reads the iterative calculation setting.

### formulas_calculator (adapter)
23. Number, text, boolean, and each error type come back as the right `CellValue`.
24. Sheet names come back in original case, including names with spaces.
25. A legacy array formula returns one value per cell of its range.
26. Cross-sheet reference and global defined name calculate correctly.
27. A cell whose function raises a Python exception comes back as a per-cell failure; other cells still calculate.
28. An empty result comes back as `None`.

### cached_value_writer (the core)
29. Number written into an empty `<v />`.
30. Text written with `t="str"`; shared-strings part unchanged.
31. Boolean written with `t="b"`.
32. Each error written with `t="e"`.
33. Existing wrong cached value replaced.
34. Cell not in results keeps its existing value byte for byte.
35. Shared-formula child `<f t="shared" si="0"/>` keeps its formula element unchanged.
36. Legacy array formula: anchor and every member cell get values.
37. Special characters in text (`&`, `<`, quotes, non-English letters) are escaped correctly.
38. `fullCalcOnLoad="1"` added when missing and kept when present; other `calcPr` attributes kept.
39. **Round trip:** every archive entry except changed sheets and the workbook part is byte-identical, in the same order, with the same compression.
40. **Round trip:** every `<f>` element in every sheet is byte-identical.
41. Charts, pivot tables, drawings, external link parts, and the calculation chain part are unchanged (sample with each).
42. Idempotent: writing twice equals writing once.
43. Output opens with openpyxl, and `data_only=True` returns the written values.

### file stores
44. Local: `replace_atomically` leaves either the old or the new file, never a partial one (simulate failure mid-write).
45. Local: temporary file is cleaned up on failure.
46. Server Message Block: same contract, tested against a fake `smbclient` module (no network in unit tests).
47. Server Message Block: one integration test against a real share, run manually.

### pipeline
48. Happy path with fake ports: report returned, bytes written once.
49. Unsupported cells are never passed to the writer.
50. File over size limit or formula limit → "too large" report, nothing written.
51. Policy "fail on unsupported" → nothing written, failure raised.
52. Re-running on an already processed file gives the same bytes (idempotent).

### function_app
53. Queue message with a path calls the pipeline once and logs the report as structured JSON.
54. A failure raises so the platform retries; after the maximum retries the message goes to the poison queue (configuration test).

### regression (offline, development only)
55. For each Excel-saved sample: remove cached values, recalculate, compare every cell to Excel's original value. Produces per-function pass and fail counts.
56. That run writes `verified_functions.json`: a function is verified only if it has at least N sample cells and zero mismatches.
57. Optional: the same comparison against LibreOffice for workbooks that were not saved by Excel.

### Your scenario (end-to-end, needs desktop Excel once to make the fixtures)
58. Source workbook with a data table sheet, INDEX/MATCH and SUMIFS, written by openpyxl (values blank) → after our service, the values match what Excel computes.
59. A linked workbook with direct references to the source, opened in Excel with the source **closed** → it shows the values we wrote. (Manual check; confirms unverified item 2.)

---

## Decisions (2026-12-19)

1. **Test workbooks:** build a look-alike generator. It writes, with openpyxl,
   a workbook shaped like the real automations: back sheets of plain data
   (a header row plus data rows, **not** named Excel tables) feeding front-sheet
   INDEX/MATCH, SUMIFS, COUNTIFS and lookups. You open it once in desktop
   Excel and save it, so Excel supplies the expected answers. The generator takes
   a size setting so the same shape can be produced at 5, 15 and 25 megabytes.
2. **Size:** medium, 5 to 25 megabytes per workbook.
3. **Unsupported formulas:** write what is verified, leave the rest untouched,
   log the list, and mark the run "partial". No per-folder override for now.
4. **Named Excel tables:** not used by the current automations, but this is a
   general-purpose tool. Detect every form of table reference (`Table1[Col]`,
   `Table1[[#This Row],[Col]]`, `Table1[#All]`, `[@Col]`...) and translate it to
   an ordinary range for calculation only. The formula in the file is never
   changed. Any form we cannot translate is reported as unsupported.
5. **Linked (downstream) workbooks:** out of scope. The README documents
   Excel's closed-source `#VALUE!` behavior for SUMIFS, COUNTIFS, OFFSET,
   INDIRECT and the D-functions. No warnings and no link refreshing.
6. **Hosting:** Azure Functions **Flex Consumption** plan. Its largest instance
   has 4 gigabytes of memory, so the first measurement task is whether a
   25-megabyte workbook fits. The configured size and formula limits come from
   that measurement. If 25 megabytes does not fit, I'll report the numbers
   before changing anything.

## Backlog

1. ~~Calculate upstream workbooks first~~ (done: the linked-workbook chain).
2. Translate Excel table references to ordinary ranges for calculation only.
3. Look-alike workbook generator (decision 1) and an independent check against a
   copy saved by desktop Excel.
4. ~~Measure memory and time at 5, 15 and 25 megabytes~~ (done under imitated
   Flex Consumption limits; see research findings section 12). Still to do: one run
   on a real 4,096 megabyte instance.
5. File store adapters (local disk, Server Message Block) and the queue-triggered
   Function App entry point around `WorkbookRecalculator`.
6. ~~Raise the formula ceiling past 80,000~~ (done: formulas of the same shape
   share one compiled graph; 200,000 filled-down formulas at 3,386 megabytes).
   Still open: every formula is still compiled once before it is shared, so load
   time grows with the formula count (about 2 seconds per 1,000); and formulas
   of many different shapes still cost about 37 kilobytes each. Calculating a very
   large workbook in parts would lift both.
7. Run the regression against the GRID-is spreadsheet-benchmark workbooks saved by
   Excel to widen the verified function list, and measure how often Excel's
   near-zero compensation changes a written value (Microsoft's example,
   1.333+1.225-1.333-1.225, is 0 in Excel; the engine gives about -2.2E-16).
