# Research findings (verified before design)

Every statement below was checked on 2026-12-19, either against Microsoft's
documentation (linked) or by running the library in a scratch environment.
Anything not verified is listed at the end.

Library versions tested: formulas 1.3.4, openpyxl 3.1.5, pycel 1.0b30,
xlcalculator 0.5.0, smbprotocol 1.17.0, Python 3.13.

---

## 1. Root cause: openpyxl throws away every cached value on save

Experiment: load a workbook saved by Microsoft Excel with
`openpyxl.load_workbook(path)`, then `save()` it without changing anything.

| Workbook | Formulas | Cached values before | Cached values after | Archive parts before / after |
|---|---|---|---|---|
| `excelcompiler.xlsx` | 75 | 75 | **0** | 33 / 20 |
| `lookup.xlsx` | 596 | 596 | **0** | 19 / 12 |

openpyxl also:
- deletes the calculation chain part (`xl/calcChain.xml`), and
- adds `fullCalcOnLoad="1"` to the workbook calculation properties.

So each automation run blanks the cached value of **every** formula in the
workbook, including formulas the automation never touched. Any program that
reads the file without recalculating (previews, search, and linked workbooks
pulling values from a closed file) sees blanks.

Consequence for the design: our writer must never load and save through
openpyxl. It must edit the archive directly. openpyxl is safe for **reading**.

## 2. How Excel orders calculation (Microsoft documentation)

Source: [Excel Recalculation](https://learn.microsoft.com/office/client-developer/excel/excel-recalculation),
[Improving calculation performance](https://learn.microsoft.com/office/vba/excel/concepts/excel-performance/excel-improving-calculation-performance).

- Excel calculates in three stages: build a **dependency tree**, build a
  **calculation chain**, then recalculate cells in chain order. If a formula
  depends on a cell not yet calculated, Excel moves it down the chain and
  calculates it again later.
- Excel does **not** calculate by row or column order. Order comes only from
  dependencies.

Source: [Working with the calculation chain](https://learn.microsoft.com/office/open-xml/spreadsheet/working-with-the-calculation-chain)
(quoting the ISO/IEC 29500 standard).

- The calculation chain part records the order cells were *last* calculated.
  It does **not** record dependencies, and "does not force or dictate ... the
  order in which calculations must be performed." Loading it is optional.

Consequence: we do not write our own ordering. The formula engine builds its
own dependency graph (the `formulas` package uses a dispatcher graph built from
cell references, which we verified in its source). We leave the calculation
chain part untouched, because the set of formula cells does not change.

## 3. Cached values and calculation properties (file format)

Source: [Working with formulas](https://learn.microsoft.com/office/open-xml/spreadsheet/working-with-formulas).

- `<f>` holds the formula text; `<v>` holds "the cached formula value based on
  the last time the formula was calculated." If `<v>` is omitted, the reader
  is responsible for computing it.

Source: [CalculationProperties](https://learn.microsoft.com/dotnet/api/documentformat.openxml.spreadsheet.calculationproperties?view=openxml-3.0.1),
[SheetCalculationProperties](https://learn.microsoft.com/dotnet/api/documentformat.openxml.spreadsheet.sheetcalculationproperties?view=openxml-3.0.1).

- `fullCalcOnLoad`: "the application should do a full calculate on load ...
  After load and successful calc, the application shall set this value to
  false." It exists on the workbook (`calcPr`) and on each sheet (`sheetCalcPr`).

## 4. Linked workbooks read cached values from the closed source file

Source: [Tips for optimizing performance obstructions](https://learn.microsoft.com/office/vba/excel/concepts/excel-performance/excel-tips-for-optimizing-performance-obstructions#optimize-references-and-links):
"use simple direct cell references that work on closed workbooks ... you can
see the values Excel has read from the closed workbook."

Source: [External links may be calculated when you open a workbook...](https://learn.microsoft.com/troubleshoot/microsoft-365-apps/excel/external-links-calculated-open-workbook-earlier-version-excel):
the linking workbook keeps "a hidden table of the link values" (the external
link part), and recalculates from that table when it cannot open the source.

**Important limit for your use case.** Source:
[SUMIF, COUNTIF, and COUNTBLANK functions return "#VALUE!" Error](https://learn.microsoft.com/troubleshoot/microsoft-365-apps/excel/formula-returns-value-error):

> A formula that contains SUMIF, SUMIFS, COUNTIF, COUNTIFS, or COUNTBLANK ...
> [or] DAVERAGE, DCOUNT, DCOUNTA, DGET, DMAX, DMIN, DPRODUCT, DSTDEV, DSTDEVP,
> DSUM, DVAR, DVARP ... OFFSET and INDIRECT ... return the "#VALUE!" error ...
> when the formula ... refers to cells in a closed workbook. Status: by design.

Consequence: put those functions **inside the source workbook**, next to the
data tables our service calculates. Linked workbooks should point at the
result cells with simple direct references. Microsoft's list does not name
INDEX or MATCH; that they work across a closed link still needs a desktop Excel
test (see open items).

## 5. Formula engine accuracy against Excel's own answers

Method: 69 sample workbooks were last saved by desktop Excel, so their cached
values are Excel's own results. We ran the `formulas` engine on each and
compared every formula cell. The 15,000-formula `test.xlsx` was left out of
this first pass.

Functions most relevant to you (from `lookup.xlsx`, `SUMIFS.xlsx`, `VLOOKUP.xlsx`):

| Function | Cells | Wrong |
|---|---|---|
| INDEX | 138 | 0 |
| MATCH | 53 | 0 |
| VLOOKUP | 55 | 0 |
| HLOOKUP | 45 | 0 |
| CHOOSE | 30 | 0 |
| SUMIFS | 1 | 0 (too few samples to trust) |
| LOOKUP | 143 | **45** (two-dimensional array form) |
| OFFSET | 21 | **21** |
| INDIRECT | 2 | **2** |

Other silent wrong answers found: some YEARFRAC day-count bases, DEC2BIN /
DEC2OCT / DEC2HEX with negative numbers or explicit places, VDB, TREND,
LINEST, SWITCH, TIMEVALUE on invalid text, and an undefined name returning
`#REF!` where Excel returns `#NAME?`.

Consequence: the engine's own function registry (645 names) **cannot** be the
coverage list. It claims support for LOOKUP, OFFSET and others that give wrong
answers. The coverage checker must use a **verified allowlist** that is earned
through regression evidence against Excel-saved workbooks.

## 6. Engine behavior details (`formulas` 1.3.4, verified by running it)

| Behavior | Observed |
|---|---|
| Unknown function | Not rejected at parse time. The registry is a `defaultdict` whose default raises `NotImplementedError`; the cell result becomes `#NAME?`. |
| Output keys | `'[book.xlsx]SHEETNAME'!A1`: workbook file name prefix, sheet name **upper-cased**. Must be mapped back to the real sheet name. |
| Output values | `Ranges` objects holding two-dimensional NumPy arrays. Errors are `XlError` objects (`#DIV/0!`, `#NAME?`...). |
| Shared formulas | Calculated correctly (B2, B3 of a hand-built shared group gave 30, 40). |
| Array formulas (legacy, Ctrl+Shift+Enter) | Calculated as a range (`D1:D3` → 4, 6, 8). |
| Dynamic array function (`SORT`) | Returned one value with **no spill**. That is a silent guess, so it must be reported as unsupported. |
| `XLOOKUP` (written `_xlfn.XLOOKUP` in the file) | Calculated correctly. |
| Global defined names | Supported. |
| Sheet-scoped defined names | **Ignored** (source comment: "Accepts only global references"). Must be reported. |
| External links (`[1]Sheet1!A1`) | Tries to open the linked file, logs an error, returns `#REF!`. Must be skipped and reported. |
| Excel table references (`Table1[Column]`) | **Fails to parse the whole workbook** (`FormulaError: Not a valid formula`). openpyxl can create Excel tables, so check whether your automations use them. |
| Circular references | Off by default; `finish(circular=True)` enables a solver. Untested against Excel's iteration settings. |
| Per-cell runtime failures | Some functions raise Python exceptions (ISEVEN on text). The adapter must turn these into a per-cell "could not calculate" result, not crash the file. |
| Volatile functions (`NOW`) | Calculated at run time. The value is only true as of our run. |

## 7. Reading formulas with openpyxl (read-only mode, verified)

- `load_workbook(path, read_only=True)` returns formula text as a string
  starting with `=`.
- Shared formulas are **expanded** per cell (B2 reads as `=A2*10` although the
  file stores only a reference to the shared group).
- Legacy array formulas come back as an `ArrayFormula` object with `.text` and `.ref`.
- `data_only=True` returns the cached values.
- Defined names are available on `workbook.defined_names`.

## 8. Swap candidates (pycel, xlcalculator)

Both evaluated the basic cases correctly. Both **raise** on an unknown function
(pycel `UnknownFunction`, xlcalculator `RuntimeError(KeyError)`), which is
safer than a silent value. pycel failed on defined names with openpyxl 3.1.5
(`'DefinedNameDict' object has no attribute 'definedName'`), so pycel is not
compatible with the current openpyxl without a fix.

## 9. Server Message Block client (`smbprotocol` / `smbclient` 1.17.0, read from source)

- `smbclient.register_session(server, username, password, port=445, encrypt=..., auth_protocol="negotiate"|"ntlm"|"kerberos", require_signing=True)`.
- `smbclient.open_file(path, mode=...)` for reading and writing bytes.
- `smbclient.replace(source, destination)` renames with replace-if-exists on
  the server (same share required). We can write a temporary file next to the
  target and swap it in one step, with no mounting.

## 10. Azure Functions hosting (Microsoft documentation)

Source: [Azure Functions hosting options](https://learn.microsoft.com/azure/azure-functions/functions-scale#function-app-timeout-duration),
[Flex Consumption plan](https://learn.microsoft.com/azure/azure-functions/flex-consumption-plan).

| Plan | Default timeout | Maximum | Memory per instance | Virtual network |
|---|---|---|---|---|
| Consumption | 5 min | 10 min | 1.5 GB | No |
| Flex Consumption | 30 min | Unbounded* | 512 MB / 2 GB / 4 GB | Yes (subnet delegated to `Microsoft.App/environments`) |
| Premium | 30 min | Unbounded* | 3.5 to 14 GB | Yes |

\* "Unbounded" still has a 60-minute grace period on scale-in and 10 minutes on
platform updates. A run can be cut off, so every run must be safe to retry.
Flex Consumption: app start must finish in 30 seconds (not configurable).
The `formulas` import alone is heavy; this needs measuring.

## 11. Typing (strict mypy)

None of `formulas`, `openpyxl`, `smbprotocol`, `pycel`, or `xlcalculator`
ships type information (`py.typed`). A `types-openpyxl` stub package exists.
Plan: keep every third-party import inside an adapter module. The ports
and the core stay strictly typed. Only the adapter modules get a narrow mypy
override for untyped imports.

---

## 12. Stress and performance findings (2026-12-19, verified by running it)

Measured by `tools/stress/stress_test.py` with the tool in its own process,
4,096 megabytes of address space, 2 cores and a 30-minute timeout. Full table in
the README.

- **Loading.** `ExcelModel().loads()` compiles every cell of every sheet: 20,000
  rows and 200 lookups took 117 seconds to calculate and 848 megabytes. Starting
  from the root's formula cells with `from_ranges` (documented in the package
  README) and loading a range of constants as one block brought that to 3 seconds
  and 215 megabytes.
- **Spelling of names.** The engine remembers loaded names by their spelling. Start
  names must look like `'[workbook-1.xlsx]SHEET'!A1` with `ExcelModel.basedir` set
  to the folder; with the full path, cells were compiled twice (22,500 compilations
  for 15,000 cells).
- **Function table cache.** `formulas.functions.get_functions` is wrapped in
  `functools.lru_cache`. A replacement placed in a submodule's `FUNCTIONS` table is
  ignored if the table was built earlier in the process, and the first
  replacement stays in use afterwards. `_engine_corrections` clears the cache on
  entry and exit. Before the fix, one run of the loading comparison slowed to a
  stall at 1.7 gigabytes.
- **Per-call range preparation.** MATCH, VLOOKUP, HLOOKUP and the SUMIFS family
  re-prepared the whole range on every call (type of every cell, lower-cased copy,
  empty-cell replacement, one Python call per cell for a condition). Preparing each
  range once per calculation, and testing a condition once per distinct value,
  took the 120,000-row lookup case from 225 to 89 seconds.
- **Memory per formula.** About 37 kilobytes in the engine's graph, whatever the
  formula: each formula compiles to its own dispatcher (about 29 kilobytes) plus
  its node in the workbook's graph. Releasing the engine's cell and workbook objects
  after loading freed nothing measurable. Ceiling at 4,096 megabytes without sharing: about 80,000
  formulas.
- **Sharing compiled formulas.** Formulas of the same shape (openpyxl's
  `Translator` gives the same text when both are moved to the far corner of the
  sheet, XFD1048576) compile to the same graph except for their input names. The
  engine orders a compiled formula's inputs by name, not by position, so inputs
  are matched through the order of the references in the formula text (the
  engine's parser returns its tokens in order). Two traps found by tests: the
  engine works out `ROW()` and `COLUMN()` while compiling and stores the answer
  inside the graph (`D1` gave 904, row 9's answer), so graphs are shared only when
  every value stored at compile time is the same; and `LET` parameter names parse
  as references with no name, which stopped a whole workbook from loading until
  such formulas were left unshared. With sharing: about 16 kilobytes per filled-down
  formula; 100,000 formulas at 1,752 megabytes and 200,000 at 3,386 megabytes.
- **Memory per data cell.** About 850 megabytes per million filled cells (the
  engine reads each workbook whole with openpyxl). Files unpack to about 10 times
  their size; 157 unpacked megabytes peaked at 3,150 megabytes, 261 ran out.
- **Running out of memory.** `MemoryError` inside the engine is caught; the model
  is released (the exception is raised outside the handler so no frame keeps it)
  and the formulas are left untouched. One process serving 25 requests stayed at
  about 150 megabytes.
- **Flex Consumption concurrency (Microsoft: *Concurrency in Azure Functions*).**
  HTTP triggers in Python apps default to one request per instance at every
  instance size. Queue triggers default to `batchSize` 16; set it to 1.

## Not yet verified (must be checked before relying on it)

1. INDEX/MATCH referencing a **closed** source workbook returns correct values
   in desktop Excel. Needs a real Excel test; Microsoft's list does not name them.
2. Whether Excel, when it updates links from a closed file, re-reads the source
   file's `<v>` values even if the source has `fullCalcOnLoad="1"` set. We expect
   it to, but there is no Microsoft documentation for this specific case. Test
   with desktop Excel.
3. SUMIFS / COUNTIFS accuracy: only one Excel-saved sample cell so far.
4. Circular-reference solving versus Excel's iterative calculation settings.
5. Memory and time on large workbooks: measured, see section 12. Not yet measured
   on a real Flex Consumption instance; the stress harness only imitates its limits.
6. Amazon FSx specifics (authentication mode, signing and encryption
   requirements) were not checked against Amazon's documentation yet.
