# Excel-Recalculate

`recalculate_workbook.py` calculates every formula in an Excel workbook and stores
the results as cached values, so programs that read the file without recalculating
(previews, search, scripts, and other workbooks linked to it) see real values. It
uses no Excel, no Microsoft Graph and no desktop application.

Why it is needed: saving a workbook with openpyxl removes the cached value of
every formula in it, including formulas the script never touched (see
[docs/research-findings.md](docs/research-findings.md), section 1).

## Use

```bash
pip install -r requirements.txt
python recalculate_workbook.py INPUT.xlsx OUTPUT.xlsx --report report.json
```

`OUTPUT` may be the same path as `INPUT`. The file is replaced atomically: you get
either the old file or the new one, never a half-written one. Running it again on
its own output gives identical bytes.

Example output:

```
partial: wrote 7 cached values for 9 formulas
  left untouched 'Summary'!B7: uses -- (the engine does not convert TRUE/FALSE to 1/0 there)
  left untouched 'Summary'!B8: uses a function not verified against Excel [OFFSET]
```

## What it changes and what it never changes

Changed:
- the cached value (`<v>`) and value type (`t`) of each formula cell it could calculate reliably,
- `fullCalcOnLoad="1"` in the workbook's calculation properties, so Excel still recalculates on open.

Never changed: formulas (including shared and array formulas), styles, charts,
pivot tables, drawings, names, external link parts, the calculation chain, and every
other part of the file. Parts are copied with identical content.

## How calculation order is handled

The tool does not invent an order. The `formulas` engine builds a dependency graph
from cell references and evaluates a cell only after everything it depends on,
which is how Excel works (Microsoft: *Excel Recalculation*). Tests cover forward and
backward references, chains that cross sheets back and forth, a 300-step chain in
shuffled positions over three sheets, aggregates over formula cells, and names that
point at formula cells. Expected values in those tests are computed independently.

## Never a guess

A formula is left untouched (and listed in the report) when it:

| Reason | Why |
|---|---|
| uses a function not on the verified list | 386 functions matched desktop Excel on 23,240 sample cells; others (LOOKUP, OFFSET, INDIRECT, TEXT, YEARFRAC, ...) gave wrong answers or have too little evidence |
| uses `--` | the engine returns TRUE where Excel returns 1, so `SUMPRODUCT(--(...))` comes out wrong. Write `(condition)*1` instead |
| refers to another workbook | not calculated yet (see backlog) |
| uses an Excel table reference (`Table1[Col]`) | the engine cannot parse it |
| uses a name scoped to one sheet, or an undefined name | the engine ignores or mis-handles these |
| is a what-if data table, or the workbook uses the 1904 date system | not supported by the engine |
| depends on any of the above, directly or through other cells | its value would be computed from a wrong input |
| the engine produced no result (for example a circular reference) | nothing reliable to write |

The report's `status` is `complete` when every formula was written, otherwise `partial`.

## Measured results

The shipped tool was run on 69 workbooks saved by desktop Excel after their cached
values were removed: **17,164 values written, 0 different from Excel's**, 6,384
formulas left untouched and reported. A 15,000-formula workbook took 42 seconds.
The verified list came from the same samples, so this run proves the ordering,
dependency exclusion and writing; an independent check on your own workbook shape
(one file saved by desktop Excel) is the next step.

## Limits worth knowing

- `NOW`, `TODAY`, `RAND` and similar volatile functions are not written: there is
  no fixed answer to verify, and the server clock is not the reader's clock.
- Excel returns `#VALUE!` for SUMIF, SUMIFS, COUNTIF, COUNTIFS, COUNTBLANK, OFFSET,
  INDIRECT and the D-functions in a *linked* workbook while the source file is closed.
  That is Excel's documented behavior and this tool cannot change it. Put those
  functions in the source workbook and point linked workbooks at the result cells.

## Development

```bash
pip install -r requirements-development.txt
mypy                 # strict mode
pytest
# Regenerate the verified function list from Excel-saved samples:
tools/regression/fetch_sample_workbooks.sh /tmp/samples
python tools/regression/compare_with_excel.py /tmp/samples results.json
```

Design notes, decisions and the full research are in [docs/](docs/).
