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

Options:

| Option | Meaning |
|---|---|
| `--report FILE` | also write the report as JSON |
| `--search-folder FOLDER` | where to look for linked workbooks by file name when the stored location does not exist (repeatable) |
| `--save-linked-workbooks` | also recalculate and save each linked workbook in place, far end of the chain first |
| `--maximum-linked-workbooks N` | stop following links after N workbooks (default 50) |
| `--maximum-unpacked-megabytes N` | refuse workbooks (with their linked workbooks) that unpack to more than N megabytes (default 200, sized for 4,096 megabytes of memory) |

Exit codes: 0 done (some formulas may be left untouched, see the report), 2 the
workbook cannot be read or is over the size limit (nothing written), 3 out of
memory outside the calculation (nothing written).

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
- the copy of linked values that the workbook keeps for each linked workbook (only cells already in that copy),
- `fullCalcOnLoad="1"` in the workbook's calculation properties, so Excel still recalculates on open,
- a hidden sheet, `_CalculationLog`, always last, listing every formula left untouched
  and why, plus the linked workbooks found. It is replaced on every run.

Never changed: formulas (including shared and array formulas), styles, charts,
pivot tables, drawings, names, the calculation chain, the input file and any linked
workbook (unless `--save-linked-workbooks`), and every other part of the file.
Parts are copied with identical content.

## Linked workbooks

Formulas like `=[1]Prices!B4` are calculated from the linked workbook itself, not
from the stale copy. The tool follows links to the far end of the chain, then
calculates back toward the workbook you gave it. Each linked file is read, but only
the cells and ranges that formulas actually reach are compiled and calculated. A link that cannot be
found, a cycle of links, or a chain longer than the maximum leaves the formulas that
depend on it untouched, with the reason in the log.

## How calculation order is handled

The tool does not invent an order. The `formulas` engine builds a dependency graph
from cell references and evaluates a cell only after everything it depends on,
which is how Excel works (Microsoft: *Excel Recalculation*). Tests cover forward and
backward references, chains that cross sheets back and forth, a 300-step chain in
shuffled positions over three sheets, aggregates over formula cells, and names that
point at formula cells. Expected values in those tests are computed independently.

Formulas filled down a column share one compiled graph. `=A9*10+A10` in B9 and
`=A10*10+A11` in B10 have the same shape: openpyxl's formula translator moves
both to the same text. The second formula runs on the first one's graph with its
own inputs, matched reference by reference. A formula keeps its own graph when
the match is not one to one (`=A2+$A$3` in row 3 names one cell twice), when it
is an array formula, when it uses `LET`, or when the engine worked something out
from its position while compiling (`ROW()`, `COLUMN()`, implicit intersection).

## Never a guess

A formula is left untouched (and listed in the report) when it:

| Reason | Why |
|---|---|
| uses a function not on the trusted list | 386 functions matched desktop Excel on 23,240 sample cells; 378 are trusted, after FACTDOUBLE and LCM failed stress tests and six base conversions (BIN2HEX, BIN2OCT, HEX2BIN, HEX2OCT, OCT2BIN, OCT2HEX) went wrong under numpy 2. Others (LOOKUP, OFFSET, INDIRECT, TEXT, YEARFRAC, ...) gave wrong answers or have too little evidence |
| uses `--` | the engine returns TRUE where Excel returns 1, so `SUMPRODUCT(--(...))` comes out wrong. Write `(condition)*1` instead |
| refers to a linked workbook that was not found, or to an untouched cell in one | no reliable input |
| uses an Excel table reference that cannot be translated exactly (an unknown table or column, `#This Row` outside the data rows, a reference beside `:`) | table references are translated to cell ranges first; the ones that cannot be translated exactly are left alone |
| uses a name scoped to one sheet, or an undefined name | the engine ignores or mis-handles these |
| is a what-if data table, or the workbook uses the 1904 date system | not supported by the engine |
| depends on any of the above, directly or through other cells | its value would be computed from a wrong input |
| the engine produced no result (for example a circular reference) | nothing reliable to write |
| the workbook needed more memory than the process may use | the engine stopped; nothing is guessed |

The report's `status` is `complete` when every formula was written, otherwise `partial`.

## Measured results

**Correctness.** On 69 workbooks saved by desktop Excel, with their cached values
removed: **17,260 values written, 0 different from Excel's**, 6,285 formulas left
untouched and reported. The verified function list came from the same samples, so
this run proves ordering, dependency exclusion and writing; an independent check on
one of your own workbooks saved by desktop Excel is the next step.

Every speed-up is checked against the unmodified engine by differential tests on
random workbooks (`tools/stress/differential_*.py`): about 25,000 lookup and
criteria results, 34,343 formula cells of the 83 sample workbooks and 60 random
ones, and 56,160 filled-down formulas calculated with and without sharing, 0 different.

**Volume, under Flex Consumption's 4,096 megabyte instance** (run by
`tools/stress/stress_test.py`: the tool in its own process limited to 4,096
megabytes of address space and 2 cores, 30-minute timeout):

| Workbook | File | Formulas | Time | Peak memory | Result |
|---|---|---|---|---|---|
| back-sheet table of 120,000 rows; INDEX/MATCH, SUMIFS, COUNTIFS, VLOOKUP, AVERAGEIFS in front | 3.2 MB | 12,000 | 89 s | 1,086 MB | all written, 0 wrong |
| the same with whole-column references (`Data!$A:$A`) | 3.2 MB | 12,000 | 131 s | 1,163 MB | all written, 0 wrong |
| table of 360,000 rows | 9.4 MB | 18,000 | 294 s | 2,098 MB | all written, 0 wrong |
| table of 600,000 rows | 15.6 MB | 24,000 | 650 s | 3,150 MB | all written, 0 wrong |
| table of 800,000 or 1,000,000 rows | 21-26 MB | | 0.4 s | | refused: over the size limit |
| SUM and COUNT over 1,000,000 cells | 7.7 MB | 4 | 32 s | 798 MB | all written, 0 wrong |
| 80,000 small formulas | 0.9 MB | 80,000 | 167 s | 1,433 MB | all written, 0 wrong |
| 100,000 small formulas | 1.1 MB | 100,000 | 199 s | 1,752 MB | all written, 0 wrong |
| 200,000 small formulas | 2.3 MB | 200,000 | 376 s | 3,386 MB | all written, 0 wrong |
| 1,000,000 small formulas | 11.5 MB | 1,000,000 | 583 s | 3,860 MB | left untouched: not enough memory |
| chain of 20,000 formulas, each needing the one above | 0.2 MB | 19,999 | 38 s | 881 MB | all written, 0 wrong |
| chain of 100,000 formulas | 0.8 MB | 99,999 | 161 s | 1,379 MB | all written, 0 wrong |
| 5,000 defined names | 0.1 MB | 5,000 | 46 s | 469 MB | all written, 0 wrong |
| chain of 25 linked workbooks | | 1 | 13 s | 310 MB | written, 0 wrong |
| 250 sheets with odd names, circular references, extreme numbers, hostile text | | | 1-2 s | | correct or left untouched with the reason |
| corrupt, truncated, empty, legacy `.xls`, 1.2 gigabytes when unpacked | | | 0.4 s | | refused with a message, nothing written |

The two ceilings, for a 4,096 megabyte instance:
- **Formulas:** about 200,000 when they are filled down (the same formula
  copied along a column or row, as automations write them). Formulas of the
  same shape share one compiled graph, which leaves about 16 kilobytes per
  formula; each formula of a different shape still costs about 37 kilobytes,
  so about 80,000 of those fit.
- **Data:** about 600,000 rows of 5 columns (a file that unpacks to about 160
  megabytes). The size limit refuses larger files in under a second.

25 requests in a row in one process (as a Function App worker serves them) kept
memory flat at about 150 megabytes (`tools/stress/repeated_requests_test.py`).

## Power BI connected tables (`refresh_power_bi_tables.py`)

A sister script refreshes Power BI *connected tables* (the Power BI add-in's
Insert Table, or "Export with live connection") before the calculation, in the
workbook and in every workbook it links to:

```bash
python refresh_power_bi_tables.py INPUT.xlsx OUTPUT.xlsx --tenant-id TENANT --client-id APP_REGISTRATION [--managed-identity-client-id ID]
```

1. It follows the links to the far end of the chain. Each linked workbook has its
   tables refreshed, is calculated, and is **saved in place**, far end first.
2. The root workbook is refreshed and calculated into `OUTPUT.xlsx`, so lookups and
   sums on its front sheets read the fresh rows.

How a table is refreshed: the connection Excel saved holds the table's query
(Data Analysis Expressions) and the semantic model's identifier (after
`sobe_wowvirtualserver-` in the connection string). The script runs the query
through Power BI's Execute Queries endpoint and writes the rows into the table,
matching columns by name (the table's columns are named as the query names its
result columns). The table's range, its filter and its hidden `ExternalData_n`
name are resized together.

Left as it was, with the reason in the report:
- the query fails, or Power BI cuts the result off (Microsoft's documented limits
  per query: 100,000 rows or 1,000,000 values, 15 megabytes; 120 queries per minute
  per user);
- the query's columns no longer match the table's;
- the result needs more rows and a cell below the table is in use. **Nothing else
  on the sheet is moved**, unlike Excel, which inserts cells. A formula or chart
  that names a fixed range of the table (`'Sales'!B4:B21`) therefore does not grow
  with it: point such formulas at whole columns (`'Sales'!$B:$B`);
- the table has a totals row or columns the query does not fill.

Not refreshed, listed in the report for Excel to refresh when the file opens:
connected PivotTables and CUBE formulas (they need queries in Multidimensional
Expressions, which Execute Queries does not accept).

**Setting up the sign-in** (Microsoft: *Replace service principal profiles with
service principals*, the managed identity and federated credentials pattern). No
secret is stored:
1. Give the Function App a managed identity.
2. Create an app registration and add a federated credential that trusts that
   managed identity.
3. In the Power BI admin portal, turn on *Dataset Execute Queries REST API* and
   *Allow service principals to use Power BI APIs*.
4. Give the app registration Read and Build permission on each semantic model (or
   add it to the workspace).
5. Models with row-level security or single sign-on cannot be queried this way
   (Microsoft: Execute Queries limitations).

Checked against an Excel-saved connected table (`ExcelDAX.xlsx` in Packt's
*Microsoft Power BI Cookbook*, MIT license) with
`tools/regression/check_power_bi_sample.py`: refreshes of the same size, larger
and smaller change only the sheet, the table and the workbook part, and keep every
part well formed. Not yet run against a live Power BI tenant.

## Power Query scripts

All of them read the workbook's queries straight from the file, as Excel keeps them
([MS-QDEFF]); none opens Excel or Power BI Desktop.

| Script | What it does |
| --- | --- |
| `extract_power_query.py` | Prints the Power Query (M) of a workbook (`.xlsx`, `.xlsm`) or Power BI file (`.pbix`, `.pbit`), without changing it. Newer `.pbix` files keep each table's M in the compressed data model, read with pbixray. |
| `convert_power_query_to_trino.py` | Prints each query as one Trino statement, every ODBC source read as Trino. Trino is asked for each table's columns. A query that cannot be converted exactly is left out, with the reason. |
| `refresh_trino_power_query.py` | Refreshes the workbook's Power Query tables from Trino (and Power BI datasets, combined in DuckDB in process), then calculates, as `recalculate_workbook.py` does. |
| `check_workbook_compatibility.py` | Says, without changing anything, whether a workbook and the workbooks it links to can be refreshed and calculated here, and what blocks it. |

```bash
python extract_power_query.py Sales.pbix --json
python convert_power_query_to_trino.py Sales.xlsx --trino-host trino.example.com --trino-user reader
python refresh_trino_power_query.py Sales.xlsx Sales.xlsx --trino-host trino.example.com --trino-user reader
python check_workbook_compatibility.py Sales.xlsx --json
```

The Trino password, when the server asks for one, is read from the `TRINO_PASSWORD`
environment variable, never from an argument.

## Function app: the scripts as tools for agents, flows and automation

`function_app.py` serves every script as a tool, three ways, from one catalog in
`workbook_tools.py`:

| Channel | Address | Key |
| --- | --- | --- |
| Model Context Protocol (agents, Copilot Studio) | `/runtime/webhooks/mcp` (streamable HTTP) | the `mcp_extension` system key |
| HTTP, answered in the request | `POST /api/tools/{tool_name}` | a function key |
| HTTP job, for flows | `POST /api/tools/{tool_name}/jobs`, then `GET /api/jobs/{job_id}` | a function key to start; the status address needs none, its long random job id is the secret |

A function app's own code can skip HTTP altogether:
`workbook_tools.default_tools(os.environ).run("recalculate_workbook", arguments)`.

### Tools

| Tool | Arguments | Returns |
| --- | --- | --- |
| `recalculate_workbook` | `workbook_base64`, `file_name`, `linked_workbooks` | `workbook_base64`, `file_name`, `content_type`, `report` |
| `refresh_power_bi_tables` | same | same |
| `refresh_power_query_tables` | same | same |
| `refresh_and_recalculate_workbook` (Power Query, then Power BI tables) | same | same |
| `check_workbook_compatibility` | same | `ready`, `workbooks` (each finding) |
| `convert_power_query_to_trino` | `m_code`, or `file_base64` and `file_name`; `query_name` | `queries` (name, sql, columns, connection), `left_untouched` (name, reason) |
| `extract_power_query` | `file_base64`, `file_name` | `file_kind`, `section`, `queries` |

Every file goes in and comes out as base64, as Power Query and Power Automate pass
files. `linked_workbooks` is a list of `{"file_name": ..., "workbook_base64": ...}`.
Refusals say why: 400 for wrong arguments, 404 for an unknown tool, 422 for a file
that cannot be read, 503 for a missing setting. Over Model Context Protocol the same
reasons come back as `{"error": ..., "error_kind": ...}`.

### Linked workbooks

A link is matched by its file name alone: the workbooks sent with the call are staged
in a private folder for that call, and nothing is read from the server's own disk,
whatever path a link stores. A linked workbook that was not sent is asked of
`LINKED_WORKBOOK_FETCHER` in `function_app.py`, with the location exactly as the
link stores it (often `\\server\share\folder\Book.xlsx`). A file share helper plugs
in there:

```python
class FileShareFetcher:
    def fetch(self, link_target: str) -> bytes | None:
        ...  # read the file over SMB; None when it is not there

LINKED_WORKBOOK_FETCHER = FileShareFetcher()
```

Fetched workbooks' own links are fetched too, up to `MAXIMUM_LINKED_WORKBOOKS`.

### Settings

| Setting | Used for |
| --- | --- |
| `TRINO_HOST`, `TRINO_PORT` (443), `TRINO_USER`, `TRINO_HTTP_SCHEME` (https), `TRINO_PASSWORD` | Power Query ODBC sources and the converter |
| `POWER_BI_TENANT_ID`, `POWER_BI_CLIENT_ID`, `MANAGED_IDENTITY_CLIENT_ID` | Power BI, signed in with the app's managed identity |
| `DUCKDB_MEMORY_LIMIT` (1GB), `MAXIMUM_UNPACKED_MEGABYTES` (200), `MAXIMUM_LINKED_WORKBOOKS` (50) | limits |
| `JobStorage__blobServiceUri`, `JobStorage__queueServiceUri`, `JobStorage__credential=managedidentity`, `JobStorage__clientId`; or `JobStorage` as a connection string | HTTP jobs: requests and results in the `workbook-jobs` container, job ids on the `workbook-jobs` queue |

A tool whose server is not configured still runs for workbooks that do not need it;
a table that needs it is left as it was, and the report names the setting to add.
`local.settings.example.json` lists them all for running locally.

### Deploying

1. Create a Flex Consumption function app on **Python 3.13**. numpy 1.26 has no
   package for 3.13, so the app uses numpy 2; "Never a guess" lists the six functions
   that are not trusted because of it.
2. Give its managed identity *Storage Blob Data Contributor* and *Storage Queue Data
   Contributor* on the job storage account, and add a lifecycle rule that deletes
   blobs in `workbook-jobs` after a day, so results nobody fetched do not stay.
3. Publish: `func azure functionapp publish <APP_NAME>` from this folder
   (`.funcignore` leaves out tests, tools and documentation).
4. Keep calculations from sharing an instance's memory:
   `az functionapp scale config set --resource-group <GROUP> --name <APP_NAME> --trigger-type http --trigger-settings perInstanceConcurrency=1`.
   `host.json` already takes one queue message at a time.

### Custom connectors

`connector/` holds two Swagger 2.0 files, made from the catalog by
`python tools/connector_definitions.py`. Replace `your-function-app.azurewebsites.net`
with the app's host, then import each one in Power Apps (*Custom connectors*,
*Import an OpenAPI file*):

- `workbook-tools-actions.swagger.json`: one action per tool for Power Automate and
  Power Apps, signed in with a function key. Each action starts a job and answers 202
  with a `Location`; Power Automate polls it until the result comes back, so a
  workbook may take longer than the 120 seconds a flow waits for one request.
  In a flow, send `base64(body('Get_file_content'))` and save the result with
  `base64ToBinary(body('Recalculate_workbook')?['workbook_base64'])`.
- `workbook-tools-mcp.swagger.json`: the Model Context Protocol server for Copilot
  Studio agents, signed in with the `mcp_extension` system key.

### Sizes

- Base64 is one third larger than the file it carries. A flow action's message is
  limited to 100 megabytes, so a workbook up to about 75 megabytes fits.
- An agent passes the whole base64 text through its conversation, so agents suit
  small workbooks; flows and automation suit large ones.

## Running on Azure Functions (Flex Consumption)

- Use the 4,096 megabyte instance size for workbooks near the ceilings above;
  2,048 megabytes should hold roughly half (an estimate from the measurements, not
  measured; set `--maximum-unpacked-megabytes 100`).
- Run one calculation per instance. Python apps get one HTTP request per instance
  by default on Flex Consumption (Microsoft: *Concurrency in Azure Functions*). A
  queue trigger takes 16 messages at a time by default: set `batchSize` to 1 in
  `host.json`, or concurrent calculations share the instance's memory.
  Each instance also gets 272 megabytes for the host (Microsoft: *Flex Consumption plan hosting*).
- The default function timeout is 30 minutes; the slowest passing case above took 11.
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
# Volume and breakage under Flex Consumption limits (takes about an hour):
python tools/stress/stress_test.py /tmp/stress
# Speed-ups against the unmodified engine:
python tools/stress/differential_engine_test.py /tmp/differential --seed 1
python tools/stress/differential_loading_test.py /tmp/loading /tmp/samples/*.xlsx
python tools/stress/repeated_requests_test.py /tmp/repeated
```

Design notes, decisions and the full research are in [docs/](docs/).
