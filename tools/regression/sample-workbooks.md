# Precalculated sample workbooks

These are workbooks whose cached values were calculated and saved by a real
spreadsheet application, so they can serve as expected answers. They are **not
committed** to this repository. Fetch them with
`tools/regression/fetch_sample_workbooks.sh` into a folder outside the repository.

| Project | License | Pinned commit | Workbooks | Saved by |
|---|---|---|---|---|
| [bradbase/xlcalculator](https://github.com/bradbase/xlcalculator) `tests/resources`, `examples` | MIT | `0a187c97f0175bdee854d47d161a61c7cb0bd699` | 66 | Mostly Microsoft Excel; 8 by LibreOffice 6.4 |
| [dgorissen/pycel](https://github.com/dgorissen/pycel) `tests/fixtures`, `example` | General Public License version 3 | `45c0ce9839767f474626966744760c3980179d95` | 14 | Microsoft Excel |
| [vinci1it2000/formulas](https://github.com/vinci1it2000/formulas) `test/test_files` | European Union Public Licence 1.1 | `0b14f8f61fcc42b3a3d9ec97ce36e87337e3498f` | 5 | Microsoft Excel for Mac |

Totals across 85 files: 23,648 formula cells, of which 23,564 have cached values;
15,383 shared-formula cells; 2,085 legacy array-formula cells; 476 distinct functions.

Files of particular interest:

- `pycel/tests/fixtures/lookup.xlsx`: INDEX, MATCH, VLOOKUP, HLOOKUP, LOOKUP, OFFSET, INDIRECT (596 formulas).
- `pycel/tests/fixtures/excelcompiler.xlsx`: Excel table, external link, defined names.
- `formulas/test/test_files/test.xlsx`: 14,974 formulas, external links, 16 defined names (stress test).
- `formulas/test/test_files/circular.xlsx`, `pycel/tests/fixtures/circular.xlsx`: circular references.
- `xlcalculator/tests/resources/SUMIFS.xlsx`: only one SUMIFS cell. **Your own Excel-saved workbooks are needed to cover SUMIFS properly.**

Gap: none of these is shaped like your automations (data tables on back sheets
feeding INDEX/MATCH and SUMIFS). One or two of your files, calculated and saved
in desktop Excel, would close that gap.
