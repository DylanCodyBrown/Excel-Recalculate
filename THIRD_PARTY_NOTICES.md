# Third-party notices

## SwissArmyBench (duckpq)

`duckpq.py` is copied unchanged from SwissArmyBench, `src/duckpq.py` (version 1.1.1),
at commit 1057c5f5e9b18b024ad0c607a70deebcb52a24a8. `convert_power_query_to_trino.py`
is a port of the same file that writes Trino SQL instead of DuckDB SQL. Both are
used under this license:

```
MIT License

Copyright (c) 2026 Dylan Brown

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

## SwissArmyBench (workbook_queries)

The Power Query section splitter in `extract_power_query.py` (`queries_of_section`,
`statement_spans` and their helpers) is a port of `split` in SwissArmyBench,
`src/workbook_queries.py`, at commit 1057c5f5e9b18b024ad0c607a70deebcb52a24a8,
used under the MIT License shown above.

## pbixray

`extract_power_query.py` reads the compressed data model of newer Power BI files with
pbixray 0.15.5 (https://github.com/Hugoberry/pbixray), installed as a dependency, not
copied. It is used under this license:

```
MIT License

Copyright (c) 2024 Igor Cotruta

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```
