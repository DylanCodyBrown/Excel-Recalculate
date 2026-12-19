"""Refresh the connected tables of an Excel-saved workbook with stand-in rows, and check what changed.

    python -I tools/regression/check_power_bi_sample.py WORKBOOK.xlsx

Used with Excel-saved samples such as ExcelDAX.xlsx from Packt's Microsoft Power
BI Cookbook (MIT license, Chapter13/3-Access_and_Analyze_Power_BI_Datasets_from_Excel).
For each table, three refreshes are tried: the same number of rows, more rows,
and fewer. Each must leave every part parsable, change only the sheet, the table
and the workbook part, keep the table, its filter and its hidden name in step,
and leave a workbook the calculator still reads.
"""

from __future__ import annotations

import sys
import tempfile
import zipfile
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
import recalculate_workbook as calculator
import refresh_power_bi_tables as subject


class StandInModels:
    def __init__(self, row_count: int, column_names: tuple[str, ...]) -> None:
        self._row_count = row_count
        self._column_names = column_names

    def run(self, model_id: str, query: str) -> subject.QueryResult:
        rows = tuple(tuple(f"row {row}" if index == 0 else row * 10.5 for index in range(len(self._column_names))) for row in range(1, self._row_count + 1))
        return subject.QueryResult(self._column_names, rows)


def parts_of(workbook: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(BytesIO(workbook)) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def check(path: Path, table: subject.ConnectedTable, row_count: int) -> list[str]:
    before = path.read_bytes()
    outcome = subject.TableRefresher(StandInModels(row_count, table.column_names)).refresh(before)
    problems = [f"{item.table_name}: {item.status.value} ({item.reason})" for item in outcome.tables if item.status is not subject.RefreshStatus.REFRESHED]
    old, new = parts_of(before), parts_of(outcome.workbook)
    changed = sorted(name for name in new if new[name] != old.get(name))
    expected = {table.sheet_part, table.table_part, "xl/workbook.xml"}
    if set(changed) - expected:
        problems.append(f"parts changed that should not: {sorted(set(changed) - expected)}")
    for name, content in new.items():
        if name.endswith((".xml", ".rels")):
            try:
                ElementTree.fromstring(content)
            except ElementTree.ParseError as error:
                problems.append(f"{name} no longer parses: {error}")
    refreshed = next(found for found in subject.find_connected_tables(outcome.workbook) if found.table_part == table.table_part)
    expected_last = refreshed.header_row + max(row_count, 1)
    if refreshed.last_row != expected_last:
        problems.append(f"table ends at row {refreshed.last_row}, expected {expected_last}")
    name_text = new["xl/workbook.xml"].decode()
    if f"${expected_last}</definedName>" not in name_text:
        problems.append("the hidden name was not resized")
    problems.extend(calculation_problems(outcome.workbook, path.suffix))
    print(f"  {row_count:3} rows: changed {changed}; left for Excel: {len(outcome.left_for_excel)}; {'OK' if not problems else problems}")
    return problems


def calculation_problems(workbook: bytes, suffix: str) -> list[str]:
    with tempfile.TemporaryDirectory() as folder:
        source = Path(folder) / f"refreshed{suffix}"
        source.write_bytes(workbook)
        report = calculator.build_default_recalculator().recalculate(source, Path(folder) / f"calculated{suffix}")
    return [] if report.formula_count >= 0 else ["the calculator could not read the refreshed workbook"]


def main() -> int:
    path = Path(sys.argv[1])
    tables = subject.find_connected_tables(path.read_bytes())
    print(f"{path.name}: {len(tables)} connected tables; left for Excel: {subject.objects_left_for_excel(path.read_bytes())}")
    problems: list[str] = []
    for table in tables:
        print(f"{table.sheet_name}!{table.reference} {table.table_name} model {table.model_id[:8]}... columns {table.column_names}")
        print(f"  query: {table.query[:90]!r}")
        current = table.last_row - table.header_row
        for row_count in (current, current + 12, 3):
            problems.extend(check(path, table, row_count))
    return 1 if problems or not tables else 0


if __name__ == "__main__":
    sys.exit(main())
