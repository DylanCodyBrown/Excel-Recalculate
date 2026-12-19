"""Tests for recalculate_workbook.py.

Expected values are worked out independently in each test (plain Python), never
by asking the engine, so a wrong calculation order shows up as a wrong value.
"""

from __future__ import annotations

import os
import random
import re
import zipfile
from collections.abc import Callable
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName as OpenpyxlDefinedName
from openpyxl.worksheet.formula import ArrayFormula

import recalculate_workbook as subject

WorkbookBuilder = Callable[[Workbook], None]


# ---------------------------------------------------------------- helpers


def build_workbook(folder: Path, fill: WorkbookBuilder, name: str = "input.xlsx") -> Path:
    workbook = Workbook()
    fill(workbook)
    path = folder / name
    workbook.save(path)
    return path


def recalculate(input_path: Path) -> tuple[Path, subject.RecalculationReport]:
    output_path = input_path.with_name(f"calculated-{input_path.name}")
    report = subject.build_default_recalculator().recalculate(input_path, output_path)
    return output_path, report


def cached_values(path: Path, sheet_name: str) -> dict[str, object]:
    workbook = load_workbook(path, data_only=True)
    return {cell.coordinate: cell.value for row in workbook[sheet_name].iter_rows() for cell in row if cell.value is not None}


def formulas_of(path: Path) -> dict[str, object]:
    workbook = load_workbook(path)
    return {f"{sheet.title}!{cell.coordinate}": cell.value for sheet in workbook.worksheets for row in sheet.iter_rows() for cell in row}


def archive_entries(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def sheet_xml(path: Path, part: str = "xl/worksheets/sheet1.xml") -> str:
    return archive_entries(path)[part].decode("utf-8")


def cell_xml(path: Path, coordinate: str, part: str = "xl/worksheets/sheet1.xml") -> str:
    match = re.search(rf'<c r="{coordinate}"[^>]*?(?:/>|>.*?</c>)', sheet_xml(path, part), re.DOTALL)
    assert match is not None, coordinate
    return match.group(0)


def unsupported_reasons(report: subject.RecalculationReport) -> dict[str, set[subject.UnsupportedReason]]:
    return {item.cell.address.coordinate: set(item.reasons) for item in report.unsupported_formulas}


def rewrite_part(path: Path, part: str, rewrite: Callable[[str], str]) -> None:
    entries = archive_entries(path)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in entries.items():
            archive.writestr(name, rewrite(content.decode("utf-8")).encode("utf-8") if name == part else content)


# ---------------------------------------------------------------- calculation order


def test_formulas_that_refer_forward_and_backward_get_correct_values(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        sheet["A1"] = "=A2*10"  # depends on a cell further down
        sheet["A2"] = "=A3+1"
        sheet["A3"] = "=B1"  # depends on a cell to the right
        sheet["B1"] = 4

    output, report = recalculate(build_workbook(tmp_path, fill))

    assert report.status is subject.RecalculationStatus.COMPLETE
    assert cached_values(output, "Sheet") == {"A1": 50, "A2": 5, "A3": 4, "B1": 4}


def test_chain_that_crosses_sheets_back_and_forth_is_calculated_in_dependency_order(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        first = workbook.active
        assert first is not None
        first.title = "First"
        second = workbook.create_sheet("Second")
        first["A1"] = "=Second!A1*2"
        second["A1"] = "=First!B1+1"
        first["B1"] = "=Second!B1-3"
        second["B1"] = 10

    output, _ = recalculate(build_workbook(tmp_path, fill))

    assert cached_values(output, "First") == {"A1": 16, "B1": 7}
    assert cached_values(output, "Second") == {"A1": 8, "B1": 10}


def test_long_chain_in_shuffled_positions_across_three_sheets(tmp_path: Path) -> None:
    chain_length = 300
    sheets = ("Alpha", "Beta", "Gamma")
    shuffle = random.Random(20261219)
    slots = [(sheet, f"{column}{row}") for sheet in sheets for column in "ABCDE" for row in range(1, 21)]
    positions = shuffle.sample(slots, chain_length)
    expected: dict[tuple[str, str], int] = {}

    def fill(workbook: Workbook) -> None:
        default = workbook.active
        assert default is not None
        workbook.remove(default)
        for sheet_name in sheets:
            workbook.create_sheet(sheet_name)
        first_sheet, first_coordinate = positions[0]
        workbook[first_sheet][first_coordinate] = 1
        expected[positions[0]] = 1
        for step in range(1, chain_length):
            sheet_name, coordinate = positions[step]
            previous_sheet, previous_coordinate = positions[step - 1]
            workbook[sheet_name][coordinate] = f"='{previous_sheet}'!{previous_coordinate}+{step}"
            expected[positions[step]] = expected[positions[step - 1]] + step

    output, report = recalculate(build_workbook(tmp_path, fill))

    assert report.written_cell_count == chain_length - 1
    actual = {(sheet, coordinate): value for sheet in sheets for coordinate, value in cached_values(output, sheet).items() if value is not None}
    assert actual == expected


def test_aggregates_over_formula_cells_wait_for_those_cells(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        summary = workbook.active
        assert summary is not None
        summary.title = "Summary"
        data = workbook.create_sheet("Data")
        data.append(["Region", "Amount", "Doubled"])
        rows = [("West", 5), ("East", 7), ("West", 11)]
        for index, (region, amount) in enumerate(rows, start=2):
            data[f"A{index}"] = region
            data[f"B{index}"] = amount
            data[f"C{index}"] = f"=B{index}*2"
        summary["A1"] = '=SUMIFS(Data!C2:C4,Data!A2:A4,"West")'
        summary["A2"] = '=INDEX(Data!C2:C4,MATCH("East",Data!A2:A4,0))'
        summary["A3"] = '=COUNTIFS(Data!A2:A4,"West",Data!C2:C4,">20")'
        summary["A4"] = "=SUMPRODUCT((Data!A2:A4=\"West\")*1)"

    output, report = recalculate(build_workbook(tmp_path, fill))

    assert report.status is subject.RecalculationStatus.COMPLETE
    assert cached_values(output, "Summary") == {"A1": 32, "A2": 14, "A3": 1, "A4": 2}


def test_defined_name_pointing_at_a_formula_cell(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        sheet["A1"] = "=Rate*100"
        sheet["B1"] = "=B2/4"
        sheet["B2"] = 2
        workbook.defined_names["Rate"] = OpenpyxlDefinedName("Rate", attr_text="Sheet!$B$1")

    output, _ = recalculate(build_workbook(tmp_path, fill))

    assert cached_values(output, "Sheet")["A1"] == 50


# ---------------------------------------------------------------- value types and writing


def test_each_result_type_is_stored_with_the_right_cell_type(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        sheet["A1"] = "=1.5*2"
        sheet["A2"] = '="a"&"b"'
        sheet["A3"] = "=1>0"
        sheet["A4"] = "=1/0"
        sheet["A5"] = "=Z99"

    output, _ = recalculate(build_workbook(tmp_path, fill))

    assert cell_xml(output, "A1") == "<c r=\"A1\"><f>1.5*2</f><v>3</v></c>"
    assert cell_xml(output, "A2") == '<c r="A2" t="str"><f>"a"&amp;"b"</f><v>ab</v></c>'
    assert cell_xml(output, "A3") == '<c r="A3" t="b"><f>1&gt;0</f><v>1</v></c>'
    assert cell_xml(output, "A4") == '<c r="A4" t="e"><f>1/0</f><v>#DIV/0!</v></c>'
    assert cell_xml(output, "A5") == '<c r="A5"><f>Z99</f><v>0</v></c>'


def test_text_with_markup_characters_and_control_characters_is_escaped() -> None:
    stored = subject.StoredValue.of("a<b & c\r_x0041_")

    assert stored == subject.StoredValue("str", "a&lt;b &amp; c_x000D__x005F_x0041_")


def test_existing_cached_value_is_replaced_and_attributes_are_kept() -> None:
    editor = subject.SheetValueEditor({"B2": 42.0})

    edited, written = editor.edit('<x:c r="B2" s="7" t="str"><x:f>A1*2</x:f><x:v>stale</x:v></x:c><x:c r="B3"/>')

    assert edited == '<x:c r="B2" s="7"><x:f>A1*2</x:f><x:v>42</x:v></x:c><x:c r="B3"/>'
    assert written == frozenset({"B2"})


def test_shared_formula_children_get_values_and_keep_their_formula_elements(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        for row in (1, 2, 3):
            sheet[f"A{row}"] = row
            sheet[f"B{row}"] = f"=A{row}*10"

    path = build_workbook(tmp_path, fill)

    def make_shared(text: str) -> str:
        text = text.replace("<f>A1*10</f>", '<f t="shared" ref="B1:B3" si="0">A1*10</f>')
        return text.replace("<f>A2*10</f>", '<f t="shared" si="0"/>').replace("<f>A3*10</f>", '<f t="shared" si="0"/>')

    rewrite_part(path, "xl/worksheets/sheet1.xml", make_shared)
    output, _ = recalculate(path)

    assert cell_xml(output, "B2") == '<c r="B2"><f t="shared" si="0"/><v>20</v></c>'
    assert cell_xml(output, "B3") == '<c r="B3"><f t="shared" si="0"/><v>30</v></c>'


def test_array_formula_writes_every_cell_of_its_range(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        for row in (1, 2, 3):
            sheet[f"A{row}"] = row
        sheet["B1"] = ArrayFormula("B1:B3", "=A1:A3*2")

    path = build_workbook(tmp_path, fill)
    add_member_cells = re.compile(r'(<c r="A([23])"[^>]*>.*?</c>)', re.DOTALL)
    rewrite_part(path, "xl/worksheets/sheet1.xml", lambda text: add_member_cells.sub(r'\1<c r="B\2"/>', text))
    output, _ = recalculate(path)

    assert cached_values(output, "Sheet") == {"A1": 1, "A2": 2, "A3": 3, "B1": 2, "B2": 4, "B3": 6}


def test_full_calculation_on_load_is_added_when_missing() -> None:
    workbook = '<workbook xmlns="x"><sheets/><definedNames/><extLst/></workbook>'

    assert subject.request_full_calculation_on_load(workbook) == '<workbook xmlns="x"><sheets/><definedNames/><calcPr fullCalcOnLoad="1"/><extLst/></workbook>'


def test_full_calculation_on_load_keeps_other_calculation_properties() -> None:
    workbook = '<workbook><calcPr calcId="191029" fullCalcOnLoad="0" iterate="1"/></workbook>'

    assert subject.request_full_calculation_on_load(workbook) == '<workbook><calcPr calcId="191029" iterate="1" fullCalcOnLoad="1"/></workbook>'


def test_only_the_changed_sheet_and_workbook_parts_differ_and_formulas_are_identical(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        sheet["A1"] = 3
        sheet["A2"] = "=A1*A1"
        workbook.create_sheet("Untouched")["A1"] = "plain text"

    path = build_workbook(tmp_path, fill)
    output, _ = recalculate(path)
    before, after = archive_entries(path), archive_entries(output)

    assert list(before) == list(after)
    changed = {name for name in before if before[name] != after[name]}
    assert changed == {"xl/worksheets/sheet1.xml", "xl/workbook.xml"}
    formula_elements = re.compile(r"<f[\s>].*?</f>|<f[^>]*/>", re.DOTALL)
    assert formula_elements.findall(sheet_xml(path)) == formula_elements.findall(sheet_xml(output))


def test_running_twice_gives_identical_bytes(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        sheet["A1"] = 2
        sheet["A2"] = '=IF(A1>1,"big","small")'

    first_output, _ = recalculate(build_workbook(tmp_path, fill))
    second_output = tmp_path / "second.xlsx"
    subject.build_default_recalculator().recalculate(first_output, second_output)

    assert first_output.read_bytes() == second_output.read_bytes()


# ---------------------------------------------------------------- never write a guess


def test_unverified_function_and_everything_depending_on_it_are_left_untouched(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        sheet["A1"] = 5
        sheet["B1"] = "=OFFSET(A1,0,0)"
        sheet["C1"] = "=B1+1"
        sheet["D1"] = "=SUM(C1:C2)"
        sheet["E1"] = "=A1+1"

    output, report = recalculate(build_workbook(tmp_path, fill))

    reasons = unsupported_reasons(report)
    assert reasons["B1"] == {subject.UnsupportedReason.UNVERIFIED_FUNCTION}
    assert reasons["C1"] == {subject.UnsupportedReason.DEPENDS_ON_UNSUPPORTED_CELL}
    assert reasons["D1"] == {subject.UnsupportedReason.DEPENDS_ON_UNSUPPORTED_CELL}
    assert report.status is subject.RecalculationStatus.PARTIAL
    values = cached_values(output, "Sheet")
    assert (values.get("B1"), values.get("C1"), values.get("D1"), values["E1"]) == (None, None, None, 6)


def test_double_negation_is_reported_because_the_engine_gets_it_wrong(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        sheet["A1"] = 1
        sheet["B1"] = "=SUMPRODUCT(--(A1:A3>0))"

    output, report = recalculate(build_workbook(tmp_path, fill))

    assert unsupported_reasons(report)["B1"] == {subject.UnsupportedReason.DOUBLE_NEGATION}
    assert "B1" not in cached_values(output, "Sheet")


def test_undefined_and_sheet_scoped_names_are_reported(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        sheet["A1"] = 2
        sheet["B1"] = "=Missing*2"
        sheet["B2"] = "=Local*2"
        sheet.defined_names["Local"] = OpenpyxlDefinedName("Local", attr_text="Sheet!$A$1")

    _, report = recalculate(build_workbook(tmp_path, fill))

    reasons = unsupported_reasons(report)
    assert subject.UnsupportedReason.UNDEFINED_NAME in reasons["B1"]
    assert subject.UnsupportedReason.SHEET_SCOPED_NAME in reasons["B2"]


def test_formula_text_analysis_finds_links_tables_and_functions() -> None:
    linked = subject.analyze_formula_text("=[1]Sheet1!A1+'[Book.xlsx]Data'!B2")
    table = subject.analyze_formula_text("=SUM(Sales[Amount])")
    plain = subject.analyze_formula_text('=_xlfn.XLOOKUP(A1,"SUM(1)",B$1:B9)+\'My Sheet\'!$C$3+TRUE')

    assert linked.refers_to_external_workbook
    assert table.uses_excel_table_reference and not table.refers_to_external_workbook
    assert plain.function_names == frozenset({"XLOOKUP"})
    assert plain.names_used == frozenset()
    assert not plain.uses_excel_table_reference and not plain.refers_to_external_workbook


def test_column_and_mixed_references_are_not_mistaken_for_names() -> None:
    findings = subject.analyze_formula_text("=SUM(A:A)+B$2+$C3+IFERROR(#N/A,0)+Sheet1:Sheet3!D4")

    assert findings.names_used == frozenset()


# ---------------------------------------------------------------- saving


def test_failed_save_leaves_the_original_file_and_no_temporary_file(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    target = tmp_path / "book.xlsx"
    target.write_bytes(b"original")

    def refuse(source: str, destination: str) -> None:
        raise OSError("disk full")

    monkeypatch.setattr(os, "replace", refuse)
    with pytest.raises(OSError):
        subject.save_atomically(target, b"new content")

    assert target.read_bytes() == b"original"
    assert [path.name for path in tmp_path.iterdir()] == ["book.xlsx"]


def test_output_can_overwrite_the_input(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        sheet["A1"] = "=6*7"

    path = build_workbook(tmp_path, fill)
    subject.build_default_recalculator().recalculate(path, path)

    assert cached_values(path, "Sheet")["A1"] == 42
    assert formulas_of(path)["Sheet!A1"] == "=6*7"


def test_output_opens_with_openpyxl_and_keeps_formulas(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        sheet["A1"] = 10
        sheet["A2"] = "=ROUND(A1/3,2)"

    output, _ = recalculate(build_workbook(tmp_path, fill))

    assert formulas_of(output)["Sheet!A2"] == "=ROUND(A1/3,2)"
    assert cached_values(output, "Sheet")["A2"] == 3.33
    load_workbook(BytesIO(output.read_bytes()))  # the archive is valid
