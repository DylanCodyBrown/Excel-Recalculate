"""Tests for recalculate_workbook.py.

Expected values are worked out independently in each test (plain Python), never
by asking the engine, so a wrong calculation order shows up as a wrong value.
"""

from __future__ import annotations

import math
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
from tools.link_parts import add_external_link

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
    editor = subject.sheet_value_editor({"B2": 42.0})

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

    assert list(after)[: len(before)] == list(before)
    changed = {name for name in before if before[name] != after[name]}
    log_parts = {"[Content_Types].xml", "xl/_rels/workbook.xml.rels"}
    assert changed == {"xl/worksheets/sheet1.xml", "xl/workbook.xml"} | log_parts
    assert list(after)[len(before):] == ["xl/worksheets/sheet3.xml"]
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

    assert linked.linked_workbook_numbers == frozenset({1})
    assert linked.refers_to_unnumbered_workbook
    assert not linked.uses_excel_table_reference
    assert table.uses_excel_table_reference and not table.linked_workbook_numbers
    assert plain.function_names == frozenset({"XLOOKUP"})
    assert plain.names_used == frozenset()
    assert not plain.uses_excel_table_reference and not plain.linked_workbook_numbers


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


# ---------------------------------------------------------------- linked workbooks

def single_sheet(name: str, cells: dict[str, str | int]) -> WorkbookBuilder:
    def fill(workbook: Workbook) -> None:
        sheet = workbook.active
        assert sheet is not None
        sheet.title = name
        for coordinate, value in cells.items():
            sheet[coordinate] = value

    return fill


def build_three_workbook_chain(folder: Path, upstream_formula: str = "=A1*2") -> Path:
    """upstream.xlsx -> middle.xlsx -> root.xlsx, each link holding a stale cached value."""
    build_workbook(folder, single_sheet("Data", {"A1": 10, "A2": upstream_formula}), "upstream.xlsx")
    middle = build_workbook(folder, single_sheet("Middle", {"B1": "=[1]Data!A2+1"}), "middle.xlsx")
    add_external_link(middle, "upstream.xlsx", ["Data"], {"Data": {"A2": "999"}})
    root = build_workbook(folder, single_sheet("Front", {"C1": "=[1]Middle!B1*10", "C2": "=C1+1"}), "root.xlsx")
    add_external_link(root, "middle.xlsx", ["Middle"], {"Middle": {"B1": "999"}})
    return root


def test_a_chain_of_linked_workbooks_is_calculated_from_its_far_end_back_to_the_root(tmp_path: Path) -> None:
    root = build_three_workbook_chain(tmp_path)

    output, report = recalculate(root)

    assert cached_values(output, "Front") == {"C1": 210, "C2": 211}
    assert report.status is subject.RecalculationStatus.COMPLETE
    assert [link.problem for link in report.linked_workbooks] == [None]


def test_the_stored_copy_of_linked_values_is_refreshed(tmp_path: Path) -> None:
    output, _ = recalculate(build_three_workbook_chain(tmp_path))

    with zipfile.ZipFile(output) as archive:
        link_part = archive.read("xl/externalLinks/externalLink1.xml").decode("utf-8")
    assert '<cell r="B1"><v>21</v></cell>' in link_part


def test_linked_workbooks_are_only_read(tmp_path: Path) -> None:
    root = build_three_workbook_chain(tmp_path)
    before = {path.name: path.read_bytes() for path in tmp_path.glob("*.xlsx")}

    recalculate(root)

    assert {name: (tmp_path / name).read_bytes() for name in before} == before


def test_a_link_that_cannot_be_found_leaves_only_its_formulas_untouched(tmp_path: Path) -> None:
    root = build_workbook(tmp_path, single_sheet("Front", {"A1": 5, "B1": "=[1]Gone!A1", "B2": "=A1*2"}), "root.xlsx")
    add_external_link(root, "nowhere.xlsx", ["Gone"], {"Gone": {"A1": "7"}})

    output, report = recalculate(root)

    assert cached_values(output, "Front") == {"A1": 5, "B2": 10}
    assert unsupported_reasons(report)["B1"] == {subject.UnsupportedReason.EXTERNAL_WORKBOOK_REFERENCE}
    assert report.linked_workbooks[0].problem == "file not found"


def test_an_unverified_function_upstream_keeps_dependent_root_cells_untouched(tmp_path: Path) -> None:
    root = build_three_workbook_chain(tmp_path, upstream_formula="=OFFSET(A1,0,0)*2")

    output, report = recalculate(root)

    assert "C1" not in cached_values(output, "Front")
    assert subject.UnsupportedReason.DEPENDS_ON_UNSUPPORTED_LINKED_CELL in unsupported_reasons(report)["C1"]
    assert subject.UnsupportedReason.DEPENDS_ON_UNSUPPORTED_LINKED_CELL in unsupported_reasons(report)["C2"]
    assert any("upstream.xlsx" in item.offending_names for item in report.unsupported_formulas)


def test_a_windows_location_is_found_by_file_name_next_to_the_linking_workbook(tmp_path: Path) -> None:
    build_workbook(tmp_path, single_sheet("Data", {"A1": 4}), "source.xlsx")
    root = build_workbook(tmp_path, single_sheet("Front", {"B1": "=[1]Data!A1*3"}), "root.xlsx")
    add_external_link(root, "file:///C:\\Users\\someone\\Reports%20Folder\\source.xlsx", ["Data"])

    output, _ = recalculate(root)

    assert cached_values(output, "Front") == {"B1": 12}


def test_a_search_folder_finds_a_workbook_that_moved(tmp_path: Path) -> None:
    elsewhere = tmp_path / "elsewhere"
    elsewhere.mkdir()
    build_workbook(elsewhere, single_sheet("Data", {"A1": 4}), "source.xlsx")
    root = build_workbook(tmp_path, single_sheet("Front", {"B1": "=[1]Data!A1*3"}), "root.xlsx")
    add_external_link(root, "../old/source.xlsx", ["Data"])

    output = tmp_path / "output.xlsx"
    subject.build_default_recalculator(search_folders=(elsewhere,)).recalculate(root, output)

    assert cached_values(output, "Front") == {"B1": 12}


def test_without_stored_locations_a_link_is_found_only_by_file_name_in_the_search_folders(tmp_path: Path) -> None:
    stored = tmp_path / "stored"
    staged = tmp_path / "staged"
    stored.mkdir()
    staged.mkdir()
    build_workbook(stored, single_sheet("Data", {"A1": 4}), "source.xlsx")
    root = build_workbook(staged, single_sheet("Front", {"B1": "=[1]Data!A1*3"}), "root.xlsx")
    add_external_link(root, str(stored / "source.xlsx"), ["Data"])

    locator = subject.LinkedWorkbookLocator((staged,), follow_stored_locations=False)

    assert locator.locate(str(stored / "source.xlsx"), staged) is None
    build_workbook(staged, single_sheet("Data", {"A1": 5}), "source.xlsx")
    assert locator.locate(str(stored / "source.xlsx"), staged) == (staged / "source.xlsx").resolve()


def test_the_default_recalculator_can_be_kept_to_its_search_folders(tmp_path: Path) -> None:
    stored = tmp_path / "stored"
    staged = tmp_path / "staged"
    stored.mkdir()
    staged.mkdir()
    build_workbook(stored, single_sheet("Data", {"A1": 4}), "source.xlsx")
    root = build_workbook(staged, single_sheet("Front", {"B1": "=[1]Data!A1*3"}), "root.xlsx")
    add_external_link(root, str(stored / "source.xlsx"), ["Data"])

    recalculator = subject.build_default_recalculator(search_folders=(staged,), follow_stored_locations=False)

    assert [member.path.name for member in recalculator.discover_chain(root).members] == ["root.xlsx"]


def test_workbooks_that_link_to_each_other_are_each_visited_once(tmp_path: Path) -> None:
    first = build_workbook(tmp_path, single_sheet("One", {"A1": 1, "B1": "=A1+1"}), "first.xlsx")
    second = build_workbook(tmp_path, single_sheet("Two", {"A1": "=[1]One!A1*5"}), "second.xlsx")
    add_external_link(first, "second.xlsx", ["Two"])
    add_external_link(second, "first.xlsx", ["One"])

    chain = subject.build_default_recalculator().discover_chain(first)
    output, _ = recalculate(first)

    assert [member.path.name for member in chain.members] == ["first.xlsx", "second.xlsx"]
    assert cached_values(output, "One")["B1"] == 2


def test_saving_linked_workbooks_writes_the_far_end_first(tmp_path: Path) -> None:
    root = build_three_workbook_chain(tmp_path)

    reports = subject.save_linked_workbooks(subject.build_default_recalculator(), root)

    assert [Path(report.output_path).name for report in reports] == ["upstream.xlsx", "middle.xlsx"]
    assert cached_values(tmp_path / "upstream.xlsx", "Data")["A2"] == 20
    assert cached_values(tmp_path / "middle.xlsx", "Middle")["B1"] == 21


# ---------------------------------------------------------------- calculation log sheet


def workbook_sheet_entries(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as archive:
        return re.findall(r"<sheet\s[^>]*/>", archive.read("xl/workbook.xml").decode("utf-8"))


def log_rows(path: Path) -> list[tuple[object, ...]]:
    loaded = load_workbook(path)
    try:
        return [tuple(cell for cell in row if cell is not None) for row in loaded[subject.CALCULATION_LOG_SHEET_NAME].iter_rows(values_only=True)]
    finally:
        loaded.close()


def test_the_log_is_a_hidden_last_sheet_that_explains_every_untouched_formula(tmp_path: Path) -> None:
    path = build_workbook(tmp_path, single_sheet("Front", {"A1": 2, "B1": "=OFFSET(A1,0,0)", "B2": "=1/0", "B3": "=A1*2"}))

    output, _ = recalculate(path)

    entries = workbook_sheet_entries(output)
    assert f'name="{subject.CALCULATION_LOG_SHEET_NAME}"' in entries[-1] and 'state="hidden"' in entries[-1]
    rows = log_rows(output)
    assert ("Status", "partial") in rows
    assert ("Front", "B1", "=OFFSET(A1,0,0)", "left untouched", subject.UnsupportedReason.UNVERIFIED_FUNCTION.value, "OFFSET") in rows
    assert ("Front", "B2", "=1/0", "calculated to an error", "#DIV/0!") in rows
    assert not any("B3" in row for row in rows)


def test_running_again_replaces_the_log_instead_of_adding_another(tmp_path: Path) -> None:
    path = build_workbook(tmp_path, single_sheet("Front", {"A1": 2, "B1": "=A1*2"}))
    first_output, _ = recalculate(path)
    second_output = tmp_path / "second.xlsx"

    subject.build_default_recalculator().recalculate(first_output, second_output)

    names = [entry for entry in workbook_sheet_entries(second_output) if subject.CALCULATION_LOG_SHEET_NAME in entry]
    assert len(names) == 1
    assert ("Status", "complete") in log_rows(second_output)


def test_the_log_lists_linked_workbooks_by_number(tmp_path: Path) -> None:
    output, _ = recalculate(build_three_workbook_chain(tmp_path))

    assert ("[1]", "middle.xlsx", "found") in log_rows(output)


# ---------------------------------------------------------------- found by the stress tests


def test_numbers_written_with_a_bare_exponent_are_calculated(tmp_path: Path) -> None:
    path = build_workbook(tmp_path, single_sheet("Sheet", {"A1": 5, "B1": "=A1*1E2", "C1": '="1E2"&"x"', "D1": "=B1+1.5E1"}))

    output, report = recalculate(path)

    assert cached_values(output, "Sheet") == {"A1": 5, "B1": 500, "C1": "1E2x", "D1": 515}
    assert report.status is subject.RecalculationStatus.COMPLETE
    assert "1E2" in cell_xml(output, "B1") and "1E+2" not in cell_xml(output, "B1")


def test_a_formula_the_engine_cannot_parse_is_set_aside_and_the_rest_is_calculated(tmp_path: Path) -> None:
    path = build_workbook(tmp_path, single_sheet("Sheet", {"A1": 5, "B1": "=SUM(A1", "C1": "=A1*2", "D1": "=B1+1"}))

    output, report = recalculate(path)

    assert cached_values(output, "Sheet") == {"A1": 5, "C1": 10}
    reasons = unsupported_reasons(report)
    assert reasons["B1"] == {subject.UnsupportedReason.ENGINE_CANNOT_PARSE_FORMULA}
    assert subject.UnsupportedReason.DEPENDS_ON_UNSUPPORTED_CELL in reasons["D1"]
    assert "<f>SUM(A1</f>" in cell_xml(output, "B1")


def test_overflow_gives_the_error_excel_documents(tmp_path: Path) -> None:
    cells: dict[str, str | int] = {"A1": "=10^309", "A2": "=10^308", "A3": "=FACT(25)", "A4": "=FACT(171)", "A5": "=FACT(20)"}

    output, _ = recalculate(build_workbook(tmp_path, single_sheet("Sheet", cells)))

    values = cached_values(output, "Sheet")
    assert values["A1"] == "#NUM!" and values["A4"] == "#NUM!"
    assert values["A2"] == 1e308
    assert values["A3"] == float(math.factorial(25))
    assert values["A5"] == 2432902008176640000


def test_corrections_still_apply_when_the_engine_was_used_earlier_in_the_process(tmp_path: Path) -> None:
    from formulas.functions import get_functions  # type: ignore[import-untyped]

    get_functions()  # a long-running service has used the engine before this request

    output, _ = recalculate(build_workbook(tmp_path, single_sheet("Sheet", {"A1": "=FACT(25)"})))

    assert cached_values(output, "Sheet")["A1"] == float(math.factorial(25))


def test_functions_that_wrap_around_on_large_integers_are_left_untouched(tmp_path: Path) -> None:
    output, report = recalculate(build_workbook(tmp_path, single_sheet("Sheet", {"A1": "=FACTDOUBLE(40)", "A2": "=LCM(4,6)"})))

    assert cached_values(output, "Sheet") == {}
    assert unsupported_reasons(report)["A1"] == {subject.UnsupportedReason.UNVERIFIED_FUNCTION}


def test_sheets_whose_names_hold_an_apostrophe_are_left_untouched(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        front = workbook.active
        assert front is not None
        front.title = "Front"
        odd = workbook.create_sheet("O'Brien")
        odd["A1"] = 3
        odd["B1"] = "=A1*2"
        front["A1"] = "='O''Brien'!A1*2"
        front["A2"] = "=A1+1"
        front["A3"] = "=7*2"

    output, report = recalculate(build_workbook(tmp_path, fill))

    assert cached_values(output, "Front") == {"A3": 14}
    reasons = unsupported_reasons(report)
    assert subject.UnsupportedReason.SHEET_NAME_WITH_APOSTROPHE in reasons["A1"]
    assert subject.UnsupportedReason.DEPENDS_ON_UNSUPPORTED_CELL in reasons["A2"]


def test_text_positions_are_left_untouched_when_the_workbook_holds_emoji(tmp_path: Path) -> None:
    cells: dict[str, str | int] = {"A1": "smile \U0001F600", "B1": "=LEN(A1)", "B2": "=UPPER(A1)", "B3": '=LEN("abc")'}

    output, report = recalculate(build_workbook(tmp_path, single_sheet("Sheet", cells)))

    assert cached_values(output, "Sheet") == {"A1": "smile \U0001F600", "B2": "SMILE \U0001F600"}
    assert unsupported_reasons(report)["B1"] == {subject.UnsupportedReason.TEXT_POSITION_WITH_SUPPLEMENTARY_CHARACTERS}


def test_text_positions_are_calculated_when_the_workbook_has_no_emoji(tmp_path: Path) -> None:
    output, _ = recalculate(build_workbook(tmp_path, single_sheet("Sheet", {"A1": "caf\u00e9 \u4e2d", "B1": "=LEN(A1)"})))

    assert cached_values(output, "Sheet")["B1"] == 6


def test_a_result_longer_than_a_cell_can_hold_is_left_untouched(tmp_path: Path) -> None:
    cells: dict[str, str | int] = {"A1": "x" * 20000, "B1": "=A1&A1", "C1": "=LEN(B1)", "D1": "=LEN(A1)"}

    output, report = recalculate(build_workbook(tmp_path, single_sheet("Sheet", cells)))

    values = cached_values(output, "Sheet")
    assert "B1" not in values and "C1" not in values and values["D1"] == 20000
    assert unsupported_reasons(report)["B1"] == {subject.UnsupportedReason.RESULT_TOO_LONG_FOR_A_CELL}


def test_an_unreadable_file_is_refused_with_a_message_and_no_output(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    broken = tmp_path / "broken.xlsx"
    broken.write_bytes(b"not a workbook")
    output = tmp_path / "output.xlsx"

    exit_code = subject.main([str(broken), str(output)])

    assert exit_code == subject.EXIT_CODE_UNREADABLE_WORKBOOK
    assert "cannot recalculate" in capsys.readouterr().err
    assert not output.exists()
    assert broken.read_bytes() == b"not a workbook"


def build_back_sheet_report(workbook: Workbook) -> None:
    """A header-and-rows table on a back sheet, read many times by the front sheet."""
    front = workbook.active
    assert front is not None
    front.title = "Report"
    data = workbook.create_sheet("Data")
    data.append(["Identifier", "Region", "Amount"])
    for row in (("A-1", "East", 10), ("A-2", "West", 20), ("A-3", "East", 30), ("A-4", None, 40), ("A-5", "west", 50)):
        data.append(list(row))
    front["A1"] = "=INDEX(Data!$C$2:$C$6,MATCH(\"A-3\",Data!$A$2:$A$6,0))"
    front["A2"] = "=INDEX(Data!$C$2:$C$6,MATCH(\"A-5\",Data!$A$2:$A$6,0))"
    front["A3"] = "=VLOOKUP(\"A-2\",Data!$A$2:$C$6,3,FALSE)"
    front["A4"] = "=IFERROR(INDEX(Data!$C$2:$C$6,MATCH(\"none\",Data!$A$2:$A$6,0)),\"missing\")"
    front["A5"] = "=INDEX(Data!$C$2:$C$6,9)"
    front["B1"] = "=SUMIFS(Data!$C$2:$C$6,Data!$B$2:$B$6,\"East\")"
    front["B2"] = "=SUMIFS(Data!$C$2:$C$6,Data!$B$2:$B$6,\"WEST\")"
    front["B3"] = "=COUNTIFS(Data!$B$2:$B$6,\"\")"
    front["B4"] = "=AVERAGEIFS(Data!$C$2:$C$6,Data!$B$2:$B$6,\"<>East\")"
    front["B5"] = "=SUMIF(Data!$B$2:$B$6,\"*st\",Data!$C$2:$C$6)"
    front["B6"] = "=COUNTIF(Data!$C$2:$C$6,\">25\")"


def test_lookups_and_criteria_reading_one_table_many_times_give_excel_answers(tmp_path: Path) -> None:
    output, report = recalculate(build_workbook(tmp_path, build_back_sheet_report))

    assert report.status is subject.RecalculationStatus.COMPLETE
    assert cached_values(output, "Report") == {
        "A1": 30, "A2": 50, "A3": 20, "A4": "missing", "A5": "#REF!",
        "B1": 40, "B2": 70, "B3": 1, "B4": 110 / 3, "B5": 110, "B6": 3,
    }


def test_formulas_nothing_refers_to_are_still_calculated(tmp_path: Path) -> None:
    def fill(workbook: Workbook) -> None:
        front = workbook.active
        assert front is not None
        front.title = "Front"
        front["A1"] = "=Used!A1*2"
        workbook.create_sheet("Used")["A1"] = 21
        unused = workbook.create_sheet("Unused")
        for row in range(1, 2001):
            unused.append([row, f"=A{row}+1"])

    output, report = recalculate(build_workbook(tmp_path, fill))

    assert cached_values(output, "Front") == {"A1": 42}
    assert cached_values(output, "Unused")["B2000"] == 2001
    assert report.status is subject.RecalculationStatus.COMPLETE


def run_out_of_memory(*_: object) -> object:
    raise MemoryError


def test_when_the_engine_runs_out_of_memory_formulas_are_left_untouched_and_logged(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(subject, "engine_model_for", run_out_of_memory)

    output, report = recalculate(build_workbook(tmp_path, single_sheet("Sheet", {"A1": 2, "B1": "=A1*2"})))

    assert unsupported_reasons(report)["B1"] == {subject.UnsupportedReason.NOT_ENOUGH_MEMORY}
    assert formulas_of(output)["Sheet!B1"] == "=A1*2"
    assert "B1" not in cached_values(output, "Sheet")


def test_running_out_of_memory_anywhere_else_exits_with_a_message_and_no_output(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    source = build_workbook(tmp_path, single_sheet("Sheet", {"A1": "=1+1"}))
    output = tmp_path / "output.xlsx"
    monkeypatch.setattr(subject.OpenpyxlWorkbookReader, "read", run_out_of_memory)

    exit_code = subject.main([str(source), str(output)])

    assert exit_code == subject.EXIT_CODE_NOT_ENOUGH_MEMORY
    assert "more memory" in capsys.readouterr().err
    assert not output.exists()


def test_a_workbook_that_unpacks_past_the_size_limit_is_refused_before_reading(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    source = build_workbook(tmp_path, single_sheet("Sheet", {"A1": "=1+1"}))
    output = tmp_path / "output.xlsx"
    limit = subject.unpacked_megabytes(source) / 2

    exit_code = subject.main([str(source), str(output), "--maximum-unpacked-megabytes", str(limit)])

    assert exit_code == subject.EXIT_CODE_UNREADABLE_WORKBOOK
    assert "the limit is" in capsys.readouterr().err
    assert not output.exists()


def test_linked_workbooks_that_together_pass_the_size_limit_leave_the_root_untouched(tmp_path: Path) -> None:
    root = build_three_workbook_chain(tmp_path)
    limit = subject.unpacked_megabytes(root) * 1.5
    output = tmp_path / "output.xlsx"

    report = subject.build_default_recalculator(maximum_unpacked_megabytes=limit).recalculate(root, output)

    assert unsupported_reasons(report)["C1"] == {subject.UnsupportedReason.NOT_ENOUGH_MEMORY}
    assert formulas_of(output)["Front!C1"] == "=[1]Middle!B1*10"


def test_a_formula_shares_its_template_with_inputs_matched_by_reference_not_by_name_order() -> None:
    template = subject.FormulaTemplate(None, ("GRID!A9", "GRID!A10"), ("GRID!A10", "GRID!A9"), ())

    order = subject.shared_argument_order(template, ("GRID!A10", "GRID!A11"), ("GRID!A10", "GRID!A11"))

    assert order == (1, 0)  # the template's first input, A10, is this cell's second reference, A11


def test_a_formula_whose_references_merge_does_not_share_its_template() -> None:
    template = subject.FormulaTemplate(None, ("GRID!A1", "GRID!A2"), ("GRID!A1", "GRID!A2"), ())  # =A1+$A$2 in row 2

    order = subject.shared_argument_order(template, ("GRID!A2", "GRID!A2"), ("GRID!A2",))  # the same formula in row 3

    assert order is None


def build_filled_down_formulas(workbook: Workbook) -> None:
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Grid"
    for row in range(1, 31):
        sheet[f"A{row}"] = row
        sheet[f"B{row}"] = f"=A{row}*10+A{row + 1}"  # its inputs sort the other way round from row 9 to row 10
        sheet[f"C{row}"] = f"=B{row}+$A$1+A$2"
        sheet[f"D{row}"] = f"=ROW()*100+COLUMN()"
        sheet[f"E{row}"] = f"=A{row}+$A$3"  # in row 3 both references are the same cell
        sheet[f"F{row}"] = f'=IF(A{row}>15,"high","low")&A{row}'


def test_formulas_filled_down_give_each_row_its_own_answer(tmp_path: Path) -> None:
    output, report = recalculate(build_workbook(tmp_path, build_filled_down_formulas))

    values = cached_values(output, "Grid")
    assert report.status is subject.RecalculationStatus.COMPLETE
    for row in range(1, 31):
        following = row + 1 if row < 30 else 0
        assert values[f"B{row}"] == row * 10 + following
        assert values[f"C{row}"] == row * 10 + following + 1 + 2
        assert values[f"D{row}"] == row * 100 + 4
        assert values[f"E{row}"] == row + 3
        assert values[f"F{row}"] == ("high" if row > 15 else "low") + str(row)


def build_formulas_with_let_parameters(workbook: Workbook) -> None:
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Grid"
    sheet["A1"] = 5
    sheet["B1"] = "=_xlfn.LET(_xlpm.x,1,_xlpm.x+A1)"  # LET's parameter names parse as references with no cell behind them
    sheet["C1"] = "=A1*2"


def test_a_formula_with_let_parameters_does_not_stop_the_others_from_being_calculated(tmp_path: Path) -> None:
    output, _ = recalculate(build_workbook(tmp_path, build_formulas_with_let_parameters))

    assert cached_values(output, "Grid")["C1"] == 10


def test_formulas_filled_down_share_one_compiled_graph(tmp_path: Path) -> None:
    import formulas  # type: ignore[import-untyped]

    path = build_workbook(tmp_path, build_filled_down_formulas, "workbook-1.xlsx")
    model = subject.efficient_engine_model()
    model.basedir = str(tmp_path)
    with subject._engine_progress_bars_disabled():
        model.from_ranges(*(f"'[workbook-1.xlsx]GRID'!B{row}" for row in range(1, 31))).finish(complete=False)

    assert isinstance(model, formulas.ExcelModel)
    assert model.formula_shapes.shared_count == 29


# ---------------------------------------------------------------- Excel tables (structured references)


SALES_TABLE = subject.ExcelTable(
    name="Sales",
    sheet_name="Sales Data",
    first_row=1,
    last_row=5,
    first_column=1,
    last_column=4,
    header_row_count=1,
    totals_row_count=1,
    column_names=("Region", "Price", "Quantity", "Amount #"),
)


def translated(formula_text: str, coordinate: str = "H3", sheet_name: str = "Sales Data") -> str:
    translator = subject.StructuredReferenceTranslator((SALES_TABLE,))
    return translator.translate(formula_text, subject.CellAddress(sheet_name, coordinate))


@pytest.mark.parametrize(
    ("formula_text", "expected"),
    [
        ("=SUM(Sales[Price])", "=SUM('Sales Data'!$B$2:$B$4)"),
        ("=SUM(sales[Price])", "=SUM('Sales Data'!$B$2:$B$4)"),
        ("=Sales[[#This Row],[Price]]*2", "='Sales Data'!$B3*2"),
        ("=Sales[[#This Row],[Price]:[Quantity]]", "='Sales Data'!$B3:$C3"),
        ("=ROWS(Sales[#All])", "=ROWS('Sales Data'!$A$1:$D$5)"),
        ("=ROWS(Sales[#Data])", "=ROWS('Sales Data'!$A$2:$D$4)"),
        ("=Sales[#Headers]", "='Sales Data'!$A$1:$D$1"),
        ("=Sales[#Totals]", "='Sales Data'!$A$5:$D$5"),
        ("=Sales[[#Headers],[Region]:[Quantity]]", "='Sales Data'!$A$1:$C$1"),
        ("=Sales[[#Headers],[#Data],[Price]]", "='Sales Data'!$B$1:$B$4"),
        ("=Sales[[#Data],[#Totals],[Price]]", "='Sales Data'!$B$2:$B$5"),
        ("=Sales[[#All],[Quantity]:[Price]]", "='Sales Data'!$B$1:$C$5"),
        ("=Sales[ [#Totals], [Price] ]", "='Sales Data'!$B$5"),
        ("=SUM(Sales[[Amount '#]])", "=SUM('Sales Data'!$D$2:$D$4)"),
        ('=IF(A1="Sales[Price]",Sales[Price],0)', "=IF(A1=\"Sales[Price]\",'Sales Data'!$B$2:$B$4,0)"),
        ("=A1+'Other [x]'!B2", "=A1+'Other [x]'!B2"),
    ],
)
def test_structured_references_become_the_ranges_excel_documents(formula_text: str, expected: str) -> None:
    assert translated(formula_text) == expected


@pytest.mark.parametrize(
    ("formula_text", "coordinate", "reason"),
    [
        ("=Sales[Missing]", "H3", "no column named Missing"),
        ("=Unknown[Price]", "H3", "no table named Unknown"),
        ("=Sales[]", "H3", "Sales[]"),
        ("=Sales[[#This Row],[Price]]", "H5", "outside the data rows"),
        ("=Sales[[#This Row],[Price]]", "H1", "outside the data rows"),
        ("=Sales[[#All],[#Data]]", "H3", "cannot be combined"),
        ("=Sales[#this row]", "H3", "#this row"),
        ("=SUM(Sales[Price]:B9)", "H3", "next to a range operator"),
        ("=[1]!Sales[Price]", "H3", "another workbook"),
        ("=Sales[Price", "H3", "unclosed"),
    ],
)
def test_structured_references_not_verified_are_refused_with_the_reason(formula_text: str, coordinate: str, reason: str) -> None:
    with pytest.raises(subject.TableReferenceNotTranslatable, match=re.escape(reason)):
        translated(formula_text, coordinate)


def test_headers_or_totals_of_a_table_without_them_are_refused() -> None:
    no_totals = subject.StructuredReferenceTranslator((subject.ExcelTable("T", "S", 1, 3, 1, 1, 1, 0, ("A",)),))
    no_headers = subject.StructuredReferenceTranslator((subject.ExcelTable("T", "S", 1, 3, 1, 1, 0, 0, ("A",)),))

    with pytest.raises(subject.TableReferenceNotTranslatable, match="no totals row"):
        no_totals.translate("=T[#Totals]", subject.CellAddress("S", "B1"))
    with pytest.raises(subject.TableReferenceNotTranslatable, match="no header row"):
        no_headers.translate("=T[[#Headers],[A]]", subject.CellAddress("S", "B1"))
    assert no_headers.translate("=SUM(T[A])", subject.CellAddress("S", "B1")) == "=SUM('S'!$A$1:$A$3)"


def test_a_column_whose_saved_name_holds_an_escaped_character_is_refused() -> None:
    table = subject.ExcelTable("T", "S", 1, 3, 1, 1, 1, 0, ("Two_x000a_Lines",))
    translator = subject.StructuredReferenceTranslator((table,))

    with pytest.raises(subject.TableReferenceNotTranslatable, match="escaped character"):
        translator.translate("=SUM(T[Two_x000a_Lines])", subject.CellAddress("S", "B1"))


def test_a_formula_without_table_references_is_returned_unchanged() -> None:
    assert translated("=[1]Sheet1!A1+SUM(B1:B3)") == "=[1]Sheet1!A1+SUM(B1:B3)"


def build_sales_table(workbook: Workbook) -> None:
    from openpyxl.worksheet.table import Table

    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Sales Data"
    sheet.append(["Region", "Price", "Quantity", "Amount #"])
    for region, price, quantity in (("North", 2, 10), ("South", 3, 5), ("North", 4, 1)):
        sheet.append([region, price, quantity, "=Sales[[#This Row],[Price]]*Sales[[#This Row],[Quantity]]"])
    sheet.append(["Total", None, None, "=SUM(Sales[[Amount '#]])"])
    sheet.add_table(Table(displayName="Sales", ref="A1:D5", totalsRowCount=1))
    front = workbook.create_sheet("Front")
    front["B1"] = "=SUMIFS(Sales[[Amount '#]],Sales[Region],\"North\")"
    front["B2"] = '=INDEX(Sales[Price],MATCH("South",Sales[Region],0))'
    front["B3"] = "=COLUMNS(Sales[[#Headers],[Region]:[Quantity]])"
    front["B4"] = "=ROWS(Sales[#All])"
    front["B5"] = "=SUM(Sales[[#Data],[#Totals],[Amount '#]])"
    front["B6"] = "=Sales[Missing]"


def test_the_reader_finds_each_table_with_its_place_and_columns(tmp_path: Path) -> None:
    contents = subject.OpenpyxlWorkbookReader().read(build_workbook(tmp_path, build_sales_table).read_bytes())

    assert contents.excel_tables == (SALES_TABLE,)


def test_formulas_with_table_references_are_calculated_and_kept(tmp_path: Path) -> None:
    input_path = build_workbook(tmp_path, build_sales_table)

    output, report = recalculate(input_path)

    data = cached_values(output, "Sales Data")
    front = cached_values(output, "Front")
    assert [data["D2"], data["D3"], data["D4"], data["D5"]] == [20, 15, 4, 39]
    assert [front["B1"], front["B2"], front["B3"], front["B4"], front["B5"]] == [24, 3, 3, 5, 78]
    assert unsupported_reasons(report) == {"B6": {subject.UnsupportedReason.EXCEL_TABLE_REFERENCE}}
    assert "B6" not in front
    workbook_formulas = {key: value for key, value in formulas_of(output).items() if not key.startswith("_CalculationLog!")}
    assert workbook_formulas == formulas_of(input_path)


def test_base_conversions_that_numpy_2_gets_wrong_are_not_trusted() -> None:
    wrong_with_numpy_2 = {"BIN2HEX", "BIN2OCT", "HEX2BIN", "HEX2OCT", "OCT2BIN", "OCT2HEX"}

    assert not wrong_with_numpy_2 & subject.TRUSTED_FUNCTIONS
    assert {"BIN2DEC", "OCT2DEC"} <= subject.TRUSTED_FUNCTIONS
