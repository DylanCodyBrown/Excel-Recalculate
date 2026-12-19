"""Give a workbook made by openpyxl a Power BI connected table, laid out as desktop Excel saves one.

The layout copies an Excel-saved file (Microsoft Power BI Cookbook, Packt, MIT
license: Chapter13/3-Access_and_Analyze_Power_BI_Datasets_from_Excel/ExcelDAX.xlsx):
a connection with the query as its command (commandType 4), a table of type
queryTable whose columns are named as the query names its result columns, a
query table part linking the two, and a hidden name covering the table.

    add_connected_table(workbook, "Sales", "A3", ["Customer[State]", "[YTD Sales]"], rows)
    workbook.save(path)
    attach_power_bi_query(path, model_id, "EVALUATE ...")
"""

from __future__ import annotations

import re
import zipfile
from collections.abc import Sequence
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

from openpyxl import Workbook
from openpyxl.utils.cell import coordinate_from_string, get_column_letter
from openpyxl.worksheet.table import Table

CONNECTED_TABLE_NAME = "Table_ExternalData_1"
QUERY_TABLE_NAME = "ExternalData_1"
MAIN_NAMESPACE = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CONNECTIONS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"
QUERY_TABLE_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"
CellValue = str | int | float | bool | None


def power_bi_connection_string(model_id: str) -> str:
    """The connection string as the Excel-saved sample has it (the model's identifier follows sobe_wowvirtualserver-)."""
    return (
        "Provider=MSOLAP.7;Integrated Security=ClaimsToken;Persist Security Info=True;"
        f"Initial Catalog=sobe_wowvirtualserver-{model_id};Data Source=pbiazure://;"
        f'Location="https://wabi-us-north-central-redirect.analysis.windows.net//xmla?vs=sobe_wowvirtualserver&db={model_id}&app=PBIAddin";'
        'Extended Properties="DataSource=pbiazure://";MDX Compatibility=1;Safety Options=2;MDX Missing Member Mode=Error;'
        "Identity Provider=https://login.microsoftonline.com/common, https://analysis.windows.net/powerbi/api, 00000000-0000-0000-0000-000000000000;"
        "Update Isolation Level=2"
    )


def excel_escaped_command(query: str) -> str:
    """Excel writes line breaks in a command as _x000d__x000a_ (the Office Open XML escape for characters)."""
    return query.replace("\r\n", "\n").replace("\n", "_x000d__x000a_")


def add_connected_table(workbook: Workbook, sheet_name: str, top_left: str, column_names: Sequence[str], rows: Sequence[Sequence[CellValue]]) -> None:
    """Write the header and rows and add the table (one connected table per workbook)."""
    sheet = workbook[sheet_name] if sheet_name in workbook.sheetnames else workbook.create_sheet(sheet_name)
    column_letters, header_row = coordinate_from_string(top_left)
    first_column = sheet[top_left].column
    for offset, name in enumerate(column_names):
        sheet.cell(row=header_row, column=first_column + offset, value=name)
    for row_offset, row in enumerate(rows or [[None] * len(column_names)], start=1):
        for offset, value in enumerate(row):
            sheet.cell(row=header_row + row_offset, column=first_column + offset, value=value)
    last_row = header_row + max(len(rows), 1)
    reference = f"{column_letters}{header_row}:{get_column_letter(first_column + len(column_names) - 1)}{last_row}"
    sheet.add_table(Table(displayName=CONNECTED_TABLE_NAME, ref=reference))


def attach_power_bi_query(path: Path, model_id: str, query: str, connection_name: str = "Connection") -> None:
    attach_query_table(path, _power_bi_connection_xml(model_id, query, connection_name))


def attach_query_table(path: Path, connection_xml: str, extra_parts: dict[str, bytes] | None = None) -> None:
    """Turn the workbook's one table into a query table bound to the connection element given (id 1)."""
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    table_part = _connected_table_part(parts)
    sheet_index, table_reference = _table_location(parts, table_part)
    parts[table_part] = _as_query_table(parts[table_part].decode()).encode()
    parts[_relationships_of(table_part)] = _relationships_xml("rId1", "queryTable", "../queryTables/queryTable1.xml").encode()
    parts["xl/queryTables/queryTable1.xml"] = _query_table_xml(parts[table_part].decode()).encode()
    parts["xl/connections.xml"] = _connections_xml(connection_xml).encode()
    parts.update(extra_parts or {})
    parts["xl/_rels/workbook.xml.rels"] = _with_relationship(parts["xl/_rels/workbook.xml.rels"].decode(), "connections", "connections.xml").encode()
    parts["[Content_Types].xml"] = _with_content_types(parts["[Content_Types].xml"].decode()).encode()
    parts["xl/workbook.xml"] = _with_query_table_name(parts["xl/workbook.xml"].decode(), sheet_index, table_reference).encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def _connected_table_part(parts: dict[str, bytes]) -> str:
    return next(name for name, content in parts.items() if name.startswith("xl/tables/") and f'displayName="{CONNECTED_TABLE_NAME}"'.encode() in content)


def _table_location(parts: dict[str, bytes], table_part: str) -> tuple[int, str]:
    """The index of the sheet holding the table (for the name's localSheetId) and the table's range with its sheet."""
    table_file = table_part.rsplit("/", 1)[1]
    sheet_part = next(name for name, content in parts.items() if name.startswith("xl/worksheets/_rels/") and table_file.encode() in content)
    sheet_file = sheet_part.rsplit("/", 1)[1].removesuffix(".rels")
    workbook_relationships = parts["xl/_rels/workbook.xml.rels"].decode()
    relationship = re.search(rf'<Relationship[^>]*Id="(rId\d+)"[^>]*Target="/?(?:xl/)?worksheets/{sheet_file}"', workbook_relationships)
    if relationship is None:
        relationship = re.search(rf'<Relationship[^>]*Target="/?(?:xl/)?worksheets/{sheet_file}"[^>]*Id="(rId\d+)"', workbook_relationships)
    assert relationship is not None
    sheets = re.findall(r'<sheet [^>]*name="([^"]*)"[^>]*r:id="(rId\d+)"', parts["xl/workbook.xml"].decode())
    index = next(position for position, (_, identifier) in enumerate(sheets) if identifier == relationship.group(1))
    reference = re.search(r'ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"', parts[table_part].decode())
    assert reference is not None
    first_column, first_row, last_column, last_row = reference.groups()
    sheet_name = sheets[index][0].replace("'", "''")
    return index, f"'{sheet_name}'!${first_column}${first_row}:${last_column}${last_row}"


def _as_query_table(table_xml: str) -> str:
    with_type = table_xml.replace(f'displayName="{CONNECTED_TABLE_NAME}"', f'displayName="{CONNECTED_TABLE_NAME}" tableType="queryTable"', 1)
    return re.sub(r'<tableColumn id="(\d+)"', lambda match: f'<tableColumn id="{match.group(1)}" uniqueName="{match.group(1)}" queryTableFieldId="{match.group(1)}"', with_type)


def _query_table_xml(table_xml: str) -> str:
    columns = re.findall(r'<tableColumn id="(\d+)"[^>]*?name="([^"]*)"', table_xml)
    fields = "".join(f'<queryTableField id="{identifier}" name="{name}" tableColumnId="{identifier}"/>' for identifier, name in columns)
    return (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<queryTable xmlns="{MAIN_NAMESPACE}" name="{QUERY_TABLE_NAME}" connectionId="1" autoFormatId="16" '
        'applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="0">'
        f'<queryTableRefresh nextId="{len(columns) + 1}"><queryTableFields count="{len(columns)}">{fields}</queryTableFields></queryTableRefresh></queryTable>'
    )


def _connections_xml(connection_xml: str) -> str:
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<connections xmlns="{MAIN_NAMESPACE}">{connection_xml}</connections>'


def _power_bi_connection_xml(model_id: str, query: str, connection_name: str) -> str:
    return (
        f'<connection id="1" keepAlive="1" name={quoteattr(connection_name)} type="5" refreshedVersion="6" background="1" saveData="1">'
        f"<dbPr connection={quoteattr(power_bi_connection_string(model_id))} command={quoteattr(excel_escaped_command(query))} commandType=\"4\"/>"
        "</connection>"
    )


def _relationships_of(part: str) -> str:
    folder, name = part.rsplit("/", 1)
    return f"{folder}/_rels/{name}.rels"


def _relationships_xml(identifier: str, kind: str, target: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="{identifier}" Type="{RELATIONSHIPS}/{kind}" Target="{target}"/></Relationships>'
    )


def _with_relationship(relationships_xml: str, kind: str, target: str) -> str:
    return relationships_xml.replace("</Relationships>", f'<Relationship Id="rIdConnections" Type="{RELATIONSHIPS}/{kind}" Target="{target}"/></Relationships>')


def _with_content_types(content_types_xml: str) -> str:
    overrides = (
        f'<Override PartName="/xl/connections.xml" ContentType="{CONNECTIONS_CONTENT_TYPE}"/>'
        f'<Override PartName="/xl/queryTables/queryTable1.xml" ContentType="{QUERY_TABLE_CONTENT_TYPE}"/>'
    )
    return content_types_xml.replace("</Types>", f"{overrides}</Types>")


def _with_query_table_name(workbook_xml: str, sheet_index: int, table_reference: str) -> str:
    name = f'<definedName name="{QUERY_TABLE_NAME}" localSheetId="{sheet_index}" hidden="1">{escape(table_reference)}</definedName>'
    workbook_xml = re.sub(r"<definedNames\s*/>", "<definedNames></definedNames>", workbook_xml, count=1)
    if "<definedNames>" in workbook_xml:
        return workbook_xml.replace("<definedNames>", f"<definedNames>{name}", 1)
    return re.sub(r"(</sheets>)", rf"\1<definedNames>{name}</definedNames>", workbook_xml, count=1)
