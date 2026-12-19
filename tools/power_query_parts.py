"""Give a workbook made by openpyxl a table loaded by Power Query, laid out as desktop Excel saves one.

The layout copies Excel-saved files (for example rwlpf/Resources, Quorum Strava
PowerBI Report, LEGO_GPS_With_Distance.xlsx): the connection reads the query
through the Mashup provider (Location is the query's name, the command is
SELECT * FROM [name]), the table is of type queryTable, and the queries
themselves are the Data Mashup in customXml ([MS-QDEFF]: base64 in UTF-16,
a version, a length and a package whose Formulas/Section1.m is the M text).

    add_power_query_table(workbook, "Data", "A1", ["Name", "Amount"], rows)
    workbook.save(path)
    attach_power_query(path, "Sales", 'section Section1; shared Sales = ...;')
"""

from __future__ import annotations

import base64
import io
import struct
import zipfile
from collections.abc import Sequence
from pathlib import Path
from xml.sax.saxutils import quoteattr

from openpyxl import Workbook

from tools.power_bi_parts import CellValue, add_connected_table, attach_query_table

DATA_MASHUP_NAMESPACE = "http://schemas.microsoft.com/DataMashup"
CUSTOM_XML_RELATIONSHIP = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"
CUSTOM_XML_PROPERTIES_RELATIONSHIP = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps"
CUSTOM_XML_PROPERTIES_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml"
MASHUP_ITEM = "customXml/item1.xml"


def add_power_query_table(workbook: Workbook, sheet_name: str, top_left: str, column_names: Sequence[str], rows: Sequence[Sequence[CellValue]]) -> None:
    """Write the header and rows and add the table (one Power Query table per workbook)."""
    add_connected_table(workbook, sheet_name, top_left, column_names, rows)


def attach_power_query(path: Path, query_name: str, section: str) -> None:
    """Bind the workbook's one table to the query of that name, and store the section's queries in the workbook."""
    attach_query_table(path, mashup_connection_xml(query_name), {MASHUP_ITEM: data_mashup_item(section), **_mashup_item_properties()})
    _add_custom_xml_relationship(path)


def mashup_connection_xml(query_name: str) -> str:
    """The connection element as Excel writes it for a query loaded to a table (a ] in the name is doubled in the command)."""
    command = "SELECT * FROM [" + query_name.replace("]", "]]") + "]"
    connection = f'Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={query_name};Extended Properties=""'
    return (
        f'<connection id="1" keepAlive="1" name={quoteattr("Query - " + query_name)} '
        f'description={quoteattr(f"Connection to the {query_name!r} query in the workbook.")} type="5" refreshedVersion="7" background="1" saveData="1">'
        f"<dbPr connection={quoteattr(connection)} command={quoteattr(command)}/></connection>"
    )


def data_mashup_item(section: str) -> bytes:
    """The customXml item holding the queries: the stream's base64, written in UTF-16 with its byte order mark."""
    encoded = base64.b64encode(data_mashup_stream(section)).decode()
    item = f'<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="{DATA_MASHUP_NAMESPACE}">{encoded}</DataMashup>'
    return b"\xff\xfe" + item.encode("utf-16-le")


def data_mashup_stream(section: str) -> bytes:
    """[MS-QDEFF] 2.2: Version 0, then each part with its length; a Power BI file keeps it raw as DataMashup."""
    package = io.BytesIO()
    with zipfile.ZipFile(package, "w") as inner:
        inner.writestr("[Content_Types].xml", "<Types/>")
        inner.writestr("Formulas/Section1.m", "\ufeff" + section)
    fields = (package.getvalue(), b"<Permissions/>", b"<Metadata/>", b"")
    return struct.pack("<I", 0) + b"".join(struct.pack("<I", len(field)) + field for field in fields)


def _mashup_item_properties() -> dict[str, bytes]:
    properties = (
        '<?xml version="1.0" encoding="UTF-8" standalone="no"?>\r\n'
        '<ds:datastoreItem ds:itemID="{6928FDEC-9484-4D4C-B551-2EB5CBFECB45}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">'
        f'<ds:schemaRefs><ds:schemaRef ds:uri="{DATA_MASHUP_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>'
    )
    relationships = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{CUSTOM_XML_PROPERTIES_RELATIONSHIP}" Target="itemProps1.xml"/></Relationships>'
    )
    return {"customXml/itemProps1.xml": properties.encode(), "customXml/_rels/item1.xml.rels": relationships.encode()}


def _add_custom_xml_relationship(path: Path) -> None:
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    relationship = f'<Relationship Id="rIdDataMashup" Type="{CUSTOM_XML_RELATIONSHIP}" Target="../{MASHUP_ITEM}"/>'
    parts["xl/_rels/workbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"].replace(b"</Relationships>", relationship.encode() + b"</Relationships>")
    override = f'<Override PartName="/customXml/itemProps1.xml" ContentType="{CUSTOM_XML_PROPERTIES_CONTENT_TYPE}"/>'
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(b"</Types>", override.encode() + b"</Types>")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
