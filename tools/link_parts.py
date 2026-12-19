"""Build the parts Excel writes for a link to another workbook (for tests and stress runs)."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

EXTERNAL_LINK_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"
RELATIONSHIP_TYPES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def external_link_part(sheet_names: list[str], cached_cells: dict[str, dict[str, str]]) -> str:
    """An externalLink part as Excel writes it: sheet names plus the cached copy of linked cells."""
    names = "".join(f'<sheetName val="{name}"/>' for name in sheet_names)
    data = ""
    for index, name in enumerate(sheet_names):
        cells = "".join(f'<cell r="{coordinate}"><v>{value}</v></cell>' for coordinate, value in cached_cells.get(name, {}).items())
        rows = f'<row r="1">{cells}</row>' if cells else ""
        data += f'<sheetData sheetId="{index}">{rows}</sheetData>'
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'xmlns:r="{RELATIONSHIP_TYPES}"><externalBook r:id="rId1"><sheetNames>{names}</sheetNames>'
        f"<sheetDataSet>{data}</sheetDataSet></externalBook></externalLink>"
    )


def add_external_link(path: Path, target: str, sheet_names: list[str], cached_cells: dict[str, dict[str, str]] | None = None) -> None:
    """Attach link [1] to a workbook saved by openpyxl, with every part Excel would write."""
    link_relationships = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{RELATIONSHIP_TYPES}/externalLinkPath" Target="{target}" TargetMode="External"/>'
        "</Relationships>"
    )

    def edit(name: str, text: str) -> str:
        if name == "xl/workbook.xml":
            return re.sub(r"(</(?:\w+:)?sheets>)", r'\1<externalReferences><externalReference r:id="rIdLink1"/></externalReferences>', text, count=1)
        if name == "xl/_rels/workbook.xml.rels":
            entry = f'<Relationship Id="rIdLink1" Type="{RELATIONSHIP_TYPES}/externalLink" Target="externalLinks/externalLink1.xml"/>'
            return text.replace("</Relationships>", entry + "</Relationships>")
        if name == "[Content_Types].xml":
            entry = f'<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="{EXTERNAL_LINK_CONTENT_TYPE}"/>'
            return text.replace("</Types>", entry + "</Types>")
        return text

    with zipfile.ZipFile(path) as source:
        entries = {name: source.read(name) for name in source.namelist()}
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target_archive:
        for name, content in entries.items():
            target_archive.writestr(name, edit(name, content.decode("utf-8")) if name.endswith((".xml", ".rels")) else content)
        target_archive.writestr("xl/externalLinks/externalLink1.xml", external_link_part(sheet_names, cached_cells or {}))
        target_archive.writestr("xl/externalLinks/_rels/externalLink1.xml.rels", link_relationships)
