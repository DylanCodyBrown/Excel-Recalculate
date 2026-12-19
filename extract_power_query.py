#!/usr/bin/env python3
"""Extract the Power Query (M) code from an Excel workbook or a Power BI file, without changing it.

    python extract_power_query.py FILE [--json]

Where the M is kept:

  .xlsx, .xlsm  the Data Mashup in customXml/itemN.xml: base64 of the [MS-QDEFF] stream, whose
                Formulas/Section1.m holds every query (read by convert_power_query_to_trino.py)
  .pbix, .pbit  the same [MS-QDEFF] stream as a raw DataMashup part, when the file has one. Newer files keep
                each table's M in the data model instead: a .pbix in its compressed DataModel (read with
                pbixray, MIT), a .pbit in DataModelSchema, the model as TMSL JSON (Microsoft's "Partitions
                object (TMSL)": a partition whose source type is "m" has an M expression; the model's
                "expressions" are its shared queries and parameters)

The section is split into its queries the way SwissArmyBench's domain/workbook_queries.py does it (MIT):
every query ends at its own `;`, and a `;` inside a text, a quoted name or a comment ends nothing.
"""

from __future__ import annotations

import argparse
import base64
import io
import json
import re
import sys
import tempfile
import zipfile
from collections.abc import Iterable, Iterator, Mapping
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import convert_power_query_to_trino as converter

WORKBOOK_SUFFIXES = (".xlsx", ".xlsm")
POWER_BI_SUFFIXES = (".pbix", ".pbit")
DATA_MASHUP_PART = "DataMashup"
DATA_MODEL_SCHEMA_PART = "DataModelSchema"
EXIT_CODE_UNREADABLE = 2


class NotAPowerQueryFile(ValueError):
    """The file cannot be read for its M; the message says why."""


@dataclass(frozen=True)
class ExtractedQuery:
    """One query: its name, its M, and where it came from (a model table's partition names its table)."""

    name: str
    expression: str
    is_shared_query: bool = True
    table: str | None = None

    def to_json(self) -> dict[str, object]:
        return {"name": self.name, "expression": self.expression, "is_shared_query": self.is_shared_query, "table": self.table}


@dataclass(frozen=True)
class ExtractedPowerQuery:
    file_kind: str
    section: str | None  # the whole Section1.m, when the file keeps one
    queries: tuple[ExtractedQuery, ...]

    def to_json(self) -> dict[str, object]:
        return {"file_kind": self.file_kind, "section": self.section, "queries": [query.to_json() for query in self.queries]}


def extract_power_query(content: bytes, file_name: str) -> ExtractedPowerQuery:
    """Every query the file keeps, by its file name's suffix."""
    suffix = Path(file_name).suffix.lower()
    try:
        if suffix in WORKBOOK_SUFFIXES:
            return _from_workbook(content)
        if suffix in POWER_BI_SUFFIXES:
            return _from_power_bi_file(content, suffix)
    except (zipfile.BadZipFile, converter.UnreadablePowerQuery, SectionNotSplit) as error:
        raise NotAPowerQueryFile(f"{file_name} cannot be read: {error}") from error
    raise NotAPowerQueryFile(f"{file_name} is not a workbook ({', '.join(WORKBOOK_SUFFIXES)}) or a Power BI file ({', '.join(POWER_BI_SUFFIXES)})")


def _from_workbook(content: bytes) -> ExtractedPowerQuery:
    section = converter.read_power_query(content)
    return ExtractedPowerQuery("Excel workbook", section, queries_of_section(section) if section is not None else ())


def _from_power_bi_file(content: bytes, suffix: str) -> ExtractedPowerQuery:
    with zipfile.ZipFile(io.BytesIO(content)) as archive:
        names = set(archive.namelist())
        section = _mashup_section(archive.read(DATA_MASHUP_PART)) if DATA_MASHUP_PART in names else None
        model_queries = _model_queries(archive, content, suffix, names)
    section_queries = queries_of_section(section) if section is not None else ()
    kind = "Power BI template" if suffix == ".pbit" else "Power BI file"
    return ExtractedPowerQuery(kind, section, section_queries + _not_already_in(model_queries, section_queries))


def _mashup_section(stream: bytes) -> str:
    """A Power BI file's DataMashup part is the [MS-QDEFF] stream itself, where a workbook keeps its base64."""
    return converter.section_of(converter.package_of(base64.b64encode(stream).decode("ascii")))


def _model_queries(archive: zipfile.ZipFile, content: bytes, suffix: str, names: set[str]) -> tuple[ExtractedQuery, ...]:
    if suffix == ".pbit" and DATA_MODEL_SCHEMA_PART in names:
        return queries_of_model_schema(decoded_json(archive.read(DATA_MODEL_SCHEMA_PART)))
    if suffix == ".pbix" and "DataModel" in names:
        return queries_of_compressed_model(content)
    return ()


def _not_already_in(model_queries: Iterable[ExtractedQuery], section_queries: Iterable[ExtractedQuery]) -> tuple[ExtractedQuery, ...]:
    """A table's partition often repeats its shared query; the section's copy is kept."""
    kept = {query.name for query in section_queries}
    return tuple(query for query in model_queries if query.name not in kept)


# ---------------------------------------------------------------------------
# The data model: TMSL JSON (.pbit), or pbixray (.pbix)
# ---------------------------------------------------------------------------


def decoded_json(raw: bytes) -> Mapping[str, Any]:
    """DataModelSchema as JSON: the first encoding that gives JSON is the file's."""
    for encoding in ("utf-16", "utf-8-sig", "utf-16-le"):
        try:
            parsed = json.loads(raw.decode(encoding))
        except (UnicodeDecodeError, json.JSONDecodeError):
            continue
        if isinstance(parsed, dict):
            return parsed
    raise NotAPowerQueryFile(f"{DATA_MODEL_SCHEMA_PART} is not JSON")


def queries_of_model_schema(schema: Mapping[str, Any]) -> tuple[ExtractedQuery, ...]:
    model = schema.get("model", {})
    shared = tuple(
        ExtractedQuery(str(expression.get("name", "")), expression_text(expression.get("expression", "")))
        for expression in model.get("expressions", ())
        if expression.get("kind", "m") == "m"
    )
    return shared + tuple(_partition_queries(model.get("tables", ())))


def _partition_queries(tables: Iterable[Mapping[str, Any]]) -> Iterator[ExtractedQuery]:
    for table in tables:
        for partition in table.get("partitions", ()):
            source = partition.get("source", {})
            if source.get("type") == "m":
                name = str(table.get("name", ""))
                yield ExtractedQuery(name, expression_text(source.get("expression", "")), is_shared_query=False, table=name)


def expression_text(expression: object) -> str:
    """TMSL writes a long expression as a list of its lines."""
    if isinstance(expression, list):
        return "\n".join(str(line) for line in expression)
    return str(expression)


def first_line_of(error: Exception) -> str:
    """The first line of an error's message, short enough for a report, or its kind when it has no message."""
    lines = str(error).splitlines()
    return lines[0][:200] if lines else type(error).__name__


def queries_of_compressed_model(content: bytes) -> tuple[ExtractedQuery, ...]:
    """Each table's M from a .pbix's compressed data model, read with pbixray."""
    # pbixray is a dependency of this helper only, so it is imported here.
    from pbixray import PBIXRay  # type: ignore[import-untyped]

    with tempfile.TemporaryDirectory(prefix="extract-power-query-") as folder:
        path = Path(folder) / "model.pbix"
        path.write_bytes(content)
        try:
            model: Any = PBIXRay(str(path), on_disk=True, temp_dir=folder)
        except Exception as error:  # pbixray's own refusal, whatever its kind, is the reason given
            raise NotAPowerQueryFile(f"pbixray could not read the data model: {first_line_of(error)}") from error
        try:
            records: list[dict[str, Any]] = model.power_query.to_dict("records")
        finally:
            model.close()
    return tuple(
        ExtractedQuery(str(record["TableName"]), str(record["Expression"]), is_shared_query=False, table=str(record["TableName"]))
        for record in records
    )


# ---------------------------------------------------------------------------
# A section's queries, split at each query's own `;` (as SwissArmyBench's workbook_queries.split)
# ---------------------------------------------------------------------------


class SectionNotSplit(ValueError):
    """The section's text is not `section Name;` followed by `shared Name = ...;` members."""


TRIVIA = re.compile(r"(?:\s+|//[^\n]*(?:\n|$)|/\*.*?\*/)*", re.DOTALL)
SECTION_HEAD = re.compile(r"(?:\[.*\]\s*)?section\s+(#\"(?:[^\"]|\"\")*\"|[^\s;]+)\s*;", re.DOTALL)
MEMBER_HEAD = re.compile(r"(?:\[.*?\]\s*)?(?:shared\s+)?(#\"(?:[^\"]|\"\")*\"|[A-Za-z_][\w.]*)\s*=", re.DOTALL)


def queries_of_section(section: str) -> tuple[ExtractedQuery, ...]:
    statements = statement_spans(section)
    if not statements or SECTION_HEAD.fullmatch(_without_leading_trivia(section[slice(*statements[0])])) is None:
        raise SectionNotSplit("the Power Query does not start with `section Section1;`")
    return tuple(_member(section[slice(*span)]) for span in statements[1:])


def _member(statement: str) -> ExtractedQuery:
    lead = _trivia_end(statement, 0)
    named = MEMBER_HEAD.match(statement, lead)
    if named is None:
        raise SectionNotSplit(f"this is not a query (each one is `shared Name = ...;`): {statement.strip()[:80]}")
    return ExtractedQuery(unquoted_name(named.group(1)), statement[named.end() :].strip().removesuffix(";").rstrip())


def statement_spans(text: str) -> list[tuple[int, int]]:
    """Where each statement is (its start, and its end just after its `;`)."""
    spans: list[tuple[int, int]] = []
    start = position = 0
    while position < len(text):
        skipped = _skip_comment_or_text(text, position)
        if skipped != position:
            position = skipped
        elif text[position] == ";":
            spans.append((start, position + 1))
            position = start = position + 1
        else:
            position += 1
    return spans


def _skip_comment_or_text(text: str, position: int) -> int:
    if text.startswith("//", position):
        end = text.find("\n", position)
        return len(text) if end < 0 else end + 1
    if text.startswith("/*", position):
        end = text.find("*/", position + 2)
        if end < 0:
            raise SectionNotSplit("a /* comment is never closed")
        return end + 2
    if text[position] == '"':
        return _text_end(text, position)
    return position


def _text_end(text: str, opening: int) -> int:
    position = opening + 1
    while True:
        end = text.find('"', position)
        if end < 0:
            raise SectionNotSplit('a text is never closed (its " is missing)')
        if not text.startswith('""', end):
            return end + 1
        position = end + 2


def _trivia_end(text: str, position: int) -> int:
    found = TRIVIA.match(text, position)
    return found.end() if found else position


def _without_leading_trivia(text: str) -> str:
    return text[_trivia_end(text, 0) :]


def unquoted_name(name: str) -> str:
    return name[2:-1].replace('""', '"') if name.startswith('#"') else name


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------


def parse_arguments(arguments: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Print the Power Query (M) of a workbook or a Power BI file.")
    parser.add_argument("input", type=Path, help="a workbook (.xlsx, .xlsm) or a Power BI file (.pbix, .pbit)")
    parser.add_argument("--json", action="store_true", help="print every query as JSON")
    return parser.parse_args(arguments)


def print_queries(extracted: ExtractedPowerQuery) -> None:
    for query in extracted.queries:
        where = f" (table {query.table})" if query.table else ""
        print(f"// {query.name}{where}\n{query.expression}\n")


def main(arguments: list[str]) -> int:
    options = parse_arguments(arguments)
    try:
        extracted = extract_power_query(options.input.read_bytes(), options.input.name)
    except (OSError, NotAPowerQueryFile) as error:
        print(f"cannot read {options.input}: {error}", file=sys.stderr)
        return EXIT_CODE_UNREADABLE
    if options.json:
        print(json.dumps(extracted.to_json(), indent=2))
    else:
        print_queries(extracted)
    return 0 if extracted.queries else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
