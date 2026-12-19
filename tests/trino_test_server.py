"""A real Trino server for the tests: the one TRINO_TEST_SERVER names (host:port), else localhost:8080.

Start one with:  docker run -d --name trino -p 8080:8080 trinodb/trino
Its tpch catalog (schemas tiny, sf1, ...) holds the tables the tests read. Tests that need it are skipped
when no server answers, so the rest of the suite still runs without Docker."""

from __future__ import annotations

import os
import socket
from collections.abc import Callable
from functools import cache
from typing import Any

import pytest

import convert_power_query_to_trino as converter

SERVER = os.environ.get("TRINO_TEST_SERVER", "localhost:8080")
HOST, _, PORT = SERVER.partition(":")


@cache
def server_answers() -> bool:
    try:
        with socket.create_connection((HOST, int(PORT or "8080")), timeout=2):
            return True
    except OSError:
        return False


needs_trino = pytest.mark.skipif(not server_answers(), reason=f"no Trino server at {SERVER}")


def connect_to_test_server(connection: str) -> converter.DatabaseConnection:
    """Every ODBC connection string is the one test server, as every ODBC source is Trino."""
    import trino

    open_trino: Callable[..., converter.DatabaseConnection] = trino.dbapi.connect
    return open_trino(host=HOST, port=int(PORT or "8080"), user="excel-recalculate-tests", catalog="tpch", schema="tiny")


def server_client() -> converter.DatabaseApiClient:
    return converter.DatabaseApiClient(connect_to_test_server)


def query_rows(text: str, name: str = "Query") -> list[tuple[Any, ...]]:
    """The rows of one query of M text, worked out by Trino."""
    return list(query_result(text, name).rows)


def query_result(text: str, name: str = "Query") -> converter.QueryResult:
    client = server_client()
    query = converter.convert(text, client).query(name)
    return client.run(query.connection or "", query.sql)
