"""
Warstwa dostępu do bazy danych MySQL / MariaDB (PyMySQL).

Wszystkie funkcje korzystają z parametryzowanych zapytań (%s), co chroni
aplikację przed podatnością SQL Injection oraz utrzymuje kod prostym i łatwym
do modyfikacji podczas obrony projektu.
"""

from __future__ import annotations

from contextlib import contextmanager
from typing import Any, Iterator

import pymysql
from pymysql.cursors import DictCursor

from config import Config


@contextmanager
def get_connection() -> Iterator[pymysql.connections.Connection]:
    """Otwiera połączenie z MySQL z kursorem słownikowym (DictCursor)."""
    conn = pymysql.connect(
        host=Config.MYSQL_HOST,
        port=Config.MYSQL_PORT,
        user=Config.MYSQL_USER,
        password=Config.MYSQL_PASSWORD,
        database=Config.MYSQL_DATABASE,
        charset="utf8mb4",
        cursorclass=DictCursor,
        autocommit=False,
    )
    try:
        yield conn
    finally:
        conn.close()


def fetch_all(sql: str, params: tuple[Any, ...] | list[Any] | None = None) -> list[dict[str, Any]]:
    """Wykonuje zapytanie SELECT i zwraca listę słowników."""
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(sql, params or ())
            return list(cur.fetchall())


def fetch_one(sql: str, params: tuple[Any, ...] | list[Any] | None = None) -> dict[str, Any] | None:
    """Wykonuje zapytanie SELECT i zwraca pojedynczy rekord lub None."""
    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(sql, params or ())
            return cur.fetchone()


def execute_write(sql: str, params: tuple[Any, ...] | list[Any] | None = None) -> int:
    """Wykonuje INSERT / UPDATE / DELETE w transakcji i zwraca lastrowid."""
    with get_connection() as conn:
        try:
            with conn.cursor() as cur:
                cur.execute(sql, params or ())
                last_id = cur.lastrowid
            conn.commit()
            return int(last_id)
        except Exception:
            conn.rollback()
            raise
