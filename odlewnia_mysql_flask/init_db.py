#!/usr/bin/env python3
"""
Automatyczny inicjalizator bazy MySQL (XAMPP) dla projektu "Odlewnia - wytopy".

Wykonuje kolejno:
  1. sql/schema.sql  -> tworzy bazę `odlewnia_wytopy` oraz 7 tabel z relacjami
  2. sql/seed.sql    -> wstawia dane testowe (42 wytopy, próbki, wyniki, odlewy)
  3. sql/reports.sql -> weryfikuje wszystkie 4 zapytania raportowe na żywym MySQL
"""

from __future__ import annotations

from pathlib import Path

import pymysql
from pymysql.cursors import DictCursor

from config import Config

ROOT = Path(__file__).resolve().parent


def run_sql_file(conn: pymysql.connections.Connection, path: Path) -> list[list[dict]]:
    """Wykonuje wszystkie instrukcje SQL z pliku (z pominięciem komentarzy)."""
    sql = path.read_text(encoding="utf-8")
    stmts: list[str] = []
    buf: list[str] = []
    for line in sql.splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith("--"):
            continue
        buf.append(line)
        if stripped.endswith(";"):
            stmts.append("\n".join(buf))
            buf = []
    if buf:
        stmts.append("\n".join(buf))

    results: list[list[dict]] = []
    with conn.cursor() as cur:
        for stmt in stmts:
            cur.execute(stmt)
            if cur.description:
                results.append(list(cur.fetchall()))
    conn.commit()
    return results


def main() -> int:
    conn = pymysql.connect(
        host=Config.MYSQL_HOST,
        port=Config.MYSQL_PORT,
        user=Config.MYSQL_USER,
        password=Config.MYSQL_PASSWORD,
        charset="utf8mb4",
        cursorclass=DictCursor,
    )
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT VERSION() AS ver")
            ver = cur.fetchone()["ver"]
        print(f"Połączono z MySQL/MariaDB: {ver}")

        run_sql_file(conn, ROOT / "sql" / "schema.sql")
        print("[OK] Zaimportowano sql/schema.sql (baza i 7 tabel utworzone)")

        run_sql_file(conn, ROOT / "sql" / "seed.sql")
        print("[OK] Zaimportowano sql/seed.sql (dane testowe wstawione)")

        report_results = run_sql_file(conn, ROOT / "sql" / "reports.sql")
        print("[OK] Zweryfikowano sql/reports.sql:")
        for idx, rows in enumerate(report_results, 1):
            print(f"  - Raport Q{idx}: {len(rows)} wierszy")
    finally:
        conn.close()

    # Szybki test głównych tras Flaska na żywej bazie MySQL
    import app as flask_app

    flask_app.app.config["TESTING"] = True
    client = flask_app.app.test_client()
    for url in ("/wytopy", "/wytopy/4", "/wytopy/9", "/wytopy/nowy", "/raporty"):
        resp = client.get(url)
        assert resp.status_code == 200, f"GET {url} zwróciło {resp.status_code}"
    print("[OK] Wszystkie trasy Flask (/wytopy, szczegóły, formularz, /raporty) działają z MySQL!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
