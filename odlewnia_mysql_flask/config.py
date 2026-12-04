"""
Konfiguracja aplikacji Flask i połączenia z bazą MySQL / MariaDB.

Domyślne ustawienia pasują do standardowej lokalnej instalacji XAMPP:
  - host:     localhost
  - port:     3306
  - user:     root
  - password: (puste)
  - database: odlewnia_wytopy

Wartości można nadpisać zmiennymi środowiskowymi lub plikiem `.env`
w katalogu głównym projektu.
"""

from __future__ import annotations

import os
from pathlib import Path

try:
    from dotenv import load_dotenv

    load_dotenv(Path(__file__).resolve().parent / ".env")
except ImportError:
    pass


class Config:
    SECRET_KEY: str = os.getenv("SECRET_KEY", "odlewnia-wytopy-dev-secret-key")

    MYSQL_HOST: str = os.getenv("MYSQL_HOST", "localhost")
    MYSQL_PORT: int = int(os.getenv("MYSQL_PORT", "3306"))
    MYSQL_USER: str = os.getenv("MYSQL_USER", "root")
    MYSQL_PASSWORD: str = os.getenv("MYSQL_PASSWORD", "")
    MYSQL_DATABASE: str = os.getenv("MYSQL_DATABASE", "odlewnia_wytopy")
