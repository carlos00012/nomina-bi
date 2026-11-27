"""Configuración central del sistema Nómina BI."""
from __future__ import annotations

import os
from pathlib import Path

from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")


def _path(value: str | None, default: Path) -> Path:
    if not value:
        return default
    p = Path(value)
    return p if p.is_absolute() else BASE_DIR / p


class Config:
    APP_NAME = "Nómina BI"
    APP_TAGLINE = "Inteligencia de negocio para la nómina estudiantil"

    SECRET_KEY = os.getenv("SECRET_KEY", "nomina-bi-dev")

    DB_HOST = os.getenv("DB_HOST", "127.0.0.1")
    DB_PORT = int(os.getenv("DB_PORT", "3306"))
    DB_USER = os.getenv("DB_USER", "root")
    DB_PASSWORD = os.getenv("DB_PASSWORD", "")
    DB_NAME = os.getenv("DB_NAME", "nomina_octavo")

    DATA_DIR = BASE_DIR / "data"
    EXCEL_FILE = _path(os.getenv("EXCEL_FILE"), DATA_DIR / "nomina_octavo.xlsx")

    MAX_CONTENT_LENGTH = 16 * 1024 * 1024  # 16 MB para importaciones
    JSON_SORT_KEYS = False

    HOST = os.getenv("HOST", "127.0.0.1")
    PORT = int(os.getenv("PORT", "5000"))
