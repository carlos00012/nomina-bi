"""Acceso a MySQL: conexiones, consultas y bitácora de cambios."""
from __future__ import annotations

from contextlib import contextmanager
from typing import Any, Iterable

import pymysql
from flask import current_app


def connect(dict_cursor: bool = True):
    cfg = current_app.config
    return pymysql.connect(
        host=cfg["DB_HOST"],
        port=cfg["DB_PORT"],
        user=cfg["DB_USER"],
        password=cfg["DB_PASSWORD"],
        database=cfg["DB_NAME"],
        charset="utf8mb4",
        cursorclass=pymysql.cursors.DictCursor if dict_cursor else pymysql.cursors.Cursor,
        autocommit=False,
    )


@contextmanager
def get_conn(dict_cursor: bool = True):
    conn = connect(dict_cursor)
    try:
        yield conn
    finally:
        conn.close()


def fetch_all(sql: str, params: Iterable[Any] = ()) -> list[dict]:
    with get_conn() as conn, conn.cursor() as cur:
        cur.execute(sql, params)
        return list(cur.fetchall())


def fetch_one(sql: str, params: Iterable[Any] = ()) -> dict | None:
    with get_conn() as conn, conn.cursor() as cur:
        cur.execute(sql, params)
        return cur.fetchone()


def execute(sql: str, params: Iterable[Any] = ()) -> tuple[int, int]:
    """Ejecuta una sentencia y confirma. Devuelve (lastrowid, rowcount)."""
    with get_conn() as conn, conn.cursor() as cur:
        cur.execute(sql, params)
        conn.commit()
        return cur.lastrowid, cur.rowcount


def log_bitacora(
    conn,
    entidad: str,
    accion: str,
    id_registro: Any = None,
    detalle: str = "",
    origen: str = "WEB",
) -> None:
    """Registra un movimiento dentro de una transacción abierta."""
    with conn.cursor() as cur:
        cur.execute(
            """
            INSERT INTO bitacora (entidad, accion, id_registro, detalle, origen)
            VALUES (%s, %s, %s, %s, %s)
            """,
            (entidad, accion, str(id_registro) if id_registro is not None else None,
             detalle[:500], origen),
        )


def ensure_schema(sql_path) -> list[str]:
    """Crea la base y las tablas de apoyo si no existen. Devuelve avisos."""
    from pathlib import Path

    cfg = current_app.config
    warnings: list[str] = []

    conn = pymysql.connect(
        host=cfg["DB_HOST"], port=cfg["DB_PORT"], user=cfg["DB_USER"],
        password=cfg["DB_PASSWORD"], charset="utf8mb4", autocommit=True,
    )
    try:
        with conn.cursor() as cur:
            cur.execute(
                f"CREATE DATABASE IF NOT EXISTS `{cfg['DB_NAME']}` "
                "CHARACTER SET utf8mb4 COLLATE utf8mb4_0900_ai_ci"
            )
        conn.select_db(cfg["DB_NAME"])

        raw = Path(sql_path).read_text(encoding="utf-8")
        statements = []
        for chunk in raw.split(";"):
            lines = [ln for ln in chunk.splitlines() if not ln.strip().startswith("--")]
            stmt = "\n".join(lines).strip()
            if stmt:
                statements.append(stmt)

        with conn.cursor() as cur:
            for stmt in statements:
                if stmt.upper().startswith("USE "):
                    continue
                try:
                    cur.execute(stmt)
                except pymysql.err.MySQLError as exc:
                    warnings.append(f"{stmt.splitlines()[0][:70]}: {exc}")
    finally:
        conn.close()
    return warnings


def db_status() -> dict:
    """Estado de la conexión y de las tablas del modelo."""
    try:
        row = fetch_one(
            """
            SELECT VERSION() AS version,
                   DATABASE() AS database_name,
                   (SELECT COUNT(*) FROM estudiante) AS estudiantes,
                   (SELECT COUNT(*) FROM canton) AS cantones,
                   (SELECT COUNT(*) FROM provincia) AS provincias
            """
        )
        return {"ok": True, **(row or {})}
    except Exception as exc:  # pragma: no cover - depende del entorno
        return {"ok": False, "error": str(exc)}
