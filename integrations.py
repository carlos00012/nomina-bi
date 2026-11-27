"""Integración con Excel vía ODBC (consulta directa a MySQL)."""
from __future__ import annotations

DSN_NAME = "conexion_nomina_octavo"


def odbc_status(dsn: str = DSN_NAME) -> dict:
    """Lee el DSN de ODBC desde el registro de Windows."""
    info = {"dsn": dsn, "exists": False, "driver": None, "server": None,
            "database": None, "user": None, "scope": None}
    try:
        import winreg
    except ImportError:
        return info

    locations = [
        (winreg.HKEY_CURRENT_USER, "Usuario"),
        (winreg.HKEY_LOCAL_MACHINE, "Sistema"),
    ]
    for root, scope in locations:
        try:
            key = winreg.OpenKey(root, rf"SOFTWARE\ODBC\ODBC.INI\{dsn}")
        except OSError:
            continue
        try:
            def read(name: str):
                try:
                    return winreg.QueryValueEx(key, name)[0]
                except OSError:
                    return None

            info.update(
                exists=True,
                driver=read("Driver"),
                server=read("Server"),
                database=read("Database"),
                user=read("User"),
                scope=scope,
            )
            break
        finally:
            winreg.CloseKey(key)
    return info


def power_query_snippet(dsn: str = DSN_NAME, database: str = "nomina_octavo",
                        table: str = "estudiante") -> str:
    """Consulta M lista para pegar en Excel › Datos › Obtener datos › Otros orígenes › ODBC."""
    return (
        "let\n"
        f'    Origen = Odbc.DataSource("dsn={dsn}", [HierarchicalNavigation=true]),\n'
        f'    Base = Origen{{[Name="{database}",Kind="Database"]}}[Data],\n'
        f'    Tabla = Base{{[Name="{table}",Kind="Table"]}}[Data]\n'
        "in\n"
        "    Tabla"
    )
