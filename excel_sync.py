"""Sincronización bidireccional entre MySQL y el Excel espejo.

Reglas del sistema
------------------
* MySQL es la fuente de verdad operativa.
* Cada cambio hecho en la web se refleja automáticamente en el Excel.
* El Excel se puede editar y volver a importar: los cambios se aplican a MySQL
  y luego se normaliza el archivo.
* El libro conserva el formato nativo de la base (hojas ``estudiante``,
  ``canton`` y ``provincia``) y agrega un ``Dashboard`` y la ``Bitácora``.
"""
from __future__ import annotations

import os
import shutil
import threading
import unicodedata
from datetime import date, datetime
from pathlib import Path

from flask import current_app
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from db import get_conn

EXCEL_LOCK = threading.Lock()

# ── Paleta alineada con la interfaz web ─────────────────────────────────────
INDIGO = "4338CA"
INDIGO_DARK = "1E1B4B"
TEAL = "0D9488"
AMBER = "F59E0B"
INK = "0F172A"
SLATE = "64748B"
SOFT = "F4F6FB"
LINE = "E2E8F0"
WHITE = "FFFFFF"
ROSE = "E11D48"

FONT = "Segoe UI"

THIN = Side(style="thin", color=LINE)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

ESTADOS = ["ACTIVO", "INACTIVO", "RETIRADO", "EGRESADO"]

# Columnas nativas (idénticas al esquema MySQL y al Excel de referencia)
COLS_ESTUDIANTE = [
    "id_est", "apellido_est", "nombre_est", "cedula_est", "direccion_est",
    "id_can", "fecha_nacimiento_est", "fecha_creacion_est",
    "fecha_actualizacion_est", "estado_est",
]
COLS_CANTON = ["id_can", "nombre_can", "id_prov"]
COLS_PROVINCIA = ["id_prov", "nombre_prov"]


# ── utilidades ──────────────────────────────────────────────────────────────


def _norm(value) -> str:
    if value is None:
        return ""
    text = unicodedata.normalize("NFKD", str(value))
    text = "".join(c for c in text if not unicodedata.combining(c))
    return " ".join(text.strip().lower().split())


def _to_int(value) -> int | None:
    if value is None or value == "":
        return None
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return None


def _to_date(value) -> date | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def validar_cedula(cedula: str) -> bool:
    """Valida una cédula ecuatoriana (10 dígitos + dígito verificador)."""
    if not cedula or len(cedula) != 10 or not cedula.isdigit():
        return False
    if cedula[:2] == "00":
        return False
    coeficientes = [2, 1, 2, 1, 2, 1, 2, 1, 2]
    total = 0
    for i, coef in enumerate(coeficientes):
        valor = int(cedula[i]) * coef
        total += valor - 9 if valor > 9 else valor
    return (10 - total % 10) % 10 == int(cedula[9])


def _fill(color: str) -> PatternFill:
    return PatternFill("solid", fgColor=color)


def _header_row(ws, row: int, headers: list[str], color: str = INDIGO):
    for idx, title in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=idx, value=title)
        cell.font = Font(name=FONT, bold=True, color=WHITE, size=10)
        cell.fill = _fill(color)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[row].height = 26


def _title(ws, text: str, subtitle: str, width: int):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width)
    cell = ws.cell(row=1, column=1, value=text)
    cell.font = Font(name=FONT, bold=True, size=20, color=WHITE)
    cell.fill = _fill(INDIGO_DARK)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 42

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=width)
    sub = ws.cell(row=2, column=1, value=subtitle)
    sub.font = Font(name=FONT, size=9, color=SLATE)
    sub.fill = _fill(SOFT)
    sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20


def _card(ws, top: int, left: int, value, label: str, color: str):
    ws.merge_cells(start_row=top, start_column=left, end_row=top + 1, end_column=left + 1)
    cell = ws.cell(row=top, column=left, value=value)
    cell.font = Font(name=FONT, bold=True, size=22, color=color)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    for r in range(top, top + 2):
        for c in range(left, left + 2):
            ws.cell(row=r, column=c).border = BORDER
            ws.cell(row=r, column=c).fill = _fill(SOFT)

    ws.merge_cells(start_row=top + 2, start_column=left, end_row=top + 2, end_column=left + 1)
    cap = ws.cell(row=top + 2, column=left, value=label)
    cap.font = Font(name=FONT, size=9, color=SLATE, bold=True)
    cap.alignment = Alignment(horizontal="center", vertical="center")


# ── lectura de datos ────────────────────────────────────────────────────────

ESTUDIANTE_SQL = """
    SELECT e.id_est, e.apellido_est, e.nombre_est, e.cedula_est, e.direccion_est,
           e.id_can, c.nombre_can, c.id_prov, p.nombre_prov,
           e.fecha_nacimiento_est, e.fecha_creacion_est,
           e.fecha_actualizacion_est, e.estado_est,
           TIMESTAMPDIFF(YEAR, e.fecha_nacimiento_est, CURDATE()) AS edad
    FROM estudiante e
    LEFT JOIN canton c ON c.id_can = e.id_can
    LEFT JOIN provincia p ON p.id_prov = c.id_prov
    ORDER BY e.apellido_est, e.nombre_est
"""


def collect_data(conn) -> dict:
    with conn.cursor() as cur:
        cur.execute(ESTUDIANTE_SQL)
        estudiantes = list(cur.fetchall())

        cur.execute(
            """
            SELECT p.id_prov, p.nombre_prov, COUNT(e.id_est) AS total
            FROM provincia p
            LEFT JOIN canton c ON c.id_prov = p.id_prov
            LEFT JOIN estudiante e ON e.id_can = c.id_can
            GROUP BY p.id_prov, p.nombre_prov
            ORDER BY total DESC, p.nombre_prov
            """
        )
        provincias = list(cur.fetchall())

        cur.execute(
            """
            SELECT c.id_can, c.nombre_can, c.id_prov, p.nombre_prov,
                   COUNT(e.id_est) AS total
            FROM canton c
            JOIN provincia p ON p.id_prov = c.id_prov
            LEFT JOIN estudiante e ON e.id_can = c.id_can
            GROUP BY c.id_can, c.nombre_can, c.id_prov, p.nombre_prov
            ORDER BY total DESC, c.nombre_can
            """
        )
        cantones = list(cur.fetchall())

        cur.execute(
            """
            SELECT b.id_bitacora, b.entidad, b.accion, b.id_registro, b.detalle,
                   b.origen, b.usuario, b.fecha
            FROM bitacora b
            ORDER BY b.id_bitacora DESC
            LIMIT 200
            """
        )
        bitacora = list(cur.fetchall())

    total = len(estudiantes)
    edades = [e["edad"] for e in estudiantes if e["edad"] is not None]
    kpis = {
        "total": total,
        "provincias": len(provincias),
        "cantones": len(cantones),
        "edad_promedio": round(sum(edades) / len(edades), 1) if edades else 0,
        "edad_min": min(edades) if edades else 0,
        "edad_max": max(edades) if edades else 0,
        "activos": sum(1 for e in estudiantes if (e["estado_est"] or "").upper() == "ACTIVO"),
        "sin_canton": sum(1 for e in estudiantes if not e["id_can"]),
    }

    rangos = {"15-17": 0, "18-20": 0, "21-23": 0, "24-26": 0, "27+": 0}
    for edad in edades:
        if edad <= 17:
            rangos["15-17"] += 1
        elif edad <= 20:
            rangos["18-20"] += 1
        elif edad <= 23:
            rangos["21-23"] += 1
        elif edad <= 26:
            rangos["24-26"] += 1
        else:
            rangos["27+"] += 1

    return {
        "estudiantes": estudiantes,
        "provincias": provincias,
        "cantones": cantones,
        "bitacora": bitacora,
        "kpis": kpis,
        "rangos": rangos,
    }


# ── construcción del Excel ──────────────────────────────────────────────────


def _sheet_dashboard(wb: Workbook, data: dict, generado: datetime):
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_view.showGridLines = False
    _title(
        ws,
        "NÓMINA BI · Panel de control",
        f"Espejo automático de MySQL · generado {generado:%d/%m/%Y %H:%M} · nomina_octavo",
        10,
    )

    kpis = data["kpis"]
    cards = [
        (1, kpis["total"], "ESTUDIANTES", INDIGO),
        (3, kpis["provincias"], "PROVINCIAS", TEAL),
        (5, kpis["cantones"], "CANTONES", AMBER),
        (7, kpis["edad_promedio"], "EDAD PROMEDIO", ROSE),
    ]
    for col, value, label, color in cards:
        _card(ws, 4, col, value, label, color)

    # Tabla por provincia
    row = 8
    ws.cell(row=row, column=1, value="Estudiantes por provincia").font = Font(
        name=FONT, bold=True, size=12, color=INK
    )
    row += 1
    _header_row(ws, row, ["Provincia", "Estudiantes", "% del total"])
    prov_header = row
    row += 1
    total = max(kpis["total"], 1)
    for item in data["provincias"]:
        ws.cell(row=row, column=1, value=item["nombre_prov"]).font = Font(name=FONT, size=10)
        ws.cell(row=row, column=2, value=int(item["total"] or 0)).alignment = Alignment(horizontal="center")
        pct = ws.cell(row=row, column=3, value=(item["total"] or 0) / total)
        pct.number_format = "0.0%"
        pct.alignment = Alignment(horizontal="center")
        for c in range(1, 4):
            ws.cell(row=row, column=c).border = BORDER
        row += 1
    prov_last = row - 1

    # Tabla por cantón (a la derecha)
    row2 = 8
    ws.cell(row=row2, column=5, value="Estudiantes por cantón").font = Font(
        name=FONT, bold=True, size=12, color=INK
    )
    row2 += 1
    _header_row(ws, row2, ["Cantón", "Provincia", "Estudiantes", "%"], color=TEAL)
    can_header = row2
    row2 += 1
    for item in data["cantones"]:
        ws.cell(row=row2, column=5, value=item["nombre_can"]).font = Font(name=FONT, size=10)
        ws.cell(row=row2, column=6, value=item["nombre_prov"]).font = Font(name=FONT, size=9, color=SLATE)
        ws.cell(row=row2, column=7, value=int(item["total"] or 0)).alignment = Alignment(horizontal="center")
        pct = ws.cell(row=row2, column=8, value=(item["total"] or 0) / total)
        pct.number_format = "0.0%"
        pct.alignment = Alignment(horizontal="center")
        for c in range(5, 9):
            ws.cell(row=row2, column=c).border = BORDER
        row2 += 1
    can_last = row2 - 1

    # Rangos de edad
    row3 = max(prov_last, can_last) + 3
    ws.cell(row=row3, column=1, value="Distribución por rango de edad").font = Font(
        name=FONT, bold=True, size=12, color=INK
    )
    row3 += 1
    _header_row(ws, row3, ["Rango", "Estudiantes"], color=AMBER)
    for rango, valor in data["rangos"].items():
        row3 += 1
        ws.cell(row=row3, column=1, value=f"{rango} años").font = Font(name=FONT, size=10)
        ws.cell(row=row3, column=2, value=valor).alignment = Alignment(horizontal="center")
        for c in range(1, 3):
            ws.cell(row=row3, column=c).border = BORDER
    rango_last = row3

    # Insights automáticos
    top_prov = data["provincias"][0] if data["provincias"] else None
    top_can = data["cantones"][0] if data["cantones"] else None
    insights = [
        f"Total de estudiantes registrados: {kpis['total']}.",
        f"Edad promedio: {kpis['edad_promedio']} años (rango {kpis['edad_min']}–{kpis['edad_max']}).",
    ]
    if top_prov:
        insights.append(
            f"{top_prov['nombre_prov']} concentra el "
            f"{(top_prov['total'] or 0) / total:.0%} de los estudiantes."
        )
    if top_can:
        insights.append(
            f"El cantón con más estudiantes es {top_can['nombre_can']} "
            f"({top_can['total']} registros)."
        )
    if kpis["sin_canton"]:
        insights.append(f"{kpis['sin_canton']} estudiante(s) sin cantón asignado.")

    row4 = rango_last + 3
    ws.cell(row=row4, column=1, value="Lectura rápida").font = Font(
        name=FONT, bold=True, size=12, color=INK
    )
    for i, texto in enumerate(insights, start=1):
        cell = ws.cell(row=row4 + i, column=1, value="•  " + texto)
        cell.font = Font(name=FONT, size=10, color=INK)
        ws.merge_cells(start_row=row4 + i, start_column=1, end_row=row4 + i, end_column=8)
        cell.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[row4 + i].height = 18

    # Gráfico de barras: provincia
    if prov_last >= prov_header + 1:
        bar = BarChart()
        bar.type = "col"
        bar.style = 10
        bar.title = "Estudiantes por provincia"
        bar.y_axis.title = "Estudiantes"
        bar.height = 7.5
        bar.width = 15
        bar.legend = None
        data_ref = Reference(ws, min_col=2, min_row=prov_header, max_row=prov_last)
        cats = Reference(ws, min_col=1, min_row=prov_header + 1, max_row=prov_last)
        bar.add_data(data_ref, titles_from_data=True)
        bar.set_categories(cats)
        bar.series[0].graphicalProperties.solidFill = INDIGO
        ws.add_chart(bar, "J4")

    # Gráfico circular: cantón
    if can_last >= can_header + 1:
        pie = PieChart()
        pie.title = "Distribución por cantón"
        pie.height = 7.5
        pie.width = 15
        data_ref = Reference(ws, min_col=7, min_row=can_header, max_row=can_last)
        cats = Reference(ws, min_col=5, min_row=can_header + 1, max_row=can_last)
        pie.add_data(data_ref, titles_from_data=True)
        pie.set_categories(cats)
        pie.dataLabels = DataLabelList()
        pie.dataLabels.showPercent = True
        ws.add_chart(pie, "J21")

    widths = {"A": 26, "B": 14, "C": 12, "D": 3, "E": 22, "F": 16, "G": 13, "H": 10}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    return ws


def _sheet_estudiante(wb: Workbook, data: dict):
    """Hoja nativa `estudiante`: mismas columnas que MySQL + 2 de referencia."""
    ws = wb.create_sheet("estudiante")
    ws.sheet_view.showGridLines = False
    _title(
        ws,
        "estudiante",
        "Hoja nativa de la base nomina_octavo · edítala y luego impórtala desde Sincronización. "
        "Las columnas *_ref son solo de referencia.",
        12,
    )
    headers = COLS_ESTUDIANTE + ["canton_ref", "provincia_ref"]
    header_row = 4
    _header_row(ws, header_row, headers)

    for idx, est in enumerate(data["estudiantes"], start=header_row + 1):
        values = [
            est["id_est"], est["apellido_est"], est["nombre_est"], est["cedula_est"],
            est["direccion_est"], est["id_can"], est["fecha_nacimiento_est"],
            est["fecha_creacion_est"], est["fecha_actualizacion_est"],
            est["estado_est"], est["nombre_can"], est["nombre_prov"],
        ]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=idx, column=col, value=value)
            cell.font = Font(name=FONT, size=10, color=INK)
            cell.border = BORDER
            if col in (1, 6, 7, 8, 9, 10):
                cell.alignment = Alignment(horizontal="center")
            else:
                cell.alignment = Alignment(vertical="center")
            if col == 4:
                cell.number_format = "@"
            if col == 7:
                cell.number_format = "yyyy-mm-dd"
            if col in (8, 9):
                cell.number_format = "yyyy-mm-dd hh:mm"
        if idx % 2 == 0:
            for col in range(1, len(headers) + 1):
                ws.cell(row=idx, column=col).fill = _fill(SOFT)

    last = header_row + len(data["estudiantes"])
    ws.auto_filter.ref = f"A{header_row}:L{max(last, header_row)}"
    ws.freeze_panes = f"A{header_row + 1}"

    dv = DataValidation(type="list", formula1='"' + ",".join(ESTADOS) + '"', allow_blank=True)
    dv.error = "Selecciona un estado válido"
    dv.errorTitle = "Estado no permitido"
    ws.add_data_validation(dv)
    if last > header_row:
        dv.add(f"J{header_row + 1}:J{max(last, header_row + 200)}")
        ws.conditional_formatting.add(
            f"F{header_row + 1}:F{last}",
            DataBarRule(start_type="num", start_value=0, end_type="num", end_value=40,
                        color=TEAL, showValue=True),
        )

    widths = [8, 20, 18, 14, 36, 9, 18, 18, 18, 12, 16, 16]
    for i, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    return ws


def _sheet_canton(wb: Workbook, data: dict):
    ws = wb.create_sheet("canton")
    ws.sheet_view.showGridLines = False
    _title(ws, "canton", "Catálogo geográfico nativo · id_can, nombre_can, id_prov", 5)
    _header_row(ws, 4, COLS_CANTON + ["estudiantes"])
    for idx, item in enumerate(data["cantones"], start=5):
        values = [item["id_can"], item["nombre_can"], item["id_prov"], int(item["total"] or 0)]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=idx, column=col, value=value)
            cell.font = Font(name=FONT, size=10)
            cell.border = BORDER
            if col != 2:
                cell.alignment = Alignment(horizontal="center")
    for col, width in {"A": 10, "B": 24, "C": 10, "D": 14}.items():
        ws.column_dimensions[col].width = width
    ws.auto_filter.ref = f"A4:D{max(5, 4 + len(data['cantones']))}"
    ws.freeze_panes = "A5"
    return ws


def _sheet_provincia(wb: Workbook, data: dict):
    ws = wb.create_sheet("provincia")
    ws.sheet_view.showGridLines = False
    _title(ws, "provincia", "Catálogo geográfico nativo · id_prov, nombre_prov", 4)
    _header_row(ws, 4, COLS_PROVINCIA + ["estudiantes"], color=TEAL)
    for idx, item in enumerate(data["provincias"], start=5):
        values = [item["id_prov"], item["nombre_prov"], int(item["total"] or 0)]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=idx, column=col, value=value)
            cell.font = Font(name=FONT, size=10)
            cell.border = BORDER
            if col != 2:
                cell.alignment = Alignment(horizontal="center")
    for col, width in {"A": 10, "B": 26, "C": 14}.items():
        ws.column_dimensions[col].width = width
    ws.auto_filter.ref = f"A4:C{max(5, 4 + len(data['provincias']))}"
    ws.freeze_panes = "A5"
    return ws


def _sheet_bitacora(wb: Workbook, data: dict):
    ws = wb.create_sheet("Bitácora")
    ws.sheet_view.showGridLines = False
    _title(ws, "Bitácora de cambios", "Últimos 200 movimientos registrados por el sistema", 8)
    _header_row(ws, 4, ["#", "Entidad", "Acción", "Registro", "Detalle", "Origen", "Usuario", "Fecha"],
                color=SLATE)
    for idx, item in enumerate(data["bitacora"], start=5):
        values = [item["id_bitacora"], item["entidad"], item["accion"], item["id_registro"],
                  item["detalle"], item["origen"], item["usuario"], item["fecha"]]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=idx, column=col, value=value)
            cell.font = Font(name=FONT, size=9)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center")
        ws.cell(row=idx, column=8).number_format = "yyyy-mm-dd hh:mm:ss"
    for col, width in {"A": 8, "B": 14, "C": 12, "D": 10, "E": 62, "F": 10, "G": 14, "H": 20}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A5"
    return ws


def _log_sync(origen: str, archivo: str | None, insertados: int = 0, actualizados: int = 0,
              omitidos: int = 0, errores: int = 0, mensaje: str = "") -> None:
    try:
        with get_conn() as conn, conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO sincronizacion
                    (origen, archivo, insertados, actualizados, omitidos, errores, mensaje)
                VALUES (%s, %s, %s, %s, %s, %s, %s)
                """,
                (origen, archivo, insertados, actualizados, omitidos, errores, mensaje[:2000]),
            )
            conn.commit()
    except Exception:
        # La sincronización no debe romper la operación principal.
        pass


def export_all(origen: str = "WEB", detalle: str = "Exportación automática") -> Path:
    """Genera el Excel espejo a partir de MySQL (escritura atómica)."""
    target = Path(current_app.config["EXCEL_FILE"])
    target.parent.mkdir(parents=True, exist_ok=True)

    with EXCEL_LOCK:
        with get_conn() as conn:
            data = collect_data(conn)

        generado = datetime.now()
        wb = Workbook()
        _sheet_dashboard(wb, data, generado)
        _sheet_estudiante(wb, data)
        _sheet_canton(wb, data)
        _sheet_provincia(wb, data)
        _sheet_bitacora(wb, data)
        wb.properties.title = "Nómina BI · espejo de nomina_octavo"
        wb.properties.creator = "Nómina BI"

        tmp = target.with_suffix(".tmp.xlsx")
        wb.save(tmp)
        os.replace(tmp, target)

    _log_sync(origen, str(target), mensaje=detalle)
    return target


def excel_status() -> dict:
    path = Path(current_app.config["EXCEL_FILE"])
    info = {
        "exists": path.exists(),
        "path": str(path),
        "size": path.stat().st_size if path.exists() else 0,
        "modified": datetime.fromtimestamp(path.stat().st_mtime) if path.exists() else None,
        "last_sync": None,
    }
    try:
        from db import fetch_one

        info["last_sync"] = fetch_one(
            "SELECT origen, archivo, insertados, actualizados, omitidos, errores, mensaje, fecha "
            "FROM sincronizacion ORDER BY id_sync DESC LIMIT 1"
        )
    except Exception:
        pass
    return info


# ── importación desde Excel ─────────────────────────────────────────────────

HEADER_ALIASES = {
    # formato nativo
    "id_est": "id",
    "apellido_est": "apellido",
    "nombre_est": "nombre",
    "cedula_est": "cedula",
    "direccion_est": "direccion",
    "id_can": "id_can",
    "fecha_nacimiento_est": "fecha_nacimiento",
    "fecha_creacion_est": "fecha_creacion",
    "estado_est": "estado",
    # formato amigable
    "id": "id",
    "apellido": "apellido",
    "apellidos": "apellido",
    "nombre": "nombre",
    "nombres": "nombre",
    "cedula": "cedula",
    "identificacion": "cedula",
    "direccion": "direccion",
    "canton": "canton",
    "nombre_can": "canton",
    "canton_ref": "canton",
    "provincia": "provincia",
    "nombre_prov": "provincia",
    "provincia_ref": "provincia",
    "fecha de nacimiento": "fecha_nacimiento",
    "fecha_nacimiento": "fecha_nacimiento",
    "nacimiento": "fecha_nacimiento",
    "fecha_creacion": "fecha_creacion",
    "estado": "estado",
}


def _pick_sheet(wb):
    for name in wb.sheetnames:
        if _norm(name) in ("estudiante", "estudiantes"):
            return wb[name]
    for ws in wb.worksheets:
        if _norm(ws.title) in ("dashboard", "bitacora"):
            continue
        return ws
    return wb.worksheets[0]


def _map_headers(ws) -> tuple[int, dict[str, int]]:
    for row_idx in range(1, min(ws.max_row, 20) + 1):
        mapping: dict[str, int] = {}
        for col_idx in range(1, min(ws.max_column, 40) + 1):
            key = HEADER_ALIASES.get(_norm(ws.cell(row=row_idx, column=col_idx).value))
            if key and key not in mapping:
                mapping[key] = col_idx
        if "apellido" in mapping and "nombre" in mapping:
            return row_idx, mapping
    raise ValueError(
        "No se encontró la fila de encabezados. La hoja debe contener al menos las columnas "
        "'apellido_est'/'Apellido' y 'nombre_est'/'Nombre'."
    )


def import_from_excel(source_path: str | Path, filename: str | None = None) -> dict:
    """Importa/actualiza estudiantes desde un Excel y normaliza el espejo."""
    source = Path(source_path)
    wb = load_workbook(source, data_only=True)
    ws = _pick_sheet(wb)
    header_row, cols = _map_headers(ws)

    result = {
        "insertados": 0,
        "actualizados": 0,
        "omitidos": 0,
        "errores": 0,
        "detalles": [],
        "ubicaciones_creadas": [],
        "hoja": ws.title,
    }

    with get_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT id_prov, nombre_prov FROM provincia")
            provincias = {_norm(r["nombre_prov"]): r["id_prov"] for r in cur.fetchall()}
            cur.execute("SELECT id_can, nombre_can, id_prov FROM canton")
            cantones = {
                (_norm(r["nombre_can"]), r["id_prov"]): r["id_can"] for r in cur.fetchall()
            }
            cantones_por_id = {r["id_can"]: r["id_prov"] for r in
                               [{"id_can": k, "id_prov": v} for (_, v), k in cantones.items()]}

            vistos: set[str] = set()
            for row_idx in range(header_row + 1, ws.max_row + 1):
                def val(key: str):
                    col = cols.get(key)
                    return ws.cell(row=row_idx, column=col).value if col else None

                apellido = str(val("apellido") or "").strip()
                nombre = str(val("nombre") or "").strip()
                if not apellido and not nombre:
                    continue

                if not apellido or not nombre:
                    result["errores"] += 1
                    result["detalles"].append(f"Fila {row_idx}: apellido y nombre son obligatorios.")
                    continue

                cedula_raw = val("cedula")
                cedula = ""
                if cedula_raw is not None and str(cedula_raw).strip() != "":
                    if isinstance(cedula_raw, float) and cedula_raw.is_integer():
                        cedula = str(int(cedula_raw))
                    else:
                        cedula = str(cedula_raw).strip().replace(" ", "")
                    if len(cedula) == 9 and cedula.isdigit():
                        cedula = "0" + cedula
                    if not validar_cedula(cedula):
                        result["errores"] += 1
                        result["detalles"].append(
                            f"Fila {row_idx}: cédula '{cedula}' no válida (dígito verificador)."
                        )
                        continue
                    if cedula in vistos:
                        result["errores"] += 1
                        result["detalles"].append(
                            f"Fila {row_idx}: cédula {cedula} duplicada en el archivo."
                        )
                        continue
                    vistos.add(cedula)

                # ── Resolver ubicación geográfica ──
                id_can = _to_int(val("id_can"))
                id_prov = None
                if id_can is not None:
                    cur.execute("SELECT id_can, id_prov FROM canton WHERE id_can = %s", (id_can,))
                    row = cur.fetchone()
                    if row:
                        id_prov = row["id_prov"]
                    else:
                        result["errores"] += 1
                        result["detalles"].append(
                            f"Fila {row_idx}: id_can {id_can} no existe en el catálogo."
                        )
                        continue
                else:
                    nombre_prov = str(val("provincia") or "").strip()
                    nombre_can = str(val("canton") or "").strip()
                    id_prov = provincias.get(_norm(nombre_prov)) if nombre_prov else None

                    if nombre_can:
                        if id_prov is not None:
                            id_can = cantones.get((_norm(nombre_can), id_prov))
                        else:
                            for (can_norm, prov_id), can_id in cantones.items():
                                if can_norm == _norm(nombre_can):
                                    id_can, id_prov = can_id, prov_id
                                    break

                        if id_can is None:
                            if not nombre_prov:
                                result["errores"] += 1
                                result["detalles"].append(
                                    f"Fila {row_idx}: el cantón '{nombre_can}' no existe y falta la provincia."
                                )
                                continue
                            if id_prov is None:
                                cur.execute(
                                    "INSERT INTO provincia (nombre_prov) VALUES (%s)",
                                    (nombre_prov.upper(),),
                                )
                                id_prov = cur.lastrowid
                                provincias[_norm(nombre_prov)] = id_prov
                                result["ubicaciones_creadas"].append(f"Provincia {nombre_prov.upper()}")
                            cur.execute(
                                "INSERT INTO canton (nombre_can, id_prov) VALUES (%s, %s)",
                                (nombre_can.upper(), id_prov),
                            )
                            id_can = cur.lastrowid
                            cantones[(_norm(nombre_can), id_prov)] = id_can
                            result["ubicaciones_creadas"].append(
                                f"Cantón {nombre_can.upper()} ({nombre_prov.upper()})"
                            )

                fecha = _to_date(val("fecha_nacimiento"))
                if val("fecha_nacimiento") not in (None, "") and fecha is None:
                    result["errores"] += 1
                    result["detalles"].append(
                        f"Fila {row_idx}: fecha de nacimiento inválida "
                        f"'{val('fecha_nacimiento')}'."
                    )
                    continue

                direccion = str(val("direccion") or "").strip() or None
                estado = str(val("estado") or "ACTIVO").strip().upper()[:25] or "ACTIVO"
                id_excel = _to_int(val("id"))
                fecha_creacion = val("fecha_creacion")

                id_destino = None
                if id_excel:
                    cur.execute("SELECT id_est FROM estudiante WHERE id_est = %s", (id_excel,))
                    if cur.fetchone():
                        id_destino = id_excel
                if id_destino is None and cedula:
                    cur.execute("SELECT id_est FROM estudiante WHERE cedula_est = %s", (cedula,))
                    row = cur.fetchone()
                    if row:
                        id_destino = row["id_est"]

                from db import log_bitacora

                if id_destino:
                    cur.execute(
                        """
                        UPDATE estudiante
                        SET apellido_est=%s, nombre_est=%s, cedula_est=%s, direccion_est=%s,
                            id_can=%s, fecha_nacimiento_est=%s, estado_est=%s,
                            fecha_actualizacion_est=NOW()
                        WHERE id_est=%s
                        """,
                        (apellido.upper(), nombre.upper(), cedula or None, direccion,
                         id_can, fecha, estado, id_destino),
                    )
                    result["actualizados"] += 1
                    log_bitacora(conn, "estudiante", "ACTUALIZAR", id_destino,
                                 f"Importado desde Excel: {apellido} {nombre}", "EXCEL")
                else:
                    if fecha_creacion:
                        cur.execute(
                            """
                            INSERT INTO estudiante
                                (apellido_est, nombre_est, cedula_est, direccion_est, id_can,
                                 fecha_nacimiento_est, fecha_creacion_est, estado_est)
                            VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                            """,
                            (apellido.upper(), nombre.upper(), cedula or None, direccion,
                             id_can, fecha, fecha_creacion, estado),
                        )
                    else:
                        cur.execute(
                            """
                            INSERT INTO estudiante
                                (apellido_est, nombre_est, cedula_est, direccion_est, id_can,
                                 fecha_nacimiento_est, estado_est)
                            VALUES (%s, %s, %s, %s, %s, %s, %s)
                            """,
                            (apellido.upper(), nombre.upper(), cedula or None, direccion,
                             id_can, fecha, estado),
                        )
                    nuevo = cur.lastrowid
                    result["insertados"] += 1
                    log_bitacora(conn, "estudiante", "CREAR", nuevo,
                                 f"Importado desde Excel: {apellido} {nombre}", "EXCEL")

            conn.commit()

    result["detalles"] = result["detalles"][:40]
    _log_sync(
        "EXCEL",
        filename or source.name,
        insertados=result["insertados"],
        actualizados=result["actualizados"],
        omitidos=result["omitidos"],
        errores=result["errores"],
        mensaje=(
            f"Importación desde Excel · {result['insertados']} insertados, "
            f"{result['actualizados']} actualizados, {result['errores']} errores."
        ),
    )
    export_all("EXCEL", "Normalización posterior a importación")
    return result


def backup_excel(keep: int = 5) -> Path | None:
    """Guarda una copia del Excel actual antes de importar."""
    src = Path(current_app.config["EXCEL_FILE"])
    if not src.exists():
        return None
    folder = src.parent / "backups"
    folder.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = folder / f"{src.stem}_{stamp}{src.suffix}"
    shutil.copy2(src, dest)
    backups = sorted(folder.glob(f"{src.stem}_*{src.suffix}"))
    for old in backups[:-keep]:
        try:
            old.unlink()
        except OSError:
            pass
    return dest
