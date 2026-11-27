"""Nómina BI · aplicación web Flask."""
from __future__ import annotations

import csv
import io
import os
import sys
import tempfile
from datetime import date, datetime
from pathlib import Path

# Garantiza que los módulos locales se resuelvan aunque se ejecute con -P.
BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from flask import (Flask, Response, abort, flash, jsonify, redirect,
                   render_template, request, send_file, url_for)
from werkzeug.utils import secure_filename

from config import Config
from db import (db_status, ensure_schema, execute, fetch_all, fetch_one,
                get_conn, log_bitacora)
from excel_sync import (ESTADOS, backup_excel, collect_data, excel_status,
                        export_all, import_from_excel, validar_cedula)
from integrations import odbc_status, power_query_snippet

MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun",
         "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
MESES_LARGOS = ["enero", "febrero", "marzo", "abril", "mayo", "junio",
                "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
PAGE_SIZE = 12


# ── utilidades de formato ───────────────────────────────────────────────────

def _fmt_fecha(value) -> str:
    if not value:
        return "—"
    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, date):
        return value.strftime("%d/%m/%Y")
    return str(value)[:10]


def _fmt_fecha_hora(value) -> str:
    if not value:
        return "—"
    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y %H:%M")
    return str(value)[:16]


def _miles(value) -> str:
    try:
        return f"{int(value):,}".replace(",", ".")
    except (TypeError, ValueError):
        return str(value)


def _iniciales(nombre: str, apellido: str) -> str:
    return f"{(nombre or '?')[:1]}{(apellido or '?')[:1]}".upper()


def _human_size(size: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024:
            return f"{size:.1f} {unit}" if unit != "B" else f"{size} B"
        size /= 1024
    return f"{size:.1f} TB"


# ── validaciones ───────────────────────────────────────────────────────────

def _validar_estudiante(payload: dict, current_id: int | None = None):
    errors: dict[str, str] = {}

    apellido = str(payload.get("apellido_est") or "").strip().upper()
    nombre = str(payload.get("nombre_est") or "").strip().upper()
    if len(apellido) < 2:
        errors["apellido_est"] = "Ingresa el apellido (mínimo 2 caracteres)."
    if len(nombre) < 2:
        errors["nombre_est"] = "Ingresa el nombre (mínimo 2 caracteres)."

    cedula = str(payload.get("cedula_est") or "").strip().replace(" ", "").replace("-", "")
    if not cedula:
        errors["cedula_est"] = "La cédula es obligatoria."
    elif len(cedula) != 10 or not cedula.isdigit():
        errors["cedula_est"] = "La cédula debe tener exactamente 10 dígitos."
    elif not validar_cedula(cedula):
        errors["cedula_est"] = "La cédula no supera la validación del dígito verificador."
    else:
        sql = "SELECT id_est FROM estudiante WHERE cedula_est = %s"
        params: list = [cedula]
        if current_id:
            sql += " AND id_est <> %s"
            params.append(current_id)
        if fetch_one(sql, params):
            errors["cedula_est"] = "Ya existe un estudiante registrado con esa cédula."

    id_can = payload.get("id_can")
    try:
        id_can = int(id_can)
    except (TypeError, ValueError):
        errors["id_can"] = "Selecciona un cantón."
        id_can = None
    else:
        if not fetch_one("SELECT 1 AS ok FROM canton WHERE id_can = %s", (id_can,)):
            errors["id_can"] = "El cantón seleccionado no existe."

    fecha_raw = payload.get("fecha_nacimiento_est")
    fecha = None
    if isinstance(fecha_raw, (date, datetime)):
        fecha = fecha_raw if isinstance(fecha_raw, date) else fecha_raw.date()
    elif fecha_raw:
        try:
            fecha = datetime.strptime(str(fecha_raw)[:10], "%Y-%m-%d").date()
        except ValueError:
            errors["fecha_nacimiento_est"] = "Usa una fecha válida (AAAA-MM-DD)."
    if fecha is None and "fecha_nacimiento_est" not in errors:
        errors["fecha_nacimiento_est"] = "La fecha de nacimiento es obligatoria."
    elif fecha and (fecha > date.today() or fecha.year < 1940):
        errors["fecha_nacimiento_est"] = "La fecha de nacimiento está fuera de rango."

    estado = str(payload.get("estado_est") or "ACTIVO").strip().upper()
    if estado not in ESTADOS:
        errors["estado_est"] = "Estado no válido."

    direccion = str(payload.get("direccion_est") or "").strip() or None
    if direccion and len(direccion) > 500:
        errors["direccion_est"] = "La dirección no puede superar 500 caracteres."

    return {
        "apellido_est": apellido,
        "nombre_est": nombre,
        "cedula_est": cedula,
        "direccion_est": direccion,
        "id_can": id_can,
        "fecha_nacimiento_est": fecha,
        "estado_est": estado,
    }, errors


def _sync_excel(detalle: str) -> dict:
    try:
        path = export_all("WEB", detalle)
        return {"ok": True, "archivo": str(path),
                "fecha": datetime.now().strftime("%d/%m/%Y %H:%M:%S")}
    except Exception as exc:  # noqa: BLE001
        return {"ok": False, "error": str(exc)}


# ── fábrica de aplicación ──────────────────────────────────────────────────

def create_app() -> Flask:
    app = Flask(__name__)
    app.config.from_object(Config)

    Path(app.config["DATA_DIR"]).mkdir(parents=True, exist_ok=True)
    Path(app.config["EXCEL_FILE"]).parent.mkdir(parents=True, exist_ok=True)

    warnings = []
    with app.app_context():
        warnings = ensure_schema(Path(app.root_path) / "schema.sql")
    for warning in warnings:
        app.logger.warning("Esquema: %s", warning)

    # ── filtros y helpers de plantilla ──
    app.jinja_env.filters["fecha"] = _fmt_fecha
    app.jinja_env.filters["fecha_hora"] = _fmt_fecha_hora
    app.jinja_env.filters["miles"] = _miles
    app.jinja_env.filters["iniciales"] = lambda e: _iniciales(e.get("nombre_est"), e.get("apellido_est"))
    app.jinja_env.filters["tamano"] = _human_size

    @app.context_processor
    def inject_globals():
        counts = {"estudiantes": 0, "cantones": 0, "provincias": 0}
        try:
            row = fetch_one(
                "SELECT (SELECT COUNT(*) FROM estudiante) AS estudiantes, "
                "(SELECT COUNT(*) FROM canton) AS cantones, "
                "(SELECT COUNT(*) FROM provincia) AS provincias"
            )
            if row:
                counts.update(row)
        except Exception:
            pass
        return {
            "app_name": app.config["APP_NAME"],
            "app_tagline": app.config["APP_TAGLINE"],
            "estados": ESTADOS,
            "nav_counts": counts,
            "hoy": date.today(),
            "mes_actual": MESES_LARGOS[date.today().month - 1],
            "active_page": request.endpoint,
        }

    # ── Dashboard ──
    @app.route("/")
    def dashboard():
        with get_conn() as conn:
            data = collect_data(conn)
            with conn.cursor() as cur:
                cur.execute(
                    """
                    SELECT p.id_prov, p.nombre_prov, COUNT(e.id_est) AS total,
                           ROUND(AVG(TIMESTAMPDIFF(YEAR, e.fecha_nacimiento_est, CURDATE())), 1)
                               AS edad_prom
                    FROM provincia p
                    LEFT JOIN canton c ON c.id_prov = p.id_prov
                    LEFT JOIN estudiante e ON e.id_can = c.id_can
                    GROUP BY p.id_prov, p.nombre_prov
                    ORDER BY total DESC, p.nombre_prov
                    """
                )
                por_provincia = list(cur.fetchall())

                cur.execute(
                    """
                    SELECT c.id_can, c.nombre_can, p.nombre_prov, COUNT(e.id_est) AS total
                    FROM canton c
                    JOIN provincia p ON p.id_prov = c.id_prov
                    LEFT JOIN estudiante e ON e.id_can = c.id_can
                    GROUP BY c.id_can, c.nombre_can, p.nombre_prov
                    ORDER BY total DESC, c.nombre_can
                    LIMIT 8
                    """
                )
                por_canton = list(cur.fetchall())

                cur.execute(
                    """
                    SELECT MONTH(fecha_nacimiento_est) AS mes, COUNT(*) AS total
                    FROM estudiante
                    WHERE fecha_nacimiento_est IS NOT NULL
                    GROUP BY MONTH(fecha_nacimiento_est)
                    ORDER BY mes
                    """
                )
                meses_raw = {r["mes"]: r["total"] for r in cur.fetchall()}

                cur.execute(
                    """
                    SELECT YEAR(fecha_nacimiento_est) AS anio, COUNT(*) AS total
                    FROM estudiante
                    WHERE fecha_nacimiento_est IS NOT NULL
                    GROUP BY YEAR(fecha_nacimiento_est)
                    ORDER BY anio
                    """
                )
                por_anio = list(cur.fetchall())

                cur.execute(
                    """
                    SELECT COALESCE(estado_est, 'SIN ESTADO') AS estado, COUNT(*) AS total
                    FROM estudiante
                    GROUP BY estado_est
                    ORDER BY total DESC
                    """
                )
                por_estado = list(cur.fetchall())

                cur.execute(
                    """
                    SELECT e.id_est, e.apellido_est, e.nombre_est, e.cedula_est,
                           c.nombre_can, p.nombre_prov, e.fecha_nacimiento_est,
                           e.estado_est,
                           TIMESTAMPDIFF(YEAR, e.fecha_nacimiento_est, CURDATE()) AS edad
                    FROM estudiante e
                    LEFT JOIN canton c ON c.id_can = e.id_can
                    LEFT JOIN provincia p ON p.id_prov = c.id_prov
                    ORDER BY e.id_est DESC
                    LIMIT 6
                    """
                )
                recientes = list(cur.fetchall())

                cur.execute(
                    """
                    SELECT e.nombre_est, e.apellido_est, e.fecha_nacimiento_est,
                           c.nombre_can, p.nombre_prov
                    FROM estudiante e
                    LEFT JOIN canton c ON c.id_can = e.id_can
                    LEFT JOIN provincia p ON p.id_prov = c.id_prov
                    WHERE e.fecha_nacimiento_est IS NOT NULL
                    ORDER BY e.fecha_nacimiento_est ASC LIMIT 1
                    """
                )
                mayor = cur.fetchone()
                cur.execute(
                    """
                    SELECT e.nombre_est, e.apellido_est, e.fecha_nacimiento_est,
                           c.nombre_can, p.nombre_prov
                    FROM estudiante e
                    LEFT JOIN canton c ON c.id_can = e.id_can
                    LEFT JOIN provincia p ON p.id_prov = c.id_prov
                    WHERE e.fecha_nacimiento_est IS NOT NULL
                    ORDER BY e.fecha_nacimiento_est DESC LIMIT 1
                    """
                )
                menor = cur.fetchone()

        kpis = data["kpis"]
        total = max(kpis["total"], 1)
        top_prov = por_provincia[0] if por_provincia else None
        top_can = por_canton[0] if por_canton else None
        mes_pico = max(meses_raw, key=meses_raw.get) if meses_raw else None
        cobertura = round(100 * (kpis["total"] - kpis["sin_canton"]) / total)

        charts = {
            "provincias": {
                "labels": [p["nombre_prov"].title() for p in por_provincia],
                "values": [int(p["total"] or 0) for p in por_provincia],
            },
            "cantones": {
                "labels": [f'{c["nombre_can"].title()} · {c["nombre_prov"].title()}' for c in por_canton],
                "values": [int(c["total"] or 0) for c in por_canton],
            },
            "meses": {
                "labels": MESES,
                "values": [int(meses_raw.get(i, 0)) for i in range(1, 13)],
            },
            "rangos": {
                "labels": list(data["rangos"].keys()),
                "values": list(data["rangos"].values()),
            },
            "estados": {
                "labels": [e["estado"].title() for e in por_estado],
                "values": [int(e["total"] or 0) for e in por_estado],
            },
            "anios": {
                "labels": [str(a["anio"]) for a in por_anio],
                "values": [int(a["total"] or 0) for a in por_anio],
            },
        }

        insights = []
        if top_prov:
            insights.append({
                "tipo": "concentracion",
                "titulo": "Concentración territorial",
                "texto": f'{top_prov["nombre_prov"].title()} reúne el '
                         f'{100 * (top_prov["total"] or 0) / total:.0f}% de los estudiantes '
                         f'({top_prov["total"]} registros).',
            })
        if top_can:
            insights.append({
                "tipo": "canton",
                "titulo": "Cantón líder",
                "texto": f'{top_can["nombre_can"].title()} es el cantón con más estudiantes: '
                         f'{top_can["total"]} registros.',
            })
        if mes_pico:
            insights.append({
                "tipo": "estacionalidad",
                "titulo": "Estacionalidad",
                "texto": f'{MESES[mes_pico - 1]} es el mes con más nacimientos registrados '
                         f'({meses_raw[mes_pico]} estudiantes).',
            })
        insights.append({
            "tipo": "calidad",
            "titulo": "Calidad del dato",
            "texto": f'{cobertura}% de los estudiantes tiene cantón asignado. '
                     f'Edad promedio: {kpis["edad_promedio"]} años.',
        })

        return render_template(
            "dashboard.html",
            kpis=kpis,
            por_provincia=por_provincia,
            por_canton=por_canton,
            por_anio=por_anio,
            por_estado=por_estado,
            recientes=recientes,
            mayor=mayor,
            menor=menor,
            cobertura=cobertura,
            insights=insights,
            charts=charts,
        )

    # ── Estudiantes ──
    @app.route("/estudiantes")
    def estudiantes():
        q = (request.args.get("q") or "").strip()
        provincia = request.args.get("provincia", type=int)
        canton = request.args.get("canton", type=int)
        estado = (request.args.get("estado") or "").strip().upper()
        orden = request.args.get("orden") or "reciente"
        page = max(request.args.get("page", 1, type=int), 1)

        where, params = ["1=1"], []
        if q:
            where.append(
                "(e.apellido_est LIKE %s OR e.nombre_est LIKE %s OR e.cedula_est LIKE %s "
                "OR c.nombre_can LIKE %s)"
            )
            like = f"%{q}%"
            params += [like, like, like, like]
        if provincia:
            where.append("p.id_prov = %s")
            params.append(provincia)
        if canton:
            where.append("e.id_can = %s")
            params.append(canton)
        if estado:
            where.append("e.estado_est = %s")
            params.append(estado)

        base_from = """
            FROM estudiante e
            LEFT JOIN canton c ON c.id_can = e.id_can
            LEFT JOIN provincia p ON p.id_prov = c.id_prov
        """
        where_sql = " AND ".join(where)

        total = fetch_one(f"SELECT COUNT(*) AS n {base_from} WHERE {where_sql}", params)["n"]
        pages = max((total + PAGE_SIZE - 1) // PAGE_SIZE, 1)
        page = min(page, pages)
        offset = (page - 1) * PAGE_SIZE

        ordenes = {
            "reciente": "e.id_est DESC",
            "apellido": "e.apellido_est ASC, e.nombre_est ASC",
            "edad": "edad ASC",
            "edad_desc": "edad DESC",
            "canton": "p.nombre_prov ASC, c.nombre_can ASC",
        }
        order_sql = ordenes.get(orden, ordenes["reciente"])

        filas = fetch_all(
            f"""
            SELECT e.id_est, e.apellido_est, e.nombre_est, e.cedula_est,
                   e.direccion_est, e.id_can, e.fecha_nacimiento_est,
                   e.fecha_creacion_est, e.fecha_actualizacion_est, e.estado_est,
                   c.nombre_can, p.nombre_prov, p.id_prov,
                   TIMESTAMPDIFF(YEAR, e.fecha_nacimiento_est, CURDATE()) AS edad
            {base_from}
            WHERE {where_sql}
            ORDER BY {order_sql}
            LIMIT %s OFFSET %s
            """,
            params + [PAGE_SIZE, offset],
        )

        stats = fetch_one(
            f"""
            SELECT COUNT(*) AS total,
                   SUM(e.estado_est = 'ACTIVO') AS activos,
                   ROUND(AVG(TIMESTAMPDIFF(YEAR, e.fecha_nacimiento_est, CURDATE())), 1) AS edad_prom
            {base_from} WHERE {where_sql}
            """,
            params,
        )

        provincias = fetch_all("SELECT id_prov, nombre_prov FROM provincia ORDER BY nombre_prov")
        cantones = fetch_all(
            "SELECT id_can, nombre_can, id_prov FROM canton ORDER BY nombre_can"
        )

        def page_url(n: int) -> str:
            args = request.args.to_dict(flat=True)
            args["page"] = n
            return url_for("estudiantes", **args)

        pagination = {
            "page": page,
            "pages": pages,
            "total": total,
            "start": offset + 1 if total else 0,
            "end": min(offset + PAGE_SIZE, total),
            "prev": page_url(page - 1) if page > 1 else None,
            "next": page_url(page + 1) if page < pages else None,
            "links": [
                {"n": n, "url": page_url(n)}
                for n in range(max(1, page - 2), min(pages, page + 2) + 1)
            ],
        }

        return render_template(
            "estudiantes.html",
            filas=filas,
            provincias=provincias,
            cantones=cantones,
            stats=stats or {},
            pagination=pagination,
            filtros={"q": q, "provincia": provincia, "canton": canton,
                     "estado": estado, "orden": orden},
        )

    # ── API estudiantes ──
    @app.route("/api/estudiantes/<int:est_id>", methods=["GET"])
    def api_estudiante_get(est_id: int):
        row = fetch_one(
            """
            SELECT e.*, c.nombre_can, p.nombre_prov,
                   TIMESTAMPDIFF(YEAR, e.fecha_nacimiento_est, CURDATE()) AS edad
            FROM estudiante e
            LEFT JOIN canton c ON c.id_can = e.id_can
            LEFT JOIN provincia p ON p.id_prov = c.id_prov
            WHERE e.id_est = %s
            """,
            (est_id,),
        )
        if not row:
            return jsonify({"ok": False, "message": "Estudiante no encontrado."}), 404
        for key in ("fecha_nacimiento_est", "fecha_creacion_est", "fecha_actualizacion_est"):
            if row.get(key):
                row[key] = row[key].strftime("%Y-%m-%d") if key == "fecha_nacimiento_est" \
                    else row[key].strftime("%Y-%m-%d %H:%M")
        return jsonify({"ok": True, "estudiante": row})

    @app.route("/api/estudiantes", methods=["POST"])
    def api_estudiante_create():
        payload = request.get_json(silent=True) or request.form.to_dict()
        values, errors = _validar_estudiante(payload)
        if errors:
            return jsonify({"ok": False, "errors": errors,
                            "message": "Revisa los campos marcados."}), 400

        with get_conn() as conn, conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO estudiante
                    (apellido_est, nombre_est, cedula_est, direccion_est, id_can,
                     fecha_nacimiento_est, estado_est)
                VALUES (%s, %s, %s, %s, %s, %s, %s)
                """,
                (values["apellido_est"], values["nombre_est"], values["cedula_est"],
                 values["direccion_est"], values["id_can"], values["fecha_nacimiento_est"],
                 values["estado_est"]),
            )
            new_id = cur.lastrowid
            log_bitacora(conn, "estudiante", "CREAR", new_id,
                         f'{values["apellido_est"]} {values["nombre_est"]} · cédula {values["cedula_est"]}')
            conn.commit()

        excel = _sync_excel(f"Alta de estudiante #{new_id}")
        return jsonify({
            "ok": True,
            "id": new_id,
            "message": f'Estudiante {values["nombre_est"]} {values["apellido_est"]} registrado.',
            "excel": excel,
        }), 201

    @app.route("/api/estudiantes/<int:est_id>", methods=["POST", "PUT"])
    def api_estudiante_update(est_id: int):
        actual = fetch_one("SELECT * FROM estudiante WHERE id_est = %s", (est_id,))
        if not actual:
            return jsonify({"ok": False, "message": "Estudiante no encontrado."}), 404

        payload = request.get_json(silent=True) or request.form.to_dict()
        values, errors = _validar_estudiante(payload, current_id=est_id)
        if errors:
            return jsonify({"ok": False, "errors": errors,
                            "message": "Revisa los campos marcados."}), 400

        with get_conn() as conn, conn.cursor() as cur:
            cur.execute(
                """
                UPDATE estudiante
                SET apellido_est=%s, nombre_est=%s, cedula_est=%s, direccion_est=%s,
                    id_can=%s, fecha_nacimiento_est=%s, estado_est=%s,
                    fecha_actualizacion_est=NOW()
                WHERE id_est=%s
                """,
                (values["apellido_est"], values["nombre_est"], values["cedula_est"],
                 values["direccion_est"], values["id_can"], values["fecha_nacimiento_est"],
                 values["estado_est"], est_id),
            )
            log_bitacora(conn, "estudiante", "ACTUALIZAR", est_id,
                         f'{values["apellido_est"]} {values["nombre_est"]} · cédula {values["cedula_est"]}')
            conn.commit()

        excel = _sync_excel(f"Actualización de estudiante #{est_id}")
        return jsonify({
            "ok": True,
            "message": "Cambios guardados correctamente.",
            "excel": excel,
        })

    @app.route("/api/estudiantes/<int:est_id>", methods=["DELETE"])
    def api_estudiante_delete(est_id: int):
        actual = fetch_one(
            "SELECT apellido_est, nombre_est, cedula_est FROM estudiante WHERE id_est = %s",
            (est_id,),
        )
        if not actual:
            return jsonify({"ok": False, "message": "Estudiante no encontrado."}), 404

        with get_conn() as conn, conn.cursor() as cur:
            cur.execute("DELETE FROM estudiante WHERE id_est = %s", (est_id,))
            log_bitacora(conn, "estudiante", "ELIMINAR", est_id,
                         f'{actual["apellido_est"]} {actual["nombre_est"]} · cédula {actual["cedula_est"]}')
            conn.commit()

        excel = _sync_excel(f"Eliminación de estudiante #{est_id}")
        return jsonify({"ok": True, "message": "Estudiante eliminado.", "excel": excel})

    # ── Ubicaciones ──
    @app.route("/ubicaciones")
    def ubicaciones():
        provincias = fetch_all(
            """
            SELECT p.id_prov, p.nombre_prov, COUNT(DISTINCT c.id_can) AS cantones,
                   COUNT(e.id_est) AS estudiantes
            FROM provincia p
            LEFT JOIN canton c ON c.id_prov = p.id_prov
            LEFT JOIN estudiante e ON e.id_can = c.id_can
            GROUP BY p.id_prov, p.nombre_prov
            ORDER BY p.nombre_prov
            """
        )
        cantones = fetch_all(
            """
            SELECT c.id_can, c.nombre_can, c.id_prov, p.nombre_prov,
                   COUNT(e.id_est) AS estudiantes
            FROM canton c
            JOIN provincia p ON p.id_prov = c.id_prov
            LEFT JOIN estudiante e ON e.id_can = c.id_can
            GROUP BY c.id_can, c.nombre_can, c.id_prov, p.nombre_prov
            ORDER BY p.nombre_prov, c.nombre_can
            """
        )
        return render_template("ubicaciones.html", provincias=provincias, cantones=cantones)

    @app.route("/api/provincias", methods=["POST"])
    def api_provincia_create():
        payload = request.get_json(silent=True) or request.form.to_dict()
        nombre = str(payload.get("nombre_prov") or "").strip().upper()
        if len(nombre) < 3:
            return jsonify({"ok": False, "message": "El nombre debe tener al menos 3 caracteres."}), 400
        if fetch_one("SELECT 1 AS ok FROM provincia WHERE nombre_prov = %s", (nombre,)):
            return jsonify({"ok": False, "message": "Esa provincia ya existe."}), 409
        new_id, _ = execute("INSERT INTO provincia (nombre_prov) VALUES (%s)", (nombre,))
        excel = _sync_excel(f"Provincia creada: {nombre}")
        return jsonify({"ok": True, "id": new_id, "message": f"Provincia {nombre} creada.", "excel": excel}), 201

    @app.route("/api/provincias/<int:prov_id>", methods=["POST", "PUT"])
    def api_provincia_update(prov_id: int):
        payload = request.get_json(silent=True) or request.form.to_dict()
        nombre = str(payload.get("nombre_prov") or "").strip().upper()
        if len(nombre) < 3:
            return jsonify({"ok": False, "message": "Nombre inválido."}), 400
        if not fetch_one("SELECT 1 AS ok FROM provincia WHERE id_prov = %s", (prov_id,)):
            return jsonify({"ok": False, "message": "Provincia no encontrada."}), 404
        if fetch_one(
            "SELECT 1 AS ok FROM provincia WHERE nombre_prov = %s AND id_prov <> %s",
            (nombre, prov_id),
        ):
            return jsonify({"ok": False, "message": "Ya existe otra provincia con ese nombre."}), 409
        execute("UPDATE provincia SET nombre_prov = %s WHERE id_prov = %s", (nombre, prov_id))
        excel = _sync_excel(f"Provincia actualizada: {nombre}")
        return jsonify({"ok": True, "message": "Provincia actualizada.", "excel": excel})

    @app.route("/api/provincias/<int:prov_id>", methods=["DELETE"])
    def api_provincia_delete(prov_id: int):
        if fetch_one("SELECT 1 AS ok FROM canton WHERE id_prov = %s", (prov_id,)):
            return jsonify({
                "ok": False,
                "message": "No se puede eliminar: la provincia tiene cantones asociados.",
            }), 409
        execute("DELETE FROM provincia WHERE id_prov = %s", (prov_id,))
        excel = _sync_excel(f"Provincia eliminada #{prov_id}")
        return jsonify({"ok": True, "message": "Provincia eliminada.", "excel": excel})

    @app.route("/api/cantones", methods=["POST"])
    def api_canton_create():
        payload = request.get_json(silent=True) or request.form.to_dict()
        nombre = str(payload.get("nombre_can") or "").strip().upper()
        id_prov = payload.get("id_prov")
        if len(nombre) < 3:
            return jsonify({"ok": False, "message": "El nombre debe tener al menos 3 caracteres."}), 400
        if not fetch_one("SELECT 1 AS ok FROM provincia WHERE id_prov = %s", (id_prov,)):
            return jsonify({"ok": False, "message": "Selecciona una provincia válida."}), 400
        if fetch_one(
            "SELECT 1 AS ok FROM canton WHERE nombre_can = %s AND id_prov = %s",
            (nombre, id_prov),
        ):
            return jsonify({"ok": False, "message": "Ese cantón ya existe en la provincia."}), 409
        new_id, _ = execute("INSERT INTO canton (nombre_can, id_prov) VALUES (%s, %s)", (nombre, id_prov))
        excel = _sync_excel(f"Cantón creado: {nombre}")
        return jsonify({"ok": True, "id": new_id, "message": f"Cantón {nombre} creado.", "excel": excel}), 201

    @app.route("/api/cantones/<int:can_id>", methods=["POST", "PUT"])
    def api_canton_update(can_id: int):
        payload = request.get_json(silent=True) or request.form.to_dict()
        nombre = str(payload.get("nombre_can") or "").strip().upper()
        id_prov = payload.get("id_prov")
        if len(nombre) < 3:
            return jsonify({"ok": False, "message": "Nombre inválido."}), 400
        if not fetch_one("SELECT 1 AS ok FROM canton WHERE id_can = %s", (can_id,)):
            return jsonify({"ok": False, "message": "Cantón no encontrado."}), 404
        if not fetch_one("SELECT 1 AS ok FROM provincia WHERE id_prov = %s", (id_prov,)):
            return jsonify({"ok": False, "message": "Provincia inválida."}), 400
        if fetch_one(
            "SELECT 1 AS ok FROM canton WHERE nombre_can = %s AND id_prov = %s AND id_can <> %s",
            (nombre, id_prov, can_id),
        ):
            return jsonify({"ok": False, "message": "Ya existe un cantón con ese nombre en la provincia."}), 409
        execute("UPDATE canton SET nombre_can = %s, id_prov = %s WHERE id_can = %s",
                (nombre, id_prov, can_id))
        excel = _sync_excel(f"Cantón actualizado: {nombre}")
        return jsonify({"ok": True, "message": "Cantón actualizado.", "excel": excel})

    @app.route("/api/cantones/<int:can_id>", methods=["DELETE"])
    def api_canton_delete(can_id: int):
        if fetch_one("SELECT 1 AS ok FROM estudiante WHERE id_can = %s LIMIT 1", (can_id,)):
            return jsonify({
                "ok": False,
                "message": "No se puede eliminar: hay estudiantes asignados a este cantón.",
            }), 409
        execute("DELETE FROM canton WHERE id_can = %s", (can_id,))
        excel = _sync_excel(f"Cantón eliminado #{can_id}")
        return jsonify({"ok": True, "message": "Cantón eliminado.", "excel": excel})

    @app.route("/api/cantones")
    def api_cantones():
        provincia = request.args.get("provincia", type=int)
        if provincia:
            rows = fetch_all(
                "SELECT id_can, nombre_can, id_prov FROM canton WHERE id_prov = %s ORDER BY nombre_can",
                (provincia,),
            )
        else:
            rows = fetch_all("SELECT id_can, nombre_can, id_prov FROM canton ORDER BY nombre_can")
        return jsonify({"ok": True, "cantones": rows})

    # ── Sincronización ──
    @app.route("/sincronizacion")
    def sincronizacion():
        historial = fetch_all(
            "SELECT * FROM sincronizacion ORDER BY id_sync DESC LIMIT 15"
        )
        bitacora = fetch_all(
            "SELECT * FROM bitacora ORDER BY id_bitacora DESC LIMIT 60"
        )
        odbc = odbc_status()
        return render_template(
            "sincronizacion.html",
            excel=excel_status(),
            db=db_status(),
            historial=historial,
            bitacora=bitacora,
            odbc=odbc,
            power_query=power_query_snippet(
                odbc["dsn"],
                db_status().get("database_name") or "nomina_octavo",
            ),
        )

    @app.route("/api/sincronizar/exportar", methods=["POST"])
    def api_exportar():
        try:
            path = export_all("WEB", "Exportación manual desde el panel")
            return jsonify({
                "ok": True,
                "message": "Excel actualizado con los datos de MySQL.",
                "archivo": str(path),
                "fecha": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
            })
        except Exception as exc:  # noqa: BLE001
            return jsonify({"ok": False, "message": f"No se pudo exportar: {exc}"}), 500

    @app.route("/api/sincronizar/importar", methods=["POST"])
    def api_importar():
        file = request.files.get("archivo")
        if not file or not file.filename:
            return jsonify({"ok": False, "message": "Selecciona un archivo Excel."}), 400
        if not file.filename.lower().endswith((".xlsx", ".xlsm")):
            return jsonify({"ok": False, "message": "El archivo debe ser .xlsx o .xlsm."}), 400

        safe = secure_filename(file.filename) or "importacion.xlsx"
        tmp_dir = Path(tempfile.gettempdir())
        tmp_path = tmp_dir / f"nomina_bi_{os.getpid()}_{safe}"
        file.save(tmp_path)

        backup = backup_excel()
        try:
            result = import_from_excel(tmp_path, filename=safe)
        except Exception as exc:  # noqa: BLE001
            return jsonify({
                "ok": False,
                "message": f"No se pudo importar: {exc}",
                "backup": str(backup) if backup else None,
            }), 400
        finally:
            try:
                tmp_path.unlink()
            except OSError:
                pass

        result["ok"] = True
        result["backup"] = str(backup) if backup else None
        result["message"] = (
            f'Importación completada: {result["insertados"]} nuevos, '
            f'{result["actualizados"]} actualizados, {result["errores"]} con error.'
        )
        return jsonify(result)

    @app.route("/descargar/excel")
    def descargar_excel():
        path = Path(app.config["EXCEL_FILE"])
        if not path.exists():
            export_all("WEB", "Generación inicial bajo demanda")
        return send_file(
            path,
            as_attachment=True,
            download_name=f"nomina_octavo_{date.today():%Y%m%d}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    @app.route("/descargar/csv/<tipo>")
    def descargar_csv(tipo: str):
        buffer = io.StringIO()
        buffer.write("\ufeff")
        writer = csv.writer(buffer, delimiter=";", lineterminator="\r\n")

        if tipo == "estudiantes":
            rows = fetch_all(
                """
                SELECT e.id_est, e.apellido_est, e.nombre_est, e.cedula_est,
                       e.direccion_est, c.nombre_can, p.nombre_prov,
                       e.fecha_nacimiento_est, e.estado_est,
                       TIMESTAMPDIFF(YEAR, e.fecha_nacimiento_est, CURDATE()) AS edad
                FROM estudiante e
                LEFT JOIN canton c ON c.id_can = e.id_can
                LEFT JOIN provincia p ON p.id_prov = c.id_prov
                ORDER BY e.apellido_est, e.nombre_est
                """
            )
            writer.writerow(["ID", "Apellido", "Nombre", "Cédula", "Dirección",
                             "Cantón", "Provincia", "Fecha nacimiento", "Estado", "Edad"])
            for r in rows:
                writer.writerow([r["id_est"], r["apellido_est"], r["nombre_est"],
                                 r["cedula_est"], r["direccion_est"], r["nombre_can"],
                                 r["nombre_prov"], r["fecha_nacimiento_est"],
                                 r["estado_est"], r["edad"]])
            filename = "estudiantes.csv"
        elif tipo == "provincias":
            rows = fetch_all(
                """
                SELECT p.id_prov, p.nombre_prov, COUNT(DISTINCT c.id_can) AS cantones,
                       COUNT(e.id_est) AS estudiantes
                FROM provincia p
                LEFT JOIN canton c ON c.id_prov = p.id_prov
                LEFT JOIN estudiante e ON e.id_can = c.id_can
                GROUP BY p.id_prov, p.nombre_prov
                ORDER BY estudiantes DESC
                """
            )
            writer.writerow(["ID", "Provincia", "Cantones", "Estudiantes"])
            for r in rows:
                writer.writerow([r["id_prov"], r["nombre_prov"], r["cantones"], r["estudiantes"]])
            filename = "provincias.csv"
        elif tipo == "cantones":
            rows = fetch_all(
                """
                SELECT c.id_can, c.nombre_can, p.nombre_prov, COUNT(e.id_est) AS estudiantes
                FROM canton c
                JOIN provincia p ON p.id_prov = c.id_prov
                LEFT JOIN estudiante e ON e.id_can = c.id_can
                GROUP BY c.id_can, c.nombre_can, p.nombre_prov
                ORDER BY estudiantes DESC
                """
            )
            writer.writerow(["ID", "Cantón", "Provincia", "Estudiantes"])
            for r in rows:
                writer.writerow([r["id_can"], r["nombre_can"], r["nombre_prov"], r["estudiantes"]])
            filename = "cantones.csv"
        else:
            abort(404)

        return Response(
            buffer.getvalue(),
            mimetype="text/csv; charset=utf-8",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )

    # ── Reportes ──
    @app.route("/reportes")
    def reportes():
        por_provincia = fetch_all(
            """
            SELECT p.id_prov, p.nombre_prov, COUNT(e.id_est) AS total,
                   SUM(e.estado_est = 'ACTIVO') AS activos,
                   ROUND(AVG(TIMESTAMPDIFF(YEAR, e.fecha_nacimiento_est, CURDATE())), 1) AS edad_prom,
                   MIN(TIMESTAMPDIFF(YEAR, e.fecha_nacimiento_est, CURDATE())) AS edad_min,
                   MAX(TIMESTAMPDIFF(YEAR, e.fecha_nacimiento_est, CURDATE())) AS edad_max
            FROM provincia p
            LEFT JOIN canton c ON c.id_prov = p.id_prov
            LEFT JOIN estudiante e ON e.id_can = c.id_can
            GROUP BY p.id_prov, p.nombre_prov
            ORDER BY total DESC
            """
        )
        por_canton = fetch_all(
            """
            SELECT c.id_can, c.nombre_can, p.nombre_prov, COUNT(e.id_est) AS total,
                   ROUND(AVG(TIMESTAMPDIFF(YEAR, e.fecha_nacimiento_est, CURDATE())), 1) AS edad_prom
            FROM canton c
            JOIN provincia p ON p.id_prov = c.id_prov
            LEFT JOIN estudiante e ON e.id_can = c.id_can
            GROUP BY c.id_can, c.nombre_can, p.nombre_prov
            ORDER BY total DESC, c.nombre_can
            """
        )
        por_anio = fetch_all(
            """
            SELECT YEAR(fecha_nacimiento_est) AS anio, COUNT(*) AS total
            FROM estudiante WHERE fecha_nacimiento_est IS NOT NULL
            GROUP BY YEAR(fecha_nacimiento_est) ORDER BY anio
            """
        )
        por_mes = fetch_all(
            """
            SELECT MONTH(fecha_nacimiento_est) AS mes, COUNT(*) AS total
            FROM estudiante WHERE fecha_nacimiento_est IS NOT NULL
            GROUP BY MONTH(fecha_nacimiento_est) ORDER BY mes
            """
        )
        por_estado = fetch_all(
            """
            SELECT COALESCE(estado_est, 'SIN ESTADO') AS estado, COUNT(*) AS total
            FROM estudiante GROUP BY estado_est ORDER BY total DESC
            """
        )
        por_edad = fetch_all(
            """
            SELECT TIMESTAMPDIFF(YEAR, fecha_nacimiento_est, CURDATE()) AS edad,
                   COUNT(*) AS total
            FROM estudiante WHERE fecha_nacimiento_est IS NOT NULL
            GROUP BY edad ORDER BY edad
            """
        )
        with get_conn() as conn:
            data = collect_data(conn)
        total = max(data["kpis"]["total"], 1)
        max_prov = max((r["total"] or 0) for r in por_provincia) if por_provincia else 1
        max_can = max((r["total"] or 0) for r in por_canton) if por_canton else 1

        return render_template(
            "reportes.html",
            kpis=data["kpis"],
            rangos=data["rangos"],
            por_provincia=por_provincia,
            por_canton=por_canton,
            por_anio=por_anio,
            por_mes=por_mes,
            por_estado=por_estado,
            por_edad=por_edad,
            total=total,
            max_prov=max_prov,
            max_can=max_can,
            meses=MESES,
        )

    # ── Salud ──
    @app.route("/api/health")
    def health():
        return jsonify({
            "ok": True,
            "app": app.config["APP_NAME"],
            "db": db_status(),
            "excel": {"exists": excel_status()["exists"]},
            "hora": datetime.now().isoformat(timespec="seconds"),
        })

    @app.errorhandler(404)
    def not_found(_error):
        return render_template("error.html", codigo=404,
                               mensaje="La página que buscas no existe."), 404

    @app.errorhandler(500)
    def server_error(_error):
        return render_template("error.html", codigo=500,
                               mensaje="Ocurrió un error inesperado. Revisa la conexión a MySQL."), 500

    return app


app = create_app()

if __name__ == "__main__":
    app.run(host=app.config["HOST"], port=app.config["PORT"], debug=True)
