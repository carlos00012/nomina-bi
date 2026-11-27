"""Pruebas de humo de Nómina BI.

Ejecutar con:
    python -m unittest discover -s tests -v

Requieren que MySQL esté disponible con la base `nomina_octavo`.
Si no hay conexión, las pruebas que dependen de la base se omiten.
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE_DIR))

from app import app  # noqa: E402
from db import fetch_one  # noqa: E402


def cedula_valida(base9: str) -> str:
    """Calcula el dígito verificador de una cédula ecuatoriana."""
    coef = (2, 1, 2, 1, 2, 1, 2, 1, 2)
    total = 0
    for i, digito in enumerate(base9):
        valor = int(digito) * coef[i]
        total += valor - 9 if valor > 9 else valor
    return base9 + str((10 - (total % 10)) % 10)


class BaseCase(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        app.config.update(TESTING=True)
        cls.client = app.test_client()
        with app.app_context():
            cls.db_ok = fetch_one("SELECT 1 AS ok") is not None

    def require_db(self):
        if not self.db_ok:
            self.skipTest("MySQL no disponible")


class PaginasTest(BaseCase):
    def test_paginas_principales(self):
        self.require_db()
        for ruta in ("/", "/estudiantes", "/ubicaciones", "/sincronizacion", "/reportes"):
            with self.subTest(ruta=ruta):
                respuesta = self.client.get(ruta)
                self.assertEqual(respuesta.status_code, 200)
                self.assertIn(b"N\xc3\xb3mina BI", respuesta.data)

    def test_health(self):
        self.require_db()
        datos = self.client.get("/api/health").get_json()
        self.assertTrue(datos["ok"])
        self.assertTrue(datos["db"]["ok"])
        self.assertEqual(datos["db"]["database_name"], app.config["DB_NAME"])

    def test_descargas(self):
        self.require_db()
        excel = self.client.get("/descargar/excel")
        self.assertEqual(excel.status_code, 200)
        self.assertIn("spreadsheetml", excel.headers["Content-Type"])
        csv = self.client.get("/descargar/csv/estudiantes")
        self.assertEqual(csv.status_code, 200)
        self.assertIn("text/csv", csv.headers["Content-Type"])
        excel.close()
        csv.close()


class EstudiantesApiTest(BaseCase):
    def test_ciclo_completo(self):
        self.require_db()
        cedula = cedula_valida("179001234")
        creado = self.client.post(
            "/api/estudiantes",
            json={
                "apellido_est": "PRUEBA",
                "nombre_est": "UNITARIA",
                "cedula_est": cedula,
                "fecha_nacimiento_est": "2004-05-05",
                "direccion_est": "Prueba automatizada",
                "id_can": 1,
                "estado_est": "ACTIVO",
            },
        )
        self.assertEqual(creado.status_code, 201, creado.data)
        cuerpo = creado.get_json()
        self.assertTrue(cuerpo["ok"])
        self.assertTrue(cuerpo["excel"]["ok"])
        est_id = cuerpo["id"]

        try:
            detalle = self.client.get(f"/api/estudiantes/{est_id}")
            self.assertEqual(detalle.status_code, 200)
            self.assertEqual(detalle.get_json()["estudiante"]["cedula_est"], cedula)

            actualizado = self.client.post(
                f"/api/estudiantes/{est_id}",
                json={
                    "apellido_est": "PRUEBA",
                    "nombre_est": "UNITARIA",
                    "cedula_est": cedula,
                    "fecha_nacimiento_est": "2004-05-05",
                    "direccion_est": "Dirección actualizada",
                    "id_can": 2,
                    "estado_est": "ACTIVO",
                },
            )
            self.assertEqual(actualizado.status_code, 200, actualizado.data)
            self.assertTrue(actualizado.get_json()["ok"])
            detalle2 = self.client.get(f"/api/estudiantes/{est_id}").get_json()["estudiante"]
            self.assertEqual(detalle2["direccion_est"], "Dirección actualizada")
        finally:
            borrado = self.client.delete(f"/api/estudiantes/{est_id}")
            self.assertEqual(borrado.status_code, 200, borrado.data)

    def test_validacion_cedula(self):
        self.require_db()
        respuesta = self.client.post(
            "/api/estudiantes",
            json={
                "apellido_est": "PRUEBA",
                "nombre_est": "INVALIDA",
                "cedula_est": "1234567890",
                "fecha_nacimiento_est": "2004-05-05",
                "id_can": 1,
                "estado_est": "ACTIVO",
            },
        )
        self.assertEqual(respuesta.status_code, 400)
        self.assertIn("cedula_est", respuesta.get_json()["errors"])

    def test_busqueda(self):
        self.require_db()
        respuesta = self.client.get("/estudiantes?q=PRUEBA&estado=TODOS")
        self.assertEqual(respuesta.status_code, 200)


class ExcelTest(BaseCase):
    def test_exportacion_genera_hojas(self):
        self.require_db()
        from openpyxl import load_workbook

        from excel_sync import export_all

        with app.app_context():
            ruta = export_all("TEST", "Prueba automatizada")
        self.assertTrue(ruta.exists())
        libro = load_workbook(ruta)
        for hoja in ("Dashboard", "estudiante", "canton", "provincia"):
            self.assertIn(hoja, libro.sheetnames)
        self.assertEqual(libro["estudiante"]["A4"].value, "id_est")


if __name__ == "__main__":
    unittest.main(verbosity=2)
