# -*- coding: utf-8 -*-
"""Pruebas del lector rápido de Excel (v10.4.66, app/comun/lector_excel.py, python-calamine): da exactamente lo mismo
que openpyxl en solo lectura (vacíos, enteros, decimales, fechas, booleanos, texto, hoja activa, hojas ocultas, filas
desde la 4), vuelve a openpyxl si calamine no está o falla, y las funciones de la Consola que lo usan (catálogo,
Productos.xlsx, Listas de productos, Purchasing) devuelven lo mismo con los dos motores. Datos inventados.

Petición de Víctor (5 dic 2026): «¿utilizar Rust podría mejorar alguna de mis aplicaciones?» → «ok, probamos si
realmente vale la pena».

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as dt
import os
import shutil
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import openpyxl  # noqa: E402

from app.comun import lector_excel as L  # noqa: E402
from app.comun import catalogo_local, catalogo_web, equivalencias_web, sap_helpers  # noqa: E402
from app.comun import comprobar_purchasing, plantilla_rinfo, rinfo_expres  # noqa: E402
from app.comun.sap_helpers import CATALOGO_COLUMNAS  # noqa: E402

try:
    import python_calamine  # noqa: F401
    HAY_CALAMINE = True
except ImportError:
    HAY_CALAMINE = False


def _con_openpyxl(ruta, hoja=None):
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        ws = wb.active if hoja is None else wb[hoja]
        filas = [tuple(f) for f in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    ancho = max((len(f) for f in filas), default=0)
    return [f + (None,) * (ancho - len(f)) for f in filas]


def _sin_vacias_al_final(filas):
    filas = list(filas)
    while filas and all(v is None for v in filas[-1]):
        filas.pop()
    return filas


class _SoloOpenpyxl:
    """Fuerza el camino de siempre (sin calamine) dentro del bloque."""
    def __enter__(self):
        self._p = mock.patch.object(L, "_LibroCalamine", side_effect=ImportError("sin calamine"))
        self._p.start()

    def __exit__(self, *_):
        self._p.stop()


class Base(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="lector_excel_")

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)

    def ruta(self, nombre):
        return os.path.join(self.dir, nombre)

    def assertIgualQueOpenpyxl(self, ruta, hoja=None):
        esperado = _sin_vacias_al_final(_con_openpyxl(ruta, hoja))
        with L.Libro(ruta) as wb:
            obtenido = _sin_vacias_al_final(wb.filas(hoja))
        self.assertEqual(len(esperado), len(obtenido))
        for n, (a, b) in enumerate(zip(esperado, obtenido), start=1):
            self.assertEqual(a, b, f"fila {n}")
            self.assertEqual([type(x) for x in a], [type(x) for x in b], f"tipos de la fila {n}")


@unittest.skipUnless(HAY_CALAMINE, "python-calamine no está instalado")
class TestMismoResultado(Base):
    def test_tipos_de_celda(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["texto ñáé", 5, 5.0, 5.5, 10100000, "0012", True, False, dt.datetime(2026, 12, 5),
                   dt.datetime(2026, 12, 5, 10, 30), dt.date(2026, 1, 2), dt.time(8, 15), None, 1e-7,
                   8710520000000, -3, 0, "=1+1", " x ", "a  b"])
        ws.append([None, None, 1])
        ws["E6"] = "lejos"
        wb.save(self.ruta("tipos.xlsx"))
        self.assertEqual(L.Libro(self.ruta("tipos.xlsx")).motor, "calamine")
        self.assertIgualQueOpenpyxl(self.ruta("tipos.xlsx"))

    def test_celda_solo_con_espacios(self):
        """Diferencia conocida: una celda con solo espacios puede salir vacía (calamine la lee así si el archivo no
        lleva xml:space="preserve"). En la Consola da igual: esos valores se recortan antes de usarlos."""
        wb = openpyxl.Workbook()
        wb.active.append(["  ", " x "])
        wb.save(self.ruta("espacios.xlsx"))
        (a, b), = L.filas(self.ruta("espacios.xlsx"))
        self.assertIn(a, (None, "  "))
        self.assertEqual(b, " x ")

    def test_entero_enorme_queda_como_decimal(self):
        self.assertEqual(L._valor(1e20), 1e20)
        self.assertIs(type(L._valor(1e20)), float)
        self.assertIs(type(L._valor(8710520000000.0)), int)
        self.assertIsNone(L._valor(""))

    def test_hoja_activa_ocultas_y_por_nombre(self):
        wb = openpyxl.Workbook()
        wb.active.title = "Uno"
        wb["Uno"]["C4"] = "x"
        wb.create_sheet("Dos").append([1, dt.date(2026, 1, 1)])
        oculta = wb.create_sheet("Oculta")
        oculta.sheet_state = "hidden"
        oculta["A1"] = 9
        wb.create_sheet("Cuatro")["B2"] = 2.5
        wb.active = 3
        wb.save(self.ruta("multi.xlsx"))
        with L.Libro(self.ruta("multi.xlsx")) as libro:
            self.assertEqual(libro.sheetnames, ["Uno", "Dos", "Oculta", "Cuatro"])
            self.assertEqual(libro.filas(), [(None, None), (None, 2.5)])        # la activa: Cuatro
            self.assertEqual(libro.filas("Uno", min_row=4), [(None, None, "x")])
            self.assertEqual(libro.filas("Dos", min_row=1, max_row=1), [(1, dt.datetime(2026, 1, 1))])
            with self.assertRaises(KeyError):
                libro.filas("No existe")
        for hoja in (None, "Uno", "Dos", "Oculta", "Cuatro"):
            self.assertIgualQueOpenpyxl(self.ruta("multi.xlsx"), hoja)


class TestSinCalamine(Base):
    def test_vuelve_a_openpyxl(self):
        wb = openpyxl.Workbook()
        wb.active.append(["a", 1])
        wb.active.append(["b"])
        wb.save(self.ruta("x.xlsx"))
        with _SoloOpenpyxl():
            libro = L.Libro(self.ruta("x.xlsx"))
            self.assertEqual(libro.motor, "openpyxl")
            self.assertEqual(libro.filas(), [("a", 1), ("b", None)])
            libro.close()

    def test_archivo_que_calamine_no_lee(self):
        """Un error de calamine al leer la hoja no para nada: se lee con openpyxl."""
        wb = openpyxl.Workbook()
        wb.active.append([7])
        wb.save(self.ruta("y.xlsx"))
        with L.Libro(self.ruta("y.xlsx")) as libro:
            if libro.motor == "calamine":
                with mock.patch.object(L._LibroCalamine, "filas", side_effect=ValueError("XML raro")):
                    self.assertEqual(libro.filas(), [(7,)])
                self.assertEqual(libro.motor, "openpyxl")


def _catalogo(ruta, n=300):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Catálogo inventado"])
    ws.append([])
    ws.append([])
    ws.append([c[1] for c in CATALOGO_COLUMNAS])
    for i in range(n):
        ws.append([10000 + i, f"PRV-{i}" if i % 4 else 8710520000000 + i, f"ARTÍCULO {i}", "UD", 7, "ALIM",
                   f"FAM {i % 5}", "SUB", f"PROVEEDOR {i % 3} SL", 10100000 + i if i % 3 else None, f"MAT {i}",
                   "UN", "Unidad", round(i * 0.37, 2) if i % 5 else None, "G1", "Grupo", "I7", "3100", "ZCOM",
                   "P01", "Compras", "SI", "12" if i % 7 == 0 else None])
    wb.save(ruta)


def _productos(ruta, n=200):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Org", "Producto", "Descripción", "Tipo", "x", "Grupo", "Desc grupo", "y", "Unidad", "Texto UM"])
    for i in range(n):
        ws.append(["1000", 10100000 + i if i % 2 else str(10100000 + i), f"MATERIAL {i}", "ZCOM", None,
                   f"G{i % 9}", "Grupo", None, "UN", "Unidad"])
    wb.save(ruta)


def _listas(ruta, n=400):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Producto", "Centro", "Descripción", "x", "y", "Categoría valoración"])
    for i in range(n):
        ws.append([f"MATERIAL {i % 150} ({10100000 + i % 150})", f"H{i % 10}", "x", None, None,
                   "CAT (3100)" if i % 37 else "OTRA (3200)"])
    wb.save(ruta)


def _purchasing(ruta):
    wb = openpyxl.Workbook()
    hojas = [wb.active] + [wb.create_sheet() for _ in range(3)]
    for ws, nombre in zip(hojas, (rinfo_expres.HOJA_1, rinfo_expres.HOJA_2, rinfo_expres.HOJA_3,
                                  rinfo_expres.HOJA_4)):
        ws.title = nombre
        ws.append([f"C{i}" for i in range(1, 46)])
    for i in range(30):
        f1 = [None] * 40
        f1[0], f1[2], f1[3], f1[4], f1[5] = 5300000000 + i, "40001", "PROVEEDOR INVENTADO SL", 10100000 + i, f"MAT {i}"
        f1[13], f1[29] = "UN", "922000000"
        f1[35] = "X" if i == 3 else None
        hojas[0].append(f1)
        for c, centro in enumerate(("GY", "IT")):
            f2 = [None] * 45
            f2[0], f2[5], f2[9] = 5300000000 + i, centro, 10100000 + i
            f2[39] = "X" if (i == 4 and c == 0) else None
            hojas[1].append(f2)
            f3 = [None] * 30
            f3[0], f3[4], f3[5] = 5300000000 + i, centro, 10100000 + i
            f3[8], f3[9] = dt.datetime(2026, 1, 1), dt.datetime(2026, 12, 31)
            f3[14], f3[16], f3[17] = 1.5 + i, 1, "UN"
            hojas[2].append(f3)
    wb.save(ruta)


@unittest.skipUnless(HAY_CALAMINE, "python-calamine no está instalado")
class TestFuncionesDeLaConsola(Base):
    """Cada función de la Consola que lee con el lector rápido da lo mismo con calamine que con openpyxl."""

    def assertMismoConLosDos(self, funcion, *args):
        rapido = funcion(*args)
        with _SoloOpenpyxl():
            de_siempre = funcion(*args)
        self.assertEqual(rapido, de_siempre)
        return rapido

    def test_catalogo(self):
        ruta = self.ruta("catalogo-dali-completo.xlsx")
        _catalogo(ruta)
        filas = self.assertMismoConLosDos(catalogo_local.leer_catalogo, ruta)
        self.assertEqual(len(filas), 300)
        self.assertEqual(filas[1][1]["cod_sap"], 10100001)
        self.assertIs(type(filas[0][1]["cod_prov"]), int)            # EAN de 13 cifras: entero, no 8,71E+12
        self.assertMismoConLosDos(catalogo_local.leer_tabla_sap, ruta)
        self.assertMismoConLosDos(catalogo_web.leer_catalogo_local, ruta)
        locales = self.assertMismoConLosDos(equivalencias_web.leer_locales, ruta)
        self.assertEqual(len(locales), 43)

    def test_productos_y_listas(self):
        _productos(self.ruta("Productos.xlsx"))
        tabla, n = self.assertMismoConLosDos(sap_helpers.leer_productos_xlsx, self.ruta("Productos.xlsx"))
        self.assertEqual(n, 200)
        self.assertIn("10100001", tabla)                           # nunca «10100001.0»
        _listas(self.ruta("Listas de productos.xlsx"))
        tabla, conflictos, n, por_cab = self.assertMismoConLosDos(
            sap_helpers.leer_listas_productos, self.ruta("Listas de productos.xlsx"))
        self.assertEqual((len(tabla), n, por_cab), (150, 400, True))
        self.assertTrue(conflictos)

    def test_purchasing(self):
        ruta = self.ruta("Purchasing Info Records.xlsx")
        _purchasing(ruta)
        mats = self.assertMismoConLosDos(rinfo_expres.materiales_de_purchasing, ruta)
        self.assertEqual(len(mats), 30)
        self.assertTrue(mats["10100003"]["borrado"])
        quiero = ["10100001", "10100003", "10100004"]
        self.assertMismoConLosDos(rinfo_expres.leer_detalle, ruta, quiero)
        self.assertMismoConLosDos(rinfo_expres.leer_bajas, ruta, quiero)
        self.assertEqual(self.assertMismoConLosDos(rinfo_expres.telefono_en_purchasing, ruta, "40001"), "922000000")
        self.assertEqual(len(self.assertMismoConLosDos(comprobar_purchasing.registros_de_purchasing, ruta)), 30)
        self.assertMismoConLosDos(plantilla_rinfo.leer_purchasing, ruta, dt.date(2026, 6, 1))


if __name__ == "__main__":
    unittest.main()
