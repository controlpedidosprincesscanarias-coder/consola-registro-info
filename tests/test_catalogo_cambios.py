# -*- coding: utf-8 -*-
"""Pruebas de app/comun/catalogo_cambios.py (v10.4.68): al regenerar el catálogo solo se escribe lo que cambia.
Sin tkinter.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import openpyxl  # noqa: E402
from openpyxl.styles import PatternFill  # noqa: E402

from app.comun import catalogo_cambios as CC  # noqa: E402
from tests.test_catalogo_local import crear_catalogo  # noqa: E402


def fila(clave, **datos):
    """Una fila en el orden de CATALOGO_COLUMNAS."""
    datos["clave"] = clave
    return [datos.get(k) for k in CC.CLAVES]


def dicts(filas):
    return [{k: v for k, v in zip(CC.CLAVES, f) if v is not None} for f in filas]


class TestIgual(unittest.TestCase):
    def test_vacios(self):
        self.assertTrue(CC.igual(None, ""))
        self.assertTrue(CC.igual("  ", None))
        self.assertFalse(CC.igual(None, 0))

    def test_numeros_y_textos(self):
        self.assertTrue(CC.igual(12, 12.0))
        self.assertTrue(CC.igual(1.2, 1.2000000000001))
        self.assertFalse(CC.igual(1.2, 1.21))
        self.assertFalse(CC.igual("8710522737132", 8710522737132), "el código de proveedor tiene que ir como texto")
        self.assertTrue(CC.igual("MANZANA ", "MANZANA"))
        self.assertFalse(CC.igual("manzana", "MANZANA"))


class TestComparar(unittest.TestCase):
    def test_resumen_por_codigo(self):
        previas = [fila(10, descripcion="A"), fila(20, descripcion="B"), fila(30, descripcion="C")]
        nuevas = [fila(10, descripcion="A"), fila(15, descripcion="K"), fila(30, descripcion="C2")]
        r = CC.comparar(previas, nuevas)
        self.assertEqual((r["nuevas"], r["quitadas"], r["cambiadas"], r["iguales"]), (1, 1, 1, 1))
        self.assertFalse(r["sin_cambios"])

    def test_sin_cambios(self):
        filas = [fila(10, descripcion="A", precio=1.5)]
        self.assertTrue(CC.comparar(filas, [list(f) for f in filas])["sin_cambios"])


class TestEscribir(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.ruta = os.path.join(self.dir.name, "catalogo-dali-completo.xlsx")

    def tearDown(self):
        self.dir.cleanup()

    def bytes(self):
        with open(self.ruta, "rb") as f:
            return f.read()

    def leer(self):
        return CC.leer_filas(self.ruta)

    def test_sin_cambios_no_toca_el_archivo(self):
        filas = [fila(10, descripcion="MANZANA", cod_prov="M-1", precio=1.2), fila(20, descripcion="PERA")]
        crear_catalogo(self.ruta, dicts(filas))
        antes = self.bytes()
        r = CC.escribir_solo_cambios(self.ruta, filas)
        self.assertTrue(r["sin_cambios"])
        self.assertEqual(r["celdas"], 0)
        self.assertEqual(self.bytes(), antes)
        self.assertIn("ya estaba al día", CC.texto_resumen(r))

    def test_solo_las_celdas_que_cambian_y_conserva_el_formato(self):
        crear_catalogo(self.ruta, dicts([fila(10, descripcion="MANZANA", precio=1.2),
                                         fila(20, descripcion="PERA", precio=2.0)]))
        wb = openpyxl.load_workbook(self.ruta)
        amarillo = PatternFill(fill_type="solid", fgColor="FFFFFF00")
        wb.active.cell(row=5, column=3).fill = amarillo          # alguien marcó «MANZANA» en amarillo
        wb.active.cell(row=6, column=3).fill = amarillo
        wb.save(self.ruta)
        r = CC.escribir_solo_cambios(self.ruta, [fila(10, descripcion="MANZANA", precio=1.2),
                                                 fila(20, descripcion="PERA CONFERENCIA", precio=2.0)])
        self.assertEqual((r["cambiadas"], r["celdas"]), (1, 1))
        ws = openpyxl.load_workbook(self.ruta).active
        self.assertEqual(ws.cell(row=6, column=3).value, "PERA CONFERENCIA")
        self.assertEqual(ws.cell(row=5, column=3).fill.fgColor.rgb, "FFFFFF00", "la celda sin cambios no se toca")
        self.assertEqual(ws.cell(row=6, column=3).fill.fgColor.rgb, "FFFFFF00", "la escrita conserva su formato")
        self.assertTrue(str(ws.cell(row=2, column=1).value).startswith("Actualizado el"))

    def test_filas_nuevas_intercaladas_y_quitadas(self):
        crear_catalogo(self.ruta, dicts([fila(10, descripcion="A"), fila(20, descripcion="B"),
                                         fila(30, descripcion="C"), fila(40, descripcion="D")]))
        nuevas = [fila(10, descripcion="A"), fila(15, descripcion="K"), fila(30, descripcion="C")]
        r = CC.escribir_solo_cambios(self.ruta, nuevas)
        self.assertEqual((r["nuevas"], r["quitadas"], r["cambiadas"]), (1, 2, 0))
        self.assertEqual([CC.clave_de(f[0]) for f in self.leer()], ["10", "15", "30"])
        self.assertEqual(self.leer(), nuevas)
        texto = CC.texto_resumen(r)
        self.assertIn("1 nueva", texto)
        self.assertIn("2 quitada", texto)

    def test_filas_nuevas_al_final_con_formato_y_codigo_como_texto(self):
        crear_catalogo(self.ruta, dicts([fila(10, descripcion="A")]))
        wb = openpyxl.load_workbook(self.ruta)
        wb.active.cell(row=5, column=2).fill = PatternFill(fill_type="solid", fgColor="FF00FF00")
        wb.save(self.ruta)
        CC.escribir_solo_cambios(self.ruta, [fila(10, descripcion="A"), fila(20, descripcion="B",
                                                                         cod_prov="8710522737132")])
        ws = openpyxl.load_workbook(self.ruta).active
        self.assertEqual(ws.cell(row=6, column=2).value, "8710522737132")
        self.assertEqual(ws.cell(row=6, column=2).number_format, "@")
        self.assertEqual(ws.cell(row=6, column=2).fill.fgColor.rgb, "FF00FF00", "toma el formato de la primera fila")

    def test_cabecera_antigua_o_filas_sin_codigo_se_escribe_entero(self):
        crear_catalogo(self.ruta, dicts([fila(10, descripcion="A")]), desordenar=True)
        self.assertIsNone(CC.escribir_solo_cambios(self.ruta, [fila(10, descripcion="A")]))
        crear_catalogo(self.ruta, [{"clave": 10, "descripcion": "A"}, {"descripcion": "SIN CODIGO"},
                                   {"clave": 30, "descripcion": "C"}])
        self.assertIsNone(CC.escribir_solo_cambios(self.ruta, [fila(10, descripcion="A")]))

    def test_cabecera_actual(self):
        cab = [t for _k, t, _a in CC.CATALOGO_COLUMNAS]
        self.assertTrue(CC.cabecera_actual(cab + [None, ""]))
        self.assertFalse(CC.cabecera_actual(cab[:-1]))
        self.assertFalse(CC.cabecera_actual(cab[:-1] + ["COVERSION DALI - SAP"]),
                         "con el título antiguo se escribe entero para dejar el actual")


if __name__ == "__main__":
    unittest.main()
