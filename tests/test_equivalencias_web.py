# -*- coding: utf-8 -*-
"""Pruebas de la sincronización de la columna «Conversión DALI - SAP» con Catálogo Asignaciones (v10.4.32):
app/comun/equivalencias_web.py y PublicarCatalogoWeb._sincronizar_equivalencias, con una web falsa. Sin red.

Petición de Víctor (3 dic 2026): complementar la información de la web con la del Excel y al contrario; si los dos
tienen un valor distinto, manda la web.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import tempfile
import threading
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from app.comun import equivalencias_web as E  # noqa: E402
from app.comun import catalogo_web as W  # noqa: E402
from app.comun.sap_helpers import CATALOGO_COLUMNAS, CATALOGO_FILA_CABECERA  # noqa: E402

from app.principal import publicar_catalogo_web as P  # noqa: E402


def _excel(ruta, filas, con_columna=True):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    titulos = [t for k, t, _a in CATALOGO_COLUMNAS if con_columna or k != "conversion"]
    for i, t in enumerate(titulos, start=1):
        ws.cell(row=CATALOGO_FILA_CABECERA, column=i, value=t)
    col = {t: i for i, t in enumerate(titulos, start=1)}
    for n, fila in enumerate(filas, start=CATALOGO_FILA_CABECERA + 1):
        for titulo, valor in fila.items():
            if titulo in col:
                ws.cell(row=n, column=col[titulo], value=valor)
    wb.save(ruta)


def _columna(ruta):
    import openpyxl
    wb = openpyxl.load_workbook(ruta, data_only=True)
    ws = wb.active
    cab = [c.value for c in ws[CATALOGO_FILA_CABECERA]]
    i_cod, i_conv = cab.index("Código DALI"), cab.index("Conversión DALI - SAP")
    datos = {r[i_cod]: r[i_conv] for r in ws.iter_rows(min_row=CATALOGO_FILA_CABECERA + 1, values_only=True) if r[i_cod]}
    wb.close()
    return datos


class TestReglas(unittest.TestCase):
    def test_normalizar_como_la_web(self):
        self.assertEqual([E.normalizar(v) for v in (1000, 1000.0, 0.7, "0,7", " 12 ", "no", "", None, "1.000")],
                         ["1000", "1000", "0.7", "0.7", "12", "NO", None, None, "1.000"])

    def test_para_excel(self):
        self.assertEqual([E.para_excel(v) for v in ("1000", "0.7", "NO", None)], [1000, 0.7, "NO", None])

    def test_manda_la_web_y_se_completa_en_los_dos_sentidos(self):
        locales = {1: "1000", 2: "0.7", 3: "NO"}
        web = {2: "0.75", 3: "NO", 4: "12"}
        bajar, subir = E.fusionar(locales, web)
        self.assertEqual(bajar, {2: "0.75", 4: "12"})          # distinto → la web; solo en la web → baja
        self.assertEqual(subir, [{"codigo_dali": 1, "valor": "1000"}])   # solo en el Excel → sube


class WebFalsa:
    def __init__(self, equivalencias, error=None):
        self.eq = dict(equivalencias)
        self.error = error
        self.completadas = []

    def equivalencias(self):
        if self.error:
            raise self.error
        return {"ok": True, "data": [{"codigo_dali": d, "conversion": v} for d, v in self.eq.items()]}

    def completar_equivalencias(self, filas):
        hechas = [f for f in filas if f["codigo_dali"] not in self.eq]
        for f in hechas:
            self.eq[f["codigo_dali"]] = f["valor"]
        self.completadas.extend(hechas)
        return {"ok": True, "completadas": len(hechas)}


class TestSincronizar(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.ruta = os.path.join(self.dir.name, "catalogo-dali-completo.xlsx")
        self.app = object.__new__(P.PublicarCatalogoWeb)
        self.app.logs = []
        self.app.log_consola = lambda m, n=">>": self.app.logs.append((n, m))
        self.app._catalogo_lock = threading.Lock()

    def tearDown(self):
        self.dir.cleanup()

    def _catalogo(self, con_columna=True):
        _excel(self.ruta, [
            {"Código DALI": 1, "Descripción - DALI": "ACEITE DEMO", "Conversión DALI - SAP": 1000},
            {"Código DALI": 2, "Descripción - DALI": "TOMATE DEMO", "Conversión DALI - SAP": 0.7},
            {"Código DALI": 3, "Descripción - DALI": "SAL DEMO"},
        ], con_columna)

    def test_baja_lo_de_la_web_y_sube_lo_que_solo_tiene_el_excel(self):
        self._catalogo()
        web = WebFalsa({2: "0.75", 3: "NO"})
        self.app._sincronizar_equivalencias(web, self.ruta)
        self.assertEqual(_columna(self.ruta), {1: 1000, 2: 0.75, 3: "NO"})
        self.assertEqual(web.completadas, [{"codigo_dali": 1, "valor": "1000"}])
        self.assertTrue(any("traída" in m for _n, m in self.app.logs))
        self.assertTrue(any("completada" in m for _n, m in self.app.logs))

    def test_si_ya_coinciden_no_hace_nada(self):
        self._catalogo()
        web = WebFalsa({1: "1000", 2: "0.7"})
        self.app._sincronizar_equivalencias(web, self.ruta)
        self.assertEqual(web.completadas, [])
        self.assertEqual(self.app.logs, [])

    def test_web_antigua_sin_la_ruta_no_dice_nada(self):
        self._catalogo()
        self.app._sincronizar_equivalencias(WebFalsa({}, W.ErrorWeb("HTTP 404", 404)), self.ruta)
        self.assertEqual(self.app.logs, [])
        self.assertEqual(_columna(self.ruta), {1: 1000, 2: 0.7, 3: None})

    def test_sin_conexion_avisa_y_no_toca_el_excel(self):
        self._catalogo()
        self.app._sincronizar_equivalencias(WebFalsa({2: "5"}, W.ErrorWeb("sin conexión")), self.ruta)
        self.assertEqual(_columna(self.ruta)[2], 0.7)
        self.assertTrue(any(n == "WARN" for n, _m in self.app.logs))

    def test_catalogo_sin_la_columna(self):
        self._catalogo(con_columna=False)
        web = WebFalsa({2: "5"})
        self.app._sincronizar_equivalencias(web, self.ruta)
        self.assertEqual(web.completadas, [])
        self.assertTrue(any("no tiene la columna" in m for _n, m in self.app.logs))


if __name__ == "__main__":
    unittest.main()
