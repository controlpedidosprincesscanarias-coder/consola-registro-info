# -*- coding: utf-8 -*-
"""(v10.4.30, petición de Víctor, 3 dic 2026) «Si de origen llega a precio 0 la línea se elimina y no se aplica a la
nueva tarifa, pero cuando se genera por descuento sí».

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import shutil
import sys
import tempfile
import unittest
from unittest import mock

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from tests.test_datos_tarifa import _HojaXls  # noqa: E402


class PrecioCeroDeOrigen(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        os.makedirs(os.path.join(self.tmp, "TARIFAS"))
        self.ruta_xls = os.path.join(self.tmp, "TARIFAS", "TARIFA.xls")
        open(self.ruta_xls, "wb").close()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _transformar(self, filas):
        from app.tarifas import transformar_tarifa as TT
        celdas = {(2, 4): 4321, (4, 4): "PROVEEDOR EJEMPLO SL", (17, 3): "01/01/2027 - 31/12/2027"}
        for i, (dali, desc, precio, dto) in enumerate(filas):
            r = 24 + i
            celdas.update({(r, 1): dali, (r, 2): f"REF-{dali}", (r, 4): desc, (r, 6): "UD", (r, 7): precio})
            if dto is not None:
                celdas[(r, 8)] = dto
        logs = []
        with mock.patch.object(TT, "_leer_xls", return_value=_HojaXls(celdas)):
            ruta, _ = TT.transformar(self.ruta_xls, log_fn=lambda m, n="INFO": logs.append((n, m)))
        ws = openpyxl.load_workbook(ruta).active
        tabla = {ws.cell(r, 2).value: ws.cell(r, 6).value for r in range(8, ws.max_row + 1) if ws.cell(r, 2).value}
        return tabla, logs

    def test_precio_cero_de_origen_se_quita(self):
        tabla, logs = self._transformar([
            (5001, "ACEITE DE PRUEBA 1L", 3.5, None),
            (5002, "SAL DE PRUEBA 1KG", 0, None),
            (5003, "AZUCAR DE PRUEBA 1KG", "0,00", None),
            (5004, "VINAGRE DE PRUEBA 1L", 1.25, None),
        ])
        self.assertEqual(set(tabla), {5001, 5004})
        self.assertTrue(any(n == "WARN" and "2 línea(s) con precio 0" in m for n, m in logs))
        self.assertTrue(any("DALI 5002" in m for _n, m in logs))

    def test_cero_por_descuento_se_queda(self):
        tabla, _ = self._transformar([
            (5001, "ACEITE DE PRUEBA 1L", 3.5, 100),     # 100 % de descuento: queda a 0
            (5002, "SAL DE PRUEBA 1KG", 0, 100),         # ya venía a 0: se quita
        ])
        self.assertEqual(set(tabla), {5001})
        self.assertEqual(tabla[5001], 0)

    def test_precio_vacio_no_se_toca(self):
        tabla, _ = self._transformar([(5001, "ACEITE DE PRUEBA 1L", "", None)])
        self.assertIn(5001, tabla)


if __name__ == "__main__":
    unittest.main()
