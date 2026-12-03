# -*- coding: utf-8 -*-
"""(v10.4.36, petición de Víctor, 3 dic 2026) «Códigos SAP faltantes» con DALI repetidos en la tarifa: cada fila con
su casilla y su formato; se pone el código en la fila que se quiere conservar y las filas del mismo DALI que quedan
sin código se quitan de la tarifa; si no se pone en ninguna, no se quita ninguna.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import tempfile
import threading
import time
import unittest
from unittest import mock

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from app.comun import sap_faltantes as SF  # noqa: E402


class Resolver(unittest.TestCase):
    def test_se_queda_la_fila_con_codigo_y_se_quita_la_otra(self):
        r = SF.resolver([(8, 4460, ""), (9, 4460, "10502666"), (10, 2943, "10502665")])
        self.assertEqual(r["errores"], [])
        self.assertEqual(r["nuevos"], {4460: 10502666, 2943: 10502665})
        self.assertEqual(r["escribir"], {9: 10502666, 10: 10502665})
        self.assertEqual(r["quitar"], [8])

    def test_sin_codigo_en_ninguna_no_se_quita_nada(self):
        r = SF.resolver([(8, 4460, ""), (9, 4460, " "), (10, 7523, "")])
        self.assertEqual((r["nuevos"], r["escribir"], r["quitar"], r["errores"]), ({}, {}, [], []))

    def test_el_mismo_codigo_en_las_dos_se_quedan_las_dos(self):
        r = SF.resolver([(8, 4460, "10502666"), (9, 4460, "10502666")])
        self.assertEqual(r["quitar"], [])
        self.assertEqual(r["escribir"], {8: 10502666, 9: 10502666})

    def test_un_dali_no_repetido_sin_codigo_no_se_quita(self):
        self.assertEqual(SF.resolver([(8, 7523, "")])["quitar"], [])

    def test_codigos_distintos_en_el_mismo_dali_no_vale(self):
        r = SF.resolver([(8, 4460, "1"), (9, 4460, "2")])
        self.assertTrue(r["errores"])
        self.assertNotIn(4460, r["nuevos"])

    def test_texto_no_numerico_no_vale(self):
        self.assertTrue(SF.resolver([(8, 4460, "abc")])["errores"])

    def test_duplicados_de_la_hoja(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        for fila, (a, b) in enumerate([(1, 10), (2, 20), (2, 30), (None, 30)], start=8):
            ws.cell(fila, 1).value, ws.cell(fila, 2).value = a, b
        self.assertEqual(SF.duplicados(ws), ([2], [30]))
        SF.quitar_filas(ws, [11])
        self.assertEqual(SF.duplicados(ws), ([2], []))


try:
    import tkinter as tk
    _r = tk.Tk()
    _r.destroy()
    HAY_TK = True
except Exception:
    HAY_TK = False


@unittest.skipUnless(HAY_TK, "necesita tkinter y pantalla")
class GuardarDePuntaAPunta(unittest.TestCase):
    def setUp(self):
        from app.comun import catalogo_local as C
        from tests.test_catalogo_local import crear_catalogo
        self.dir = tempfile.TemporaryDirectory()
        os.makedirs(os.path.join(self.dir.name, "RECURSOS"))
        self.cat = C.ruta_catalogo(self.dir.name)
        C._CACHE.clear()
        crear_catalogo(self.cat, [{"clave": 4460}, {"clave": 6412}, {"clave": 7523}])
        self.tarifa = os.path.join(self.dir.name, "TARIFA DEMO.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        filas = [(4460, "PULSERA VERDE", "CAJA 500 UD"), (4460, "PULSERA VERDE", "UNIDAD"),
                 (6412, "PULSERA AMARILLA", "CAJA 500UD"), (6412, "PULSERA AMARILLA", "CAJA 500UD"),
                 (7523, "CAMBIO TINTA", "UNIDAD")]
        for i, (d, desc, fmt) in enumerate(filas, start=8):
            ws.cell(i, 2).value, ws.cell(i, 4).value, ws.cell(i, 5).value = d, desc, fmt
        wb.save(self.tarifa)
        self.faltantes = [(8 + i, d) for i, (d, _x, _y) in enumerate(filas)]
        self.desc_fila = {8 + i: (desc, fmt) for i, (_d, desc, fmt) in enumerate(filas)}

    def tearDown(self):
        self.dir.cleanup()

    def test_quita_la_fila_repetida_sin_codigo(self):
        from app.ui.tarifa_dialogs import VentanaSAPFaltantes
        from app.comun import catalogo_local as C
        root = tk.Tk()
        root.withdraw()
        root._catalogo_lock = threading.Lock()
        ven = VentanaSAPFaltantes(root, self.faltantes, self.cat, consola_fn=lambda m, n="INFO": None,
                                  descripciones={4460: ("PULSERA VERDE", "UNIDAD")},
                                  descripciones_fila=self.desc_fila, ruta_tarifa=self.tarifa)
        # cada fila tiene su casilla y su formato
        self.assertIsNot(ven._entradas[8][1], ven._entradas[9][1])
        textos = [w.get() for w in ven.winfo_children()[-1].winfo_children()[0].winfo_children()[0]
                  .winfo_children() if isinstance(w, tk.Entry)]
        self.assertIn("CAJA 500 UD", textos)
        ven._entradas[9][1].set("10502666")      # DALI 4460: se queda la fila 9 (UNIDAD)
        ven._entradas[10][1].set("10502667")     # DALI 6412: se queda la fila 10
        with mock.patch("tkinter.messagebox.showinfo"):
            ven._guardar()
            fin = time.time() + 10
            while ven.winfo_exists() and time.time() < fin:
                root.update()
                time.sleep(0.02)
            for _ in range(5):
                root.update()
                time.sleep(0.02)
        self.assertTrue(ven.guardado)
        self.assertEqual(ven.filas_quitadas, 2)
        self.assertFalse(ven.quedan_duplicados)
        self.assertEqual(ven.escritos_en_tarifa, 4)          # 2 escritas + 2 quitadas; 7523 sigue sin código
        ws = openpyxl.load_workbook(self.tarifa).active
        filas = [(ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, 5).value) for r in range(8, ws.max_row + 1)]
        self.assertEqual(filas, [(10502666, 4460, "UNIDAD"), (10502667, 6412, "CAJA 500UD"), (None, 7523, "UNIDAD")])
        tabla = {str(k): d for k, d in C.leer_catalogo(self.cat)}
        self.assertEqual(tabla["4460"]["cod_sap"], 10502666)
        root.destroy()


if __name__ == "__main__":
    unittest.main()
