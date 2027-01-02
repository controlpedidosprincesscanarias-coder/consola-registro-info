# -*- coding: utf-8 -*-
"""Ventana de la Acción 1 sin listado nuevo de DALI (v10.4.96): app/comun/articulos_faltan.py y
app/ui/ventana_articulos_faltan.py. Con datos inventados.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from app.comun import articulos_faltan as AF  # noqa: E402

try:
    import tkinter as tk
    from app.ui.ventana_articulos_faltan import VentanaArticulosFaltan
    HAY_TK = True
except ImportError:            # sin tkinter
    HAY_TK = False


class TestTextos(unittest.TestCase):
    def test_lo_que_falta(self):
        with tempfile.TemporaryDirectory() as d:
            a1 = os.path.join(d, "ARTICULOS1.xls")
            open(a1, "w").close()
            faltan = AF.faltantes(a1, os.path.join(d, "ARTICULOS2.xls"), "ARTICULOS.htm")
        self.assertEqual([n for n, _ in faltan], ["ARTICULOS.htm", "ARTICULOS1.xls + ARTICULOS2.xls"])

    def test_las_9_columnas_en_el_orden_que_lee_la_consola(self):
        from app.acciones import articulos_htm
        self.assertEqual(len(AF.COLUMNAS_HTM), len(articulos_htm.COLUMNAS))
        self.assertEqual(AF.COLUMNAS_HTM[:6], ("Código", "Descripción", "Unidad", "Familia", "Subfamilia", "Naturaleza"))
        self.assertEqual(AF.COLUMNAS_HTM[6:], ("Impuesto Compra", "Proveedor por Defecto", "No permitir compra"))

    def test_con_y_sin_listado_anterior(self):
        con = AF.textos("30/12/2026  12:45")
        self.assertIn("30/12/2026", con["existente"])
        self.assertTrue(con["pregunta"])
        sin = AF.textos(None)
        self.assertIsNone(sin["existente"])
        self.assertIsNone(sin["pregunta"])

    def test_opcion_de_dali_unica(self):
        """Antes un aviso decía «opción 331» y otro «opción 131»: la buena es la 131."""
        self.assertEqual(AF.OPCION_DALI, "131")
        raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        codigo = open(os.path.join(raiz, "app", "principal", "accion_organizar_dali.py"), encoding="utf-8").read()
        self.assertNotIn("331", codigo)


@unittest.skipUnless(HAY_TK, "sin tkinter")
class TestVentana(unittest.TestCase):
    def setUp(self):
        try:
            self.raiz = tk.Tk()
        except tk.TclError:
            self.skipTest("sin pantalla")
        self.raiz.withdraw()
        self.abiertas = []

    def tearDown(self):
        self.raiz.destroy()

    def _botones(self, v):
        salida, pendientes = [], [v]
        while pendientes:
            w = pendientes.pop()
            pendientes.extend(w.winfo_children())
            if isinstance(w, tk.Button):
                salida.append(w)
        return {b.cget("text"): b for b in salida}

    def test_con_listado_anterior_se_puede_usar(self):
        v = VentanaArticulosFaltan(self.raiz, [("ARTICULOS1.xls", "no está")], "/RECURSOS", info_fecha="30/12/2026",
                                   abrir=self.abiertas.append)
        b = self._botones(v)
        b["📁  Abrir RECURSOS"].invoke()
        self.assertEqual(self.abiertas, ["/RECURSOS"])
        b["✔  Usar el existente y actualizar"].invoke()
        self.assertEqual(v.resultado, "usar")

    def test_sin_listado_anterior_solo_explica(self):
        v = VentanaArticulosFaltan(self.raiz, [("ARTICULOS1.xls", "no está")], "/RECURSOS", abrir=self.abiertas.append)
        b = self._botones(v)
        self.assertNotIn("✔  Usar el existente y actualizar", b)
        b["Cerrar"].invoke()
        self.assertIsNone(v.resultado)


if __name__ == "__main__":
    unittest.main()
