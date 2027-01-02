# -*- coding: utf-8 -*-
"""Sello «SAP en producción» de la cabecera (app/ui/sello_sap.py, v10.4.96): los textos según el día y que se
dibuja sin imágenes.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as dt
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
try:
    from app.ui import sello_sap as S
    HAY_TK = True
except ImportError:            # sin tkinter
    HAY_TK = False


@unittest.skipUnless(HAY_TK, "sin tkinter")
class TestSelloSap(unittest.TestCase):
    def test_antes_y_despues_del_1_de_enero(self):
        estado, l1, _l2 = S.textos_sello(dt.date(2026, 12, 31))
        self.assertEqual((estado, l1), ("pronto", "SAP LLEGA EL 1 DE ENERO"))
        estado, l1, l2 = S.textos_sello(dt.date(2027, 1, 1))
        self.assertEqual((estado, l1), ("produccion", "SAP EN PRODUCCIÓN"))
        self.assertIn("01/01/2027", l2)

    def test_se_dibuja_sin_imagenes(self):
        import tkinter as tk
        try:
            raiz = tk.Tk()
        except tk.TclError:
            self.skipTest("sin pantalla")
        try:
            sello = S.crear_sello(raiz, hoy=dt.date(2027, 1, 2))
            textos, pendientes = [], [sello]
            while pendientes:
                w = pendientes.pop()
                pendientes.extend(w.winfo_children())
                if isinstance(w, tk.Label):
                    self.assertEqual(str(w.cget("image")), "")
                    textos.append(w.cget("text"))
            self.assertIn("SAP", textos)
            self.assertIn("SAP EN PRODUCCIÓN", textos)
        finally:
            raiz.destroy()

    def test_el_logo_danado_ya_no_esta(self):
        raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        self.assertFalse(os.path.exists(os.path.join(raiz, "assets", "logo_sap.png")))


if __name__ == "__main__":
    unittest.main()
