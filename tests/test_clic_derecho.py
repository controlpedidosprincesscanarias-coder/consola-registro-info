# -*- coding: utf-8 -*-
"""Pruebas del botón derecho (petición de Víctor, 1 dic 2026): copia la celda o, si está vacía, pega; en la consola
de mensajes, el código pulsado o la línea sin la hora.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from app.comun import clic_derecho as CD  # noqa: E402

try:
    import tkinter as tk
    from tkinter import ttk
    from app.ui import clic_derecho as UI
    _r = tk.Tk()
    _r.destroy()
    HAY_TK = True
except Exception:  # sin tkinter o sin pantalla
    HAY_TK = False


class Regla(unittest.TestCase):
    def test_con_contenido_copia(self):
        self.assertEqual(CD.accion_campo(" 10101985 ", "", True, "x"), ("copiar", "10101985"))
        self.assertEqual(CD.accion_campo("PALOMITAS DULCES", "DULCES"), ("copiar", "DULCES"))

    def test_vacio_pega_la_primera_linea(self):
        self.assertEqual(CD.accion_campo("", "", True, "\n 10104150\t\notra"), ("pegar", "10104150"))
        self.assertIsNone(CD.accion_campo("", "", False, "10104150"))     # solo lectura: nada
        self.assertIsNone(CD.accion_campo("", "", True, ""))              # portapapeles vacío: nada

    def test_consola_de_mensajes(self):
        linea = " 12:53:05 [OK     ]    ✔ DALI 020498 → SAP 10104150 (fila 20502)"
        self.assertEqual(CD.texto_de_log(linea, "10104150"), "10104150")
        self.assertEqual(CD.texto_de_log(linea, "SAP"), "DALI 020498 → SAP 10104150 (fila 20502)")
        self.assertEqual(CD.texto_de_log(" 12:58:30 [INFO   ]  └ TRUCHA BLANCA CONG.", "TRUCHA"),
                         "TRUCHA BLANCA CONG.")


@unittest.skipUnless(HAY_TK, "necesita tkinter y pantalla")
class EnPantalla(unittest.TestCase):
    def setUp(self):
        self.root = tk.Tk()
        self.root.withdraw()
        UI.activar(self.root)
        self.top = tk.Toplevel(self.root)

    def tearDown(self):
        self.root.destroy()

    def _clic(self, w, x=5, y=5):
        w.update()
        w.event_generate("<Button-3>", x=x, y=y)
        w.update()

    def test_campo_copia_y_campo_vacio_pega(self):
        lleno = tk.Entry(self.top)
        lleno.insert(0, "10101985")
        vacio = tk.Entry(self.top)
        lleno.pack()
        vacio.pack()
        self._clic(lleno)
        self.assertEqual(self.root.clipboard_get(), "10101985")
        self._clic(vacio)
        self.assertEqual(vacio.get(), "10101985")

    def test_celda_de_solo_lectura_copia(self):
        e = tk.Entry(self.top)
        e.insert(0, "BAYETA AZUL")
        e.configure(state="readonly")
        e.pack()
        self._clic(e)
        self.assertEqual(self.root.clipboard_get(), "BAYETA AZUL")

    def test_contrasena_no_se_copia(self):
        self.root.clipboard_clear()
        self.root.clipboard_append("nada")
        e = tk.Entry(self.top, show="•")
        e.insert(0, "secreta")
        e.pack()
        self._clic(e)
        self.assertEqual(self.root.clipboard_get(), "nada")

    def test_consola_copia_el_codigo_pulsado(self):
        t = tk.Text(self.top, width=80, height=3, font=("Courier", 10))
        t.insert("1.0", "12:53:05 [OK     ]  SAP 10104150 guardado\n")
        t.pack()
        t.update()
        x, y, _w, _h = t.bbox("1.24")                 # dentro de «10104150»
        self._clic(t, x + 1, y + 1)
        self.assertEqual(self.root.clipboard_get(), "10104150")

    def test_lista_copia_la_celda(self):
        tv = ttk.Treeview(self.top, columns=("a", "b"), show="headings")
        tv.insert("", "end", values=("PROVEEDOR DEMO SL [01-12-2026].xlsx", "01/12/2026"))
        tv.pack()
        tv.update()
        fila = tv.get_children()[0]
        x, y, _w, _h = tv.bbox(fila, "#1")
        self._clic(tv, x + 3, y + 3)
        self.assertEqual(self.root.clipboard_get(), "PROVEEDOR DEMO SL [01-12-2026].xlsx")


if __name__ == "__main__":
    unittest.main()
