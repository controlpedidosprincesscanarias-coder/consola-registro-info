# -*- coding: utf-8 -*-
"""(v10.4.32, petición de Víctor, 3 dic 2026) En el RINFO exprés las fechas «Desde» y «hasta» se eligen con un
calendario (📅 o pulsando en la casilla) y se escriben como «dd/mm/aaaa», el formato de esa ventana.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as dt
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
try:
    import tkinter as tk
    _r = tk.Tk()
    _r.destroy()
    HAY = True
except Exception:
    HAY = False


@unittest.skipUnless(HAY, "necesita tkinter y pantalla")
class CalendarioEnElExpres(unittest.TestCase):
    def setUp(self):
        from app.ui.ventana_rinfo_expres import VentanaRinfoExpres
        self.root = tk.Tk()
        self.root.withdraw()
        self.v = VentanaRinfoExpres(self.root, lambda c: {}, lambda p: None, hoy=dt.date(2026, 12, 3))
        self.v.update()

    def tearDown(self):
        self.root.destroy()

    def _calendarios(self):
        from app.comun.selector_fecha import Calendario
        return [w for w in self.v.winfo_children() if isinstance(w, Calendario)]

    def test_boton_abre_calendario_y_escribe_con_barras(self):
        self.v._var_ini.set("03/12/2026")
        self.v._btn_cal_ini.invoke()
        self.v.update()
        cal = self._calendarios()
        self.assertEqual(len(cal), 1)
        cal[0]._elegir(dt.date(2026, 12, 15))
        self.assertEqual(self.v._var_ini.get(), "15/12/2026")
        self.v._btn_cal_fin.invoke()
        self.v.update()
        self._calendarios()[0]._elegir(dt.date(2027, 1, 31))
        self.assertEqual(self.v._var_fin.get(), "31/01/2027")

    def test_pulsar_en_la_casilla_abre_el_calendario(self):
        import time
        from app.comun.selector_fecha import Calendario, campo_con_calendario
        self.assertTrue(self.v._ent_ini.bind("<Button-1>"))      # las dos casillas del exprés lo tienen
        self.assertTrue(self.v._ent_fin.bind("<Button-1>"))
        top = tk.Toplevel(self.root)
        var = tk.StringVar(value="03/12/2026")
        ent = tk.Entry(top, textvariable=var)
        ent.pack()
        campo_con_calendario(ent, var, formato=lambda d: d.strftime("%d/%m/%Y"))
        top.update()
        ent.event_generate("<Button-1>", x=5, y=5, when="tail")
        fin = time.time() + 2
        cal = []
        while not cal and time.time() < fin:
            top.update()
            cal = [w for w in top.winfo_children() if isinstance(w, Calendario)]
        self.assertEqual(len(cal), 1)
        cal[0]._elegir(dt.date(2026, 12, 24))
        self.assertEqual(var.get(), "24/12/2026")

if __name__ == "__main__":
    unittest.main()
