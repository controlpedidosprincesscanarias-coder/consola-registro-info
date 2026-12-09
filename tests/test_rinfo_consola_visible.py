# -*- coding: utf-8 -*-
"""(v10.4.28, petición de Víctor, 3 dic 2026) Al terminar un RINFO, por cualquiera de los caminos, la Consola sigue
en su estado (no se oculta ni se minimiza) y la ventana de finalización sale encima de ella.

Causa: desde «Purchasing encontrado», CreadorRINFO y GeneradorDesdeExistente reciben la ventana principal como padre
y al acabar (o al cancelar o fallar) hacían `self._parent.withdraw()`: la Consola desaparecía hasta cerrar la
confirmación.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import inspect
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
try:
    import tkinter as tk
    from app.rinfo import comun_rinfo, creador_rinfo, generador_existente, ventanas_rinfo
    _r = tk.Tk()
    _r.destroy()
    HAY = True
except Exception:  # sin tkinter o sin pantalla
    HAY = False


@unittest.skipUnless(HAY, "necesita tkinter y pantalla")
class ConsolaVisibleAlTerminarRinfo(unittest.TestCase):
    def setUp(self):
        self.root = tk.Tk()
        self.root.update()

    def tearDown(self):
        self.root.destroy()

    def test_nunca_oculta_la_principal(self):
        comun_rinfo._ocultar_sin_tocar_la_consola(self.root)
        self.root.update()
        self.assertEqual(self.root.state(), "normal")
        top = tk.Toplevel(self.root)
        self.root.update()
        comun_rinfo._ocultar_sin_tocar_la_consola(top)
        self.assertEqual(top.state(), "withdrawn")

    def test_confirmacion_encima_de_la_consola(self):
        self.root.withdraw()             # como la dejaba la versión anterior
        v = ventanas_rinfo.VentanaConfirmacionRINFO(self.root, "RINFO X.xlsx", "/tmp/RINFO X.xlsx", "PROV", "1",
                                                    ["Hoja1"], 3)
        self.root.update()
        self.assertEqual(self.root.state(), "normal")
        self.assertEqual(str(v.transient()), str(self.root))
        v.destroy()

    def test_creador_y_generador_no_ocultan_la_consola(self):
        # (v10.4.72) generador_existente está repartido en varios módulos: se miran todos
        from app.rinfo import (generador_hoja1, generador_hoja2, generador_hoja3, generador_heredados_h3,
                               generador_bajas)
        for mod in (creador_rinfo, generador_existente, generador_hoja1, generador_hoja2, generador_hoja3,
                    generador_heredados_h3, generador_bajas):
            src = inspect.getsource(mod)
            self.assertNotIn("_safe_after(self._parent, self._parent.withdraw)", src, mod.__name__)
            self.assertNotIn("self._parent.master\n", src, mod.__name__)
        for mod in (creador_rinfo, generador_existente):
            self.assertIn("_ocultar_sin_tocar_la_consola", inspect.getsource(mod), mod.__name__)

    def test_las_ventanas_finales_se_ponen_encima(self):
        for cls in (ventanas_rinfo.VentanaConfirmacionRINFO, ventanas_rinfo.VentanaConfirmacionGenerado,
                    ventanas_rinfo.VentanaMaterialesParaReactivar):
            self.assertIn("_encima_de_la_consola(self)", inspect.getsource(cls.__init__), cls.__name__)


if __name__ == "__main__":
    unittest.main()
