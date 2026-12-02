# -*- coding: utf-8 -*-
"""(2 dic 2026, petición de Víctor) Con una versión nueva, su aviso prevalece sobre cualquier otra ventana y la de elegir
la tarifa no sale hasta cerrarlo con «Más tarde».

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import unittest

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)


def _tk():
    try:
        import tkinter as tk
        r = tk.Tk()
        r.withdraw()
        return r
    except Exception:  # noqa: BLE001
        return None


INFO = {"version": "10.4.99", "notas": "Cambios"}


class Aplazar(unittest.TestCase):
    def _app(self):
        from app.principal.interfaz import InterfazApp
        app = object.__new__(InterfazApp)
        app.abiertas = []
        app.mensajes = []
        app._abrir_seleccion = lambda a, c: app.abiertas.append((a, c))
        app.log_consola = lambda m, n="INFO": app.mensajes.append(m)
        app.after = lambda ms, f: f()
        return app

    def test_con_version_nueva_no_sale_y_se_abre_tras_mas_tarde(self):
        app = self._app()
        app._estado_actualizacion = "hay"
        app._abrir_seleccion_si_procede(["A.xls"], "T")
        self.assertEqual(app.abiertas, [])
        self.assertTrue(any("versión nueva" in m for m in app.mensajes))
        app._tras_aviso_actualizacion()
        self.assertEqual(app.abiertas, [(["A.xls"], "T")])

    def test_sin_version_nueva_sale_al_momento(self):
        app = self._app()
        app._estado_actualizacion = "no"
        app._abrir_seleccion_si_procede(["A.xls"], "T")
        self.assertEqual(app.abiertas, [(["A.xls"], "T")])

    def test_mientras_se_comprueba_espera(self):
        app = self._app()
        app._estado_actualizacion = "pendiente"
        llamadas = []
        app.after = lambda ms, f: llamadas.append(f)
        app._abrir_seleccion_si_procede(["A.xls"], "T")
        self.assertEqual((app.abiertas, len(llamadas)), ([], 1))   # vuelve a mirar en un momento
        app._estado_actualizacion = "no"
        llamadas[0]()
        self.assertEqual(app.abiertas, [(["A.xls"], "T")])


class Ventana(unittest.TestCase):
    def setUp(self):
        self.root = _tk()
        if self.root is None:
            self.skipTest("sin pantalla")

    def tearDown(self):
        self.root.destroy()

    def test_siempre_delante_modal_y_mas_tarde_devuelve_el_control(self):
        import tkinter as tk
        from app.ui.ventana_actualizacion import VentanaActualizacion
        self.root.deiconify()       # en Linux sin gestor de ventanas, «-topmost» solo se lee bien con la raíz visible
        otra = tk.Toplevel(self.root)
        otra.update()
        otra.grab_set()
        cerrada, pedidas = [], []
        original = VentanaActualizacion.attributes

        def anotar(self_, *a):
            pedidas.append(a)
            return original(self_, *a)
        VentanaActualizacion.attributes = anotar
        try:
            v = VentanaActualizacion(self.root, INFO, "v 10.4.18", lambda m, n="INFO": None,
                                     al_cerrar=lambda: cerrada.append(True))
            v.update()
        finally:
            VentanaActualizacion.attributes = original
        self.assertIn(("-topmost", True), pedidas)            # siempre delante (en Windows; Xvfb no lo refleja)
        self.assertIs(v.grab_current(), v)
        v._btn_no.invoke()
        self.assertEqual(cerrada, [True])
        self.assertIs(self.root.grab_current(), otra)            # la que era modal vuelve a serlo

    def test_la_ventana_de_tarifas_abierta_se_cierra_y_se_aplaza(self):
        import tkinter as tk
        from app.principal.interfaz import InterfazApp
        from app.ui.tarifa_dialogs import VentanaSeleccionXLS
        app = object.__new__(InterfazApp)
        app.mensajes = []
        app.log_consola = lambda m, n="INFO": app.mensajes.append(m)
        app.consola = None
        archivos = [{"nombre": "CODORNIU.xls", "ruta": "/x/CODORNIU.xls", "fecha_mod": "02-12-2026"}]
        app._vent_seleccion = VentanaSeleccionXLS(self.root, archivos, "/x", None)
        creadas = []
        import app.ui.ventana_actualizacion as VA
        original = VA.VentanaActualizacion
        VA.VentanaActualizacion = lambda *a, **k: creadas.append(k)
        try:
            InterfazApp._resultado_actualizacion(app, INFO, "v 10.4.18")
        finally:
            VA.VentanaActualizacion = original
        self.assertFalse(app._vent_seleccion.winfo_exists())
        self.assertEqual(app._seleccion_aplazada, (archivos, "/x"))
        self.assertEqual(app._estado_actualizacion, "hay")
        self.assertTrue(creadas and creadas[0].get("al_cerrar"))


if __name__ == "__main__":
    unittest.main()
