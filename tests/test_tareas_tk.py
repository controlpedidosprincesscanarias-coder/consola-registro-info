# -*- coding: utf-8 -*-
"""Pruebas de las tareas de Tk que se cancelan al cerrar su ventana (v10.4.76, app/comun/tareas_tk.py).

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.
"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

try:
    import tkinter as tk
    HAY_TK = True
except ImportError:
    HAY_TK = False


@unittest.skipUnless(HAY_TK, "sin tkinter")
class TestTareasTk(unittest.TestCase):
    def setUp(self):
        from app.comun import tareas_tk
        tareas_tk.instalar()
        try:
            self.root = tk.Tk()
        except tk.TclError:
            self.skipTest("sin pantalla")
        self.root.withdraw()

    def tearDown(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass

    def _programadas(self):
        return set(self.root.tk.splitlist(self.root.tk.call("after", "info")))

    def test_esta_instalado_al_importar_tarifa_core(self):
        import app.comun.tarifa_core  # noqa: F401
        self.assertTrue(getattr(tk.Misc, "_tareas_tk_instalado", False))

    def test_al_cerrar_la_ventana_se_cancelan_sus_tareas_y_las_de_sus_widgets(self):
        ventana = tk.Toplevel(self.root)
        etiqueta = tk.Label(ventana)
        hechas = []
        ids = [ventana.after(10000, lambda: hechas.append(1)),
               ventana.after_idle(lambda: hechas.append(2)),
               etiqueta.after(10000, lambda: hechas.append(3))]
        self.assertTrue(set(ids) <= self._programadas())
        ventana.destroy()
        self.assertFalse(set(ids) & self._programadas())
        self.root.update()
        self.assertEqual(hechas, [])

    def test_las_de_otra_ventana_siguen(self):
        ventana = tk.Toplevel(self.root)
        otra = self.root.after(10000, lambda: None)
        ventana.after(10000, lambda: None)
        ventana.destroy()
        self.assertIn(otra, self._programadas())
        self.root.after_cancel(otra)

    def test_la_tarea_se_ejecuta_con_sus_argumentos_y_se_olvida(self):
        hechas = []
        self.root.after(1, hechas.append, "hecha")
        self.root.after_idle(hechas.append, "en reposo")
        for _ in range(50):
            self.root.update()
            if len(hechas) == 2:
                break
            self.root.after(5)
        self.assertEqual(sorted(hechas), ["en reposo", "hecha"])
        self.assertEqual(self.root.__dict__.get("_tareas_tk_pendientes"), set())

    def test_cancelar_a_mano_sigue_valiendo(self):
        hechas = []
        identificador = self.root.after(1, lambda: hechas.append(1))
        self.root.after_cancel(identificador)
        self.assertNotIn(identificador, self.root.__dict__.get("_tareas_tk_pendientes", set()))
        self.root.after(20)
        self.root.update()
        self.assertEqual(hechas, [])

    def test_after_sin_funcion_solo_espera(self):
        self.assertIsNone(self.root.after(1))

    def test_instalar_dos_veces_no_envuelve_dos_veces(self):
        from app.comun import tareas_tk
        antes = tk.Misc.after
        tareas_tk.instalar()
        self.assertIs(tk.Misc.after, antes)


if __name__ == "__main__":
    unittest.main()
