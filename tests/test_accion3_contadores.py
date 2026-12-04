# -*- coding: utf-8 -*-
"""(v10.4.46, petición de Víctor, 4 dic 2026) «La Acción 3 debería estar sombreada mientras no existan tarifas a
tratar; junto a la misma línea, marcar en dos colores la cantidad de tarifas a generar y el total de tarifas
incompletas, similar a la Acción 4 (ese número debería coincidir con el de la Acción 3 y mismo color)».

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import gc
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from app.comun import incompletos  # noqa: E402
from app.comun.tarifa_constants import C_N_INCOMPLETAS, C_N_POR_GENERAR, C_N_TARIFA_XLS  # noqa: E402


class _Var:
    def __init__(self, v):
        self.v = v

    def get(self):
        return self.v


class Contar(unittest.TestCase):
    def test_por_renombrar_sin_tarifa_xls(self):
        with tempfile.TemporaryDirectory() as d:
            for n in ("TARIFA.xls", "BIMBO DEMO.xls", "CAVAS DEMO.XLS", "~$abierto.xls"):
                open(os.path.join(d, n), "w").close()
            self.assertEqual(incompletos.contar_por_renombrar(d), 2)

    def test_por_generar_son_los_xls(self):
        with tempfile.TemporaryDirectory() as d:
            for n in ("TARIFA.xls", "MEDIA DEMO.XLS", "~$abierto.xls", "A [INCOMPLETO] [01-12-2026].xlsx",
                      "Purchasing Info Records.xlsx"):
                open(os.path.join(d, n), "w").close()
            self.assertEqual(incompletos.contar_por_generar(d), 2)
        self.assertEqual(incompletos.contar_por_generar("/no/existe"), 0)


class Botones(unittest.TestCase):
    def setUp(self):
        try:
            import tkinter as tk
            self.root = tk.Tk()
        except Exception:  # noqa: BLE001
            self.skipTest("sin pantalla")
        import tkinter as tk
        from app.principal.interfaz import InterfazApp
        self.tmp = tempfile.TemporaryDirectory()
        os.makedirs(os.path.join(self.tmp.name, "TARIFAS"))
        app = self.app = object.__new__(InterfazApp)
        app._carpeta_proyecto = _Var(self.tmp.name)
        app._procesar = lambda: None
        app._crear_registro_sap = lambda: None
        app._btn_procesar = app._boton_accion(self.root, "3", "Generar TARIFA final", "⚙️", app._procesar)
        app._btn_procesar.pack()
        app._btn_incompletos = app._boton_accion(self.root, "4", "Actualizar manualmente", "💾",
                                                 app._crear_registro_sap, state="disabled")
        app._btn_incompletos.pack()
        app._lbl_por_renombrar = tk.Label(self.root, bg=C_N_POR_GENERAR)   # (v10.4.52) en «Estado de TARIFA.xls»
        app._lbl_n_tarifa_xls = tk.Label(app._btn_procesar, bg=C_N_TARIFA_XLS)
        app._lbl_n_incompletos = tk.Label(app._btn_incompletos, bg=C_N_INCOMPLETAS)

    def tearDown(self):
        # (v10.4.48, compilación en Windows) Nada de Tk vivo en la prueba: si se libera más tarde desde otro hilo,
        # Windows corta la batería con «Tcl_AsyncDelete: async handler deleted by the wrong thread».
        self.root.destroy()
        del self.app, self.root
        gc.collect()
        self.tmp.cleanup()

    def _crear(self, nombre):
        open(os.path.join(self.tmp.name, "TARIFAS", nombre), "w").close()

    def _visibles(self):
        """Los números que se ven, de izquierda a derecha. Por el orden de colocación (side="right": el primero que se
        coloca queda a la derecha), no por la posición en pantalla, que sin ventana visible (Windows en GitHub) es 0."""
        lbls = [w for w in self.app._btn_procesar.pack_slaves()
                if w is self.app._lbl_n_tarifa_xls]
        return [(w.cget("text"), w.cget("bg").upper()) for w in reversed(lbls)]

    def test_sin_tarifas_sombreada_y_sin_numeros(self):
        self.app._refrescar_btn_incompletos()
        self.assertFalse(self.app._btn_procesar._enabled)
        self.assertEqual(self._visibles(), [])

    def test_verde_solo_con_tarifa_xls(self):
        """(v10.4.56, petición de Víctor) En el botón 3 solo «1» en verde cuando está TARIFA.xls; las [INCOMPLETO], en
        rojo solo en el botón 4; los .xls por renombrar, en azul en «Estado de TARIFA.xls»."""
        self._crear("TARIFA.xls")
        self._crear("OTRO DEMO.xls")
        self._crear("A [INCOMPLETO] [01-12-2026].xlsx")
        self.app._refrescar_btn_incompletos()
        self.assertTrue(self.app._btn_procesar._enabled)
        self.assertEqual(self._visibles(), [("1", C_N_TARIFA_XLS.upper())])
        self.assertEqual(self.app._lbl_n_incompletos.cget("text"), "1")
        self.assertEqual(self.app._lbl_por_renombrar.cget("text"), "1 por renombrar")
        self.assertTrue(self.app._lbl_por_renombrar.winfo_manager())

    def test_solo_xls_por_renombrar_sombreada_y_sin_numero(self):
        """(v10.4.56) Los .xls por renombrar no encienden la Acción 3: se renombran desde «Estado de TARIFA.xls»."""
        self._crear("OTRO DEMO.xls")
        self.app._refrescar_btn_incompletos()
        self.assertFalse(self.app._btn_procesar._enabled)
        self.assertEqual(self._visibles(), [])
        self.assertEqual(self.app._lbl_por_renombrar.cget("text"), "1 por renombrar")

    def test_solo_incompletas_la_enciende_sin_numero_verde(self):
        self._crear("A [INCOMPLETO] [01-12-2026].xlsx")
        self.app._refrescar_btn_incompletos()
        self.assertTrue(self.app._btn_procesar._enabled)
        self.assertEqual(self._visibles(), [])

    def test_mientras_se_genera_se_apaga_y_luego_vuelve(self):
        self._crear("TARIFA.xls")
        self.app._habilitar_btn_procesar(False)
        self.assertFalse(self.app._btn_procesar._enabled)
        self.app._habilitar_btn_procesar(True)
        self.assertTrue(self.app._btn_procesar._enabled)
        os.remove(os.path.join(self.tmp.name, "TARIFAS", "TARIFA.xls"))      # la TARIFA ya se generó
        self.app._refrescar_btn_procesar()
        self.assertFalse(self.app._btn_procesar._enabled)
        self.assertEqual(self._visibles(), [])
        self.assertFalse(self.app._lbl_por_renombrar.winfo_manager())


class SinVentanaDeRenombrar(unittest.TestCase):
    def test_la_accion_3_no_abre_la_ventana_de_renombrar(self):
        """(v10.4.56, petición de Víctor) La Acción 3 no abre la ventana para renombrar .xls: eso solo desde «Estado de
        TARIFA.xls» (Buscar o «N por renombrar»)."""
        import inspect
        try:
            from app.principal.accion_tarifa import AccionesTarifa
        except ImportError:
            self.skipTest("sin tkinter")
        fuente = inspect.getsource(AccionesTarifa._procesar)
        self.assertNotIn("VentanaSeleccionXLS", fuente)
