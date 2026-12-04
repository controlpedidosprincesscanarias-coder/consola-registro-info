# -*- coding: utf-8 -*-
"""(v10.4.54, petición de Víctor, 4 dic 2026, caso BIMBO DONUTS CANARIAS SLU: 4 coincidencias en Proveedores.xlsx,
una al 100 %) «¿No debería coger directamente el 100 % y omitir el resto? ¿Por qué no funciona cuando pulso el primero?
Se queda parado.» Una sola coincidencia exacta se elige sin preguntar, y un segundo «Crear Registro Info» no abre otra
ventana (se quedaba con el control y la del proveedor dejaba de responder).

Datos inventados. Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

try:
    import tkinter as tk
    from app.rinfo import crear_registro_info as cri
    _r = tk.Tk()
    _r.destroy()
    HAY = True
except Exception:  # noqa: BLE001
    HAY = False


@unittest.skipUnless(HAY, "necesita tkinter y pantalla")
class ProveedorExacto(unittest.TestCase):
    def _procesar(self, candidatos):
        v = object.__new__(cri.VentanaSeleccionTarifa)
        logs, abiertas, preguntas = [], [], []
        v._parent = object()
        v._carpeta_tarifas = os.path.join(tempfile.gettempdir(), "TARIFAS")
        v.withdraw = lambda: None
        v._dialogo_seleccion_proveedor = lambda nombre, cand: preguntas.append(cand) or (None, None)
        with mock.patch.object(cri, "_leer_proveedor_tarifa", lambda r: "BIMBO DEMO SLU"), \
                mock.patch.object(cri, "_buscar_proveedor_en_xlsx", lambda n, r: candidatos), \
                mock.patch.object(cri, "_buscar_purchasing_compatible", lambda n, c: None), \
                mock.patch.object(cri.os.path, "isfile", lambda r: True), \
                mock.patch.object(cri, "_log", lambda p, m, n="INFO": logs.append(m)), \
                mock.patch.object(cri, "VentanaOpcionesSinPurchasing",
                                  lambda *a, **k: abiertas.append(a)):
            v._procesar_tarifa("t.xlsx", "BIMBO DEMO SLU [04-12-2026].xlsx")
        return abiertas[0], preguntas, logs

    def test_una_al_100_se_elige_sin_preguntar(self):
        args, preguntas, logs = self._procesar([(100, "BIMBO DEMO SLU", "1002307"),
                                                (95, "FT DEL - BIMBO DEMO", "1002304"),
                                                (95, "GC DEL - BIMBO DEMO", "1002305")])
        self.assertEqual(preguntas, [])
        self.assertEqual(args[4:6], ("BIMBO DEMO SLU", "1002307"))       # nombre y código SAP
        self.assertTrue(any("coincidencia exacta (100 %)" in m for m in logs))

    def test_dos_al_100_se_pregunta(self):
        _args, preguntas, _logs = self._procesar([(100, "BIMBO DEMO SLU", "1"), (100, "BIMBO DEMO SLU", "2")])
        self.assertEqual(len(preguntas), 1)

    def test_ninguna_al_100_se_pregunta(self):
        _args, preguntas, _logs = self._procesar([(95, "A DEMO", "1"), (92, "B DEMO", "2")])
        self.assertEqual(len(preguntas), 1)


@unittest.skipUnless(HAY, "necesita tkinter y pantalla")
class SinDobleVentana(unittest.TestCase):
    def tearDown(self):
        import gc
        gc.collect()        # sin Tk vivo para otro hilo («Tcl_AsyncDelete» en Windows)

    def test_segundo_crear_registro_info_trae_delante_el_abierto(self):
        root = tk.Tk()
        try:
            root._ventana_crear_registro_info = abierta = tk.Toplevel(root)
            dlg = tk.Toplevel(abierta)                                   # «Seleccionar proveedor SAP»
            root.update()
            creadas = []
            with mock.patch.object(cri, "_listar_tarifas_validas", lambda c: [{"x": 1}]), \
                    mock.patch.object(cri.os.path, "isdir", lambda c: True), \
                    mock.patch.object(cri, "_log", lambda *a, **k: None), \
                    mock.patch.object(cri, "VentanaSeleccionTarifa", lambda *a, **k: creadas.append(a)):
                cri.iniciar_crear_registro_info(root, "C:/PROYECTO")
            self.assertEqual(creadas, [], "no se abre otra")
            self.assertTrue(cri._se_ve(abierta))
            dlg.destroy()
            abierta.withdraw()                                           # el flujo siguió en otras ventanas
            root.update()
            self.assertFalse(cri._se_ve(abierta))
        finally:
            root.destroy()


@unittest.skipUnless(HAY, "necesita tkinter y pantalla")
class DialogoResponde(unittest.TestCase):
    def tearDown(self):
        import gc
        gc.collect()

    def test_pulsar_el_primero_lo_elige(self):
        root = tk.Tk()
        try:
            top = tk.Toplevel(root)
            root.update()

            def pulsar():
                dlg = [w for w in top.winfo_children() if isinstance(w, tk.Toplevel)][0]
                self.assertEqual(dlg.grab_current(), dlg)                  # tiene el control
                botones = [w for w in dlg.winfo_children()[1].winfo_children() if isinstance(w, tk.Button)]
                botones[0].invoke()
            root.after(300, pulsar)
            r = cri.VentanaSeleccionTarifa._dialogo_seleccion_proveedor(
                top, "BIMBO DEMO SLU", [(95, "FT DEL - BIMBO DEMO", "1002304"), (95, "GC DEL - BIMBO DEMO", "1002305")])
            self.assertEqual(r, ("FT DEL - BIMBO DEMO", "1002304"))
        finally:
            root.destroy()
