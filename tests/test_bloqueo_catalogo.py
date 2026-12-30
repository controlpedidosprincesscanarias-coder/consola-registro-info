# -*- coding: utf-8 -*-
"""(2 dic 2026, petición de Víctor) Dos Consolas en PCs distintos con la misma carpeta del proyecto no escriben a la vez
el catálogo (marca en RECURSOS), y el botón 4 dice cuántas tarifas [INCOMPLETO] hay.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as dt
import json
import os
import sys
import tempfile
import gc
import threading
import time
import unittest

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)
from app.comun import bloqueo_catalogo as BC  # noqa: E402
from app.comun import incompletos  # noqa: E402


class Marca(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = self.tmp.name
        self.avisos = []

    def tearDown(self):
        self.tmp.cleanup()

    def _bloqueo(self, usuario, equipo, **kw):
        return BC.BloqueoCatalogo(lambda: self.d, lambda: usuario,
                                  lambda t, n="INFO": self.avisos.append((n, t)), equipo=equipo, espera_s=0.05, **kw)

    def test_deja_la_marca_y_la_quita(self):
        b = self._bloqueo("Ana", "PC-1")
        with b:
            info = BC.leer(self.d)
            self.assertEqual((info["usuario"], info["equipo"]), ("Ana", "PC-1"))
        self.assertIsNone(BC.leer(self.d))

    def test_otro_pc_espera_a_que_termine(self):
        a, b = self._bloqueo("Ana", "PC-1"), self._bloqueo("Víctor", "PC-2")
        a.acquire()
        self.assertFalse(b.acquire(blocking=False))          # ocupado por el otro PC
        hecho = []
        t = threading.Thread(target=lambda: (b.acquire(), hecho.append(BC.leer(self.d)["equipo"]), b.release()))
        t.start()
        time.sleep(0.2)
        self.assertEqual(hecho, [])                           # sigue esperando
        self.assertTrue(any("Ana (PC-1)" in t_ for _n, t_ in self.avisos))
        a.release()
        t.join(2)
        self.assertEqual(hecho, ["PC-2"])
        self.assertIsNone(BC.leer(self.d))

    def test_marca_abandonada_se_toma(self):
        viejo = (dt.datetime.now() - dt.timedelta(minutes=BC.CADUCA_MIN + 5)).isoformat(timespec="seconds")
        with open(os.path.join(self.d, BC.ARCHIVO), "w", encoding="utf-8") as f:
            json.dump({"usuario": "Ana", "equipo": "PC-1", "desde": viejo, "latido": viejo, "token": "x"}, f)
        b = self._bloqueo("Víctor", "PC-2")
        self.assertTrue(b.acquire(blocking=False))
        self.assertEqual(BC.leer(self.d)["equipo"], "PC-2")
        self.assertTrue(any(n == "WARN" and "se toma" in t for n, t in self.avisos))
        b.release()

    def test_no_borra_la_marca_de_otro(self):
        b = self._bloqueo("Víctor", "PC-2")
        b.acquire()
        with open(os.path.join(self.d, BC.ARCHIVO), "w", encoding="utf-8") as f:   # otro la tomó entretanto
            json.dump({"usuario": "Ana", "equipo": "PC-1", "desde": "", "latido": "", "token": "otro"}, f)
        b.release()
        self.assertEqual(BC.leer(self.d)["token"], "otro")

    def test_sin_carpeta_solo_bloqueo_local(self):
        b = BC.BloqueoCatalogo(lambda: "", equipo="PC-1")
        with b:
            self.assertTrue(b.locked())
        self.assertFalse(b.locked())

    def test_la_consola_usa_el_bloqueo_compartido(self):
        with open(os.path.join(RAIZ, "tarifa_app.py"), encoding="utf-8") as f:
            self.assertIn("self._catalogo_lock = BloqueoCatalogo(", f.read())


class ContadorIncompletos(unittest.TestCase):
    def test_contar(self):
        with tempfile.TemporaryDirectory() as d:
            for n in ("A [INCOMPLETO] [01-12-2026].xlsx", "INC B [INCOMPLETO] [01-12-2026].xlsx",
                      "C [01-12-2026].xlsx", "RINFO D [INCOMPLETO] [01-12-2026].xlsx"):
                open(os.path.join(d, n), "w").close()
            self.assertEqual(incompletos.contar(d), 2)
        self.assertEqual(incompletos.contar("/no/existe"), 0)

    def test_el_boton_4_lleva_el_numero(self):
        try:
            import tkinter as tk
            r = tk.Tk()
        except Exception:  # noqa: BLE001
            self.skipTest("sin pantalla")
        app = None
        try:
            from app.principal.interfaz import InterfazApp
            app = object.__new__(InterfazApp)
            app._btn_incompletos = tk.Frame(r)
            app._btn_incompletos._label_w = tk.Label(app._btn_incompletos, text="Actualizar…")
            app._btn_incompletos._label_w.pack(side="left")
            app._lbl_n_incompletos = tk.Label(app._btn_incompletos, bg="#D32F2F")
            app._poner_contador_incompletos(3)
            self.assertEqual(app._lbl_n_incompletos.cget("text"), "3")
            self.assertTrue(app._lbl_n_incompletos.winfo_manager())
            app._poner_contador_incompletos(0)
            self.assertFalse(app._lbl_n_incompletos.winfo_manager())
        finally:
            r.destroy()
            # Que Python libere aquí, en el hilo principal, lo que queda de Tk: si lo hace más tarde dentro de un hilo
            # de otra prueba, el proceso entero se cae («Tcl_AsyncDelete: async handler deleted by the wrong thread»).
            app = r = None
            gc.collect()


if __name__ == "__main__":
    unittest.main()
