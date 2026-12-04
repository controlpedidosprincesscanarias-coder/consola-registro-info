# -*- coding: utf-8 -*-
"""(v10.4.48, petición de Víctor, 4 dic 2026, caso 10103365 de MILO: «¿podría indicar también el reg. info para poder
trabajar sobre él en SAP y quitar el bloqueo?») El RINFO exprés enseña, de los materiales dados de baja, su Registro
Info (copiable) y los hoteles bloqueados, con la guía de SAP para quitar la marca de borrado.

Datos inventados. Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as dt
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from app.comun import rinfo_expres as RX  # noqa: E402
from tests.test_plantilla_rinfo import crear_purchasing, h1, h3  # noqa: E402


def h2(reg, mat, centro, borrado=None):
    return {1: reg, 6: centro, 10: mat, 40: borrado}


def _purchasing(ruta):
    crear_purchasing(
        ruta,
        h1=[h1("5300011", "10103365", texto="QUESO DEMO"), h1("5300012", "10103366", borrado="X"),
            h1("5300013", "10103367")],
        h2=[h2("5300011", "10103365", "0910", borrado="X"), h2("5300011", "10103365", "0110", borrado="X"),
            h2("5300012", "10103366", "0110"), h2("5300013", "10103367", "0110"),
            h2("5300013", "10103367", "0210", borrado="X")],
        h3=[h3("5300013", "10103367", "0110", 2.0)])


class LeerBajas(unittest.TestCase):
    def test_registro_y_hoteles(self):
        with tempfile.TemporaryDirectory() as d:
            ruta = os.path.join(d, "Purchasing Info Records.xlsx")
            _purchasing(ruta)
            r = RX.leer_bajas(ruta, ["10103365", "10103366", "10103367"])
        self.assertEqual(r["10103365"], {"registro": "5300011", "texto": "QUESO DEMO", "centros": ["0110", "0910"],
                                         "entero": False})
        self.assertEqual(r["10103366"]["registro"], "5300012")     # el Registro Info entero marcado (H1 AJ)
        self.assertTrue(r["10103366"]["entero"])
        self.assertEqual(r["10103366"]["centros"], ["0110"])
        self.assertNotIn("10103367", r)                             # tiene un hotel activo


try:
    from app.principal.accion_rinfo_expres import AccionRinfoExpres
    HAY_TK = True
except ImportError:
    HAY_TK = False


@unittest.skipUnless(HAY_TK, "app.principal necesita tkinter")
class Buscar(unittest.TestCase):
    def test_los_dos_tipos_de_baja_salen_con_su_registro(self):
        with tempfile.TemporaryDirectory() as d:
            tarifas = os.path.join(d, "TARIFAS")
            os.makedirs(tarifas)
            _purchasing(os.path.join(tarifas, "Purchasing Info Records.xlsx"))
            app = object.__new__(AccionRinfoExpres)
            app._rx_carpeta = d
            r = app._rx_buscar(["10103365", "10103366", "10103367"])
        self.assertEqual(r["de_baja"], ["10103365", "10103366"])   # antes el de H1 AJ no salía en ningún sitio
        self.assertEqual(r["bajas"]["10103365"]["registro"], "5300011")
        self.assertEqual(list(r["detalle"]), ["10103367"])


try:
    import tkinter as tk
    _r = tk.Tk()
    _r.destroy()
    HAY_PANTALLA = True
except Exception:
    HAY_PANTALLA = False


@unittest.skipUnless(HAY_PANTALLA, "necesita tkinter y pantalla")
class Ventana(unittest.TestCase):
    def test_registro_copiable_y_boton_de_la_guia(self):
        from app.ui.ventana_rinfo_expres import VentanaRinfoExpres
        root = tk.Tk()
        root.withdraw()
        try:
            pedidos = []
            v = VentanaRinfoExpres(root, lambda c: {}, lambda p: None, hoy=dt.date(2026, 12, 4),
                                   reactivar=lambda parent, b, prov: pedidos.append((b, prov)))
            bajas = {"10103365": {"registro": "5300011", "texto": "QUESO DEMO", "centros": ["0110", "0910"],
                                  "entero": False}}
            v.mostrar({"purchasing": ("r", "Purchasing Info Records (2).xlsx", None), "proveedor": "1000555",
                       "nombre": "MILO DEMO SL", "detalle": {}, "sin_registro": [], "de_baja": ["10103365"],
                       "bajas": bajas})
            v.update()
            ent = v._ent_registros["10103365"]
            self.assertEqual(ent.get(), "5300011")
            self.assertEqual(str(ent.cget("state")), "readonly")
            textos = " ".join(w.cget("text") for w in ent.master.winfo_children() if isinstance(w, tk.Label))
            self.assertIn("hoteles GY FV", textos)
            v._btn_reactivar.invoke()
            self.assertEqual(pedidos, [(bajas, ("1000555", "MILO DEMO SL"))])
        finally:
            root.destroy()

    def tearDown(self):
        # (v10.4.48, compilación en Windows) Lo que quede de Tk se libera aquí, en el hilo principal: si lo libera más
        # tarde otro hilo, Windows corta la batería con «Tcl_AsyncDelete: async handler deleted by the wrong thread».
        import gc
        gc.collect()


@unittest.skipUnless(HAY_PANTALLA, "necesita tkinter y pantalla")
class AvisoConPurchasing(unittest.TestCase):
    """(v10.4.50, caso real: 10100154 dado de baja en sus 10 hoteles y 10104167 sin Registro Info) Hay Purchasing:
    el aviso no dice «No se encontró Purchasing», sino que el nuevo no tiene Registro Info y el otro ya está de baja."""

    def tearDown(self):
        import gc
        gc.collect()

    def test_aviso_claro_y_hoteles_sin_cortar(self):
        from app.ui.ventana_rinfo_expres import VentanaRinfoExpres
        root = tk.Tk()
        root.withdraw()
        try:
            v = VentanaRinfoExpres(root, lambda c: {}, lambda p: None, hoy=dt.date(2026, 12, 4))
            todos = ["0110", "0120", "0210", "0310", "0410", "0510", "0610", "0710", "0810", "0910"]
            v.mostrar({"purchasing": ("r", "Purchasing Info Records (2).xlsx", None), "proveedor": "1000777",
                       "nombre": "LACTEOS DEMO SL", "detalle": {}, "sin_registro": ["10104167"],
                       "de_baja": ["10100154"], "bajas": {"10100154": {"registro": "5300006229", "texto": "QUESO",
                                                                         "centros": todos, "entero": False}},
                       "cero": {"detalle": {}}, "motivo_sin_cero": ""})
            v.update()
            textos = [w.cget("text") for w in v._frm_aviso.winfo_children()[0].winfo_children()
                      if isinstance(w, tk.Label)]
            self.assertTrue(textos[0].startswith("⚠  Sin Registro Info en el Purchasing: 10104167"), textos)
            self.assertIn("10100154 ya está dado de baja en SAP en todos sus hoteles", textos[1])
            fila = v._ent_registros["10100154"].master
            self.assertIn("en sus 10 hoteles", [w.cget("text") for w in fila.winfo_children()
                                                if isinstance(w, tk.Label)])
        finally:
            root.destroy()
