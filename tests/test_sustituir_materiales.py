# -*- coding: utf-8 -*-
"""«Sustituir materiales» del RINFO exprés (v10.4.46, petición de Víctor, 4 dic 2026: «la idea son 4 materiales,
2 nuevos y 2 a retirar, se sustituyen entre sí»): en UN SOLO RINFO los que tienen Registro Info salen (baja desde el
día del cambio) y los que no lo tienen entran (alta con su precio desde ese día).

Datos inventados. Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as dt
import os
import shutil
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl  # noqa: E402

from app.comun import rinfo_expres as RX  # noqa: E402
from tests.test_plantilla_rinfo import crear_purchasing, h1, h3  # noqa: E402

try:
    from tests.test_crear_registro_info import _CRI, _parchear_rinfo
    from app.rinfo.generador_existente import GeneradorDesdeExistente
    HAY_TK = _CRI is not None
except ImportError:
    HAY_TK = False

D = dt.date


def h2(reg, mat, centro, borrado=None):
    return {1: reg, 6: centro, 10: mat, 40: borrado}


class Logica(unittest.TestCase):
    def test_hoteles_de_los_que_salen_en_orden(self):
        det = {"1": {"centros": ["0910", "0110"]}, "2": {"centros": ["0610"]}}
        self.assertEqual(RX.centros_de_los_que_salen(det), ["0110", "0610", "0910"])

    def test_fin_propuesto(self):
        det = {"1": {"periodos": {"0110": [{"inicio": D(2026, 1, 1), "fin": D(2027, 3, 31), "precio": 7.5}]}}}
        self.assertEqual(RX.fin_propuesto_sustitucion(det, D(2026, 12, 4)), D(2027, 3, 31))
        self.assertEqual(RX.fin_propuesto_sustitucion({"1": {"periodos": {}}}, D(2026, 12, 4)), D(2026, 12, 31))

    def test_validar(self):
        hoy = D(2026, 12, 4)
        self.assertEqual(RX.validar_sustitucion(hoy, D(2026, 12, 31), {"1": 2.5}, ["0110"], hoy), ([], []))
        err, _ = RX.validar_sustitucion(hoy, D(2026, 12, 31), {"1": None}, ["0110"], hoy)
        self.assertIn("Falta el precio", err[0])
        err, _ = RX.validar_sustitucion(hoy, D(2026, 12, 31), {"1": 0.0}, ["0110"], hoy)
        self.assertIn("mayor que 0", err[0])
        err, _ = RX.validar_sustitucion(hoy, D(2026, 12, 1), {"1": 1.0}, [], hoy)
        self.assertEqual(len(err), 2)
        _e, avisos = RX.validar_sustitucion(D(2026, 7, 1), D(2026, 12, 31), {"1": 1.0}, ["0110"], hoy)
        self.assertTrue(avisos)

    def test_nombre_sin_pisar(self):
        hoy = D(2026, 12, 4)
        self.assertEqual(RX.nombre_mini_sustitucion("T", "AHUMADOS DEMO SA", hoy, existe=lambda r: False),
                         "SUSTITUCION AHUMADOS DEMO SA [04-12-2026].xlsx")
        ya = {os.path.join("T", "RINFO SUSTITUCION AHUMADOS DEMO SA [04-12-2026].xlsx")}
        self.assertEqual(RX.nombre_mini_sustitucion("T", "AHUMADOS DEMO SA", hoy, existe=lambda r: r in ya),
                         "SUSTITUCION AHUMADOS DEMO SA (2) [04-12-2026].xlsx")


@unittest.skipUnless(HAY_TK, "app.rinfo necesita tkinter")
class DePuntaAPunta(unittest.TestCase):
    """El RINFO completo de verdad (GeneradorDesdeExistente._ejecutar) con un Purchasing de 3 materiales, de los que
    salen 2 (el tercero no entra en el archivo), y una TARIFA mínima con los 2 que entran."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.tarifas = os.path.join(self.tmp, "TARIFAS")
        recursos = os.path.join(self.tmp, "RECURSOS")
        os.makedirs(self.tarifas)
        os.makedirs(recursos)
        self.pur = os.path.join(self.tarifas, "Purchasing Info Records.xlsx")
        centros = ("0110", "0910")
        crear_purchasing(
            self.pur,
            h1=[h1("5300001", "10101092", nombre="AHUMADOS DEMO SA", tel="928000000"),
                h1("5300002", "10101636", nombre="AHUMADOS DEMO SA"),
                h1("5300003", "10200000", nombre="AHUMADOS DEMO SA")],
            h2=[h2(r, m, c) for r, m in (("5300001", "10101092"), ("5300002", "10101636"), ("5300003", "10200000"))
                for c in centros],
            h3=[h3(r, m, c, 7.5, "01.01.2026", "31.03.2027")
                for r, m in (("5300001", "10101092"), ("5300002", "10101636"), ("5300003", "10200000"))
                for c in centros])
        from tests.test_catalogo_local import crear_catalogo
        crear_catalogo(os.path.join(recursos, "catalogo-dali-completo.xlsx"), [
            {"clave": 30001, "descripcion": "CAVIAR NUEVO ROJO", "cod_sap": "10104164", "desc_sap": "CAVIAR NUEVO ROJO",
             "unidad_sap": "KG", "ind_imp": "AB", "grp_compras": "500", "proveedor": "AHUMADOS DEMO SA"},
            {"clave": 30002, "descripcion": "CAVIAR NUEVO NEGRO", "cod_sap": "10104166",
             "desc_sap": "CAVIAR NUEVO NEGRO", "unidad_sap": "KG", "ind_imp": "AB", "grp_compras": "500",
             "proveedor": "AHUMADOS DEMO SA"}])
        self.mini = os.path.join(self.tmp, "SUSTITUCION AHUMADOS DEMO SA [04-12-2026].xlsx")
        RX.escribir_mini_tarifa(self.mini, "AHUMADOS DEMO SA",
                                [("10104164", 30001, "R-1", "CAVIAR NUEVO ROJO", "KG", 8.25),
                                 ("10104166", 30002, "N-1", "CAVIAR NUEVO NEGRO", "KG", 9.10)],
                                D(2026, 12, 15), D(2027, 3, 31))

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_un_solo_rinfo_con_bajas_y_altas(self):
        class _Hilo:
            def __init__(self, target=None, **_k):
                self.target = target

            def start(self):
                self.target()

        class _Barra:
            def __getattr__(self, _n):
                return lambda *a, **k: None

        class _App:
            _barra = _Barra()

            def after(self, _ms, fn=None):
                return None

            def winfo_exists(self):
                return True

            def _root(self):
                return self

        logs, terminado, ventana = [], [], []
        with _parchear_rinfo("_log", lambda _p, m, n="INFO": logs.append((n, m))), \
                _parchear_rinfo("_safe_after", lambda w, fn, ms=0: None), \
                _parchear_rinfo("_ventana_sin_tarifa", lambda *a: ventana.append(a) or []), \
                mock.patch("threading.Thread", _Hilo):
            app = _App()
            GeneradorDesdeExistente(
                app, self.mini, os.path.basename(self.mini), "AHUMADOS DEMO SA", "1000123",
                {"ruta": self.pur, "archivo": "Purchasing Info Records.xlsx"}, self.tarifas, app_root=app,
                telefono_proveedor="928000000", fecha_inicio="15.12.2026", fecha_fin="31.03.2027",
                centros_activos=[("0110", "GUAYARMINA"), ("0910", "FUERTEVENTURA")],
                materiales_purchasing=["10101092", "10101636"], bajas_decididas=["10101092", "10101636"],
                al_terminar=terminado.append)
        errores = [m for n, m in logs if n == "ERROR"]
        self.assertEqual(errores, [])
        self.assertEqual(ventana, [], "la baja ya está decidida: sin ventana «sin tarifa»")
        destino = os.path.join(self.tarifas, "RINFO SUSTITUCION AHUMADOS DEMO SA "
                                             f"[{dt.date.today():%d-%m-%Y}].xlsx")
        self.assertEqual(terminado, [destino])
        wb = openpyxl.load_workbook(destino, read_only=True)
        try:
            def filas(hoja):
                return [f for f in wb[hoja].iter_rows(min_row=2, values_only=True) if f and any(f)]
            h1f = {str(f[4]): f for f in filas(RX.HOJA_1)}
            # Los 2 que salen y los 2 que entran; el tercero del Purchasing no está
            self.assertEqual(set(h1f), {"10101092", "10101636", "10104164", "10104166"})
            self.assertEqual(h1f["10101092"][35], "X")            # baja (todos sus hoteles: H1 AJ)
            self.assertEqual(h1f["10101636"][35], "X")
            self.assertEqual(h1f["10104164"][36], "X")            # nuevos: AK = X
            self.assertEqual(h1f["10104166"][36], "X")
            h3f = filas(RX.HOJA_3)
            salen = sorted((str(f[5]), str(f[4]), f[9], f[24]) for f in h3f if str(f[5]) in ("10101092", "10101636"))
            self.assertEqual(salen, [(m, c, "14.12.2026", "X") for m in ("10101092", "10101636")
                                     for c in ("0110", "0910")])   # cerrados la víspera y marcados para borrar
            entran = sorted((str(f[5]), str(f[4]), f[8], f[9], f[14]) for f in h3f
                            if str(f[5]) in ("10104164", "10104166"))
            self.assertEqual(entran, [("10104164", "0110", "15.12.2026", "31.03.2027", 8.25),
                                      ("10104164", "0910", "15.12.2026", "31.03.2027", 8.25),
                                      ("10104166", "0110", "15.12.2026", "31.03.2027", 9.10),
                                      ("10104166", "0910", "15.12.2026", "31.03.2027", 9.10)])
            self.assertEqual(filas(RX.HOJA_4), [])
        finally:
            wb.close()
        # El Purchasing no se toca
        self.assertEqual(len(list(openpyxl.load_workbook(self.pur)[RX.HOJA_1].iter_rows(min_row=2))), 3)


try:
    import tkinter as tk
    _r = tk.Tk()
    _r.destroy()
    HAY_PANTALLA = True
except Exception:
    HAY_PANTALLA = False


@unittest.skipUnless(HAY_PANTALLA, "necesita tkinter y pantalla")
class Ventanas(unittest.TestCase):
    """La caja «¿Se sustituyen entre sí?» del exprés y la ventana «Sustituir materiales»."""

    def setUp(self):
        from app.ui.ventana_rinfo_expres import VentanaRinfoExpres
        self.root = tk.Tk()
        self.root.withdraw()
        self.pedidos = []
        self.v = VentanaRinfoExpres(self.root, lambda c: {}, self.pedidos.append, hoy=D(2026, 12, 4))
        periodos = {c: [{"id": 2, "inicio": D(2026, 1, 1), "fin": D(2027, 3, 31), "precio": 7.5, "por": 1.0}]
                    for c in ("0110", "0910")}
        salen = {m: {"texto": f"SALE {m}", "um": "KG", "centros": ["0110", "0910"], "periodos": periodos,
                     "escalas": False, "telefono": "928000000"} for m in ("10101092", "10101636")}
        entran = {m: {"texto": f"ENTRA {m}", "um": "KG", "precio_ref": None, "centros": [], "periodos": {},
                      "dali": "30001", "cod_prov": ""} for m in ("10104164", "10104166")}
        self.datos = {"purchasing": ("ruta", "Purchasing Info Records (1).xlsx", None), "proveedor": "1000123",
                      "nombre": "AHUMADOS DEMO SA", "detalle": salen, "sin_registro": list(entran),
                      "sustituir": {"salen": salen, "entran": entran, "telefono": "928000000"},
                      "motivo_sin_sustituir": ""}

    def tearDown(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass
        del self.v, self.root          # (v10.4.48) sin Tk vivo para otro hilo («Tcl_AsyncDelete» en Windows)
        import gc
        gc.collect()

    def test_sustituir_pide_precios_y_genera_un_solo_rinfo(self):
        self.v.mostrar(self.datos)
        self.v.update()
        self.assertEqual(str(self.v._btn_sustituir["state"]), "normal")
        s = self.v._abrir_sustituir()
        s.update()
        self.assertEqual(str(s._btn_generar["state"]), "disabled")      # faltan los precios de los que entran
        self.assertEqual(s._var_fin.get(), "31/03/2027")                 # fin del periodo de los que salen
        s._precio["10104164"].set("8,25")
        s._precio["10104166"].set("9,10")
        s._var_ini.set("15/12/2026")
        s._hotel["0410"].set(False)
        s.update()
        self.assertEqual(str(s._btn_generar["state"]), "normal")
        s._pulsar_generar()
        self.assertEqual(len(self.pedidos), 1)
        pet = self.pedidos[0]
        self.assertEqual(pet["modo"], "sustituir")
        self.assertEqual(pet["inicio"], D(2026, 12, 15))
        self.assertEqual(pet["precios"], {"10104164": 8.25, "10104166": 9.10})
        self.assertEqual(pet["centros"], ["0110", "0910"])               # los de los que salen
        self.assertEqual(pet["telefono"], "928000000")
        self.assertFalse(self.v.winfo_exists())                          # el exprés se cierra

    def test_sin_poder_sustituir_dice_por_que(self):
        datos = dict(self.datos, sustituir=None, motivo_sin_sustituir="Los que entran tienen otro proveedor.")
        self.v.mostrar(datos)
        self.v.update()
        self.assertEqual(str(self.v._btn_sustituir["state"]), "disabled")
        textos = [w.cget("text") for w in self.v._frm_aviso.winfo_children()[0].winfo_children()
                  if isinstance(w, tk.Label)]
        self.assertIn("Los que entran tienen otro proveedor.", textos)


@unittest.skipUnless(HAY_TK, "app.principal necesita tkinter")
class Busqueda(unittest.TestCase):
    """_rx_datos_sustituir: los que entran tienen que poder darse de alta y ser del mismo proveedor."""

    def _accion(self, cero):
        from app.principal.accion_rinfo_expres import AccionRinfoExpres
        a = object.__new__(AccionRinfoExpres)
        a._rx_datos_desde_cero = lambda carpeta, codigos: cero
        return a

    def test_mismo_proveedor(self):
        cero = {"cero": {"detalle": {"10104164": {}}, "proveedor_dali": "AHUMADOS DEMO SA", "telefono": "922"}}
        r = self._accion(cero)._rx_datos_sustituir("C", {"nombre": "AHUMADOS DEMO SA",
                                                        "detalle": {"10101092": {"telefono": "928"}}}, ["10104164"])
        self.assertEqual(r["sustituir"]["entran"], {"10104164": {}})
        self.assertEqual(r["sustituir"]["telefono"], "928")             # el del Purchasing

    def test_otro_proveedor_no(self):
        cero = {"cero": {"detalle": {"10104164": {}}, "proveedor_dali": "OTRO PROVEEDOR SL"}}
        r = self._accion(cero)._rx_datos_sustituir("C", {"nombre": "AHUMADOS DEMO SA", "detalle": {}}, ["10104164"])
        self.assertIsNone(r["sustituir"])
        self.assertIn("otro proveedor", r["motivo_sin_sustituir"])

    def test_sin_codigo_en_el_catalogo_dice_el_motivo(self):
        r = self._accion({"cero": None, "motivo_sin_cero": "asígnalo con la Acción 5"})._rx_datos_sustituir(
            "C", {"nombre": "X", "detalle": {}}, ["1"])
        self.assertEqual(r, {"sustituir": None, "motivo_sin_sustituir": "asígnalo con la Acción 5"})
