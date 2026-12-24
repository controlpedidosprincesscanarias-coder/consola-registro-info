# -*- coding: utf-8 -*-
"""Pruebas de los precios con fechas de validez (app/comun/precios_periodo.py): qué va al Excel y qué a la web, los
pendientes, el envío con una web falsa, la Acción 3, el final del RINFO y el RINFO exprés. Sin red y con datos inventados.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as dt
import io
import json
import os
import sys
import tempfile
import threading
import unittest
import urllib.error
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from app.comun import catalogo_local as C  # noqa: E402
from app.comun import precios_periodo as PP  # noqa: E402
from tests.test_catalogo_local import crear_catalogo  # noqa: E402

try:
    from app.principal.accion_rinfo_expres import AccionRinfoExpres
    from app.principal.accion_tarifa import AccionesTarifa
    from app.principal.catalogo_dali import CatalogoDali
    from tests import test_publicar_catalogo_web as TP
    from tests.test_catalogo_web import _Resp
    HAY_TK = TP.HAY_TK
except ImportError:
    HAY_TK = False

HOY = dt.date.today()
DIA = dt.timedelta(days=1)
AHORA = (HOY - 30 * DIA, HOY + 30 * DIA)
DESPUES = (HOY + 31 * DIA, HOY + 90 * DIA)
ANTES = (HOY - 90 * DIA, HOY - DIA)
PROV = "SUMINISTROS DEMO SL"


class TestLogica(unittest.TestCase):
    def test_fechas(self):
        self.assertEqual(PP.rango(("01.01.2027", "31.03.2027")), (dt.date(2027, 1, 1), dt.date(2027, 3, 31)))
        for mal in (None, (None, HOY), ("x", "31.03.2027"), (HOY, HOY - DIA)):
            self.assertIsNone(PP.rango(mal))
        self.assertEqual(PP.rango((HOY, dt.date(9999, 12, 31)))[1], PP.SIN_FIN)
        self.assertEqual([PP.vale_hoy(r) for r in (None, (HOY, HOY), AHORA, DESPUES, ANTES)],
                         [True, True, True, False, False])
        self.assertEqual(PP.texto_fechas((dt.date(2027, 1, 1), PP.SIN_FIN)), "desde el 01/01/2027")

    def test_fila(self):
        self.assertEqual(PP.fila("90001.0", PROV, 4.3512, (dt.date(2027, 1, 1), dt.date(2027, 3, 31)), archivo="T.xlsx"),
                         {"codigo_dali": 90001, "proveedor": PROV, "precio": 4.35, "desde": "2027-01-01",
                          "hasta": "2027-03-31", "tipo": "tarifa", "archivo": "T.xlsx"})
        for dali, precio in (("", 1), ("x", 1), (1, None), (1, -1), (1, float("nan"))):
            self.assertIsNone(PP.fila(dali, PROV, precio, AHORA))

    def test_pendientes(self):
        with tempfile.TemporaryDirectory() as d:
            a, b = PP.fila(1, PROV, 2, AHORA), PP.fila(1, PROV, 3, DESPUES)
            PP.anotar_pendientes(d, [a, None, b])
            nuevo = PP.fila(1, PROV, 2.5, AHORA)
            PP.anotar_pendientes(d, [nuevo])
            self.assertEqual(PP.leer_pendientes(d), [b, nuevo])
            PP.quitar_pendientes(d, [a, b])                # «a» cambió mientras se enviaba: su precio nuevo se queda
            self.assertEqual(PP.leer_pendientes(d), [nuevo])
            PP.quitar_pendientes(d, [nuevo])
            self.assertEqual(os.listdir(d), [])

    def test_envios_sin_mezclar_tarifas_y_en_lotes(self):
        filas = [PP.fila(i, PROV, 1, AHORA, archivo="A" if i <= 501 else "B") for i in range(1, 504)]
        self.assertEqual([(a, len(f)) for a, f in PP.envios(filas)], [("A", 500), ("A", 1), ("B", 2)])


@unittest.skipUnless(HAY_TK, "necesita tkinter")
class TestEnvio(unittest.TestCase):
    """Con la clase y la web falsa de test_publicar_catalogo_web."""
    def setUp(self):
        self.t = TP.TestPublicar("test_simula_pregunta_y_aplica_solo_lo_distinto")
        self.t.setUp()
        self.addCleanup(self.t.tearDown)
        self.recursos = os.path.dirname(self.t.ruta)
        self.recibidos, self.estado, self.respuesta = [], 200, {"cambiados": 0, "futuras": 1, "omitidos": []}
        normal = self.t.web

        def web(req, timeout=None):
            if not req.full_url.endswith("/precios-periodo"):
                return normal(req, timeout)
            if self.estado != 200:
                raise urllib.error.HTTPError(req.full_url, self.estado, "x", {}, io.BytesIO(b'{"error":"no"}'))
            self.recibidos.append(json.loads(req.data))
            return _Resp(
                json.dumps(self.respuesta).encode())
        p = mock.patch.object(TP.W.ClienteCatalogo, "__init__", lambda s, base="", abrir=None: (
            setattr(s, "base", "https://x"), setattr(s, "_abrir", web))[0])
        p.start()
        self.addCleanup(p.stop)
        PP.anotar_pendientes(self.recursos, [PP.fila(1, "PROV A", 4, DESPUES, archivo="T.xlsx")])

    def publicar(self, si=True):
        with mock.patch.object(TP.V, "pedir_confirmacion", lambda *a: (si, False)):
            self.t.app._publicar_catalogo_web_una_vez("Acción 3", None)

    def test_se_envia_despues_de_los_lotes_y_no_se_repite(self):
        self.publicar()
        self.assertEqual(self.recibidos, [{"archivo": "T.xlsx", "filas": [
            {"codigo_dali": 1, "proveedor": "PROV A", "precio": 4.0, "desde": DESPUES[0].isoformat(),
             "hasta": DESPUES[1].isoformat(), "tipo": "tarifa"}]}])
        self.assertEqual(PP.leer_pendientes(self.recursos), [])
        self.assertTrue(any("la web los pondrá ese día" in m for _n, m in self.t.app.logs), self.t.app.logs)

    def test_ahora_no_los_deja_para_la_proxima(self):
        self.publicar(si=False)
        self.assertEqual(self.recibidos, [])
        self.assertEqual(len(PP.leer_pendientes(self.recursos)), 1)

    def test_web_anterior_o_sin_migracion_quedan_pendientes(self):
        for self.estado in (404, 503):
            self.publicar()
            self.assertEqual(len(PP.leer_pendientes(self.recursos)), 1, self.estado)
        self.estado = 400                                   # la web no los aceptará nunca: no se atascan
        self.publicar()
        self.assertEqual(PP.leer_pendientes(self.recursos), [])

    def test_si_la_web_cambia_un_precio_hoy_baja_al_excel(self):
        self.respuesta = {"cambiados": 1, "omitidos": [{"codigo_dali": 9, "motivo": "no está en la web"}]}
        with mock.patch.object(type(self.t.app), "_bajar_de_la_web", autospec=True,
                               side_effect=type(self.t.app)._bajar_de_la_web) as bajar:
            self.publicar()
        self.assertEqual(bajar.call_count, 2)
        self.assertTrue(any("DALI 9: sin guardar, no está en la web" in m for _n, m in self.t.app.logs))


@unittest.skipUnless(HAY_TK, "necesita tkinter")
class TestDeDondeSalen(unittest.TestCase):
    def setUp(self):
        d = tempfile.TemporaryDirectory()
        self.addCleanup(d.cleanup)
        self.dir = d.name
        self.recursos = os.path.join(self.dir, "RECURSOS")
        os.makedirs(self.recursos)
        os.makedirs(os.path.join(self.dir, "TARIFAS"))
        self.cat = C.ruta_catalogo(self.dir)
        crear_catalogo(self.cat, [
            {"clave": 90001, "descripcion": "ACEITE DEMO", "proveedor": PROV, "precio": 4.0, "cod_sap": "10100001"},
            {"clave": 90002, "descripcion": "VINAGRE DEMO", "proveedor": PROV, "precio": 1.0, "cod_sap": "10100002"}])
        C._CACHE.clear()

    def app(self, clase):
        app = object.__new__(type("AppPrueba", (clase,), {}))
        app.logs = []
        app.log_consola = lambda m, n=">>": app.logs.append(m)
        app._catalogo_lock = threading.Lock()
        app._adquirir_lock_catalogo_con_aviso = app._catalogo_lock.acquire
        app._publicar_catalogo_web = mock.Mock()
        app._carpeta_proyecto = mock.Mock(get=lambda: self.dir)
        app._rx_carpeta = self.dir
        return app

    def precios(self):
        C._CACHE.clear()
        return [d.get("precio") for _k, d in C.leer_catalogo(self.cat)]

    def pendientes(self):
        salida = [(f["codigo_dali"], f["precio"], f["desde"], f["hasta"], f["tipo"])
                  for f in PP.leer_pendientes(self.recursos)]
        PP.quitar_pendientes(self.recursos, PP.leer_pendientes(self.recursos))
        return salida

    def tarifa(self, periodo, *precios):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title, ws["C2"], ws["C3"] = "TARIFA", PROV, periodo
        for i, t in enumerate(("CODIGO SAP", "CODIGO DALI", "CODIGO PROVEEDOR", "DESCRIPCION", "FORMATO", "PRECIO"), 1):
            ws.cell(7, i, t)
        for i, p in enumerate(precios, 1):
            ws.append([10100000 + i, 90000 + i, f"R{i}", "X", "UD", p])
        ruta = os.path.join(self.dir, "TARIFAS", "T DEMO.xlsx")
        wb.save(ruta)
        return ruta

    def test_accion_3(self):
        import openpyxl
        wb = openpyxl.Workbook()
        for n in (90001, 90002):
            wb.active.cell(n - 90001 + 8, 1, n)
            wb.active.cell(n - 90001 + 8, 8, PROV)
        wb.save(os.path.join(self.recursos, "ARTICULOS_DALI.xlsx"))
        app = self.app(CatalogoDali)
        for r, excel in ((AHORA, [5.0, 1.0]), (DESPUES, [4.0, 1.0]), (ANTES, [4.0, 1.0])):
            crear_catalogo(self.cat, [{"clave": 90001, "proveedor": PROV, "precio": 4.0},
                                      {"clave": 90002, "proveedor": PROV, "precio": 1.0}])
            app._actualizar_codigo_proveedor_catalogo(self.tarifa(f"{r[0]:%d/%m/%Y} - {r[1]:%d/%m/%Y}", 5.0, None))
            self.assertEqual(self.precios(), excel, app.logs)
            self.assertEqual(self.pendientes(), [(90001, 5.0, r[0].isoformat(), r[1].isoformat(), "tarifa")])
        app._actualizar_codigo_proveedor_catalogo(self.tarifa("sin periodo claro", 6.0, None))
        self.assertEqual((self.precios(), self.pendientes()), ([6.0, 1.0], []), "sin fechas, como siempre")

    def test_al_terminar_el_rinfo_van_todos_con_las_fechas_confirmadas(self):
        app = self.app(AccionesTarifa)
        ruta = self.tarifa("", 5.0, 1.0)
        fechas = tuple(f"{f:%d.%m.%Y}" for f in DESPUES)
        app._precio_nuevo_al_catalogo_hilo(ruta, (PROV,), fechas)
        self.assertEqual(self.precios(), [4.0, 1.0])
        self.assertEqual([p[:2] for p in self.pendientes()], [(90001, 5.0), (90002, 1.0)])
        app._publicar_catalogo_web.assert_called_once()
        self.assertFalse(app._catalogo_lock.locked())
        app._precio_nuevo_al_catalogo_hilo(ruta, ("OTRO PROVEEDOR SA",), fechas)
        self.assertEqual(self.pendientes(), [])

    def expres(self, tipo, r, cfg=None, datos=None, vuelven=()):
        app = self.app(AccionRinfoExpres)
        mat = {"precio": 3.0, "precios": {"0110": 3.0}, "cero": None, "inicio": r[0], "fin": r[1], **(cfg or {})}
        app._rx_precio_al_catalogo({"tipo": tipo, "materiales": {"10100001": mat}, "datos": datos}, nombre_sap=PROV,
                                   vuelven=vuelven)
        return self.precios()[0], self.pendientes()

    def test_rinfo_expres(self):
        def fila(r, precio=3.0, tipo="tarifa"):
            return [(90001, precio, r[0].isoformat(), r[1].isoformat(), tipo)]
        self.assertEqual(self.expres("oferta", AHORA), (4.0, fila(AHORA, tipo="oferta")))
        self.assertEqual(self.expres("nuevo", DESPUES), (4.0, fila(DESPUES)))
        self.assertEqual(self.expres("nuevo", AHORA, vuelven={"10100001"}), (4.0, fila(AHORA, tipo="oferta")))
        un_hotel = {"detalle": {"10100001": {"centros": ["0110", "0120"]}}}
        self.assertEqual(self.expres("oferta", AHORA, datos=un_hotel), (4.0, []))
        self.assertEqual(self.expres("corregir", AHORA), (3.0, fila(AHORA)))
        self.assertEqual(self.expres("corregir", AHORA), (3.0, fila(AHORA)), "mismo precio: van las fechas")

    def test_bajas(self):
        from app.comun import rinfo_expres as RX
        borrar = {"precio": 0.0, "precios": {"0110": 0.0}, "cero": RX.CERO_BORRAR}
        self.assertEqual(self.expres("nuevo", DESPUES, {**borrar, "baja_desde": DESPUES[0]}),
                         (4.0, [(90001, 0.0, DESPUES[0].isoformat(), "2099-12-31", "tarifa")]), "sustituir: ese día")
        self.assertEqual(self.expres("oferta", AHORA, borrar),
                         (0.0, [(90001, 0.0, HOY.isoformat(), "2099-12-31", "tarifa")]))


if __name__ == "__main__":
    unittest.main()
