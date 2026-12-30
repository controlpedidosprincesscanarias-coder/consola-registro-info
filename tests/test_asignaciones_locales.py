# -*- coding: utf-8 -*-
"""Pruebas de las asignaciones locales desde el RINFO (app/comun/asignaciones_locales.py, 30 dic 2026): cuándo una
tarifa es local, la lectura de la tarifa como la lee la web, los pendientes, el final del RINFO (que no toca el
catálogo general) y el envío con una web falsa. Sin red y con datos inventados.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as dt
import os
import sys
import tempfile
import threading
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from app.comun import asignaciones_locales as AL  # noqa: E402
from app.comun import catalogo_local as C  # noqa: E402
from app.comun import catalogo_web as W  # noqa: E402
from app.comun import datos_tarifa as DT  # noqa: E402
from app.comun import precios_periodo as PP  # noqa: E402
from tests.test_catalogo_local import crear_catalogo  # noqa: E402

try:
    from app.principal.accion_tarifa import AccionesTarifa
    from app.principal.publicar_catalogo_web import PublicarCatalogoWeb
    HAY_APP = True
except ImportError:            # sin tkinter
    HAY_APP = False

HOY = dt.date.today()
DIA = dt.timedelta(days=1)
PROV = "FRUTAS LOCALES DEMO SL"
CABECERA = ("CODIGO SAP", "CODIGO DALI", "CODIGO PROVEEDOR", "DESCRIPCION", "FORMATO", "PRECIO", "DESCUENTO")


def hoja(*filas, proveedor=PROV, cabecera=CABECERA):
    return [[None, "Código:", 103], [None, "Proveedor:", proveedor], [None, "Periodo:", "01-01-2027 al 31-01-2027"],
            [], [], [], list(cabecera), *filas]


class TestLogica(unittest.TestCase):
    def test_es_local_solo_con_algunos_hoteles(self):
        self.assertTrue(AL.es_local(["JN", "FV"]))
        self.assertFalse(AL.es_local([]))
        self.assertFalse(AL.es_local(["GY", "IT", "LP", "TA", "SU", "MG", "GC", "MT", "JN", "FV"]))

    def test_aviso_de_otro_proveedor_segun_los_hoteles(self):
        # Algunos hoteles: no es irregular, se dice que irán como asignación local al crear el Registro Info.
        nivel, texto = AL.aviso_otro_proveedor(132, PROV, ["IT", "GY"])
        self.assertEqual(nivel, "INFO")
        self.assertNotIn("IRREGULAR", texto)
        self.assertIn("asignación local de GY, IT", texto)
        self.assertIn("132 código(s)", texto)
        # Sin hoteles marcados: sigue el aviso y se recuerda marcarlos.
        nivel, texto = AL.aviso_otro_proveedor(5, PROV, [])
        self.assertEqual(nivel, "WARN")
        self.assertIn("CASO IRREGULAR", texto)
        self.assertIn("márcalos", texto)
        # Los 10: tarifa general, el aviso de siempre.
        nivel, texto = AL.aviso_otro_proveedor(5, PROV, ["GY", "IT", "LP", "TA", "SU", "MG", "GC", "MT", "JN", "FV"])
        self.assertEqual(nivel, "WARN")
        self.assertIn("CASO IRREGULAR", texto)
        self.assertNotIn("márcalos", texto)
        self.assertNotIn("asignación local", texto)

    def test_plantilla_solo_sap_toma_el_dali_del_catalogo(self):
        cab = ("CODIGO SAP", "CODIGO PROVEEDOR", "DESCRIPCION SAP", "UNIDAD SAP", "PRECIO", "DESCUENTO",
               "REGISTRO INFO", "PRECIO NUEVO", "FECHA INICIO")
        prov, filas = AL.leer_filas(hoja(["10100001", "R1", "ACEITE", "UN", 4.35, None, 5300001, 4.6, None],
                                         ["10100002", "R2", "VINAGRE", "UN", 1.2, None, 5300002, None, None],
                                         ["10100009", "R9", "SIN ARTICULO", "UN", 2.0, None, None, None, None],
                                         cabecera=cab))
        self.assertEqual(prov, PROV)
        self.assertEqual([(f["codigo_dali"], f["codigo_sap"], f["precio"]) for f in filas],
                         [(None, "10100001", 4.6), (None, "10100002", 1.2), (None, "10100009", 2.0)])
        catalogo = [(5001, {"cod_sap": "10100001"}), (5002, {"cod_sap": 10100002}), (5003, {"cod_sap": "10100002"})]
        filas, sin = AL.con_dali_del_catalogo(filas, catalogo)
        self.assertEqual([(f["codigo_dali"], f["codigo_sap"]) for f in filas],
                         [(5001, "10100001"), (5002, "10100002"), (5003, "10100002")])
        self.assertEqual(sin, ["10100009"])

    def test_lee_la_tarifa_como_la_web(self):
        prov, filas = AL.leer_filas(hoja(
            [10101643, "001956", None, "AGUACATE - KG", "KILOGRAMO", 2.5, 0],
            [10101650, 1967.0, 11205, "FLORES COMESTIBLES - KG", "KILOGRAMO", "35,00 €", 0],
            [None, None, None, "nota sin código", None, 3, None],
            [10101651, 1968, None, "SIN PRECIO", "KILOGRAMO", None, 0],
            [10101652, 1969, None, "PRECIO CERO", "KILOGRAMO", 0, 0],
            [],
            [99999999, 9999, None, "DESPUÉS DEL HUECO", "UD", 1, 0]))
        self.assertEqual(prov, PROV)
        self.assertEqual(filas, [
            {"codigo_dali": 1956, "codigo_sap": "10101643", "codigo_proveedor": None, "descripcion": "AGUACATE - KG", "precio": 2.5},
            {"codigo_dali": 1967, "codigo_sap": "10101650", "codigo_proveedor": "11205",
             "descripcion": "FLORES COMESTIBLES - KG", "precio": 35.0}])

    def test_precio_nuevo_manda_si_lo_trae(self):
        _p, filas = AL.leer_filas(hoja([1, 1956, None, "A", "KG", 2.5, 0, 2.8], [2, 1958, None, "B", "KG", 9.5, 0, None],
                                       cabecera=CABECERA + ("PRECIO NUEVO",)))
        self.assertEqual([f["precio"] for f in filas], [2.8, 9.5])

    def test_sin_proveedor_o_sin_cabecera_nada(self):
        self.assertEqual(AL.leer_filas(hoja([1, 1956, None, "A", "KG", 2.5], proveedor=None)), (None, []))
        self.assertEqual(AL.leer_filas([[None, "Proveedor:", PROV]]), (None, []))

    def test_clave_dali_sin_ceros(self):
        self.assertEqual({AL.clave_dali("001956"), AL.clave_dali(1956.0), AL.clave_dali(1956)}, {"1956"})

    def test_pendientes_el_ultimo_de_la_misma_tarifa_sustituye(self):
        with tempfile.TemporaryDirectory() as d:
            r = (HOY + DIA, HOY + 30 * DIA)
            e1 = AL.envio(PROV, ["FV", "JN"], r, [{"codigo_dali": 1, "precio": 1.0}], "T.xlsx")
            e2 = AL.envio(PROV, ["JN", "FV"], r, [{"codigo_dali": 1, "precio": 2.0}], "T.xlsx")
            AL.anotar(d, e1)
            AL.anotar(d, e2)
            self.assertEqual(AL.leer_pendientes(d), [e2])
            self.assertEqual(e2["hoteles"], ["FV", "JN"])
            self.assertEqual(e2["valida_desde"], r[0].isoformat())
            AL.quitar(d, e2)
            self.assertEqual(AL.leer_pendientes(d), [])
            self.assertFalse(os.path.exists(os.path.join(d, AL.NOMBRE_PENDIENTES)))


@unittest.skipUnless(HAY_APP, "sin tkinter")
class TestFinalDelRinfo(unittest.TestCase):
    def setUp(self):
        d = tempfile.TemporaryDirectory()
        self.addCleanup(d.cleanup)
        self.dir = d.name
        self.recursos = os.path.join(self.dir, "RECURSOS")
        os.makedirs(self.recursos)
        os.makedirs(os.path.join(self.dir, "TARIFAS"))
        self.cat = C.ruta_catalogo(self.dir)
        crear_catalogo(self.cat, [{"clave": 1956, "descripcion": "AGUACATE", "proveedor": "GENERAL DEMO SA", "precio": 3.0,
                                   "cod_sap": "10101643"}])
        C._CACHE.clear()
        self.app = object.__new__(type("AppPrueba", (AccionesTarifa,), {}))
        self.app.logs = []
        self.app.log_consola = lambda m, n=">>": self.app.logs.append(m)
        self.app._catalogo_lock = threading.Lock()
        self.app._adquirir_lock_catalogo_con_aviso = self.app._catalogo_lock.acquire
        self.app._publicar_catalogo_web = mock.Mock()

    def tarifa(self, centros, extra=()):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "TARIFA"
        DT.escribir_huecos(ws, "928000000", centros)
        ws["B2"], ws["C2"] = "Proveedor:", PROV
        for i, t in enumerate(CABECERA, 1):
            ws.cell(7, i, t)
        ws.append([10101643, 1956, "11205", "AGUACATE - KG", "KILOGRAMO", 2.5, 0])
        for fila in extra:
            ws.append(fila)
        ruta = os.path.join(self.dir, "TARIFAS", "FRUTAS LOCALES (JN-FV).xlsx")
        wb.save(ruta)
        return ruta

    def test_tarifa_de_algunos_hoteles_va_como_asignacion_local_y_no_al_general(self):
        r = (HOY + DIA, HOY + 30 * DIA)
        ruta = self.tarifa(["0810", "0910"])
        self.app._precio_nuevo_al_catalogo_hilo(ruta, (PROV,), tuple(f"{f:%d.%m.%Y}" for f in r))
        [e] = AL.leer_pendientes(self.recursos)
        self.assertEqual((e["proveedor"], e["hoteles"], e["valida_desde"], e["valida_hasta"]),
                         (PROV, ["FV", "JN"], r[0].isoformat(), r[1].isoformat()))
        self.assertEqual(e["filas"][0]["codigo_dali"], 1956)
        self.assertEqual(PP.leer_pendientes(self.recursos), [], "nada al precio general")
        C._CACHE.clear()
        self.assertEqual([d.get("precio") for _k, d in C.leer_catalogo(self.cat)], [3.0], "el catálogo no cambia")
        self.app._publicar_catalogo_web.assert_called_once()
        self.assertTrue(any("solo para JN, FV" in m for m in self.app.logs), self.app.logs)

    def test_los_que_ya_son_de_ese_proveedor_siguen_en_el_general(self):
        """Una tarifa de la Acción 6 marca solo los hoteles con Registro Info, también la del proveedor general."""
        crear_catalogo(self.cat, [
            {"clave": 1956, "descripcion": "AGUACATE", "proveedor": "GENERAL DEMO SA", "precio": 3.0, "cod_sap": "10101643"},
            {"clave": 1958, "descripcion": "ARANDANOS", "proveedor": PROV, "precio": 9.0, "cod_sap": "10101645"}])
        C._CACHE.clear()
        r = (HOY - DIA, HOY + 30 * DIA)
        ruta = self.tarifa(["0810", "0910"], ([10101645, 1958, None, "ARANDANOS - KG", "KILOGRAMO", 9.5, 0],))
        self.app._precio_nuevo_al_catalogo_hilo(ruta, (PROV,), tuple(f"{f:%d.%m.%Y}" for f in r))
        [e] = AL.leer_pendientes(self.recursos)
        self.assertEqual([f["codigo_dali"] for f in e["filas"]], [1956], "solo el de otro proveedor, como local")
        self.assertEqual([(p["codigo_dali"], p["precio"]) for p in PP.leer_pendientes(self.recursos)], [(1958, 9.5)],
                         "el suyo, al precio general con sus fechas, como siempre")
        self.assertTrue(any("siguen en el precio general" in m for m in self.app.logs), self.app.logs)

    def test_tarifa_del_proveedor_general_con_algunos_hoteles_no_crea_nada_local(self):
        crear_catalogo(self.cat, [{"clave": 1956, "descripcion": "AGUACATE", "proveedor": PROV, "precio": 3.0, "cod_sap": "10101643"}])
        C._CACHE.clear()
        r = (HOY - DIA, HOY + 30 * DIA)
        self.app._precio_nuevo_al_catalogo_hilo(self.tarifa(["0110"]), (PROV,), tuple(f"{f:%d.%m.%Y}" for f in r))
        self.assertEqual(AL.leer_pendientes(self.recursos), [])

    def test_sin_fechas_no_se_envia_y_se_dice(self):
        self.app._precio_nuevo_al_catalogo_hilo(self.tarifa(["0810"]), (PROV,), None)
        self.assertEqual(AL.leer_pendientes(self.recursos), [])
        self.assertTrue(any("Importar asignación local" in m for m in self.app.logs), self.app.logs)

    def test_con_los_10_hoteles_es_general_como_siempre(self):
        todos = [c for _s, c, _n in DT.CENTROS_TARIFA]
        self.app._precio_nuevo_al_catalogo_hilo(self.tarifa(todos), (PROV,), None)
        self.assertEqual(AL.leer_pendientes(self.recursos), [])


@unittest.skipUnless(HAY_APP, "sin tkinter")
class TestEnvio(unittest.TestCase):
    def setUp(self):
        d = tempfile.TemporaryDirectory()
        self.addCleanup(d.cleanup)
        self.recursos = d.name
        self.ruta = os.path.join(d.name, "catalogo-dali-completo.xlsx")
        self.e = AL.envio(PROV, ["JN", "FV"], (HOY + DIA, HOY + 30 * DIA), [{"codigo_dali": 1956, "precio": 2.5}], "T.xlsx")
        AL.anotar(self.recursos, self.e)
        self.app = object.__new__(type("AppPrueba", (PublicarCatalogoWeb,), {}))
        self.app.logs = []
        self.app.log_consola = lambda m, n=">>": self.app.logs.append((n, m))

    def test_enviada_se_quita_y_se_dice(self):
        cliente = mock.Mock()
        cliente.asignaciones_locales.return_value = {"pendiente": True, "valida_desde": self.e["valida_desde"],
                                                     "filas_aplicadas": 1, "no_encontrados": [{"codigo_dali": 9}]}
        self.assertEqual(self.app._enviar_asignaciones_locales(cliente, self.ruta), 1)
        cliente.asignaciones_locales.assert_called_once_with(self.e)
        self.assertEqual(AL.leer_pendientes(self.recursos), [])
        textos = " ".join(m for _n, m in self.app.logs)
        self.assertIn("se aplicarán el", textos)
        self.assertIn("1 código(s) DALI que no están", textos)

    def test_web_antigua_o_sin_red_se_queda_esperando(self):
        cliente = mock.Mock()
        cliente.asignaciones_locales.side_effect = W.ErrorWeb("no encontrada", 404)
        self.assertEqual(self.app._enviar_asignaciones_locales(cliente, self.ruta), 0)
        self.assertEqual(AL.leer_pendientes(self.recursos), [self.e])
        self.assertTrue(any("v1.22.37" in m for _n, m in self.app.logs))

    def test_la_web_no_la_acepta_no_se_queda_atascada(self):
        cliente = mock.Mock()
        cliente.asignaciones_locales.side_effect = W.ErrorWeb("La tarifa marca todos los hoteles", 400)
        self.app._enviar_asignaciones_locales(cliente, self.ruta)
        self.assertEqual(AL.leer_pendientes(self.recursos), [])
        self.assertTrue(any(n == "WARN" for n, _m in self.app.logs))


if __name__ == "__main__":
    unittest.main()
