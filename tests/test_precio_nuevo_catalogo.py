# -*- coding: utf-8 -*-
"""Pruebas del PRECIO NUEVO de la plantilla de la Acción 6 al catálogo y a Catálogo Asignaciones (v10.4.68):
datos_tarifa.precios_nuevos / precio_nuevo_para_catalogo, AccionesTarifa._precio_nuevo_al_catalogo (con la clase
real, sin red) y que «Crear / Actualizar Registro Info SAP» lo engancha al terminar el Creador y el Generador.
Con datos inventados.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import tempfile
import threading
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import openpyxl  # noqa: E402

from app.comun import catalogo_local as C  # noqa: E402
from app.comun import datos_tarifa as DT  # noqa: E402
from app.comun import plantilla_rinfo as PR  # noqa: E402
from tests.test_catalogo_local import crear_catalogo  # noqa: E402
from tests.test_plantilla_rinfo import HOY, crear_purchasing, h1, h3  # noqa: E402

try:
    from app.principal.accion_tarifa import AccionesTarifa
    HAY_TK = True
except ImportError:
    HAY_TK = False


def _catalogo(**extra):
    return [
        (90001, {"clave": 90001, "cod_sap": "10100001", "proveedor": "SUMINISTROS DEMO SL", "precio": 4.35}),
        (90002, {"clave": 90002, "cod_sap": "10100002", "proveedor": "SUMINISTROS DEMO SL", "precio": 1.2}),
        (90003, {"clave": 90003, "cod_sap": "10100002", "proveedor": "OTRO PROVEEDOR DEMO SA", "precio": 1.1}),
    ]


def _mismo(prov):
    return prov == "SUMINISTROS DEMO SL"


class TestPrecioNuevoParaCatalogo(unittest.TestCase):
    def test_por_dali_y_solo_del_proveedor_de_la_tarifa(self):
        cambios, omitidos = DT.precio_nuevo_para_catalogo(
            _catalogo(), [("90001", "10100001", 4.6), ("90003", "10100002", 1.3)], _mismo)
        self.assertEqual(cambios, {"90001": {"precio": 4.6, "antes": 4.35, "sap": "10100001"}})
        self.assertEqual(omitidos, [("10100002", "90003", "tiene asignado otro proveedor (OTRO PROVEEDOR DEMO SA)")])

    def test_sin_dali_va_a_los_articulos_de_ese_sap(self):
        cambios, omitidos = DT.precio_nuevo_para_catalogo(_catalogo(), [("", "10100002", 1.3)], _mismo)
        self.assertEqual(list(cambios), ["90002"])
        self.assertEqual(len(omitidos), 1, "el 90003 es de otro proveedor")

    def test_mismo_precio_o_fuera_del_catalogo(self):
        cambios, omitidos = DT.precio_nuevo_para_catalogo(
            _catalogo(), [("90002", "10100002", 1.2), ("99999", "10109999", 2.0), ("", "10109998", 3.0)], _mismo)
        self.assertEqual(cambios, {})
        self.assertEqual([o[2] for o in omitidos], ["no está en el catálogo", "no está en el catálogo"])


class Base(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.proyecto = self.dir.name
        self.tarifas = os.path.join(self.proyecto, "TARIFAS")
        os.makedirs(self.tarifas)
        os.makedirs(os.path.join(self.proyecto, "RECURSOS"))
        crear_purchasing(os.path.join(self.tarifas, "Purchasing Info Records.xlsx"),
                         h1=[h1("5300001", "10100001", ref="REF-1"), h1("5300002", "10100002", ref="REF-2")],
                         h3=[h3("5300001", "10100001", "0110", 4.35), h3("5300002", "10100002", "0110", 1.2)])
        from app.tarifas.plantilla_tarifa import escribir_plantilla
        cat = PR.mapa_catalogo([(90001, "ACEITE DEMO 1L", "UD", 10100001), (90002, "VINAGRE DEMO", "UD", 10100002)])
        pl = PR.preparar_plantillas(PR.leer_purchasing(os.path.join(self.tarifas, "Purchasing Info Records.xlsx"),
                                                       hoy=HOY), cat, fecha=HOY)[0]
        self.tarifa = escribir_plantilla(pl, self.tarifas)

    def tearDown(self):
        self.dir.cleanup()

    def rellenar(self, **celdas):
        wb = openpyxl.load_workbook(self.tarifa)
        for celda, valor in celdas.items():
            wb.active[celda] = valor
        wb.save(self.tarifa)


class TestPreciosNuevos(Base):
    def test_sin_rellenar_no_hay_nada(self):
        self.assertEqual(DT.precios_nuevos(self.tarifa), [])

    def test_lee_las_filas_rellenas_de_la_plantilla_real(self):
        self.rellenar(I8=4.6, I9="1,30 €")
        self.assertEqual(DT.precios_nuevos(self.tarifa), [("90001", "10100001", 4.6), ("90002", "10100002", 1.3)])

    def test_tarifa_sin_columna_precio_nuevo(self):
        ruta = os.path.join(self.tarifas, "NORMAL [01-12-2026].xlsx")
        wb = openpyxl.Workbook()
        wb.active.title = "TARIFA"
        for i, t in enumerate(["CODIGO SAP", "CODIGO DALI", "CODIGO PROVEEDOR", "DESCRIPCION", "FORMATO", "PRECIO"], 1):
            wb.active.cell(7, i, t)
        wb.active.append([10100001, 90001, "R", "X", "UD", 2.5])
        wb.save(ruta)
        self.assertEqual(DT.precios_nuevos(ruta), [])


class _Var:
    def __init__(self, v):
        self.v = v

    def get(self):
        return self.v


@unittest.skipUnless(HAY_TK, "necesita tkinter")
class TestAlCatalogo(Base):
    def setUp(self):
        super().setUp()
        self.cat = C.ruta_catalogo(self.proyecto)
        crear_catalogo(self.cat, [
            {"clave": 90001, "descripcion": "ACEITE DEMO 1L", "proveedor": "SUMINISTROS DEMO SL", "precio": 4.35,
             "cod_sap": "10100001"},
            {"clave": 90002, "descripcion": "VINAGRE DEMO", "proveedor": "SUMINISTROS DEMO S.L.", "precio": 1.2,
             "cod_sap": "10100002"},
        ])
        C._CACHE.clear()
        app = object.__new__(type("AppPrueba", (AccionesTarifa,), {}))
        app.logs = []
        app.log_consola = lambda m, n=">>": app.logs.append((n, m))
        app._catalogo_lock = threading.Lock()
        app._adquirir_lock_catalogo_con_aviso = app._catalogo_lock.acquire
        app._publicar_catalogo_web = mock.Mock()
        self.app = app

    def precios(self):
        C._CACHE.clear()
        return {str(k): d.get("precio") for k, d in C.leer_catalogo(self.cat)}

    def test_pasa_al_catalogo_y_a_la_web(self):
        self.rellenar(I8=4.6, I9=1.3)
        self.app._precio_nuevo_al_catalogo_hilo(self.tarifa, ("SUMINISTROS DEMO SL",))
        self.assertEqual(self.precios(), {"90001": 4.6, "90002": 1.3}, "«S.L.» y «SL» se parecen al 90 %")
        self.app._publicar_catalogo_web.assert_called_once()
        self.assertTrue(any("DALI 90001 (SAP 10100001) 4,35 € → 4,60 €" in m for _n, m in self.app.logs),
                        self.app.logs)

    def test_sin_precio_nuevo_no_toca_nada(self):
        self.app._precio_nuevo_al_catalogo_hilo(self.tarifa, ("SUMINISTROS DEMO SL",))
        self.assertEqual(self.precios(), {"90001": 4.35, "90002": 1.2})
        self.app._publicar_catalogo_web.assert_not_called()
        self.assertEqual(self.app.logs, [])

    def test_otro_proveedor_no_cambia_y_avisa(self):
        self.rellenar(I8=4.6)
        self.app._precio_nuevo_al_catalogo_hilo(self.tarifa, ("BEBIDAS EJEMPLO SA",))
        self.assertEqual(self.precios()["90001"], 4.35)
        self.app._publicar_catalogo_web.assert_not_called()
        self.assertTrue(any("otro proveedor" in m for n, m in self.app.logs if n == "WARN"))

    def test_catalogo_abierto_en_excel(self):
        self.rellenar(I8=4.6)
        with mock.patch.object(C, "escribir_campos", side_effect=PermissionError):
            self.app._precio_nuevo_al_catalogo_hilo(self.tarifa, ("SUMINISTROS DEMO SL",))
        self.app._publicar_catalogo_web.assert_not_called()
        self.assertTrue(any("abierto en Excel" in m for _n, m in self.app.logs))
        self.assertFalse(self.app._catalogo_lock.locked(), "el bloqueo se suelta siempre")


class TestEnganche(unittest.TestCase):
    def test_nombres_limpios_y_sin_app(self):
        try:
            from app.rinfo.crear_registro_info import _precio_nuevo_al_terminar
        except ImportError:
            self.skipTest("necesita tkinter")
        self.assertIsNone(_precio_nuevo_al_terminar(object(), "t.xlsx", "X"))
        llamada = mock.Mock()
        app = mock.Mock(_precio_nuevo_al_catalogo=llamada)
        f = _precio_nuevo_al_terminar(app, "t.xlsx", "SUMINISTROS DEMO SL", None,
                                      "SUMINISTROS DEMO SL (GY-IT) [05-12-2026].xlsx", fechas=("01.01.2027", "31.03.2027"))
        f("RINFO x.xlsx")
        llamada.assert_called_once_with("t.xlsx", ("SUMINISTROS DEMO SL", "SUMINISTROS DEMO SL (GY-IT)"),
                                        ("01.01.2027", "31.03.2027"))

    def test_los_tres_generadores_lo_reciben(self):
        import inspect
        try:
            from app.rinfo import crear_registro_info
        except ImportError:
            self.skipTest("necesita tkinter")
        self.assertEqual(inspect.getsource(crear_registro_info).count("al_terminar=_precio_nuevo_al_terminar("), 3)


if __name__ == "__main__":
    unittest.main()
