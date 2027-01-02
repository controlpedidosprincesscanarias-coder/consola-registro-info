# -*- coding: utf-8 -*-
"""Pruebas del «RINFO exprés» (Acción 7, petición de Víctor, 1 dic 2026): el cálculo de los tramos, la búsqueda de
los códigos en los Purchasing y el archivo que se genera (solo los materiales elegidos, con las fechas explícitas).

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as dt
import os
import shutil
import sys
import tempfile
import time
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl  # noqa: E402

from app.comun import rinfo_expres as RX  # noqa: E402
from tests.test_plantilla_rinfo import crear_purchasing, h1, h3  # noqa: E402

try:
    from app.rinfo import generador_expres as GX
    HAY_TK = True
except ImportError:          # app.rinfo importa tkinter
    HAY_TK = False

D = dt.date
HOY = D(2026, 12, 1)


def huecos(resultado, desde, hasta):
    """[(inicio, fin)] sin precio entre `desde` y `hasta` en el resultado de RX.tramos (comprobación de las pruebas)."""
    salida, cursor = [], desde
    for a, b, _p, _t in sorted(resultado, key=lambda t: t[0]):
        if b < cursor:
            continue
        if a > cursor:
            salida.append((cursor, min(a - RX.DIA, hasta)))
        cursor = max(cursor, b + RX.DIA)
        if cursor > hasta:
            break
    if cursor <= hasta:
        salida.append((cursor, hasta))
    return [h for h in salida if h[0] <= h[1]]


def h2(reg, mat, centro, borrado=None):
    return {1: reg, 6: centro, 10: mat, 40: borrado}


def p(id_, ini, fin, precio):
    return {"id": id_, "inicio": ini, "fin": fin, "precio": precio}


class Tramos(unittest.TestCase):
    """Las fechas siempre explícitas: lo que pasa con cada periodo que ya hay en SAP."""

    def test_oferta_en_medio_reanuda_el_precio_anterior(self):
        # Decisión 2 de Víctor: al acabar la oferta vuelve el precio anterior hasta su fin
        t = RX.calcular_tramos([p(5, D(2026, 1, 1), D(2027, 3, 31), 2.35)], D(2026, 12, 1), D(2026, 12, 31), 1.95)
        self.assertEqual(t["cambiar"], [(5, None, D(2026, 11, 30))])
        self.assertEqual(t["quitar"], [])
        self.assertEqual([(n["inicio"], n["fin"], n["precio"], n["tipo"]) for n in t["nuevas"]],
                         [(D(2026, 12, 1), D(2026, 12, 31), 1.95, "nuevo"),
                          (D(2027, 1, 1), D(2027, 3, 31), 2.35, "reanuda")])
        self.assertEqual([(a, b, pr, ti) for a, b, pr, ti in t["resultado"]],
                         [(D(2026, 1, 1), D(2026, 11, 30), 2.35, "recortado"),
                          (D(2026, 12, 1), D(2026, 12, 31), 1.95, "nuevo"),
                          (D(2027, 1, 1), D(2027, 3, 31), 2.35, "reanuda")])
        self.assertEqual(huecos(t["resultado"], D(2026, 1, 1), D(2027, 3, 31)), [])

    def test_corregir_un_periodo_lo_sustituye(self):
        t = RX.calcular_tramos([p(3, D(2026, 7, 1), D(2026, 12, 31), 9.0), p(4, D(2027, 1, 1), D(2027, 6, 30), 2.0)],
                               D(2026, 7, 1), D(2026, 12, 31), 1.9)
        self.assertEqual(t["quitar"], [3])
        self.assertEqual(t["cambiar"], [])
        self.assertEqual(len(t["nuevas"]), 1)
        self.assertEqual(t["nuevas"][0]["modelo"], 3)
        self.assertIn((D(2027, 1, 1), D(2027, 6, 30), 2.0, "igual"), t["resultado"])

    def test_periodo_que_empieza_dentro_se_retrasa(self):
        t = RX.calcular_tramos([p(7, D(2026, 12, 15), D(2027, 3, 31), 2.5)], D(2026, 12, 1), D(2026, 12, 31), 2.0)
        self.assertEqual(t["cambiar"], [(7, D(2027, 1, 1), None)])

    def test_periodo_que_acaba_dentro_se_cierra(self):
        t = RX.calcular_tramos([p(7, D(2026, 1, 1), D(2026, 12, 10), 2.5)], D(2026, 12, 1), D(2026, 12, 31), 2.0)
        self.assertEqual(t["cambiar"], [(7, None, D(2026, 11, 30))])
        self.assertEqual([n["tipo"] for n in t["nuevas"]], ["nuevo"])

    def test_sin_periodos_solo_el_nuevo(self):
        t = RX.calcular_tramos([], D(2026, 12, 1), D(2026, 12, 31), 2.0)
        self.assertEqual([n["tipo"] for n in t["nuevas"]], ["nuevo"])
        self.assertIsNone(t["nuevas"][0]["modelo"])

    def test_varios_periodos_a_la_vez(self):
        periodos = [p(2, D(2026, 1, 1), D(2026, 11, 30), 1.0), p(3, D(2026, 12, 1), D(2026, 12, 10), 1.1),
                    p(4, D(2026, 12, 11), D(2027, 2, 28), 1.2)]
        t = RX.calcular_tramos(periodos, D(2026, 12, 5), D(2027, 1, 15), 0.9)
        self.assertEqual(t["cambiar"], [(3, None, D(2026, 12, 4)), (4, D(2027, 1, 16), None)])
        self.assertEqual(t["quitar"], [])
        self.assertEqual(huecos(t["resultado"], D(2026, 1, 1), D(2027, 2, 28)), [])


class FechasYPrecios(unittest.TestCase):
    def test_codigos_pegados(self):
        self.assertEqual(RX.parsear_codigos("10101985, 10100358\n10101985;  abc 10200111"),
                         ["10101985", "10100358", "10200111"])

    def test_leer_fecha_y_precio(self):
        for texto in ("01/12/2026", "1.12.2026", "01-12-2026", "01122026"):
            self.assertEqual(RX.leer_fecha(texto), D(2026, 12, 1))
        self.assertIsNone(RX.leer_fecha("31/02/2026"))
        self.assertEqual(RX.leer_precio("1,95 €"), 1.95)
        self.assertEqual(RX.leer_precio("0"), 0)          # (2 dic 2026) el 0 vale: borrado o precio 0
        self.assertIsNone(RX.leer_precio("-1"))
        self.assertIsNone(RX.leer_precio("abc"))
        self.assertEqual(RX.fmt_precio(1.95), "1,95")
        self.assertEqual(RX.fmt_precio(0.12345), "0,1235")

    def test_fechas_por_modo(self):
        periodos = [p(2, D(2026, 1, 1), D(2027, 3, 31), 2.35)]
        self.assertEqual(RX.fechas_por_modo("oferta", HOY), (HOY, D(2026, 12, 31)))
        self.assertEqual(RX.fechas_por_modo("nuevo", HOY, periodos), (HOY, D(2027, 3, 31)))
        self.assertEqual(RX.fechas_por_modo("corregir", HOY, periodos), (D(2026, 1, 1), D(2027, 3, 31)))
        self.assertEqual(RX.fechas_por_modo("corregir", HOY, periodos, periodos[0]), (D(2026, 1, 1), D(2027, 3, 31)))

    def test_cambio_grande_en_rojo(self):
        self.assertTrue(RX.es_cambio_grande(2.35, 1.5))
        self.assertFalse(RX.es_cambio_grande(2.35, 1.95))

    def test_validar(self):
        err, av = RX.validar(D(2026, 12, 31), D(2026, 12, 1), {("1", "0110"): 1.0}, HOY)
        self.assertTrue(err)
        err, av = RX.validar(HOY, D(2026, 12, 31), {("1", "0110"): None}, HOY)
        self.assertTrue(err)
        err, av = RX.validar(D(2026, 7, 1), D(2026, 12, 31), {("1", "0110"): 1.0}, HOY)
        self.assertEqual(err, [])
        self.assertTrue(av)                                 # empieza hace más de un mes (caso LA GAVIOTA)

    def test_nombre_del_archivo(self):
        existentes = {os.path.join("T", "RINFO EXPRES LA DEMO SL [01-12-2026].xlsx")}
        self.assertEqual(RX.nombre_archivo("T", "LA DEMO SL", HOY, existe=existentes.__contains__),
                         "RINFO EXPRES LA DEMO SL [01-12-2026] (2).xlsx")


class VistaPrevia(unittest.TestCase):
    def test_un_tramo_por_hotel_con_precio(self):
        periodos = {"0110": [p(2, D(2026, 1, 1), D(2027, 3, 31), 2.35)]}
        v = RX.vista_previa(periodos, {"0910": 2.0, "0110": 1.95, "0210": None}, D(2026, 12, 1), D(2026, 12, 31))
        self.assertEqual(list(v), ["0110", "0910"])                 # en el orden de los hoteles; sin precio, fuera
        self.assertEqual(len(v["0110"]["nuevas"]), 2)
        self.assertEqual(RX.vista_previa(periodos, {"0110": 1.0}, D(2026, 12, 31), D(2026, 12, 1)), {})

    def test_hoteles_iguales_en_una_fila(self):
        per = {"0110": [p(2, D(2026, 1, 1), D(2026, 12, 31), 2.0)], "0120": [p(3, D(2026, 1, 1), D(2026, 12, 31), 2.0)],
               "0210": [p(4, D(2026, 1, 1), D(2026, 12, 31), 2.5)]}
        grupos = RX.agrupar_hoteles(per, {"0110": 1.9, "0120": 1.9, "0210": 1.9}, ["0210", "0120", "0110"])
        self.assertEqual(grupos, [["0110", "0120"], ["0210"]])
        self.assertEqual(RX.etiqueta_hoteles(["0110", "0120"]), "GY IT")
        self.assertEqual(RX.etiqueta_hoteles([c for _s, c, _n in RX.CENTROS_TARIFA]), "GY…FV (10)")

    def test_rango_y_meses(self):
        desde, hasta = RX.rango_linea_tiempo(D(2026, 12, 1), D(2026, 12, 31), HOY)
        self.assertEqual((desde, hasta), (D(2026, 10, 1), D(2027, 3, 31)))
        self.assertEqual(len(RX.meses_entre(desde, hasta)), 6)


class Localizar(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _p(self, nombre, filas):
        ruta = os.path.join(self.tmp, nombre)
        crear_purchasing(ruta, h1=filas)
        return ruta

    def test_el_mas_reciente_con_todos_y_mismo_proveedor(self):
        self._p("Purchasing Info Records.xlsx", [h1("53001", "10101985"), h1("53002", "10100358")])
        time.sleep(0.05)
        self._p("Purchasing Info Records (1).xlsx", [h1("53001", "10101985"), h1("53002", "10100358"),
                                                    h1("54000", "10200111", prov="1000999", nombre="OTRO SL")])
        r = RX.localizar(self.tmp, ["10101985", "10100358", "10200111", "99999999"])
        self.assertEqual(r["purchasing"][1], "Purchasing Info Records (1).xlsx")
        self.assertEqual(list(r["encontrados"]), ["10101985", "10100358"])
        self.assertEqual(r["otro_proveedor"], {"10200111": "OTRO SL"})
        self.assertEqual(r["sin_registro"], ["99999999"])
        self.assertEqual(r["nombre"], "SUMINISTROS DEMO SL")

    def test_sin_purchasing(self):
        r = RX.localizar(self.tmp, ["10101985"])
        self.assertIsNone(r["purchasing"])
        self.assertEqual(r["sin_registro"], ["10101985"])

    def test_detalle(self):
        ruta = os.path.join(self.tmp, "Purchasing Info Records.xlsx")
        crear_purchasing(ruta, h1=[h1("53001", "10101985", tel="928000000")],
                         h2=[h2("53001", "10101985", "0110"), h2("53001", "10101985", "0910"),
                             h2("53001", "10101985", "0610", borrado="X")],
                         h3=[h3("53001", "10101985", "0110", 23.5, por=10),
                             h3("53001", "10101985", "0910", 2.4, borrado="X")],
                         h4=[{6: "10101985"}])
        d = RX.leer_detalle(ruta, ["10101985"])["10101985"]
        self.assertEqual(d["centros"], ["0110", "0910"])
        self.assertAlmostEqual(d["periodos"]["0110"][0]["precio"], 2.35)
        self.assertNotIn("0910", d["periodos"])
        self.assertTrue(d["escalas"])
        self.assertEqual(d["telefono"], "928000000")


class DesdeCero(unittest.TestCase):
    """Sin Purchasing: los datos salen del catálogo y una TARIFA mínima va al RINFO de siempre (decisión 5)."""

    def test_datos_del_catalogo(self):
        filas = [(10001, {"clave": 10001, "cod_sap": 10509011, "desc_sap": "BAYETA AZUL", "unidad_sap": "PI",
                          "precio": "2,10", "cod_prov": "B-11", "proveedor": "SUMINISTROS DEMO SL", "activo": "NO"}),
                 (10002, {"clave": 10002, "cod_sap": 10509011, "desc_sap": "BAYETA AZUL 40", "unidad_sap": "PI",
                          "precio": 2.15, "cod_prov": "B-12", "proveedor": "SUMINISTROS DEMO SL", "activo": "SI"})]
        enc, faltan = RX.datos_desde_catalogo(filas, ["10509011", "10509012"])
        self.assertEqual(faltan, ["10509012"])
        self.assertEqual(enc["10509011"]["dali"], "10002")              # el activo manda
        self.assertEqual(enc["10509011"]["precio_ref"], 2.15)

    def test_candidatos_de_proveedor(self):
        def sim(a, b):
            return 100 if a == b else (92 if b.startswith(a.split()[0]) else 10)
        filas = [("OTRO SL", "1"), ("SUMINISTROS DEMO SL", "2"), ("SUMINISTROS DEMO SL", "2"), ("SUMINISTROS X", "3")]
        c = RX.candidatos_proveedor(filas, "SUMINISTROS DEMO SL", sim)
        self.assertEqual([n for _p, n, _c in c["lista"]], ["SUMINISTROS DEMO SL", "SUMINISTROS X", "OTRO SL"])
        self.assertIsNone(c["elegido"])                              # dos llegan al 90 %: se elige a mano
        c = RX.candidatos_proveedor([("SUMINISTROS DEMO SL", "2"), ("OTRO SL", "1")], "SUMINISTROS DEMO SL", sim)
        self.assertEqual(c["elegido"], 0)
        self.assertIsNone(RX.candidatos_proveedor([("OTRO SL", "1")], "SUMINISTROS DEMO SL", sim)["elegido"])

    def test_ultima_tarifa_del_proveedor(self):
        with tempfile.TemporaryDirectory() as d:
            for nombre, prov in (("SUMINISTROS DEMO SL [01-10-2026].xlsx", "SUMINISTROS DEMO SL"),
                                 ("RINFO SUMINISTROS DEMO SL [02-10-2026].xlsx", "SUMINISTROS DEMO SL"),
                                 ("OTRO SL [03-10-2026].xlsx", "OTRO SL")):
                wb = openpyxl.Workbook()
                wb.active.title = "TARIFA"
                wb.active["C2"] = prov
                wb.save(os.path.join(d, nombre))
                time.sleep(0.02)
            self.assertEqual(os.path.basename(RX.ultima_tarifa_de(d, "suministros  demo sl")),
                             "SUMINISTROS DEMO SL [01-10-2026].xlsx")
            self.assertIsNone(RX.ultima_tarifa_de(d, "NADIE SL"))

    def test_tarifa_minima_la_lee_el_rinfo_de_siempre(self):
        from app.comun import datos_tarifa as DT
        with tempfile.TemporaryDirectory() as d:
            ruta = os.path.join(d, "EXPRES SUMINISTROS DEMO SL [01-12-2026].xlsx")
            RX.escribir_mini_tarifa(ruta, "SUMINISTROS DEMO SL", [("10509011", "10002", "B-12", "BAYETA", "PI", 1.85)],
                                    D(2026, 12, 1), D(2026, 12, 31))
            wb = openpyxl.load_workbook(ruta)
            ws = wb["TARIFA"]
            self.assertEqual(DT.precios_tarifa(ws)[0], {"10509011": 1.85})
            self.assertEqual(ws["C2"].value, "SUMINISTROS DEMO SL")
            self.assertEqual(DT.periodo_propuesto(ruta), "01/12/2026 - 31/12/2026")


@unittest.skipUnless(HAY_TK, "app.rinfo necesita tkinter")
class Generar(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.pur = os.path.join(self.tmp, "Purchasing Info Records.xlsx")
        crear_purchasing(
            self.pur,
            h1=[h1("53001", "10101985", texto="PALOMITAS DEMO"), h1("53002", "10100358"), h1("53003", "10200000")],
            h2=[h2("53001", "10101985", "0110"), h2("53001", "10101985", "0910"), h2("53002", "10100358", "0110"),
                h2("53003", "10200000", "0110")],
            h3=[h3("53001", "10101985", "0110", 2.35, "01.01.2026", "31.03.2027"),
                h3("53001", "10101985", "0910", 23.5, "01.01.2026", "31.03.2027", por=10),
                h3("53002", "10100358", "0110", 1.10),
                h3("53003", "10200000", "0110", 5.0)],
            h4=[{6: "10200000"}])
        self.dest = os.path.join(self.tmp, "RINFO EXPRES DEMO [01-12-2026].xlsx")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _filas(self, hoja):
        wb = openpyxl.load_workbook(self.dest, read_only=True)
        try:
            return [f for f in wb[hoja].iter_rows(min_row=2, values_only=True) if f and any(f)]
        finally:
            wb.close()

    def test_oferta_de_un_material(self):
        r = GX.generar(self.pur, self.dest, {"10101985": {
            "inicio": D(2026, 12, 1), "fin": D(2026, 12, 31), "precios": {"0110": 1.95, "0910": 2.0}}})
        self.assertEqual(r["avisos"], [])
        self.assertEqual(r["resumen"], {"materiales": 1, "hoteles": 2, "nuevas": 4, "cambiadas": 2, "quitadas": 0,
                                        "bajas": 0})
        # Solo el material elegido, en las tres hojas; la de escalas, vacía
        self.assertEqual({str(f[4]) for f in self._filas(RX.HOJA_1)}, {"10101985"})
        self.assertEqual({str(f[9]) for f in self._filas(RX.HOJA_2)}, {"10101985"})
        self.assertEqual(self._filas(RX.HOJA_4), [])
        h3f = self._filas(RX.HOJA_3)
        tramos = sorted((f[4], f[8], f[9], f[14], f[25]) for f in h3f)
        self.assertEqual(tramos, [
            ("0110", "01.01.2026", "30.11.2026", 2.35, "X"),
            ("0110", "01.01.2027", "31.03.2027", 2.35, "X"),
            ("0110", "01.12.2026", "31.12.2026", 1.95, "X"),
            ("0910", "01.01.2026", "30.11.2026", 23.5, "X"),
            ("0910", "01.01.2027", "31.03.2027", 23.5, "X"),      # por 10 unidades: importe × 10
            ("0910", "01.12.2026", "31.12.2026", 20.0, "X")])
        self.assertEqual([f[10] for f in h3f], [str(i) for i in range(1, 7)])   # K 1..N
        # El Purchasing no se toca
        self.assertEqual(len(list(openpyxl.load_workbook(self.pur)[RX.HOJA_3].iter_rows(min_row=2))), 4)

    def test_corregir_sustituye_y_quita_el_viejo(self):
        GX.generar(self.pur, self.dest, {"10100358": {
            "inicio": D(2026, 1, 1), "fin": D(2026, 12, 31), "precios": {"0110": 1.25}}})
        h3f = self._filas(RX.HOJA_3)
        self.assertEqual([(f[8], f[9], f[14], f[25]) for f in h3f], [("01.01.2026", "31.12.2026", 1.25, "X")])

    def test_marcas_nueva_heredadas_se_limpian(self):
        wb = openpyxl.load_workbook(self.pur)
        wb[RX.HOJA_1].cell(row=2, column=37).value = "X"
        wb.save(self.pur)
        GX.generar(self.pur, self.dest, {"10101985": {
            "inicio": D(2026, 12, 1), "fin": D(2026, 12, 31), "precios": {"0110": 1.95}}})
        self.assertIsNone(self._filas(RX.HOJA_1)[0][36])
        # El hotel que no se cambia se queda tal cual y sin marca
        self.assertIn(("0910", "01.01.2026", "31.03.2027", None),
                      [(f[4], f[8], f[9], f[25]) for f in self._filas(RX.HOJA_3)])

    # (2 dic 2026, petición y decisión de Víctor) Precio 0: marcar para borrado o precio 0, según se elija
    def test_precio_0_marcar_para_borrado_en_un_hotel(self):
        r = GX.generar(self.pur, self.dest, {"10101985": {
            "inicio": D(2026, 12, 1), "fin": D(2026, 12, 31), "precios": {"0110": 0.0}, "cero": RX.CERO_BORRAR}})
        self.assertEqual(r["resumen"]["bajas"], 1)
        self.assertEqual(r["bajas_h1"], [])                     # queda el 0910: la hoja 1 no se marca
        self.assertIsNone(self._filas(RX.HOJA_1)[0][35])
        self.assertEqual(sorted((f[5], f[39]) for f in self._filas(RX.HOJA_2)), [("0110", "X"), ("0910", None)])
        h3f = sorted((f[4], f[8], f[9], f[24], f[25]) for f in self._filas(RX.HOJA_3))
        self.assertEqual(h3f, [("0110", "01.01.2026", "30.11.2026", "X", None),     # cerrado la víspera
                               ("0910", "01.01.2026", "31.03.2027", None, None)])
        self.assertEqual(r["plan"][("10101985", "0110")]["resultado"],
                         [(D(2026, 1, 1), D(2026, 11, 30), 2.35, "recortado")])

    def test_precio_0_en_todos_sus_hoteles_marca_tambien_la_hoja_1(self):
        r = GX.generar(self.pur, self.dest, {"10101985": {
            "inicio": D(2026, 12, 1), "fin": D(2026, 12, 31), "precios": {"0110": 0.0, "0910": 0.0},
            "cero": RX.CERO_BORRAR}})
        self.assertEqual(r["bajas_h1"], ["10101985"])
        self.assertEqual(self._filas(RX.HOJA_1)[0][35], "X")
        self.assertEqual({f[24] for f in self._filas(RX.HOJA_3)}, {"X"})

    def test_precio_0_tal_cual(self):
        r = GX.generar(self.pur, self.dest, {"10100358": {
            "inicio": D(2026, 1, 1), "fin": D(2026, 12, 31), "precios": {"0110": 0.0}, "cero": RX.CERO_PRECIO}})
        self.assertEqual(r["resumen"]["bajas"], 0)
        self.assertEqual([(f[8], f[9], f[14], f[24]) for f in self._filas(RX.HOJA_3)],
                         [("01.01.2026", "31.12.2026", 0.0, None)])


@unittest.skipUnless(HAY_TK, "app.rinfo necesita tkinter")
class Accion7(unittest.TestCase):
    """La búsqueda de la Acción 7 de punta a punta (sin ventana)."""

    def test_buscar_clasifica_los_materiales(self):
        from app.principal.accion_rinfo_expres import AccionRinfoExpres
        with tempfile.TemporaryDirectory() as d:
            tarifas = os.path.join(d, "TARIFAS")
            os.makedirs(tarifas)
            crear_purchasing(os.path.join(tarifas, "Purchasing Info Records.xlsx"),
                             h1=[h1("53001", "10101985"), h1("53002", "10100358"), h1("53003", "10200000")],
                             h2=[h2("53001", "10101985", "0110"), h2("53002", "10100358", "0110", borrado="X"),
                                 h2("53003", "10200000", "0110")],
                             h3=[h3("53001", "10101985", "0110", 2.35), h3("53003", "10200000", "0110", 5.0)],
                             h4=[{6: "10200000"}])
            app = object.__new__(AccionRinfoExpres)
            app._rx_carpeta = d
            r = app._rx_buscar(["10101985", "10100358", "10200000"])
        self.assertEqual(list(r["detalle"]), ["10101985"])
        self.assertEqual(r["de_baja"], ["10100358"])           # sin ningún hotel activo
        self.assertEqual(r["con_escalas"], ["10200000"])       # con escalado: con el RINFO completo

    def test_desde_cero_proveedor_telefono_y_datos_del_catalogo(self):
        from app.principal.accion_rinfo_expres import AccionRinfoExpres
        from tests.test_catalogo_local import crear_catalogo
        with tempfile.TemporaryDirectory() as d:
            tarifas, recursos = os.path.join(d, "TARIFAS"), os.path.join(d, "RECURSOS")
            os.makedirs(tarifas)
            crear_catalogo(os.path.join(recursos, "catalogo-dali-completo.xlsx"), [
                {"clave": 10002, "cod_sap": 10104161, "desc_sap": "BAYETA AZUL", "unidad_sap": "PI", "precio": 2.15,
                 "cod_prov": "B-12", "proveedor": "SUMINISTROS DEMO SL", "activo": "SI"}])
            crear_purchasing(os.path.join(recursos, "Purchasing Info Records.xlsx"))     # la plantilla de SAP
            wb = openpyxl.Workbook()
            wb.active.append(["SUMINISTROS DEMO SL", "1009999"])
            wb.active.append(["OTRO PROVEEDOR SA", "1001111"])
            wb.save(os.path.join(recursos, "Proveedores.xlsx"))
            wb = openpyxl.Workbook()
            wb.active.title = "TARIFA"
            wb.active["C2"], wb.active["B4"], wb.active["C4"] = "SUMINISTROS DEMO SL", "Teléfono:", "928123456"
            wb.save(os.path.join(tarifas, "SUMINISTROS DEMO SL [01-10-2026].xlsx"))
            app = object.__new__(AccionRinfoExpres)
            app._rx_carpeta = d
            r = app._rx_buscar(["10104161"])
        cero = r["cero"]
        self.assertEqual(r["motivo_sin_cero"], "")
        self.assertEqual(cero["detalle"]["10104161"]["texto"], "BAYETA AZUL")
        self.assertEqual(cero["detalle"]["10104161"]["dali"], "10002")
        self.assertEqual(cero["candidatos_proveedor"][cero["proveedor_elegido"]][1:], ("SUMINISTROS DEMO SL", "1009999"))
        self.assertEqual(cero["telefono"], "928123456")
        self.assertIn(("OTRO PROVEEDOR SA", "1001111"), cero["proveedores_sap"])     # para elegir por código

    def test_desde_cero_sin_proveedor_en_dali_se_elige_por_codigo(self):
        """(v10.4.66, caso real 10101644) El artículo no tiene Proveedor Asignado en DALI: «Crear desde cero» sigue
        disponible y el proveedor SAP se elige en la ventana por su código."""
        from app.principal.accion_rinfo_expres import AccionRinfoExpres
        from tests.test_catalogo_local import crear_catalogo
        with tempfile.TemporaryDirectory() as d:
            tarifas, recursos = os.path.join(d, "TARIFAS"), os.path.join(d, "RECURSOS")
            os.makedirs(tarifas)
            crear_catalogo(os.path.join(recursos, "catalogo-dali-completo.xlsx"), [
                {"clave": 10003, "cod_sap": 10101644, "desc_sap": "GUANTE NITRILO M", "unidad_sap": "CJ",
                 "activo": "SI"}])
            crear_purchasing(os.path.join(recursos, "Purchasing Info Records.xlsx"))
            wb = openpyxl.Workbook()
            wb.active.append(["SUMINISTROS DEMO SL", "1009999"])
            wb.save(os.path.join(recursos, "Proveedores.xlsx"))
            wb = openpyxl.Workbook()                       # una TARIFA cualquiera: no se coge su teléfono
            wb.active.title = "TARIFA"
            wb.active["C2"], wb.active["B4"], wb.active["C4"] = "OTRO DEMO SL", "Teléfono:", "928000000"
            wb.save(os.path.join(tarifas, "OTRO DEMO SL [01-10-2026].xlsx"))
            app = object.__new__(AccionRinfoExpres)
            app._rx_carpeta = d
            r = app._rx_buscar(["10101644"])
        self.assertEqual(r["motivo_sin_cero"], "")
        cero = r["cero"]
        self.assertEqual(cero["proveedor_dali"], "")
        self.assertEqual(cero["candidatos_proveedor"], [])
        self.assertIsNone(cero["proveedor_elegido"])
        self.assertEqual(cero["telefono"], "")
        self.assertIn(("SUMINISTROS DEMO SL", "1009999"), cero["proveedores_sap"])
        self.assertEqual(RX.proveedor_por_codigo(cero["proveedores_sap"], "1009999"), ("SUMINISTROS DEMO SL", "1009999"))

    def test_sin_purchasing_ofrece_desde_cero_o_dice_por_que_no(self):
        from app.principal.accion_rinfo_expres import AccionRinfoExpres
        with tempfile.TemporaryDirectory() as d:
            os.makedirs(os.path.join(d, "TARIFAS"))
            app = object.__new__(AccionRinfoExpres)
            app._rx_carpeta = d
            r = app._rx_buscar(["10509011"])
        self.assertIsNone(r["cero"])
        self.assertIn("catálogo", r["motivo_sin_cero"])



class PrecioAlCatalogo(unittest.TestCase):
    """(2 dic 2026, decisión de Víctor) «Corregir» y «Precio nuevo» pasan el precio al catálogo y a la web; la oferta
    no."""

    FILAS = [(10001, {"clave": 10001, "cod_sap": 10101985, "proveedor": "SUMINISTROS DEMO SL", "precio": 2.35}),
             (10002, {"clave": 10002, "cod_sap": 10101985, "proveedor": "OTRO PROVEEDOR SA", "precio": 2.10}),
             (10003, {"clave": 10003, "cod_sap": 10100358, "proveedor": "SUMINISTROS DEMO SL", "precio": 1.95})]

    @staticmethod
    def _mismo(prov):
        return prov == "SUMINISTROS DEMO SL"

    def test_oferta_no_cambia_nada(self):
        mats = {"10101985": {"precio": 1.99, "precios": {"0110": 1.99}}}
        self.assertEqual(RX.precios_para_catalogo(self.FILAS, mats, "oferta", self._mismo), ({}, []))

    def test_corregir_solo_el_del_proveedor_y_si_cambia(self):
        mats = {"10101985": {"precio": 2.4, "precios": {"0110": 2.4, "0120": 2.6}},
                "10100358": {"precio": 1.95, "precios": {"0110": 1.95}},        # ya tiene ese precio
                "10999999": {"precio": 3.0, "precios": {"0110": 3.0}}}
        cambios, omitidos = RX.precios_para_catalogo(self.FILAS, mats, "corregir", self._mismo)
        self.assertEqual(dict(cambios), {"10001": {"precio": 2.4, "antes": 2.35, "sap": "10101985"}})
        self.assertIn(("10101985", "10002", "tiene asignado otro proveedor (OTRO PROVEEDOR SA)"), omitidos)
        self.assertIn(("10999999", None, "no está en el catálogo"), omitidos)

    def test_borrado_pone_0_tambien_en_oferta_y_precio_0_solo_al_corregir(self):
        borrar = {"10100358": {"precio": 0.0, "precios": {"0110": 0.0}, "cero": RX.CERO_BORRAR}}
        cambios, _o = RX.precios_para_catalogo(self.FILAS, borrar, "oferta", self._mismo)
        self.assertEqual(cambios["10003"]["precio"], 0.0)
        cero = {"10100358": {"precio": 0.0, "precios": {"0110": 0.0}, "cero": RX.CERO_PRECIO}}
        self.assertEqual(RX.precios_para_catalogo(self.FILAS, cero, "oferta", self._mismo), ({}, []))
        cambios, _o = RX.precios_para_catalogo(self.FILAS, cero, "corregir", self._mismo)
        self.assertEqual(cambios["10003"]["precio"], 0.0)

    def test_calcular_baja_y_cambio_grande(self):
        per = [p(1, D(2026, 1, 1), D(2026, 6, 30), 1.0), p(2, D(2026, 7, 1), D(2026, 12, 31), 1.2),
               p(3, D(2027, 1, 1), D(2027, 3, 31), 1.3)]
        r = RX.calcular_baja(per, D(2026, 10, 1))
        self.assertTrue(r["baja"])
        self.assertEqual(r["resultado"], [(D(2026, 1, 1), D(2026, 6, 30), 1.0, "igual"),
                                          (D(2026, 7, 1), D(2026, 9, 30), 1.2, "recortado")])
        self.assertFalse(RX.es_cambio_grande(1.4, 0))           # el 0 es a propósito

    def test_precio_general(self):
        self.assertEqual(RX.precio_general({"precio": 2.0, "precios": {"a": 3.0}}), 2.0)
        self.assertEqual(RX.precio_general({"precios": {"a": 3.0, "b": 2.0, "c": 3.0}}), 3.0)
        self.assertIsNone(RX.precio_general({"precios": {}}))

    def _app(self, d, publicados):
        import threading
        from app.principal.accion_rinfo_expres import AccionRinfoExpres
        app = object.__new__(AccionRinfoExpres)
        app._rx_carpeta = d
        app._catalogo_lock = threading.Lock()
        app.mensajes = []
        app.log_consola = lambda m, n="INFO": app.mensajes.append((n, m))
        app._publicar_catalogo_web = lambda motivo, archivo=None: publicados.append(motivo)
        return app

    def test_de_punta_a_punta_escribe_y_envia(self):
        from app.comun import catalogo_local
        from tests.test_catalogo_local import crear_catalogo
        with tempfile.TemporaryDirectory() as d:
            ruta = os.path.join(d, "RECURSOS", "catalogo-dali-completo.xlsx")
            crear_catalogo(ruta, [f for _c, f in self.FILAS])
            publicados = []
            app = self._app(d, publicados)
            pet = {"tipo": "nuevo", "materiales": {"10101985": {"precio": 2.5, "precios": {"0110": 2.5}}}}
            app._rx_precio_al_catalogo(pet, nombre_sap="SUMINISTROS DEMO, S.L.")
            precios = {c: f["precio"] for c, f in catalogo_local.leer_catalogo(ruta)}
            self.assertEqual(precios, {10001: 2.5, 10002: 2.10, 10003: 1.95})
            self.assertEqual(publicados, ["RINFO exprés (Acción 7)"])
            # una oferta no toca el catálogo ni envía nada
            app._rx_precio_al_catalogo({"tipo": "oferta", "materiales": pet["materiales"]}, nombre_sap="X")
            self.assertEqual(publicados, ["RINFO exprés (Acción 7)"])

    def test_desde_cero_usa_el_proveedor_del_catalogo(self):
        from app.comun import catalogo_local
        from tests.test_catalogo_local import crear_catalogo
        with tempfile.TemporaryDirectory() as d:
            ruta = os.path.join(d, "RECURSOS", "catalogo-dali-completo.xlsx")
            crear_catalogo(ruta, [f for _c, f in self.FILAS])
            publicados = []
            app = self._app(d, publicados)
            pet = {"tipo": "corregir", "materiales": {"10100358": {"precio": 2.0, "precios": {"0110": 2.0}}}}
            app._rx_precio_al_catalogo(pet, proveedor_dali="SUMINISTROS DEMO SL", nombre_sap="NOMBRE SAP DISTINTO")
            precios = {c: f["precio"] for c, f in catalogo_local.leer_catalogo(ruta)}
        self.assertEqual(precios[10003], 2.0)
        self.assertEqual(publicados, ["RINFO exprés (Acción 7)"])

    def test_la_ventana_pasa_el_tipo_y_el_precio(self):
        with open(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "app/ui/ventana_rinfo_expres.py"), encoding="utf-8") as f:
            texto = f.read()
        self.assertIn('"tipo": self._modo.get()', texto)
        self.assertIn('"precio": RX.leer_precio(self._precio[mat].get())', texto)


def _hay_pantalla():
    try:
        import tkinter as tk
        r = tk.Tk()
        r.destroy()
        return True
    except Exception:  # noqa: BLE001
        return False


@unittest.skipUnless(HAY_TK and _hay_pantalla(), "necesita tkinter y pantalla")
class BotonesLegibles(unittest.TestCase):
    """(2 dic 2026, caso real en Windows: «los botones verdes no se leen») Desactivados, grises con texto oscuro."""

    def test_desactivado_gris_y_activo_verde(self):
        import tkinter as tk
        from app.ui import ventana_rinfo_expres as V
        root = tk.Tk()
        try:
            b = tk.Button(root, text="Generar")
            V.estado_boton(b, False, "#27AE60")
            self.assertEqual(str(b.cget("state")), "disabled")
            self.assertEqual(b.cget("bg"), V.C_APAGADO_BG)
            self.assertEqual(b.cget("disabledforeground"), V.C_APAGADO_FG)
            V.estado_boton(b, True, "#27AE60")
            self.assertEqual((str(b.cget("state")), b.cget("bg"), b.cget("fg")), ("normal", "#27AE60", "white"))
        finally:
            root.destroy()


@unittest.skipUnless(HAY_TK and _hay_pantalla(), "necesita tkinter y pantalla")
class VentanaSinPurchasing(unittest.TestCase):
    """(1 dic 2026, caso real con la v10.4.08) Sin Purchasing, el aviso con «Crear desde cero» tiene que verse."""

    def test_el_boton_crear_desde_cero_se_ve_y_lleva_al_paso_2(self):
        import tkinter as tk
        from app.ui.ventana_rinfo_expres import VentanaRinfoExpres
        root = tk.Tk()
        root.withdraw()
        try:
            datos = {"sin_registro": ["10104161"], "nombre": "SUMINISTROS DEMO SL", "detalle": {},
                     "cero": {"detalle": {"10104161": {"texto": "BAYETA DEMO", "um": "PI", "precio_ref": 2.1,
                                                       "centros": [], "periodos": {}, "dali": "10002",
                                                       "cod_prov": "B-1"}},
                              "nombre": "SUMINISTROS DEMO SL", "proveedor": "1009999", "telefono": "928000000",
                              "proveedor_dali": "SUMINISTROS DEMO SL",
                              "candidatos_proveedor": [(100, "SUMINISTROS DEMO SL", "1009999"),
                                                       (91, "SUMINISTROS DEMO CANARIAS SL", "1008888")],
                              "proveedor_elegido": None}}
            v = VentanaRinfoExpres(root, lambda c: datos, lambda p: None, hoy=HOY, texto_inicial="10104161")
            v.update()
            v.mostrar(datos)
            v.update()

            def hijos(w):
                for h in w.winfo_children():
                    yield h
                    yield from hijos(h)
            boton = next(h for h in hijos(v) if isinstance(h, tk.Button) and "Crear desde cero" in h.cget("text"))
            self.assertEqual(str(boton.cget("state")), "normal")
            self.assertTrue(boton.winfo_ismapped(), "el botón «Crear desde cero» no se ve")
            abajo = boton.winfo_rooty() + boton.winfo_height()
            self.assertLessEqual(abajo, v._btn_generar.winfo_rooty(), "el botón queda escondido debajo del pie")
            boton.invoke()
            v.update()
            self.assertTrue(v._frm_paso2.winfo_ismapped())
            v._precio["10104161"].set("1,85")
            # Decisión de Víctor: los 10 hoteles salen marcados, y se pueden desmarcar
            self.assertTrue(all(v._hotel_on[("10104161", c)].get() for c in RX.ORDEN_CENTRO))
            for c in RX.ORDEN_CENTRO:
                v._hotel_on[("10104161", c)].set(c in ("0110", "0910"))
            self.assertEqual(v._var_tel.get(), "928000000")          # el de su última TARIFA
            _pet, errores, _avisos = v.peticion()
            self.assertIn("Elige el proveedor SAP.", errores)        # dos parecidos: hay que elegir
            v._var_prov.set(list(v._opciones_prov)[1])
            v._refrescar()
            pet, errores, _avisos = v.peticion()
            self.assertEqual(errores, [])
            self.assertEqual(pet["modo"], "cero")
            self.assertEqual(pet["proveedor_sap"], ("SUMINISTROS DEMO CANARIAS SL", "1008888"))
            self.assertEqual(pet["materiales"]["10104161"]["precios"], {"0110": 1.85, "0910": 1.85})
        finally:
            root.destroy()


if __name__ == "__main__":
    unittest.main()


@unittest.skipUnless(HAY_TK and _hay_pantalla(), "necesita tkinter y pantalla")
class VentanaPrecioCero(unittest.TestCase):
    """(2 dic 2026, petición y decisión de Víctor) Con un precio 0 la ventana pregunta: borrado o precio 0."""

    def test_al_escribir_0_pregunta_y_no_deja_generar_sin_elegir(self):
        import tkinter as tk
        from app.ui.ventana_rinfo_expres import VentanaRinfoExpres
        root = tk.Tk()
        root.withdraw()
        try:
            per = {"0110": [p(1, D(2026, 11, 1), D(2026, 12, 31), 1.40)]}
            datos = {"purchasing": ("x.xlsx", "Purchasing Info Records.xlsx", None), "nombre": "FRUTAS DEMO SL",
                     "detalle": {"10102056": {"texto": "MANDARINAS", "um": "KG", "precio_ref": 1.4,
                                              "centros": ["0110"], "periodos": per, "escalas": False}}}
            v = VentanaRinfoExpres(root, lambda c: datos, lambda pet: None, hoy=HOY, texto_inicial="10102056")
            v.update()
            v.mostrar(datos)
            v.update()
            v._precio["10102056"].set("0")
            v._refrescar()
            v.update()
            self.assertTrue(v._frm_cero.winfo_ismapped(), "no sale la pregunta del precio 0")
            pet, errores, _a = v.peticion()
            self.assertTrue(any("precio 0" in e for e in errores))
            v._cero["10102056"].set(RX.CERO_BORRAR)
            pet, errores, _a = v.peticion()
            self.assertEqual(errores, [])
            self.assertEqual(pet["materiales"]["10102056"]["cero"], RX.CERO_BORRAR)
            v._precio["10102056"].set("1,20")
            v._refrescar()
            v.update()
            self.assertFalse(v._frm_cero.winfo_ismapped())
            pet, errores, _a = v.peticion()
            self.assertIsNone(pet["materiales"]["10102056"]["cero"])     # sin 0, la elección no cuenta
            if v._pendiente:
                v.after_cancel(v._pendiente)
            v.destroy()
        finally:
            root.destroy()


class ProveedorPorCodigo(unittest.TestCase):
    """(2 dic 2026, petición de Víctor) Desde cero, el proveedor SAP también se puede poner por su código."""

    FILAS = [("FRAN Y CHEMI, SL", 1001411.0), ("OTRO PROVEEDOR SA", "1001111"), (None, "1009999")]

    def test_busca_el_codigo_en_proveedores(self):
        self.assertEqual(RX.proveedor_por_codigo(self.FILAS, "1001411"), ("FRAN Y CHEMI, SL", "1001411"))
        self.assertEqual(RX.proveedor_por_codigo(self.FILAS, " 1001111 "), ("OTRO PROVEEDOR SA", "1001111"))
        self.assertIsNone(RX.proveedor_por_codigo(self.FILAS, "1009999"))     # sin nombre: no vale
        self.assertIsNone(RX.proveedor_por_codigo(self.FILAS, "123"))
        self.assertIsNone(RX.proveedor_por_codigo(self.FILAS, ""))

    @unittest.skipUnless(HAY_TK and _hay_pantalla(), "necesita tkinter y pantalla")
    def test_en_la_ventana(self):
        import tkinter as tk
        from app.ui.ventana_rinfo_expres import VentanaRinfoExpres
        root = tk.Tk()
        root.withdraw()
        try:
            datos = {"sin_registro": ["10104161"], "nombre": "FRAN Y CHEMI SL", "detalle": {},
                     "cero": {"detalle": {"10104161": {"texto": "MANDARINAS KILO", "um": "KG", "precio_ref": 1.4,
                                                       "centros": [], "periodos": {}, "dali": "10002",
                                                       "cod_prov": ""}},
                              "nombre": "FRAN Y CHEMI SL", "proveedor": "", "telefono": "",
                              "proveedor_dali": "FRAN Y CHEMI SL",
                              "candidatos_proveedor": [(100, "FRAN Y CHEMI, SL", "1001411")],
                              "proveedor_elegido": 0,
                              "proveedores_sap": [("FRAN Y CHEMI, SL", "1001411"), ("OTRO PROVEEDOR SA", "1001111")]}}
            v = VentanaRinfoExpres(root, lambda c: datos, lambda pet: None, hoy=HOY, texto_inicial="10104161")
            v.update()
            v.mostrar(datos)
            v.update()
            cero = None
            pila = list(v.winfo_children())
            while pila:
                w = pila.pop()
                pila.extend(w.winfo_children())
                if isinstance(w, tk.Button) and "Crear desde cero" in w.cget("text"):
                    cero = w
            cero.invoke()
            v.update()
            self.assertEqual(v.proveedor_elegido(), ("FRAN Y CHEMI, SL", "1001411"))
            v._var_cod_prov.set("1001111")
            self.assertEqual(v.proveedor_elegido(), ("OTRO PROVEEDOR SA", "1001111"))
            self.assertIn("encontrado", v._lbl_prov.cget("text"))
            v._var_cod_prov.set("999")
            self.assertIsNone(v.proveedor_elegido())
            self.assertIn("no está en Proveedores.xlsx", v._lbl_prov.cget("text"))
            _pet, errores, _a = v.peticion()
            self.assertIn("Elige el proveedor SAP.", errores)
            if v._pendiente:
                v.after_cancel(v._pendiente)
            v.destroy()
        finally:
            root.destroy()

    @unittest.skipUnless(HAY_TK and _hay_pantalla(), "necesita tkinter y pantalla")
    def test_en_la_ventana_sin_proveedor_en_dali(self):
        """(v10.4.66, caso real 10101644) Sin Proveedor Asignado en DALI: «Crear desde cero» se puede pulsar y pide el
        código SAP del proveedor; con él, deja seguir."""
        import tkinter as tk
        from app.ui.ventana_rinfo_expres import VentanaRinfoExpres
        root = tk.Tk()
        root.withdraw()
        try:
            datos = {"sin_registro": ["10101644"], "nombre": "", "detalle": {}, "motivo_sin_cero": "",
                     "cero": {"detalle": {"10101644": {"texto": "GUANTE NITRILO M", "um": "CJ", "precio_ref": None,
                                                       "centros": [], "periodos": {}, "dali": "10003",
                                                       "cod_prov": ""}},
                              "nombre": "", "proveedor": "", "telefono": "", "proveedor_dali": "",
                              "candidatos_proveedor": [], "proveedor_elegido": None,
                              "proveedores_sap": [("SUMINISTROS DEMO SL", "1009999")]}}
            v = VentanaRinfoExpres(root, lambda c: datos, lambda pet: None, hoy=HOY, texto_inicial="10101644")
            v.update()
            v.mostrar(datos)
            v.update()
            cero = None
            pila = list(v.winfo_children())
            while pila:
                w = pila.pop()
                pila.extend(w.winfo_children())
                if isinstance(w, tk.Button) and "Crear desde cero" in w.cget("text"):
                    cero = w
            self.assertEqual(str(cero.cget("state")), "normal")
            cero.invoke()
            v.update()
            self.assertIn("Sin proveedor asignado en DALI", v._lbl_prov.cget("text"))
            self.assertIsNone(v.proveedor_elegido())
            v._var_cod_prov.set("1009999")
            self.assertEqual(v.proveedor_elegido(), ("SUMINISTROS DEMO SL", "1009999"))
            if v._pendiente:
                v.after_cancel(v._pendiente)
            v.destroy()
        finally:
            root.destroy()


@unittest.skipUnless(HAY_TK, "app.rinfo necesita tkinter")
class DesdeCeroProveedorElegido(unittest.TestCase):
    """(2 dic 2026, caso real con la v10.4.14) Se eligió otro proveedor SAP y el RINFO salió con el nombre del
    propuesto: el archivo tiene que llevar el nombre del elegido, y el precio del catálogo no se toca si no es el
    proveedor asignado en DALI."""

    def _generar(self, proveedor_sap):
        from unittest import mock
        from app.principal.accion_rinfo_expres import AccionRinfoExpres
        app = object.__new__(AccionRinfoExpres)
        app._rx_carpeta = tempfile.mkdtemp()
        app.consola = mock.Mock()
        app.log_consola = lambda m, n="INFO": None
        llamadas = {}
        app._rx_precio_al_catalogo = lambda pet, **kw: llamadas.setdefault("catalogo", kw)
        datos = {"detalle": {"10104161": {"texto": "MANDARINAS KILO", "um": "KG", "dali": "10002", "cod_prov": ""}},
                 "nombre": "FRAN Y CHEMI, SL", "proveedor": "1001411", "proveedor_dali": "FRAN Y CHEMI SL"}
        pet = {"modo": "cero", "datos": datos, "proveedor_sap": proveedor_sap, "telefono": "", "tipo": "nuevo",
               "materiales": {"10104161": {"inicio": D(2026, 12, 1), "fin": D(2026, 12, 31),
                                           "precios": {"0110": 1.5}, "precio": 1.5}}}
        with mock.patch("tkinter.Toplevel"), mock.patch("app.rinfo.creador_rinfo.CreadorRINFO") as creador:
            app._rx_generar_desde_cero(pet)
        args, kw = creador.call_args
        kw["al_terminar"]("ruta")
        shutil.rmtree(app._rx_carpeta, ignore_errors=True)
        return args, llamadas["catalogo"]

    def test_otro_proveedor_da_nombre_al_archivo_y_no_toca_el_catalogo(self):
        args, cat = self._generar(("AMD MAYORISTAS EN FRUTAS Y VERDURAS", "1003740"))
        self.assertIn("AMD MAYORISTAS EN FRUTAS Y VERDURAS", args[2])          # nombre de la TARIFA mínima
        self.assertNotIn("FRAN Y CHEMI", args[2])
        self.assertEqual((args[3], args[4]), ("AMD MAYORISTAS EN FRUTAS Y VERDURAS", "1003740"))
        self.assertIsNone(cat["proveedor_dali"])
        self.assertEqual(cat["nombre_sap"], "AMD MAYORISTAS EN FRUTAS Y VERDURAS")

    def test_el_propuesto_sigue_igual(self):
        args, cat = self._generar(("FRAN Y CHEMI, SL", "1001411"))
        self.assertIn("FRAN Y CHEMI", args[2])
        self.assertEqual(cat["proveedor_dali"], "FRAN Y CHEMI SL")


@unittest.skipUnless(HAY_TK, "app.rinfo necesita tkinter")
class TelefonoDelElegido(unittest.TestCase):
    """(2 dic 2026, petición de Víctor) Desde cero, al elegir otro proveedor se busca su teléfono."""

    def test_purchasing_por_codigo_y_tarifa_por_nombre(self):
        from app.principal.accion_rinfo_expres import AccionRinfoExpres
        with tempfile.TemporaryDirectory() as d:
            tarifas = os.path.join(d, "TARIFAS")
            os.makedirs(tarifas)
            crear_purchasing(os.path.join(tarifas, "Purchasing Info Records.xlsx"),
                             h1=[h1("53001", "10101985", prov="1003740", nombre="AMD MAYORISTAS DEMO", tel=922555111)])
            self.assertEqual(RX.telefono_en_purchasing(os.path.join(tarifas, "Purchasing Info Records.xlsx"),
                                                       "1003740"), "922555111")
            wb = openpyxl.Workbook()
            wb.active.title = "TARIFA"
            wb.active["C2"], wb.active["B4"], wb.active["C4"] = "OTRO DEMO SA", "Teléfono:", "928777666"
            wb.save(os.path.join(tarifas, "OTRO DEMO SA [01-11-2026].xlsx"))
            app = object.__new__(AccionRinfoExpres)
            app._rx_carpeta = d
            app._rx_cero = {"proveedor_dali": "FRAN Y CHEMI SL", "telefono": "628000000",
                            "telefono_de": "FRAN Y CHEMI SL [01-10-2026].xlsx"}
            self.assertEqual(app._rx_telefono_de("FRAN Y CHEMI, SL", "1001411"),
                             ("628000000", "FRAN Y CHEMI SL [01-10-2026].xlsx"))    # el propuesto: el de siempre
            self.assertEqual(app._rx_telefono_de("AMD MAYORISTAS DEMO", "1003740"),
                             ("922555111", "Purchasing Info Records.xlsx"))
            self.assertEqual(app._rx_telefono_de("OTRO DEMO SA", "1009999"),
                             ("928777666", "OTRO DEMO SA [01-11-2026].xlsx"))
            self.assertEqual(app._rx_telefono_de("SIN NADA SL", "1000000"), ("", ""))

    @unittest.skipUnless(_hay_pantalla(), "necesita pantalla")
    def test_la_ventana_cambia_el_telefono_al_cambiar_de_proveedor(self):
        import time as _t
        import tkinter as tk
        from app.ui.ventana_rinfo_expres import VentanaRinfoExpres
        root = tk.Tk()
        root.withdraw()
        try:
            datos = {"sin_registro": ["10104161"], "nombre": "FRAN Y CHEMI SL", "detalle": {},
                     "cero": {"detalle": {"10104161": {"texto": "MANDARINAS KILO", "um": "KG", "precio_ref": 1.4,
                                                       "centros": [], "periodos": {}, "dali": "10002",
                                                       "cod_prov": ""}},
                              "nombre": "FRAN Y CHEMI, SL", "proveedor": "1001411", "telefono": "628000000",
                              "proveedor_dali": "FRAN Y CHEMI SL",
                              "candidatos_proveedor": [(100, "FRAN Y CHEMI, SL", "1001411")], "proveedor_elegido": 0,
                              "proveedores_sap": [("FRAN Y CHEMI, SL", "1001411"), ("AMD DEMO", "1003740"),
                                                  ("NADIE DEMO", "1000000")]}}
            tels = {"1001411": ("628000000", "tarifa"), "1003740": ("922555111", "Purchasing Info Records.xlsx")}
            v = VentanaRinfoExpres(root, lambda c: datos, lambda pet: None, hoy=HOY, texto_inicial="10104161",
                                   telefono=lambda n, c: tels.get(c, ("", "")))
            v.update()
            v.mostrar(datos)
            v.update()
            pila = list(v.winfo_children())
            while pila:
                w = pila.pop()
                pila.extend(w.winfo_children())
                if isinstance(w, tk.Button) and "Crear desde cero" in w.cget("text"):
                    w.invoke()
                    break

            def esperar(valor):
                for _i in range(50):
                    v.update()
                    if v._var_tel.get() == valor:
                        return
                    _t.sleep(0.02)
            v.update()
            esperar("628000000")
            self.assertEqual(v._var_tel.get(), "628000000")
            v._var_cod_prov.set("1003740")
            esperar("922555111")
            self.assertEqual(v._var_tel.get(), "922555111")
            self.assertIn("Purchasing", v._lbl_tel.cget("text"))
            v._var_cod_prov.set("1000000")
            esperar("")
            self.assertEqual(v._var_tel.get(), "")
            self.assertIn("no encontrado", v._lbl_tel.cget("text"))
            if v._pendiente:
                v.after_cancel(v._pendiente)
            v.destroy()
        finally:
            root.destroy()
