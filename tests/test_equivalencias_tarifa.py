# -*- coding: utf-8 -*-
"""Pruebas de la ventana «Equivalencias DALI → SAP» al terminar una tarifa (v10.4.56): la lógica
(app/comun/equivalencias_tarifa.py), la ventana (app/ui/ventana_equivalencias.py), el guardado en el catálogo y en
la web (AccionesTarifa._guardar_equivalencias_tarifa, PublicarCatalogoWeb._enviar_equivalencias_pendientes) y que la
ventana se pide en los cuatro sitios donde la tarifa queda lista. Web falsa y datos inventados, sin red.

Petición de Víctor (4 dic 2026): al quedar la tarifa sin [INCOMPLETO], antes de crear el Registro Info, una ventana
con código, nombre y unidad de DALI y de SAP y la equivalencia, que siempre se pueda cambiar. Decisión: siempre.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import gc
import os
import sys
import tempfile
import threading
import unittest
from contextlib import nullcontext

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from app.comun import catalogo_web as W  # noqa: E402
from app.comun import equivalencias_tarifa as EQ  # noqa: E402
from app.comun.sap_helpers import CATALOGO_COLUMNAS, CATALOGO_FILA_CABECERA  # noqa: E402
from tests.test_equivalencias_web import WebFalsa, _columna, _excel  # noqa: E402

try:
    import tkinter as tk
    _r = tk.Tk()
    _r.destroy()
    HAY_TK = True
except Exception:  # noqa: BLE001
    HAY_TK = False

CATALOGO = [
    {"Código DALI": 30168, "Descripción - DALI": "LECHUGA ICEBERG DEMO", "Unidad - DALI": "KG", "Código SAP": 10100001,
     "Descripción SAP": "LECHUGA ICEBERG", "Unidad SAP": "KG", "Conversión DALI - SAP": 1},
    {"Código DALI": 30196, "Descripción - DALI": "ACEITE OLIVA 5L DEMO", "Unidad - DALI": "GARRAFA",
     "Código SAP": 10100002, "Descripción SAP": "ACEITE OLIVA", "Unidad SAP": "L"},
    {"Código DALI": 30200, "Descripción - DALI": "SAL FINA DEMO", "Unidad - DALI": "UN", "Código SAP": 10100003,
     "Descripción SAP": "SAL FINA", "Unidad SAP": "UN"},
]


def _tarifa(ruta, filas):
    """TARIFA final inventada: cabecera en la fila 7 y datos desde la 8 (A SAP, B DALI, D descripción, E formato)."""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TARIFA"
    for i, t in enumerate(("CÓDIGO SAP", "CÓDIGO DALI", "CÓD. PROV.", "DESCRIPCIÓN", "FORMATO", "PRECIO"), 1):
        ws.cell(row=7, column=i, value=t)
    for n, (sap, dali, desc, fmt) in enumerate(filas, start=8):
        ws.cell(row=n, column=1, value=sap)
        ws.cell(row=n, column=2, value=dali)
        ws.cell(row=n, column=4, value=desc)
        ws.cell(row=n, column=5, value=fmt)
        ws.cell(row=n, column=6, value=1.5)
    wb.save(ruta)


class TestLogica(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.tarifa = os.path.join(self.dir.name, "TARIFA DEMO.xlsx")
        self.cat = os.path.join(self.dir.name, "catalogo-dali-completo.xlsx")
        _excel(self.cat, CATALOGO)
        _tarifa(self.tarifa, [(10100002, 30196, "ACEITE", "GARRAFA"), (10100001, 30168, "LECHUGA", "KG"),
                              (10100002, 30196, "ACEITE (repetido)", "GARRAFA"), (None, 99999, "NUEVO", "CAJA"),
                              ("", None, "", "")])

    def tearDown(self):
        self.dir.cleanup()

    def _filas(self):
        from app.comun import catalogo_local
        return EQ.filas_ventana(EQ.codigos_de_tarifa(self.tarifa), dict(catalogo_local.leer_catalogo(self.cat)))

    def test_una_fila_por_dali_en_el_orden_de_la_tarifa_con_los_datos_del_catalogo(self):
        filas = self._filas()
        self.assertEqual([f["dali"] for f in filas], [30196, 30168, 99999])
        f = filas[0]
        self.assertEqual((f["nombre_dali"], f["ud_dali"], f["sap"], f["nombre_sap"], f["ud_sap"], f["conversion"]),
                         ("ACEITE OLIVA 5L DEMO", "GARRAFA", "10100002", "ACEITE OLIVA", "L", None))
        self.assertEqual(filas[1]["conversion"], "1")
        self.assertFalse(filas[2]["en_catalogo"])           # no está en el catálogo: con lo de la tarifa
        self.assertEqual((filas[2]["nombre_dali"], filas[2]["ud_dali"]), ("NUEVO", "CAJA"))
        self.assertEqual(EQ.resumen(filas), (3, 1, 2, 0))

    def test_validar_y_mostrar(self):
        self.assertEqual([EQ.validar(t) for t in ("", " 1 ", "0,7", "1000", "no", "5.5")],
                         [None, "1", "0.7", "1000", "NO", "5.5"])
        for malo in ("abc", "0", "-1", "1,2,3"):
            with self.assertRaises(ValueError):
                EQ.validar(malo)
        self.assertEqual([EQ.mostrar(v) for v in ("0.7", 1000, None, "NO")], ["0,7", "1000", "", "NO"])

    def test_cambios_solo_lo_distinto_y_del_catalogo(self):
        filas = self._filas()
        escritos = {30196: "4,5", 30168: "1", 99999: "3"}
        self.assertEqual(EQ.cambios(filas, escritos), {30196: "4.5"})
        self.assertEqual(EQ.cambios(filas, {30168: ""}), {30168: None})        # vaciarla = borrarla
        self.assertEqual(EQ.cambios(filas, {30196: "x"}), {})
        self.assertEqual(set(EQ.errores({30196: "x", 30168: "1"})), {30196})
        self.assertEqual(EQ.para_web({30168: None, 30196: "4.5"}),
                         [{"codigo_dali": 30168, "valor": None}, {"codigo_dali": 30196, "valor": "4.5"}])

    def test_misma_unidad(self):
        self.assertTrue(EQ.misma_unidad({"ud_dali": "kg", "ud_sap": "KG"}))
        self.assertFalse(EQ.misma_unidad({"ud_dali": "GARRAFA", "ud_sap": "L"}))
        self.assertFalse(EQ.misma_unidad({"ud_dali": "", "ud_sap": ""}))

    def test_pendientes(self):
        r = self.dir.name
        self.assertEqual(EQ.leer_pendientes(r), {})
        EQ.anotar_pendientes(r, {1: "2", 3: None})
        EQ.anotar_pendientes(r, {1: "5"})
        self.assertEqual(EQ.leer_pendientes(r), {1: "5", 3: None})
        EQ.quitar_pendientes(r, {1: "2", 3: None})           # el 1 cambió mientras tanto: se queda
        self.assertEqual(EQ.leer_pendientes(r), {1: "5"})
        EQ.quitar_pendientes(r, {1: "5"})
        self.assertFalse(os.path.exists(EQ.ruta_pendientes(r)))


class WebConFijar(WebFalsa):
    def __init__(self, equivalencias, error=None, error_fijar=None):
        super().__init__(equivalencias, error)
        self.error_fijar = error_fijar
        self.fijadas = []

    def fijar_equivalencias(self, filas):
        if self.error_fijar:
            raise self.error_fijar
        self.fijadas.extend(filas)
        for f in filas:
            if f["valor"] is None:
                self.eq.pop(f["codigo_dali"], None)
            else:
                self.eq[f["codigo_dali"]] = f["valor"]
        return {"ok": True, "recibidas": len(filas), "cambiadas": len(filas), "no_encontrados_total": 0}


def _app(web):
    from app.principal.accion_tarifa import AccionesTarifa
    from app.principal.publicar_catalogo_web import PublicarCatalogoWeb

    class AppPrueba(AccionesTarifa, PublicarCatalogoWeb):
        pass
    app = object.__new__(AppPrueba)
    app.logs = []
    app.log_consola = lambda m, n=">>": app.logs.append((n, m))
    app._catalogo_lock = threading.Lock()
    app._lock_cache_web = lambda: nullcontext()
    app._conectar_catalogo_web = lambda que="": web
    app._ejecutar_en_hilo_principal_y_esperar = lambda f: f()
    return app


class TestGuardar(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.cat = os.path.join(self.dir.name, "catalogo-dali-completo.xlsx")
        _excel(self.cat, CATALOGO)

    def tearDown(self):
        self.dir.cleanup()

    def test_guarda_en_el_excel_y_en_la_web(self):
        web = WebConFijar({30168: "1"})
        app = _app(web)
        app._guardar_equivalencias_tarifa(self.cat, {30196: "5", 30168: None})
        col = _columna(self.cat)
        self.assertEqual((col[30196], col[30168]), (5, None))
        self.assertEqual(web.fijadas, [{"codigo_dali": 30168, "valor": None}, {"codigo_dali": 30196, "valor": "5"}])
        self.assertEqual(EQ.leer_pendientes(self.dir.name), {})
        self.assertTrue(any("guardada(s) en Catálogo Asignaciones" in m for _n, m in app.logs))

    def test_web_sin_la_ruta_quedan_pendientes_y_la_sincronizacion_no_las_pisa(self):
        web = WebConFijar({30168: "1"}, error_fijar=W.ErrorWeb("HTTP 404", 404))
        app = _app(web)
        app._guardar_equivalencias_tarifa(self.cat, {30168: "2"})
        self.assertEqual(_columna(self.cat)[30168], 2)
        self.assertEqual(EQ.leer_pendientes(self.dir.name), {30168: "2"})
        self.assertTrue(any("v1.20.94" in m for _n, m in app.logs))
        # Sincronización de un envío (manda la web): la pendiente no se baja con el valor antiguo
        app._sincronizar_equivalencias(web, self.cat)
        self.assertEqual(_columna(self.cat)[30168], 2)
        # Cuando la web ya lo admite, se envía antes de sincronizar y deja de estar pendiente
        web.error_fijar = None
        app._sincronizar_equivalencias(web, self.cat)
        self.assertEqual(web.eq[30168], "2")
        self.assertEqual(EQ.leer_pendientes(self.dir.name), {})

    def test_catalogo_abierto_en_excel_pregunta_y_si_se_cancela_no_guarda(self):
        from unittest import mock
        web = WebConFijar({})
        app = _app(web)
        with mock.patch("app.comun.catalogo_local.escribir_campos", side_effect=PermissionError), \
                mock.patch("app.principal.accion_tarifa.messagebox.askretrycancel", return_value=False) as preg:
            app._guardar_equivalencias_tarifa(self.cat, {30196: "5"})
        preg.assert_called_once()
        self.assertEqual(web.fijadas, [])
        self.assertTrue(any("abierto en Excel" in m for _n, m in app.logs))


@unittest.skipUnless(HAY_TK, "sin tkinter")
class TestVentana(unittest.TestCase):
    def setUp(self):
        self.root = tk.Tk()
        self.root.withdraw()
        self.filas = [
            {"dali": 30196, "nombre_dali": "ACEITE OLIVA 5L DEMO", "ud_dali": "GARRAFA", "sap": "10100002",
             "nombre_sap": "ACEITE OLIVA", "ud_sap": "L", "conversion": None, "en_catalogo": True},
            {"dali": 30168, "nombre_dali": "LECHUGA ICEBERG DEMO", "ud_dali": "KG", "sap": "10100001",
             "nombre_sap": "LECHUGA ICEBERG", "ud_sap": "KG", "conversion": "1", "en_catalogo": True},
            {"dali": 30200, "nombre_dali": "SAL FINA DEMO", "ud_dali": "UN", "sap": "10100003",
             "nombre_sap": "SAL FINA", "ud_sap": "UN", "conversion": None, "en_catalogo": True},
            {"dali": 99999, "nombre_dali": "NUEVO", "ud_dali": "CAJA", "sap": "", "nombre_sap": "", "ud_sap": "",
             "conversion": None, "en_catalogo": False},
        ]
        self.cerrado = []

    def tearDown(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass
        gc.collect()

    def _ventana(self):
        from app.ui.ventana_equivalencias import VentanaEquivalencias
        v = VentanaEquivalencias(self.root, self.filas, ruta_tarifa="TARIFA DEMO.xlsx",
                                 al_cerrar=lambda c: self.cerrado.append(c))
        v.update_idletasks()
        return v

    def test_contadores_filtro_y_guardar(self):
        v = self._ventana()
        self.assertEqual([v._chips[k].cget("text") for k in ("total", "con", "sin", "camb")], ["4", "1", "2", "0"])
        self.assertEqual(str(v._btn_guardar.cget("state")), "disabled")
        v._var_solo_sin.set(True)
        v._refrescar()
        self.assertEqual(v._filas_visibles(), [30196, 30200, 99999])
        v._vars[30196].set("5")
        self.assertEqual(v._chips["camb"].cget("text"), "1")
        self.assertEqual(str(v._btn_guardar.cget("state")), "normal")
        v._vars[30200].set("abc")                            # un error no deja guardar
        self.assertEqual(str(v._btn_guardar.cget("state")), "disabled")
        v._vars[30200].set("")
        v._guardar()
        self.assertEqual(self.cerrado, [{30196: "5"}])

    def test_poner_uno_donde_la_unidad_es_la_misma(self):
        v = self._ventana()
        self.assertEqual(v._candidatas_uno(), [30200])
        v._poner_uno()
        self.assertEqual(v._vars[30200].get(), "1")
        self.assertEqual(str(v._btn_uno.cget("state")), "disabled")

    def test_continuar_sin_cambios(self):
        v = self._ventana()
        v._continuar_sin_cambios()
        self.assertEqual(self.cerrado, [None])

    def test_buscar_y_articulo_fuera_del_catalogo_no_editable(self):
        v = self._ventana()
        v._var_buscar.set("lechuga")
        self.assertEqual(v._filas_visibles(), [30168])
        v._var_buscar.set("")
        self.assertEqual(str(v._celdas[99999].cget("state")), "disabled")


class TestEnganche(unittest.TestCase):
    """La ventana se pide en los cuatro sitios donde la tarifa queda lista (sin [INCOMPLETO])."""

    def test_cuatro_llamadas_en_accion_tarifa(self):
        from app.comun.tarifa_constants import RAIZ_PROYECTO
        with open(os.path.join(RAIZ_PROYECTO, "app", "principal", "accion_tarifa.py"), encoding="utf-8") as f:
            codigo = f.read()
        for llamada in ("self._revisar_equivalencias_tarifa(ruta_salida)", "self._revisar_equivalencias_tarifa(_ruta_nueva)",
                        "self._revisar_equivalencias_tarifa(_ruta_sf)", "self._revisar_equivalencias_tarifa(ruta_inc)"):
            self.assertIn(llamada, codigo)
        self.assertEqual(codigo.count("self._revisar_equivalencias_tarifa(_ruta_nueva)"), 2)


if __name__ == "__main__":
    unittest.main()


class TestEsperaDatosSap(unittest.TestCase):
    """(v10.4.58, caso real CAVAS CATALANAS SL, 4 dic 2026) La ventana salía mientras la Acción 2 completaba los
    datos SAP (nombre y unidad SAP vacíos). Ahora espera a que termine el último y la barra cubre todo."""

    class BarraFalsa:
        def __init__(self):
            self.ocupados, self.eventos = 0, []

        def ocupar(self, t):
            self.ocupados += 1
            self.eventos.append(("ocupar", t))

        def liberar(self):
            self.ocupados -= 1
            self.eventos.append(("liberar", None))

        def rotular(self, t):
            self.eventos.append(("rotular", t))

        def completado(self, t):
            self.eventos.append(("completado", t))

    def _app(self):
        from app.principal.accion_tarifa import AccionesTarifa
        from app.principal.publicar_catalogo_web import PublicarCatalogoWeb

        class AppPrueba(AccionesTarifa, PublicarCatalogoWeb):
            pass
        app = object.__new__(AppPrueba)
        app.logs = []
        app.log_consola = lambda m, n=">>": app.logs.append((n, m))
        app.after = lambda _ms, f: f()
        app._barra = self.BarraFalsa()
        app._carpeta_proyecto_txt = ""
        return app

    def test_espera_al_ultimo_trabajo_de_datos_sap(self):
        from unittest import mock
        from app.principal import datos_sap_en_marcha as D
        app = self._app()
        D.inicio(app)
        D.inicio(app)                                      # p. ej. la reserva de la guía y la Acción 2
        with mock.patch("threading.Thread") as hilo:
            app._revisar_equivalencias_tarifa("/x/TARIFA DEMO.xlsx")
            hilo.assert_not_called()                       # todavía no lee ni abre la ventana
            self.assertTrue(any("cuando terminen" in m for _n, m in app.logs))
            D.fin(app)
            hilo.assert_not_called()
            D.fin(app)                                     # termina el último: ahora sí
            hilo.assert_called_once()
        self.assertEqual(app._n_datos_sap, 0)

    def test_sin_trabajos_sale_enseguida(self):
        from unittest import mock
        app = self._app()
        with mock.patch("threading.Thread") as hilo:
            app._revisar_equivalencias_tarifa("/x/TARIFA DEMO.xlsx")
            hilo.assert_called_once()

    def test_la_barra_sigue_ocupada_hasta_el_final(self):
        from unittest import mock
        from app.principal import datos_sap_en_marcha as D
        app = self._app()
        b = app._barra
        D.inicio(app)
        with mock.patch("threading.Thread"):
            app._revisar_equivalencias_tarifa("/x/TARIFA DEMO.xlsx")
            D.fin(app)
        self.assertEqual(b.ocupados, 1)                    # los datos SAP ya acabaron; las equivalencias, no
        app._eq_barra_terminar()
        self.assertEqual(b.ocupados, 0)
        self.assertEqual(b.eventos[-2], ("completado", "TARIFA preparada para crear el Registro Info"))


@unittest.skipUnless(HAY_TK, "sin tkinter")
class TestScrollVentana(unittest.TestCase):
    """(v10.4.60, caso real de Víctor) La rueda no movía la tabla, al bajar con el cursor la tabla no le seguía y la
    ventana salía primero pequeña arriba a la izquierda."""

    def setUp(self):
        self.root = tk.Tk()
        self.root.geometry("200x100+0+0")       # visible, como la Consola (la ventana es transient de ella)
        filas = [{"dali": 30000 + i, "nombre_dali": f"ARTICULO DEMO {i}", "ud_dali": "KG", "sap": str(10500000 + i),
                  "nombre_sap": f"MATERIAL DEMO {i}", "ud_sap": "KG", "conversion": "1", "en_catalogo": True}
                 for i in range(80)]
        from app.ui.ventana_equivalencias import VentanaEquivalencias
        self.v = VentanaEquivalencias(self.root, filas)
        self.v.geometry("900x400")
        self.v.update()

    def tearDown(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass
        gc.collect()

    def test_pasos_de_la_rueda(self):
        from app.ui.rueda_raton import pasos
        self.assertEqual([pasos(-120), pasos(120), pasos(-240), pasos(-30), pasos(30), pasos(0)], [1, -1, 2, 1, -1, 0])

    def test_la_rueda_sobre_una_fila_mueve_la_tabla(self):
        celda = self.v._celdas[30005]
        self.assertEqual(self.v._canvas.yview()[0], 0.0)
        celda.event_generate("<MouseWheel>", delta=-120 * 5, x=5, y=5)
        self.v.update()
        self.assertGreater(self.v._canvas.yview()[0], 0.0)

    def test_al_bajar_con_intro_la_tabla_acompana(self):
        orden = self.v._filas_visibles()
        for dali in orden[:-1]:
            self.v._siguiente(dali, 1)
        self.v.update()
        ultima = self.v._celdas[orden[-1]]
        y_ultima = ultima.winfo_rooty() - self.v._canvas.winfo_rooty()
        self.assertGreater(self.v._canvas.yview()[0], 0.5)
        self.assertLessEqual(y_ultima + ultima.winfo_height(), self.v._canvas.winfo_height() + 1)   # se ve entera

    def test_sale_ya_con_su_tamano(self):
        self.assertEqual(self.v.state(), "normal")
        self.assertGreater(self.v.winfo_width(), 300)


class TestFormulas(unittest.TestCase):
    """(v10.4.62, petición de Víctor, 5 dic 2026) La casilla acepta una fórmula simple como en Excel (=a/b)."""

    def test_calcula_como_excel(self):
        self.assertEqual(EQ.calcular_formula("=1000/12"), "83.333333")
        self.assertEqual(EQ.calcular_formula("= 5/2"), "2.5")
        self.assertEqual(EQ.calcular_formula("=0,5*2"), "1")
        self.assertEqual(EQ.calcular_formula("=(1+1)/4"), "0.5")
        self.assertEqual(EQ.calcular_formula("=12"), "12")
        self.assertEqual(EQ.validar("=1000/12"), "83.333333")
        self.assertEqual(EQ.mostrar(EQ.validar("=3/4")), "0,75")

    def test_lo_que_no_vale(self):
        for malo in ("=", "=1/0", "=2-5", "=abc", "=__import__('os')", "=2**10", "=1/", "=" + "1+" * 60 + "1"):
            with self.assertRaises(ValueError, msg=malo):
                EQ.calcular_formula(malo)
            with self.assertRaises(ValueError):
                EQ.validar(malo)
        self.assertIn(30196, EQ.errores({30196: "=1/0"}))

    def test_cambios_con_formula(self):
        filas = [{"dali": 1, "conversion": None, "en_catalogo": True}]
        self.assertEqual(EQ.cambios(filas, {1: "=1000/8"}), {1: "125"})


@unittest.skipUnless(HAY_TK, "sin tkinter")
class TestFormulaEnLaVentana(unittest.TestCase):
    def setUp(self):
        self.root = tk.Tk()
        self.root.geometry("200x100+0+0")
        from app.ui.ventana_equivalencias import VentanaEquivalencias
        filas = [{"dali": d, "nombre_dali": "DEMO", "ud_dali": "CAJA", "sap": "10500000", "nombre_sap": "DEMO",
                  "ud_sap": "UN", "conversion": None, "en_catalogo": True} for d in (1, 2)]
        self.cerrado = []
        self.v = VentanaEquivalencias(self.root, filas, al_cerrar=self.cerrado.append)
        self.v.update()

    def tearDown(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass
        gc.collect()

    def test_intro_sustituye_la_formula_por_su_resultado(self):
        self.v._vars[1].set("=1000/12")
        self.assertEqual(self.v._chips["camb"].cget("text"), "1")      # ya cuenta mientras se escribe
        self.v._siguiente(1, 1)
        self.assertEqual(self.v._vars[1].get(), "83,333333")
        self.v._guardar()
        self.assertEqual(self.cerrado, [{1: "83.333333"}])

    def test_formula_que_no_vale_se_queda_y_no_deja_guardar(self):
        self.v._vars[2].set("=1/0")
        self.v._siguiente(2, -1)
        self.assertEqual(self.v._vars[2].get(), "=1/0")
        self.assertEqual(str(self.v._btn_guardar.cget("state")), "disabled")
        self.assertIn("divide entre 0", self.v._lbl_estado.cget("text"))


class TestLecturaRapida(unittest.TestCase):
    """(v10.4.64, petición de Víctor) La ventana lee el catálogo directamente del XML: mismo resultado que openpyxl."""

    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.cat = os.path.join(self.dir.name, "catalogo-dali-completo.xlsx")
        _excel(self.cat, CATALOGO + [{"Código DALI": 30300, "Descripción - DALI": "QUESO DEMO", "Unidad - DALI": "PIEZA",
                                      "Código SAP": 10100009, "Unidad SAP": "KG", "Conversión DALI - SAP": 0.7},
                                     {"Código DALI": 30400, "Descripción - DALI": "AGUA DEMO",
                                      "Conversión DALI - SAP": "NO"}])

    def tearDown(self):
        self.dir.cleanup()

    def test_igual_que_openpyxl(self):
        from app.comun import catalogo_local
        normal = dict(catalogo_local.leer_catalogo(self.cat))
        rapido = EQ.leer_catalogo_rapido(self.cat)
        self.assertEqual(set(normal), set(rapido))
        for dali, datos in normal.items():
            for k in EQ.CLAVES_VENTANA:
                self.assertEqual(rapido[dali].get(k), datos.get(k), (dali, k))
        self.assertEqual(rapido[30300]["conversion"], 0.7)
        self.assertEqual(rapido[30400]["conversion"], "NO")

    def test_solo_los_dali_pedidos(self):
        self.assertEqual(sorted(EQ.leer_catalogo_rapido(self.cat, [30168, 30400, 99999])), [30168, 30400])

    def test_si_falla_lee_como_siempre(self):
        from unittest import mock
        with mock.patch.object(EQ, "leer_catalogo_rapido", side_effect=ValueError("raro")):
            datos = EQ.leer_catalogo_para_ventana(self.cat, [30196])
        self.assertEqual(list(datos), [30196])
        self.assertEqual(datos[30196]["unidad_sap"], "L")


@unittest.skipUnless(HAY_TK, "sin tkinter")
class TestCargaPorPartes(unittest.TestCase):
    """(v10.4.64) Sale al momento con lo de la tarifa (casillas bloqueadas) y se completa al leer el catálogo; con
    muchas filas, se pintan por tandas."""

    def setUp(self):
        self.root = tk.Tk()
        self.root.geometry("200x100+0+0")

    def tearDown(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass
        gc.collect()

    def test_cargando_y_completar(self):
        from app.ui.ventana_equivalencias import VentanaEquivalencias
        codigos = [(30196, "10100002", "ACEITE", "GARRAFA"), (30168, "10100001", "LECHUGA", "KG")]
        v = VentanaEquivalencias(self.root, EQ.filas_ventana(codigos, {}), cargando=True)
        v.update()
        self.assertEqual(str(v._celdas[30196].cget("state")), "disabled")
        self.assertIn("Leyendo", v._lbl_estado.cget("text"))
        catalogo = {30196: {"descripcion": "ACEITE DEMO", "unidad": "GARRAFA", "cod_sap": 10100002,
                            "desc_sap": "ACEITE", "unidad_sap": "L", "conversion": None}}
        v.completar(EQ.filas_ventana(codigos, catalogo))
        v.update()
        self.assertEqual(str(v._celdas[30196].cget("state")), "normal")
        v._vars[30196].set("5")
        self.assertEqual(str(v._btn_guardar.cget("state")), "normal")

    def test_error_de_carga(self):
        from app.ui.ventana_equivalencias import VentanaEquivalencias
        v = VentanaEquivalencias(self.root, EQ.filas_ventana([(1, "", "X", "UN")], {}), cargando=True)
        v.error_de_carga("archivo dañado")
        self.assertIn("archivo dañado", v._lbl_estado.cget("text"))
        self.assertEqual(str(v._btn_guardar.cget("state")), "disabled")

    def test_muchas_filas_por_tandas(self):
        from app.ui.ventana_equivalencias import VentanaEquivalencias
        filas = [{"dali": i, "nombre_dali": "DEMO", "ud_dali": "KG", "sap": "1", "nombre_sap": "DEMO", "ud_sap": "KG",
                  "conversion": "1", "en_catalogo": True} for i in range(200)]
        v = VentanaEquivalencias(self.root, filas)
        self.assertTrue(v.pintando())
        self.assertLess(len(v._filas_visibles()), 200)
        for _ in range(200):
            if not v.pintando():
                break
            v.update()
        self.assertFalse(v.pintando())
        self.assertEqual(len(v._filas_visibles()), 200)


@unittest.skipUnless(HAY_TK, "sin tkinter")
class TestSiempreDelante(unittest.TestCase):
    """(v10.4.82, caso real: CADELSA, 21 dic 2026) La ventana quedó detrás de la Consola maximizada y la Consola
    parecía colgada. Es hija de la Consola desde que sale, vuelve delante al completarse y al activar la Consola."""

    def setUp(self):
        self.root = tk.Tk()
        self.root.geometry("200x100+0+0")

    def tearDown(self):
        try:
            self.root.destroy()
        except tk.TclError:
            pass
        gc.collect()

    def _ventana(self, **kw):
        from app.ui.ventana_equivalencias import VentanaEquivalencias
        return VentanaEquivalencias(self.root, EQ.filas_ventana([(30168, "10100001", "LECHUGA", "KG")], {}), **kw)

    def test_hija_de_la_consola(self):
        v = self._ventana()
        self.assertEqual(str(v.transient()), str(self.root))
        self.assertEqual(v.state(), "normal")

    def test_al_completarse_vuelve_delante(self):
        v = self._ventana(cargando=True)
        llamadas = []
        v.traer_delante = lambda: llamadas.append(1)
        v.completar(EQ.filas_ventana([(30168, "10100001", "LECHUGA", "KG")], {}))
        self.assertEqual(llamadas, [1])

    def test_traer_delante_la_saca_si_estaba_oculta(self):
        v = self._ventana()
        v.withdraw()
        v.traer_delante()
        self.assertEqual(v.state(), "normal")

    def test_al_activar_la_consola_vuelve_delante(self):
        from app.principal.accion_tarifa import AccionesTarifa
        app = object.__new__(AccionesTarifa)
        llamadas = []

        class VentanaFalsa:
            def winfo_exists(self):
                return True

            def traer_delante(self):
                llamadas.append(1)
        app._ventana_equivalencias = VentanaFalsa()
        app.after_idle = lambda fn: fn()
        app._eq_traer_delante()
        self.assertEqual(llamadas, [1])
        app._ventana_equivalencias = None          # cerrada: no hace nada
        app._eq_traer_delante()
        self.assertEqual(llamadas, [1])

    def test_el_enganche_de_la_consola_se_pone_una_vez(self):
        from app.principal.accion_tarifa import AccionesTarifa
        app = object.__new__(AccionesTarifa)
        enganches = []
        app.bind = lambda ev, fn, add=None: enganches.append(ev)
        app._eq_enganchar_consola()
        app._eq_enganchar_consola()
        self.assertEqual(sorted(enganches), ["<Button-1>", "<FocusIn>", "<Map>"])
