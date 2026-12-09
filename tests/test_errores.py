# -*- coding: utf-8 -*-
"""Pruebas del registro de errores inesperados (v10.4.70, app/comun/errores.py e InterfazApp._registrar_error_inesperado).

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.
"""
import os
import re
import sys
import tempfile
import threading
import unittest
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from app.comun import errores  # noqa: E402

try:
    import tkinter  # noqa: F401
    HAY_TK = True
except ImportError:
    HAY_TK = False

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _error():
    try:
        {}["falta"]
    except KeyError:
        return sys.exc_info()


class TestTexto(unittest.TestCase):
    def test_resumen_y_detalle(self):
        resumen, detalle = errores.texto_error(*_error(), origen="hilo Acción 3")
        self.assertEqual(resumen, "KeyError: 'falta'  [hilo Acción 3]")
        self.assertIn("Traceback", detalle)
        self.assertIn("_error", detalle)

    def test_donde_da_archivo_linea_y_funcion(self):
        _r, detalle = errores.texto_error(*_error())
        lineas = errores.donde(detalle)
        self.assertEqual(len(lineas), 1)
        self.assertTrue(re.fullmatch(r"test_errores\.py, line \d+, in _error", lineas[0]), lineas)


class TestGuardar(unittest.TestCase):
    def test_anade_con_fecha_usuario_y_version(self):
        with tempfile.TemporaryDirectory() as d:
            for _ in range(2):
                ruta = errores.guardar(d, "v 10.4.70", "KeyError: 'x'", "Traceback…",
                                       ahora=datetime(2026, 12, 9, 10, 5), quien=("ana", "PC-01"))
            self.assertEqual(ruta, os.path.join(d, errores.NOMBRE_ARCHIVO))
            with open(ruta, encoding="utf-8") as f:
                texto = f.read()
            self.assertEqual(texto.count("==== 09/12/2026 10:05:00 · ana en PC-01 · Consola v 10.4.70"), 2)
            self.assertIn("KeyError: 'x'\nTraceback…", texto)

    def test_sin_carpeta_no_falla(self):
        self.assertIsNone(errores.guardar("", "v", "r", "d"))
        self.assertIsNone(errores.guardar("/no/existe", "v", "r", "d"))

    def test_recorta_si_pasa_del_maximo(self):
        with tempfile.TemporaryDirectory() as d:
            ruta = os.path.join(d, errores.NOMBRE_ARCHIVO)
            with open(ruta, "w", encoding="utf-8") as f:
                for i in range(400):
                    f.write(f"==== bloque {i}\n" + "x" * 100 + "\n\n")
            errores._recortar_si_grande(ruta, maximo=10_000)
            with open(ruta, encoding="utf-8") as f:
                texto = f.read()
            self.assertLessEqual(len(texto), 5_000)
            self.assertTrue(texto.startswith("==== bloque "))     # empieza en un bloque entero
            self.assertIn("==== bloque 399", texto)                 # se queda lo más reciente


class TestHilos(unittest.TestCase):
    def setUp(self):
        self._anterior = threading.excepthook

    def tearDown(self):
        threading.excepthook = self._anterior

    def test_un_hilo_que_falla_se_registra(self):
        vistos = []
        threading.excepthook = lambda args: None          # que la prueba no ensucie la salida
        errores.instalar_en_hilos(lambda origen, tipo, exc, tb: vistos.append((origen, tipo, str(exc))))
        h = threading.Thread(target=lambda: 1 / 0, name="Acción 3")
        h.start()
        h.join()
        self.assertEqual(vistos, [("hilo Acción 3", ZeroDivisionError, "division by zero")])

    def test_systemexit_no_cuenta_y_un_registro_que_falla_no_rompe(self):
        vistos = []
        threading.excepthook = lambda args: None

        def registrar(*a):
            vistos.append(a)
            raise RuntimeError("al registrar")

        errores.instalar_en_hilos(registrar)
        for destino in (lambda: sys.exit(0), lambda: 1 / 0):
            h = threading.Thread(target=destino)
            h.start()
            h.join()
        self.assertEqual(len(vistos), 1)


@unittest.skipUnless(HAY_TK, "necesita tkinter")
class TestApp(unittest.TestCase):
    def _app(self, carpeta):
        from app.principal.interfaz import InterfazApp

        class Barra:
            def __init__(self):
                self.estados = []

            def reset(self, estado="Listo"):
                self.estados.append(estado)

        app = object.__new__(InterfazApp)
        app.lineas = []
        app._carpeta_proyecto_txt = carpeta
        app._version_para_errores = "v 10.4.70"
        app._barra = Barra()
        app.log_consola = lambda msg, nivel=">>": app.lineas.append((nivel, msg))
        app.after = lambda ms, fn: fn()
        return app

    def test_error_de_hilo_a_consola_archivo_y_barra(self):
        with tempfile.TemporaryDirectory() as d:
            os.makedirs(os.path.join(d, "RECURSOS"))
            app = self._app(d)
            app._registrar_error_inesperado("hilo Acción 3", *_error(), de_hilo=True)
            self.assertEqual(app.lineas[0], ("ERROR", "✖ Error inesperado: KeyError: 'falta'  [hilo Acción 3]"))
            self.assertTrue(any("consola_errores.txt" in m for _n, m in app.lineas))
            self.assertTrue(os.path.isfile(os.path.join(d, "RECURSOS", errores.NOMBRE_ARCHIVO)))
            self.assertEqual(app._barra.estados, ["Error inesperado: ver la consola"])

    def test_error_de_ventana_no_toca_la_barra_y_sin_carpeta_avisa(self):
        app = self._app("")
        app._registrar_error_inesperado("ventana", *_error())
        self.assertEqual(app._barra.estados, [])
        self.assertIn(("WARN", "  No se pudo guardar el detalle (sin carpeta del proyecto)."), app.lineas)

    def test_la_app_lo_instala_al_arrancar(self):
        with open(os.path.join(RAIZ, "tarifa_app.py"), encoding="utf-8") as f:
            texto = f.read()
        self.assertIn("self._instalar_registro_de_errores(APP_VERSION)", texto)


class TestSinShell(unittest.TestCase):
    """(v10.4.70) Nada de shell=True: una ruta con «&» (proveedor «A & B») rompía el comando de abrir el Excel."""

    def test_no_hay_shell_true(self):
        hallados = []
        for base, _dirs, archivos in os.walk(os.path.join(RAIZ, "app")):
            for nombre in archivos:
                if nombre.endswith(".py"):
                    ruta = os.path.join(base, nombre)
                    with open(ruta, encoding="utf-8") as f:
                        for n, linea in enumerate(f, 1):
                            if re.search(r"shell\s*=\s*True", linea.split("#")[0]):
                                hallados.append(f"{ruta}:{n}")
        self.assertEqual(hallados, [])


if __name__ == "__main__":
    unittest.main()
