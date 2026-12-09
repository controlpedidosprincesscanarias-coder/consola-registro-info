# -*- coding: utf-8 -*-
"""Pruebas de los errores que antes se ignoraban sin decir nada (v10.4.74).

Cada `except Exception: pass` que queda en la Consola lleva su motivo en la misma línea, y los que escondían
problemas reales ahora avisan: configuración dañada o que no se guarda, huecos de códigos DALI sin comprobar,
descripciones de un [INCOMPLETO] sin leer, RINFO a medias que no se puede borrar, un paso perdido en _safe_after
y el botón «Abrir» del RINFO terminado.

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.
"""
import ast
import glob
import json
import os
import sys
import tempfile
import threading
import unittest
from unittest import mock

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)

try:
    import tkinter  # noqa: F401
    HAY_TK = True
except ImportError:
    HAY_TK = False


def _silenciosos_sin_motivo():
    """`except Exception/BaseException/desnudo: pass` sin comentario en la línea del except."""
    faltan = []
    archivos = sorted(glob.glob(os.path.join(RAIZ, "app", "**", "*.py"), recursive=True))
    archivos.append(os.path.join(RAIZ, "tarifa_app.py"))
    for ruta in archivos:
        with open(ruta, encoding="utf-8") as f:
            texto = f.read()
        lineas = texto.splitlines()
        for nodo in ast.walk(ast.parse(texto)):
            if not isinstance(nodo, ast.ExceptHandler):
                continue
            if not all(isinstance(b, ast.Pass) for b in nodo.body):
                continue
            tipo = ast.unparse(nodo.type) if nodo.type else ""
            if tipo in ("", "Exception", "BaseException") and "#" not in lineas[nodo.lineno - 1]:
                faltan.append(f"{os.path.relpath(ruta, RAIZ)}:{nodo.lineno}")
    return faltan


class TestSinSilenciosSinMotivo(unittest.TestCase):
    def test_cada_except_que_ignora_todo_dice_por_que(self):
        self.assertEqual(
            _silenciosos_sin_motivo(), [],
            "Un `except Exception: pass` nuevo tiene que decir en su línea por qué no importa el error "
            "(`# noqa: BLE001 — motivo`) o, mejor, avisar en la consola.")


class TestConfiguracion(unittest.TestCase):
    def setUp(self):
        from app.comun import tarifa_core
        self.tc = tarifa_core
        self.tmp = tempfile.TemporaryDirectory()
        self.ruta = os.path.join(self.tmp.name, "tarifa_config.json")
        self._parche = mock.patch.object(tarifa_core, "get_config_path", return_value=self.ruta)
        self._parche.start()
        tarifa_core.AVISOS_CONFIG.clear()
        tarifa_core._ULTIMO_AVISO_GUARDAR[0] = None

    def tearDown(self):
        self._parche.stop()
        self.tc.AVISOS_CONFIG.clear()
        self.tmp.cleanup()

    def test_sin_archivo_no_avisa(self):
        self.assertEqual(self.tc.cargar_config(), {})
        self.assertEqual(self.tc.AVISOS_CONFIG, [])

    def test_bien_se_lee(self):
        with open(self.ruta, "w", encoding="utf-8") as f:
            json.dump({"carpeta_proyecto": "G:/P"}, f)
        self.assertEqual(self.tc.cargar_config(), {"carpeta_proyecto": "G:/P"})
        self.assertEqual(self.tc.AVISOS_CONFIG, [])

    def test_danado_avisa_y_guarda_copia(self):
        with open(self.ruta, "w", encoding="utf-8") as f:
            f.write('{"carpeta_proyecto": "G:/P"')          # cortado
        self.assertEqual(self.tc.cargar_config(), {})
        self.assertEqual(len(self.tc.AVISOS_CONFIG), 1)
        self.assertIn("No se pudo leer la configuración", self.tc.AVISOS_CONFIG[0])
        copia = os.path.join(self.tmp.name, "tarifa_config.dañado.json")
        self.assertTrue(os.path.isfile(copia))
        self.assertIn("tarifa_config.dañado.json", self.tc.AVISOS_CONFIG[0])

    def test_no_es_diccionario(self):
        with open(self.ruta, "w", encoding="utf-8") as f:
            json.dump([1, 2], f)
        self.assertEqual(self.tc.cargar_config(), {})
        self.assertEqual(len(self.tc.AVISOS_CONFIG), 1)

    def test_no_se_puede_guardar_avisa_una_vez(self):
        with mock.patch.object(self.tc, "get_config_path",
                               return_value=os.path.join(self.tmp.name, "no", "existe", "c.json")):
            self.tc.guardar_config({"a": 1})
            self.tc.guardar_config({"a": 2})
        self.assertEqual(len(self.tc.AVISOS_CONFIG), 1)
        self.assertIn("No se pudo guardar la configuración", self.tc.AVISOS_CONFIG[0])
        self.tc.guardar_config({"a": 3})                  # vuelve a poder: se escribe
        with open(self.ruta, encoding="utf-8") as f:
            self.assertEqual(json.load(f), {"a": 3})

    def test_la_consola_los_ensena_una_vez(self):
        from app.principal.interfaz import InterfazApp
        app = object.__new__(InterfazApp)
        escritos = []
        app.log_consola = lambda texto, nivel="INFO": escritos.append((nivel, texto))
        self.tc.AVISOS_CONFIG.append("aviso de prueba")
        app._avisos_de_configuracion()
        app._avisos_de_configuracion()
        self.assertEqual(escritos, [("WARN", "⚠  aviso de prueba")])


class TestHuecosDali(unittest.TestCase):
    def test_codigo_que_no_es_numero_avisa(self):
        import pandas as pd
        from app.acciones.organizar_dali import detectar_codigos_faltantes
        escritos = []
        df = pd.DataFrame({"CODIGO": ["1", "X2"]})
        saltos, faltan = detectar_codigos_faltantes(df, 0, lambda t, n="INFO": escritos.append((n, t)))
        self.assertEqual((saltos, faltan), ([], []))
        self.assertTrue(any(n == "WARN" and "No se pudieron comprobar" in t for n, t in escritos), escritos)

    def test_con_numeros_sigue_igual(self):
        import pandas as pd
        from app.acciones.organizar_dali import detectar_codigos_faltantes
        escritos = []
        df = pd.DataFrame({"CODIGO": [1, 2, 5]})
        saltos, faltan = detectar_codigos_faltantes(df, 5, lambda t, n="INFO": escritos.append((n, t)))
        self.assertEqual(faltan, [3, 4])
        self.assertEqual(saltos, [(3, 4, 2)])
        self.assertFalse(any("No se pudieron comprobar" in t for _, t in escritos))


@unittest.skipUnless(HAY_TK, "sin tkinter")
class TestRinfo(unittest.TestCase):
    def _intentar_eliminar_que_falla(self, modulo, clase):
        import importlib
        mod = importlib.import_module(modulo)
        obj = object.__new__(getattr(mod, clase))
        obj._parent = None
        escritos = []
        with tempfile.TemporaryDirectory() as tmp:
            ruta = os.path.join(tmp, "RINFO X.xlsx")
            open(ruta, "w").close()
            with mock.patch.object(mod, "_log", lambda _a, t, n="INFO": escritos.append((n, t))), \
                    mock.patch.object(mod.os, "remove", side_effect=PermissionError("en uso")):
                obj._intentar_eliminar(ruta)
        self.assertEqual(len(escritos), 1)
        self.assertEqual(escritos[0][0], "WARN")
        self.assertIn("RINFO X.xlsx", escritos[0][1])

    def test_archivo_a_medias_creador(self):
        self._intentar_eliminar_que_falla("app.rinfo.creador_rinfo", "CreadorRINFO")

    def test_archivo_a_medias_generador(self):
        self._intentar_eliminar_que_falla("app.rinfo.generador_existente", "GeneradorDesdeExistente")

    def test_safe_after_pasa_el_error_al_registro(self):
        from app.rinfo.comun_rinfo import _safe_after
        recibidos = []

        def falla():
            raise ValueError("paso perdido")

        with mock.patch.object(threading, "excepthook", lambda args: recibidos.append(args.exc_value)):
            _safe_after(None, falla)                        # sin widget: se ejecuta aquí y falla
        self.assertEqual([str(e) for e in recibidos], ["paso perdido"])

    def test_abrir_rinfo_que_falla_avisa(self):
        from app.rinfo import ventanas_rinfo as VR
        for clase in ("VentanaConfirmacionGenerado", "VentanaConfirmacionRINFO"):
            obj = object.__new__(getattr(VR, clase))
            obj._ruta_nuevo = "G:/TARIFAS/RINFO X.xlsx"
            cerrada = []
            obj._cerrar = lambda: cerrada.append(True)
            with mock.patch.object(VR, "abrir_con_su_programa", side_effect=OSError("sin Excel")), \
                    mock.patch.object(VR.messagebox, "showwarning") as aviso:
                obj._abrir_y_cerrar()
            self.assertEqual(aviso.call_count, 1, clase)
            self.assertIn("sin Excel", aviso.call_args[0][1])
            self.assertEqual(cerrada, [True])

    def test_abrir_rinfo_bien(self):
        from app.rinfo import ventanas_rinfo as VR
        obj = object.__new__(VR.VentanaConfirmacionRINFO)
        obj._ruta_nuevo = "G:/TARIFAS/RINFO X.xlsx"
        obj._cerrar = lambda: None
        with mock.patch.object(VR, "abrir_con_su_programa") as abrir, \
                mock.patch.object(VR.messagebox, "showwarning") as aviso:
            obj._abrir_y_cerrar()
        abrir.assert_called_once_with("G:/TARIFAS/RINFO X.xlsx")
        aviso.assert_not_called()


if __name__ == "__main__":
    unittest.main()
