# -*- coding: utf-8 -*-
"""(2 dic 2026, petición y decisión de Víctor) El botón 2 queda sombreado hasta que los DOS listados de SAP
(Productos.xlsx y Listas de productos.xlsx) sean más recientes que los cargados la última vez.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import re
import sys
import tempfile
import unittest

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)
from app.comun import listados_sap as L  # noqa: E402


class ListadosNuevos(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = self.tmp.name

    def tearDown(self):
        self.tmp.cleanup()

    def _listado(self, nombre, cuando):
        ruta = os.path.join(self.d, nombre)
        open(ruta, "w").close()
        os.utime(ruta, (cuando, cuando))

    def test_sin_listados_apagado(self):
        self.assertFalse(L.hay_listados_nuevos(self.d))
        self._listado(L.PRODUCTOS, 1000)
        self.assertFalse(L.hay_listados_nuevos(self.d))          # falta uno

    def test_primera_vez_encendido_y_al_cargar_se_apaga(self):
        self._listado(L.PRODUCTOS, 1000)
        self._listado(L.LISTAS, 1000)
        self.assertTrue(L.hay_listados_nuevos(self.d))           # aún no se ha cargado ninguno
        self.assertIsNotNone(L.anotar_cargados(self.d))
        self.assertFalse(L.hay_listados_nuevos(self.d))

    def test_hacen_falta_los_dos_mas_recientes(self):
        self._listado(L.PRODUCTOS, 1000)
        self._listado(L.LISTAS, 1000)
        L.anotar_cargados(self.d)
        self._listado(L.PRODUCTOS, 5000)
        self.assertFalse(L.hay_listados_nuevos(self.d))          # solo uno nuevo: sigue apagado
        self._listado(L.LISTAS, 5000)
        self.assertTrue(L.hay_listados_nuevos(self.d))
        self._listado(L.LISTAS, 1000)                            # uno más antiguo que lo cargado: no
        self.assertFalse(L.hay_listados_nuevos(self.d))

    def test_registro_roto_cuenta_como_sin_cargar(self):
        self._listado(L.PRODUCTOS, 1000)
        self._listado(L.LISTAS, 1000)
        with open(os.path.join(self.d, L.ARCHIVO_CARGADOS), "w") as f:
            f.write("no es json")
        self.assertTrue(L.hay_listados_nuevos(self.d))


class Boton(unittest.TestCase):
    def test_el_boton_2_empieza_sombreado(self):
        with open(os.path.join(RAIZ, "app/principal/interfaz.py"), encoding="utf-8") as f:
            texto = f.read()
        bloque = texto[texto.index('frm_acc, "2"'):texto.index('frm_acc, "3"')]
        self.assertIn('state="disabled"', bloque)
        self.assertTrue(re.search(r"def _refrescar_btn_accion2", texto))

    def test_al_cargar_los_listados_se_apunta(self):
        with open(os.path.join(RAIZ, "app/principal/accion_listado_sap.py"), encoding="utf-8") as f:
            self.assertIn("anotar_cargados(", f.read())


if __name__ == "__main__":
    unittest.main()
