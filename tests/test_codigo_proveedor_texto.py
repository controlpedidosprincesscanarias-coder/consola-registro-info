# -*- coding: utf-8 -*-
"""(2 dic 2026, caso real UNILEVER) Los códigos del proveedor (EAN de 13 cifras) pasan a la TARIFA final y al catálogo
como texto con todas sus cifras, no como número (Excel los enseñaba «8,71052E+12»).

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import unittest

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)
from app.comun.sap_helpers import codigo_como_texto  # noqa: E402


class CodigoComoTexto(unittest.TestCase):
    def test_ean_y_otros(self):
        self.assertEqual(codigo_como_texto(8710522737132.0), "8710522737132")   # como llega del .xls
        self.assertEqual(codigo_como_texto(8710522737132), "8710522737132")
        self.assertEqual(codigo_como_texto(" 0001234 "), "0001234")            # el texto, tal cual
        self.assertEqual(codigo_como_texto("AB-12"), "AB-12")
        self.assertEqual(codigo_como_texto(12.5), "12.5")
        self.assertIsNone(codigo_como_texto(None))
        self.assertEqual(codigo_como_texto(""), "")

    def test_se_usa_al_escribir_la_tarifa_y_el_catalogo(self):
        with open(os.path.join(RAIZ, "app/tarifas/transformar_tarifa.py"), encoding="utf-8") as f:
            t = f.read()
        self.assertIn("ws.cell(fila_dest, 3).value = codigo_como_texto(col_b)", t)
        self.assertIn('ws.cell(fila_dest, 3).number_format = "@"', t)
        with open(os.path.join(RAIZ, "app/principal/catalogo_dali.py"), encoding="utf-8") as f:
            c = f.read()
        self.assertIn("_cod_prov_tarifa[clave] = codigo_como_texto(v_prov)", c)
        self.assertIn("cod_prov = codigo_como_texto(cod_prov_prev)", c)


if __name__ == "__main__":
    unittest.main()
