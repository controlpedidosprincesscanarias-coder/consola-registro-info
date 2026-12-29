# -*- coding: utf-8 -*-
"""(v10.4.86) Un código SAP que baja de Catálogo Asignaciones y no es un número se avisa en la consola; si la
descripción sí lo es, se dice que parecen cambiados de sitio (caso real del 29 dic 2026, datos inventados aquí).

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from app.comun import catalogo_web as W  # noqa: E402


class CodigoSapRaro(unittest.TestCase):
    def test_detecta_los_que_no_son_numero(self):
        bajar = {19579: {"codigo_sap": "GIN DEMO 0,70 L", "descripcion_sap": "10200598"},
                 3983: {"codigo_sap": "10502736", "descripcion_sap": "QUEMADOR DEMO"},
                 4000: {"codigo_sap": 10502737.0},
                 5000: {"precio": 1.5},
                 6000: {"codigo_sap": "AB-12", "descripcion_sap": "OTRA COSA"}}
        raros = W.codigos_sap_raros(bajar)
        self.assertEqual([r[0] for r in raros], [19579, 6000])
        self.assertIn("cambiados de sitio", W.texto_codigo_sap_raro(*raros[0]))
        self.assertNotIn("cambiados de sitio", W.texto_codigo_sap_raro(*raros[1]))

    def test_se_avisa_al_traer_de_la_web(self):
        ruta = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                            "app", "principal", "publicar_catalogo_web.py")
        with open(ruta, encoding="utf-8") as f:
            src = f.read()
        self.assertIn("W.codigos_sap_raros(fus[\"bajar\"])", src)


if __name__ == "__main__":
    unittest.main()
