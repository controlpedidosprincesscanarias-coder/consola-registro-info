# -*- coding: utf-8 -*-
"""(1 dic 2026, petición de Víctor: «pienso que este aviso ya no es necesario, las nuevas versiones tienen info y
ventanas mucho más informativas») La Acción 3 ya no abre «Completado con advertencias»: lo que decía va a la consola.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import unittest

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


class SinVentanaCompletadoConAdvertencias(unittest.TestCase):
    def test_no_queda_en_el_codigo(self):
        for carpeta, _d, archivos in os.walk(os.path.join(RAIZ, "app")):
            for nombre in archivos:
                if nombre.endswith(".py"):
                    with open(os.path.join(carpeta, nombre), encoding="utf-8") as f:
                        self.assertNotIn("Completado con advertencias", f.read(), nombre)


if __name__ == "__main__":
    unittest.main()
