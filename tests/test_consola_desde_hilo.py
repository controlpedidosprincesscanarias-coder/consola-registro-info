# -*- coding: utf-8 -*-
"""El separador y el borrado de la consola y la barra de progreso llamados desde un hilo se programan en el hilo principal (30 dic 2026):
«INICIO DE BÚSQUEDA» se escribía desde el hilo de _buscar y Tk podía cerrar la app (se vio al hacer las capturas del
manual, con «Segmentation fault»). Sin pantalla: la consola es un objeto sin __init__ con el texto simulado.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import threading
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
try:
    from app.comun.tarifa_core import CanvasProgressBar, ConsolaLog
    HAY_TK = True
except ImportError:            # sin tkinter
    HAY_TK = False


@unittest.skipUnless(HAY_TK, "sin tkinter")
class TestConsolaDesdeHilo(unittest.TestCase):
    def consola(self):
        c = object.__new__(ConsolaLog)
        c.txt = mock.Mock()
        c.after = mock.Mock()
        return c

    def en_hilo(self, fn):
        h = threading.Thread(target=fn)
        h.start()
        h.join()

    def test_separador_desde_un_hilo_no_toca_tk(self):
        c = self.consola()
        self.en_hilo(lambda: c.separador("INICIO DE BÚSQUEDA"))
        c.txt.insert.assert_not_called()
        c.after.assert_called_once()
        c.after.call_args[0][1]()            # lo que se ejecutará en el hilo principal
        self.assertIn("INICIO DE BÚSQUEDA", c.txt.insert.call_args[0][1])

    def test_limpiar_desde_un_hilo_no_toca_tk(self):
        c = self.consola()
        self.en_hilo(c.limpiar)
        c.txt.delete.assert_not_called()
        c.after.assert_called_once()

    def test_desde_el_hilo_principal_escribe_al_momento(self):
        c = self.consola()
        c.separador("PROYECTO CREADO")
        c.after.assert_not_called()
        c.txt.insert.assert_called_once()

    def test_la_barra_desde_un_hilo_no_toca_tk(self):
        b = object.__new__(CanvasProgressBar)
        b.after = mock.Mock()
        b._lbl_pct = mock.Mock()
        b._lbl_estado = mock.Mock()
        for llamar in (lambda: b.set(10, 100, "Verificando carpetas..."), lambda: b.indeterminate("Trayendo..."),
                       lambda: b.reset(), lambda: b.completado(), lambda: b.ocupar("Enviando..."), b.liberar):
            self.en_hilo(llamar)
        b._lbl_pct.config.assert_not_called()
        b._lbl_estado.config.assert_not_called()
        self.assertEqual(b.after.call_count, 6)


if __name__ == "__main__":
    unittest.main()
