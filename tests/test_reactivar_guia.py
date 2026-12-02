# -*- coding: utf-8 -*-
"""(2 dic 2026, petición de Víctor) «Materiales a reactivar manualmente en SAP»: la guía paso a paso con imágenes
(«Borrar registro info de compras», primera pantalla con proveedor y material + Intro, casillas de borrado) y el
código, el registro info y el proveedor copiables con el botón derecho.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import sys
import unittest

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, RAIZ)

IMAGENES = ("guia_borrar_registro_app.png", "guia_borrar_registro_acceso.png", "guia_borrar_registro_peticiones.png")


def _hay_pantalla():
    try:
        import tkinter as tk
        r = tk.Tk()
        r.destroy()
        return True
    except Exception:  # noqa: BLE001
        return False


class Imagenes(unittest.TestCase):
    def test_estan_en_assets_y_en_el_exe(self):
        with open(os.path.join(RAIZ, "build_exe.py"), encoding="utf-8") as f:
            build = f.read()
        for img in IMAGENES:
            self.assertTrue(os.path.isfile(os.path.join(RAIZ, "assets", img)), img)
            self.assertIn(f'"{img}"', build)


@unittest.skipUnless(_hay_pantalla(), "necesita tkinter y pantalla")
class Ventana(unittest.TestCase):
    def test_pasos_imagenes_y_campos_copiables(self):
        import tkinter as tk
        from app.rinfo.ventanas_rinfo import VentanaMaterialesParaReactivar
        from app.ui import clic_derecho
        root = tk.Tk()
        root.withdraw()
        clic_derecho.activar(root)
        try:
            v = VentanaMaterialesParaReactivar(root, {"10509003": "5300009991"}, {"10509003": "GRAPAS DEMO"},
                                               {"10509003": ["0110", "0120"]},
                                               proveedor=("1009999", "SUMINISTROS DEMO SL"))
            v.update()
            textos = []
            pila = list(v.winfo_children())
            while pila:
                w = pila.pop()
                pila.extend(w.winfo_children())
                if w.winfo_class() == "Label":
                    textos.append(str(w.cget("text")))
            todo = "\n".join(textos)
            self.assertIn("Borrar registro info de compras", todo)
            # (2 dic 2026, corrección de Víctor) proveedor o registro info, material y org. compras obligatorios,
            # un centro cada vez, Grabar y repetir por centro
            self.assertIn("Proveedor o Registro info", todo)
            self.assertIn("Material y Org.compras", todo)
            self.assertIn("pulsa Intro", todo)
            self.assertIn("«Grabar»", todo)
            self.assertIn("cada centro", todo)
            try:
                from PIL import ImageTk  # noqa: F401
                self.assertEqual(len(v._imgs_pasos), 3)          # una imagen en cada uno de los tres primeros pasos
            except ImportError:                                  # sin ImageTk (algún Linux) no se pintan imágenes
                pass
            copiables = [e.get() for e in v.campos_copiables]
            for t in ("10509003", "5300009991", "1009999"):
                self.assertIn(t, copiables)
            self.assertTrue(all(str(e.cget("state")) == "readonly" for e in v.campos_copiables))
            # el botón derecho lo copia (la regla de toda la Consola)
            campo = next(e for e in v.campos_copiables if e.get() == "5300009991")
            ev = tk.Event()
            ev.widget = campo
            clic_derecho.en_campo(ev)
            self.assertEqual(root.clipboard_get(), "5300009991")
            v.destroy()
        finally:
            root.destroy()


if __name__ == "__main__":
    unittest.main()
