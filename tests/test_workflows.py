# -*- coding: utf-8 -*-
"""Pruebas de los workflows de GitHub (v10.4.76): acciones fijadas por su commit y firma opcional antes del SHA-256.

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.
"""
import glob
import os
import re
import unittest

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WORKFLOWS = sorted(glob.glob(os.path.join(RAIZ, ".github", "workflows", "*.yml")))


def _leer(ruta):
    with open(ruta, encoding="utf-8") as f:
        return f.read()


class TestWorkflows(unittest.TestCase):
    def test_hay_workflows(self):
        nombres = {os.path.basename(r) for r in WORKFLOWS}
        self.assertTrue({"compilar.yml", "pruebas.yml"} <= nombres, nombres)

    def test_acciones_fijadas_por_commit(self):
        """Una etiqueta (@v5) se puede mover; un commit no. La versión va en el comentario."""
        for ruta in WORKFLOWS:
            for n, linea in enumerate(_leer(ruta).splitlines(), 1):
                m = re.search(r"uses:\s*(\S+)", linea)
                if not m or m.group(1).startswith("./"):
                    continue
                self.assertRegex(m.group(1), r"^[\w.-]+/[\w.-]+@[0-9a-f]{40}$",
                                 f"{os.path.basename(ruta)}:{n} no está fijada por commit: {linea.strip()}")
                self.assertRegex(linea, r"#\s*v\d", f"{os.path.basename(ruta)}:{n} sin la versión en el comentario")

    def test_firma_antes_del_sha256_y_sin_secretos_escritos(self):
        texto = _leer(os.path.join(RAIZ, ".github", "workflows", "compilar.yml"))
        firma = texto.index("Firmar el ejecutable")
        sha = texto.index("Calcular el SHA-256")
        subir = texto.index("Guardar el ejecutable como descarga")
        self.assertLess(firma, sha, "el .sha256 tiene que ser del .exe ya firmado")
        self.assertLess(sha, subir)
        self.assertIn("secrets.FIRMA_PFX_BASE64", texto)
        self.assertIn("Remove-Item $pfx", texto)                 # el certificado no queda en el equipo
        self.assertIn("exit 0", texto[firma:sha])                # sin certificado no falla la compilación

    def test_nunca_publica_la_release(self):
        texto = _leer(os.path.join(RAIZ, ".github", "workflows", "compilar.yml"))
        self.assertIn("--draft", texto)
        self.assertNotIn("gh release edit", texto)
        self.assertIn("workflow_dispatch", texto)
        self.assertNotRegex(texto, r"(?m)^on:\s*\n\s*(push|pull_request):")


if __name__ == "__main__":
    unittest.main()
