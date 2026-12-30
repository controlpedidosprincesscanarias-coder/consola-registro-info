# -*- coding: utf-8 -*-
"""Pruebas de la conexión con GitHub para las actualizaciones (30 dic 2026, app/comun/actualizaciones.py): el motivo
exacto de un fallo, el reintento con más espera y la vía de Windows (PowerShell, simulado). Sin red.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import socket
import ssl
import subprocess
import sys
import unittest
import urllib.error
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from app.comun import actualizaciones as A  # noqa: E402


class _Resp:
    def __init__(self, cuerpo=b"{}"):
        self.cuerpo = cuerpo

    def read(self, n=-1):
        return self.cuerpo

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False


class Motivo(unittest.TestCase):
    def test_cada_fallo_con_su_motivo_en_castellano(self):
        casos = [
            (urllib.error.URLError(socket.timeout("timed out")), "tiempo agotado"),
            (urllib.error.URLError(ssl.SSLCertVerificationError("certificate verify failed")), "certificado no reconocido"),
            (urllib.error.URLError(socket.gaierror(11001, "getaddrinfo failed")), "DNS"),
            (urllib.error.URLError(ConnectionResetError(10054, "reset")), "conexión se ha cortado"),
            (urllib.error.URLError(OSError("Tunnel connection failed: 403 Forbidden")), "no deja pasar"),
            (urllib.error.HTTPError(A.API_ULTIMA, 407, "Proxy Authentication Required", {}, None), "usuario y contraseña"),
            (TimeoutError("timed out"), "tiempo agotado"),
        ]
        for e, esperado in casos:
            self.assertIn(esperado, A.motivo_red(e), e)
        self.assertIn("a través de Windows: sin permiso", A.motivo_red(A.ErrorRed("tiempo agotado", "sin permiso")))


class Reintento(unittest.TestCase):
    def test_reintenta_esperando_mas(self):
        esperas = []

        def urlopen(req, timeout, context):
            esperas.append(timeout)
            if len(esperas) == 1:
                raise urllib.error.URLError(socket.timeout("timed out"))
            return _Resp(b'{"tag_name": "v10.4.90"}')
        with mock.patch.object(A.urllib.request, "urlopen", side_effect=urlopen):
            self.assertIsNone(A.consultar_ultima())       # sin el .exe en la Release: None, pero ha llegado
        self.assertEqual(esperas, [A.ESPERAS[0], A.ESPERAS[1]])

    def test_un_error_http_no_se_reintenta(self):
        err = urllib.error.HTTPError(A.API_ULTIMA, 403, "rate limit", {}, None)
        with mock.patch.object(A.urllib.request, "urlopen", side_effect=err) as u:
            with self.assertRaises(urllib.error.HTTPError):
                A.consultar_ultima()
        self.assertEqual(u.call_count, 1)

    def test_fuera_de_windows_sin_via_de_windows(self):
        err = urllib.error.URLError(socket.timeout("timed out"))
        with mock.patch.object(A.urllib.request, "urlopen", side_effect=err), \
                mock.patch.object(A, "_por_windows") as pw, mock.patch.object(A.os, "name", "posix"):
            with self.assertRaises(urllib.error.URLError):
                A.consultar_ultima()
        pw.assert_not_called()


class ViaDeWindows(unittest.TestCase):
    def test_si_no_llega_directamente_va_por_windows(self):
        err = urllib.error.URLError(socket.timeout("timed out"))
        with mock.patch.object(A.urllib.request, "urlopen", side_effect=err), \
                mock.patch.object(A, "_por_windows", return_value=_Resp(b'{"tag_name": "v10.4.90"}')) as pw:
            r = A._pedir(A.API_ULTIMA, "application/vnd.github+json", por_windows=True)
        self.assertEqual(r.read(), b'{"tag_name": "v10.4.90"}')
        self.assertEqual(pw.call_args.args[:2], (A.API_ULTIMA, "application/vnd.github+json"))

    def test_si_tampoco_por_windows_se_dicen_los_dos_motivos(self):
        err = urllib.error.URLError(socket.timeout("timed out"))
        with mock.patch.object(A.urllib.request, "urlopen", side_effect=err), \
                mock.patch.object(A, "_por_windows", side_effect=OSError("No es posible conectar con el servidor remoto")):
            with self.assertRaises(A.ErrorRed) as c:
                A._pedir(A.API_ULTIMA, por_windows=True)
        self.assertIn("tiempo agotado", c.exception.directo)
        self.assertIn("No es posible conectar", A.motivo_red(c.exception))

    def test_powershell_descarga_a_un_temporal_que_se_borra_al_cerrar(self):
        def correr(args, **kw):
            orden = args[-1]
            self.assertNotIn("shell", kw)
            ruta = orden.split("-OutFile '")[1].split("'")[0]
            with open(ruta, "wb") as f:
                f.write(b"contenido")
            return subprocess.CompletedProcess(args, 0, "", "")
        with mock.patch.object(A.subprocess, "run", side_effect=correr) as run:
            r = A._por_windows("https://api.github.com/repos/x/y/releases/latest", "application/vnd.github+json")
        orden = run.call_args.args[0]
        self.assertEqual(orden[0], "powershell")
        self.assertIn("DefaultNetworkCredentials", orden[-1])
        self.assertIn("-UserAgent 'ConsolaRegistroInfo'", orden[-1])
        with r:
            self.assertEqual(r.read(), b"contenido")
            self.assertEqual(r.headers["Content-Length"], "9")
            ruta = r._ruta
        self.assertFalse(os.path.exists(ruta))

    def test_powershell_con_error_dice_el_motivo_y_no_deja_restos(self):
        creados = []

        def correr(args, **kw):
            creados.append(args[-1].split("-OutFile '")[1].split("'")[0])
            return subprocess.CompletedProcess(args, 1, "", "No es posible conectar con el servidor remoto\nmás")
        with mock.patch.object(A.subprocess, "run", side_effect=correr):
            with self.assertRaises(OSError) as c:
                A._por_windows("https://github.com/x/y/releases/download/v1/TARIFA_Finder.exe")
        self.assertIn("No es posible conectar", str(c.exception))
        self.assertFalse(os.path.exists(creados[0]))

    def test_solo_direcciones_https_limpias(self):
        for url in ("http://github.com/x", "https://github.com/x'; Remove-Item C:\\", "https://github.com/x y"):
            with self.assertRaises(OSError):
                A._por_windows(url)

    def test_fuera_de_windows_el_proxy_no_se_lee(self):
        with mock.patch.object(A.os, "name", "posix"):
            self.assertEqual(A.proxy_de_windows(), "")


if __name__ == "__main__":
    unittest.main()
