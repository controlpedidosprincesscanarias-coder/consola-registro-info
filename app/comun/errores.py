# -*- coding: utf-8 -*-
"""
errores.py — (v10.4.70) Registro de los errores inesperados de la Consola, sin tkinter.

Motivo (auditoría del 9 dic 2026): la Consola hace casi todo su trabajo en hilos de fondo (29 en total) y en
llamadas de Tk. Si una de ellas fallaba sin capturar el error, Python lo escribía en una consola que el .exe
(--windowed) no tiene: no quedaba rastro y la barra se quedaba girando («se ha quedado colgada»).

Ahora `instalar_en_hilos` engancha `threading.excepthook` y la App engancha `report_callback_exception` de Tk;
los dos llaman a `App._registrar_error_inesperado`, que escribe el error en la consola (ERROR) y, con
`guardar`, en RECURSOS/consola_errores.txt (archivo compartido por todos los PC del proyecto, con usuario y
equipo, para poder mandarlo cuando algo falle). Pruebas: tests/test_errores.py.

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.
"""
import getpass
import os
import socket
import threading
import traceback
from datetime import datetime

NOMBRE_ARCHIVO = "consola_errores.txt"
TAMANO_MAXIMO = 1024 * 1024        # 1 MB: al pasarlo se guarda solo la mitad más reciente


def texto_error(tipo, exc, tb, origen=""):
    """Las líneas del error, la última (la más útil) primero en la consola: (resumen, detalle completo)."""
    resumen = "".join(traceback.format_exception_only(tipo, exc)).strip() or getattr(tipo, "__name__", "Error")
    detalle = "".join(traceback.format_exception(tipo, exc, tb)).rstrip()
    if origen:
        resumen = f"{resumen}  [{origen}]"
    return resumen, detalle


def donde(detalle, cuantas=3):
    """Las últimas `cuantas` posiciones del error («archivo.py, línea N, en función»), para la consola."""
    lineas = []
    for linea in detalle.splitlines():
        linea = linea.strip()
        if linea.startswith('File "'):
            ruta, _, resto = linea[6:].partition('"')
            lineas.append(f"{os.path.basename(ruta)}{resto}")
    return lineas[-cuantas:]


def _quien():
    try:
        usuario = getpass.getuser()
    except Exception:  # noqa: BLE001 — sin usuario no se deja de guardar el error
        usuario = "?"
    try:
        equipo = socket.gethostname()
    except Exception:  # noqa: BLE001
        equipo = "?"
    return usuario, equipo


def guardar(carpeta_recursos, version, resumen, detalle, ahora=None, quien=None):
    """Añade el error a RECURSOS/consola_errores.txt. Devuelve la ruta o None si no se pudo (nunca lanza)."""
    if not carpeta_recursos or not os.path.isdir(carpeta_recursos):
        return None
    ruta = os.path.join(carpeta_recursos, NOMBRE_ARCHIVO)
    usuario, equipo = quien or _quien()
    momento = (ahora or datetime.now()).strftime("%d/%m/%Y %H:%M:%S")
    bloque = (f"==== {momento} · {usuario} en {equipo} · Consola {version}\n"
              f"{resumen}\n{detalle}\n\n")
    try:
        _recortar_si_grande(ruta)
        with open(ruta, "a", encoding="utf-8") as f:
            f.write(bloque)
        return ruta
    except OSError:
        return None


def _recortar_si_grande(ruta, maximo=TAMANO_MAXIMO):
    try:
        if os.path.getsize(ruta) <= maximo:
            return
        with open(ruta, encoding="utf-8", errors="replace") as f:
            texto = f.read()
        resto = texto[-(maximo // 2):]
        corte = resto.find("\n==== ")
        resto = resto[corte + 1:] if corte >= 0 else resto
        with open(ruta, "w", encoding="utf-8") as f:
            f.write(resto)
    except OSError:
        pass


def instalar_en_hilos(registrar):
    """Engancha threading.excepthook: un error sin capturar en un hilo llama a registrar(origen, tipo, exc, tb).
    Se sigue llamando al gancho anterior (sale en la terminal al lanzar con «python tarifa_app.py»)."""
    anterior = threading.excepthook

    def _gancho(args):
        if args.exc_type is SystemExit:
            return
        try:
            nombre = getattr(args.thread, "name", "") or "hilo"
            registrar(f"hilo {nombre}", args.exc_type, args.exc_value, args.exc_traceback)
        except Exception:  # noqa: BLE001 — registrar nunca debe provocar otro error
            pass
        try:
            anterior(args)
        except Exception:  # noqa: BLE001
            pass

    threading.excepthook = _gancho
    return _gancho
