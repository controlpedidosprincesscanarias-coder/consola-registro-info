# -*- coding: utf-8 -*-
"""
bloqueo_catalogo.py — que dos Consolas en PCs distintos no escriban a la vez catalogo-dali-completo.xlsx
(2 dic 2026, petición de Víctor: «cuando somos dos usuarios trabajando a la vez, cada uno con su aplicación…»).

Hasta ahora el bloqueo del catálogo (`App._catalogo_lock`) era un `threading.Lock`: protegía las escrituras dentro de
UNA Consola, pero no veía las de otro PC que trabajara con la misma carpeta del proyecto. `BloqueoCatalogo` se usa
igual (`acquire`/`release`/`with`) y además deja una marca en RECURSOS, `consola_catalogo_en_uso.json`, con quién la
tiene, en qué equipo y desde cuándo:

- La marca se crea con O_CREAT|O_EXCL (si dos PCs llegan a la vez, solo uno la consigue).
- Mientras se tiene, un hilo renueva su «latido» cada minuto. Si una Consola se cierra de golpe, la marca deja de
  latir y a los `CADUCA_MIN` minutos otra Consola la da por abandonada y la toma (lo dice en la consola).
- Quien espera lo dice una vez en la consola («Ana está actualizando el catálogo desde las 10:42…») y vuelve a mirar
  cada pocos segundos.
- Sin carpeta de proyecto o si la marca no se puede escribir (permisos), se sigue solo con el bloqueo local: la marca
  ayuda, pero nunca impide trabajar.

Sin tkinter. Pruebas en tests/test_bloqueo_catalogo.py.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as _dt
import json
import os
import socket
import threading
import time
import uuid

ARCHIVO = "consola_catalogo_en_uso.json"
CADUCA_MIN = 15          # sin latido durante este tiempo, la marca se da por abandonada
LATIDO_S = 60
ESPERA_S = 3


def _ahora():
    return _dt.datetime.now()


def leer(carpeta_recursos):
    """La marca actual ({usuario, equipo, desde, latido, token}) o None. Una marca ilegible cuenta como abandonada
    ({"_rota": True})."""
    ruta = os.path.join(carpeta_recursos, ARCHIVO)
    try:
        with open(ruta, encoding="utf-8") as f:
            return json.load(f)
    except FileNotFoundError:
        return None
    except (OSError, ValueError):
        return {"_rota": True}


def abandonada(info, ahora=None, caduca_min=CADUCA_MIN):
    if not info or info.get("_rota"):
        return True
    try:
        latido = _dt.datetime.fromisoformat(info.get("latido") or info.get("desde"))
    except (TypeError, ValueError):
        return True
    return ((ahora or _ahora()) - latido).total_seconds() > caduca_min * 60


def texto_quien(info):
    """«Ana López (PC-COMPRAS2) desde las 10:42» para los avisos."""
    if not info or info.get("_rota"):
        return "otra Consola"
    hora = ""
    try:
        hora = _dt.datetime.fromisoformat(info.get("desde")).strftime("%H:%M")
    except (TypeError, ValueError):
        pass
    quien = info.get("usuario") or "otra Consola"
    equipo = info.get("equipo")
    return f"{quien}" + (f" ({equipo})" if equipo else "") + (f" desde las {hora}" if hora else "")


class BloqueoCatalogo:
    """Bloqueo del catálogo dentro de la Consola y, con una marca en RECURSOS, entre Consolas de distintos PCs.

    `carpeta_fn()` → carpeta RECURSOS del proyecto (o ""), `quien_fn()` → nombre del usuario, `aviso_fn(texto,
    nivel)` → para la consola. Se usa como un `threading.Lock` (no es reentrante)."""

    def __init__(self, carpeta_fn, quien_fn=None, aviso_fn=None, equipo=None, espera_s=ESPERA_S,
                 latido_s=LATIDO_S, caduca_min=CADUCA_MIN):
        self._local = threading.Lock()
        self._carpeta_fn = carpeta_fn
        self._quien_fn = quien_fn or (lambda: "")
        self._aviso_fn = aviso_fn or (lambda texto, nivel="INFO": None)
        self._equipo = equipo or socket.gethostname()
        self._espera_s, self._latido_s, self._caduca_min = espera_s, latido_s, caduca_min
        self._token = None
        self._carpeta = None
        self._parar_latido = None

    # ── como un Lock ──────────────────────────────────────────────────────────────────────────────────────
    def acquire(self, blocking=True, timeout=-1):
        if not self._local.acquire(blocking, timeout):
            return False
        try:
            if self._tomar_marca(blocking):
                return True
        except Exception:  # noqa: BLE001 — la marca nunca impide trabajar
            return True
        self._local.release()
        return False

    def release(self):
        try:
            self._soltar_marca()
        finally:
            self._local.release()

    def locked(self):
        return self._local.locked()

    def __enter__(self):
        self.acquire()
        return self

    def __exit__(self, *_exc):
        self.release()
        return False

    # ── la marca en RECURSOS ──────────────────────────────────────────────────────────────────────────────
    def _datos(self, desde=None):
        ahora = _ahora().isoformat(timespec="seconds")
        return {"usuario": self._quien_fn() or "", "equipo": self._equipo, "desde": desde or ahora,
                "latido": ahora, "token": self._token}

    def _crear(self, ruta):
        fd = os.open(ruta, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(self._datos(), f, ensure_ascii=False)

    def _tomar_marca(self, blocking):
        carpeta = ""
        try:
            carpeta = self._carpeta_fn() or ""
        except Exception:  # noqa: BLE001
            carpeta = ""
        if not carpeta or not os.path.isdir(carpeta):
            self._carpeta = None
            return True
        ruta = os.path.join(carpeta, ARCHIVO)
        self._token = uuid.uuid4().hex
        avisado = False
        while True:
            try:
                self._crear(ruta)
                break
            except FileExistsError:
                info = leer(carpeta)
                if info is None:
                    continue                         # se soltó entretanto: otra vuelta
                if abandonada(info, caduca_min=self._caduca_min):
                    self._aviso_fn(f"La marca de catálogo en uso de {texto_quien(info)} lleva más de "
                                   f"{self._caduca_min} min sin renovarse (¿se cerró esa Consola?): se toma.", "WARN")
                    try:
                        os.remove(ruta)
                    except OSError:
                        pass
                    continue
                if not blocking:
                    return False
                if not avisado:
                    self._aviso_fn(f"Esperando: {texto_quien(info)} está actualizando el catálogo "
                                   "(catalogo-dali-completo.xlsx). Se seguirá en cuanto termine.", "WARN")
                    avisado = True
                time.sleep(self._espera_s)
            except OSError:
                self._carpeta = None                 # sin permiso o sin red: solo el bloqueo local
                return True
        self._carpeta = carpeta
        if avisado:
            self._aviso_fn("El catálogo ya está libre: se sigue.", "INFO")
        self._empezar_latido(ruta)
        return True

    def _empezar_latido(self, ruta):
        parar = threading.Event()
        self._parar_latido = parar
        token, desde = self._token, _ahora().isoformat(timespec="seconds")

        def latir():
            while not parar.wait(self._latido_s):
                try:
                    with open(ruta, encoding="utf-8") as f:
                        if json.load(f).get("token") != token:
                            return               # ya no es nuestra (la tomó otra Consola por abandonada)
                    with open(ruta, "w", encoding="utf-8") as f:
                        json.dump(self._datos(desde), f, ensure_ascii=False)
                except (OSError, ValueError):
                    pass
        threading.Thread(target=latir, daemon=True, name="LatidoCatalogo").start()

    def _soltar_marca(self):
        if self._parar_latido is not None:
            self._parar_latido.set()
            self._parar_latido = None
        carpeta, token = self._carpeta, self._token
        self._carpeta = self._token = None
        if not carpeta or not token:
            return
        info = leer(carpeta)
        if info and info.get("token") == token:
            try:
                os.remove(os.path.join(carpeta, ARCHIVO))
            except OSError:
                pass
