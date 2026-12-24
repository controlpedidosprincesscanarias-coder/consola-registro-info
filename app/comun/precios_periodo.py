# -*- coding: utf-8 -*-
"""
precios_periodo.py — los precios con sus fechas de validez, para Catálogo Asignaciones (24 dic 2026). Sin tkinter.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).

Decisión de Víctor (24 dic 2026): la web enseña solo el precio del periodo actual y lo cambia cuando corresponde.
  - El catálogo (Excel) y el envío de siempre llevan solo el precio que vale HOY. Uno que empieza más adelante, o que ya
    acabó, no se escribe en el Excel: va a la web con sus fechas, la web lo pone el día que toca y baja al Excel como
    cualquier otro cambio hecho allí.
  - Las ofertas puntuales van siempre por aquí: al acabar, la web vuelve al precio anterior.
  - Se guardan en RECURSOS/consola_precios_pendientes.json hasta que la web los tiene.
Contrato con POST /admin/catalogo/precios-periodo (web v1.22.26). Pruebas en tests/test_precios_periodo.py.
"""
import json
import os
import threading
from datetime import date, datetime

NOMBRE_PENDIENTES = "consola_precios_pendientes.json"
FILAS_POR_ENVIO = 500
SIN_FIN = date(2099, 12, 31)          # un material dado de baja: precio 0 sin fecha de fin
_CERROJO = threading.Lock()


def a_fecha(v):
    """date, datetime o «dd.mm.aaaa» (como las da la ventana de fechas del RINFO) → date; None si no se entiende."""
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    try:
        return datetime.strptime(str(v or "").strip().replace("/", "."), "%d.%m.%Y").date()
    except ValueError:
        return None


def rango(fechas):
    """(inicio, fin) como date, o None si falta alguna o están al revés."""
    if not fechas or len(fechas) != 2:
        return None
    a, b = a_fecha(fechas[0]), a_fecha(fechas[1])
    return (a, min(b, SIN_FIN)) if a and b and a <= b else None


def vale_hoy(r, hoy=None):
    """True si el precio va al Excel como siempre: sin fechas, o con las de hoy dentro."""
    return r is None or r[0] <= (hoy or date.today()) <= r[1]


def fila(dali, proveedor, precio, r, tipo="tarifa", archivo=None):
    """La fila que entiende la web, o None si el código o el precio no valen."""
    try:
        codigo, valor = int(float(str(dali).strip())), round(float(precio), 2)
    except (TypeError, ValueError):
        return None
    if codigo <= 0 or not 0 <= valor < 1e9:
        return None
    return {"codigo_dali": codigo, "proveedor": str(proveedor or "").strip(), "precio": valor,
            "desde": r[0].isoformat(), "hasta": r[1].isoformat(), "tipo": tipo, "archivo": archivo or ""}


def _clave(f):
    return f["codigo_dali"], f["tipo"], f["desde"]


def leer_pendientes(carpeta_recursos):
    try:
        with open(os.path.join(carpeta_recursos, NOMBRE_PENDIENTES), encoding="utf-8") as f:
            return list(json.load(f)["pendientes"])
    except (OSError, ValueError, KeyError, TypeError):
        return []


def anotar_pendientes(carpeta_recursos, filas):
    """Junta `filas` con las que ya esperaban (el último precio del mismo artículo, tipo e inicio manda)."""
    filas = [f for f in filas if f]
    if not filas:
        return
    with _CERROJO:
        todas = {_clave(f): f for f in leer_pendientes(carpeta_recursos)}
        for f in filas:
            todas.pop(_clave(f), None)      # el último, al final: la web los recibe en orden
            todas[_clave(f)] = f
        _escribir(carpeta_recursos, list(todas.values()))


def quitar_pendientes(carpeta_recursos, enviadas):
    """Quita las que ya tiene la web (si no han cambiado mientras tanto)."""
    with _CERROJO:
        _escribir(carpeta_recursos, [f for f in leer_pendientes(carpeta_recursos) if f not in enviadas])


def _escribir(carpeta_recursos, filas):
    ruta = os.path.join(carpeta_recursos, NOMBRE_PENDIENTES)
    if not filas:
        try:
            os.remove(ruta)
        except FileNotFoundError:
            pass
        return
    tmp = ruta + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"pendientes": filas}, f, ensure_ascii=False, indent=1)
    os.replace(tmp, ruta)


def envios(filas):
    """[(archivo, [filas])] de como mucho FILAS_POR_ENVIO, sin mezclar tarifas."""
    por_archivo = {}
    for f in filas:
        por_archivo.setdefault(f.get("archivo") or "", []).append(f)
    return [(archivo, lista[i:i + FILAS_POR_ENVIO]) for archivo, lista in por_archivo.items()
            for i in range(0, len(lista), FILAS_POR_ENVIO)]


def texto_fechas(r):
    return f"desde el {r[0]:%d/%m/%Y}" if r[1] >= SIN_FIN else f"del {r[0]:%d/%m/%Y} al {r[1]:%d/%m/%Y}"
