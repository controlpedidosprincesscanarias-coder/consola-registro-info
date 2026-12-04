# -*- coding: utf-8 -*-
"""Tarifas [INCOMPLETO] de la carpeta TARIFAS (20 nov 2026, v10.2.86).

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).

Las usa la Acción 4 (antes 6, «Actualizar manualmente archivos [INCOMPLETOS]») para listarlas, y la ventana
principal para dejar ese botón sombreado mientras no haya ninguna (petición de Víctor, 20 nov 2026).
Mismo criterio que tenía la Acción 6: «PROVEEDOR [INCOMPLETO] [dd-mm-aaaa].xlsx», sin los RINFO.
Sin tkinter. Pruebas en tests/test_incompletos.py.
"""
import os
import re
from datetime import datetime

_RE_TARIFA = re.compile(r".+\[\d{2}-\d{2}-\d{4}\].*\.xlsx$", re.IGNORECASE)


def es_incompleto(nombre: str) -> bool:
    nu = str(nombre).upper()
    return bool(_RE_TARIFA.match(str(nombre))) and not nu.startswith("RINFO") and "[INCOMPLETO]" in nu


def listar(carpeta_tarifas: str) -> list:
    """[{nombre, ruta, fecha}] de las tarifas [INCOMPLETO], por nombre. Sin carpeta o sin permiso: []."""
    salida = []
    try:
        entradas = sorted(os.scandir(carpeta_tarifas), key=lambda e: e.name.lower())
    except (OSError, TypeError):
        return salida
    for entry in entradas:
        try:
            if not entry.is_file() or not es_incompleto(entry.name):
                continue
            fecha = datetime.fromtimestamp(entry.stat().st_mtime).strftime("%d-%m-%Y %H:%M")
        except OSError:
            continue
        salida.append({"nombre": entry.name, "ruta": entry.path, "fecha": fecha})
    return salida


def hay(carpeta_tarifas: str) -> bool:
    """True si en TARIFAS hay al menos una tarifa [INCOMPLETO]."""
    try:
        with os.scandir(carpeta_tarifas) as it:
            return any(e.is_file() and es_incompleto(e.name) for e in it)
    except (OSError, TypeError):
        return False


def contar(carpeta_tarifas: str) -> int:
    """(2 dic 2026, petición de Víctor) Cuántas tarifas [INCOMPLETO] hay en TARIFAS: el número rojo del botón 4."""
    try:
        with os.scandir(carpeta_tarifas) as it:
            return sum(1 for e in it if e.is_file() and es_incompleto(e.name))
    except (OSError, TypeError):
        return 0


def contar_por_generar(carpeta_tarifas: str) -> int:
    """(v10.4.46, petición de Víctor, 4 dic 2026) Cuántas tarifas de proveedor hay por generar: los .xls de TARIFAS
    (TARIFA.xls o los que aún no se han renombrado). El número azul del botón 3."""
    try:
        with os.scandir(carpeta_tarifas) as it:
            return sum(1 for e in it if e.is_file() and e.name.lower().endswith(".xls")
                       and not e.name.startswith("~$"))
    except (OSError, TypeError):
        return 0


def contar_por_renombrar(carpeta_tarifas: str) -> int:
    """(v10.4.52, petición de Víctor, 4 dic 2026) Los .xls de TARIFAS que aún no se llaman TARIFA.xls: el número azul
    del recuadro «Estado de TARIFA.xls»."""
    try:
        with os.scandir(carpeta_tarifas) as it:
            return sum(1 for e in it if e.is_file() and e.name.lower().endswith(".xls")
                       and not e.name.startswith("~$") and e.name.lower() != "tarifa.xls")
    except (OSError, TypeError):
        return 0


def contar_tarifa_xls(carpeta_tarifas: str) -> int:
    """(v10.4.56, petición de Víctor, 4 dic 2026: «en la Acción 3 solo se debe indicar cuando exista una tarifa inicial
    para generar… el Excel TARIFA.xls; en otro color, no en rojo») 1 si en TARIFAS está TARIFA.xls, si no 0: el número
    verde del botón 3."""
    try:
        with os.scandir(carpeta_tarifas) as it:
            return int(any(e.is_file() and e.name.lower() == "tarifa.xls" for e in it))
    except (OSError, TypeError):
        return 0
