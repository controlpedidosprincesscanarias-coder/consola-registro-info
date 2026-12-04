# -*- coding: utf-8 -*-
"""
datos_sap_en_marcha.py — (v10.4.58) ¿Se están completando los datos SAP del catálogo?

Petición de Víctor (4 dic 2026, con la ventana de equivalencias de CAVAS CATALANAS SL a medio rellenar): «debería
salir después de actualizar los datos para que salgan completos». El cruce tras «Códigos SAP faltantes» o la Acción 2
lanzada por la guía de los listados de SAP corren en un hilo; mientras alguno sigue, la ventana «Equivalencias DALI →
SAP» espera (AccionesTarifa._revisar_equivalencias_tarifa) y sale cuando termina el último.

Funciones sobre la `App` (cualquier mixin las usa), seguras desde cualquier hilo.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import threading

_CERROJO = threading.Lock()


def inicio(app):
    with _CERROJO:
        app._n_datos_sap = getattr(app, "_n_datos_sap", 0) + 1
    _barra(app, "ocupar")


def _barra(app, que):
    """La barra sigue en marcha mientras se completan los datos SAP (su «completado» espera al último)."""
    barra = getattr(app, "_barra", None)
    if barra is None or not hasattr(barra, que):
        return
    try:
        if que == "ocupar":
            app.after(0, lambda: barra.ocupar("Completando los datos SAP…"))
        else:
            app.after(0, barra.liberar)
    except Exception:  # noqa: BLE001 — sin ventana (pruebas)
        pass


def fin(app):
    """Si era el último y una tarifa esperaba, sale su ventana de equivalencias (en el hilo principal)."""
    with _CERROJO:
        app._n_datos_sap = max(0, getattr(app, "_n_datos_sap", 0) - 1)
        ruta = getattr(app, "_equivalencias_en_espera", None) if app._n_datos_sap == 0 else None
        if ruta:
            app._equivalencias_en_espera = None
    _barra(app, "liberar")
    if ruta:
        app.after(0, lambda: app._revisar_equivalencias_tarifa(ruta))


def en_marcha_o_esperar(app, ruta):
    """True (y apunta la tarifa) si hay datos SAP completándose; False si la ventana puede salir ya."""
    with _CERROJO:
        if getattr(app, "_n_datos_sap", 0) > 0:
            app._equivalencias_en_espera = ruta
            return True
    return False
