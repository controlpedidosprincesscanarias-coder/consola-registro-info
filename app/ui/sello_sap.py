# -*- coding: utf-8 -*-
"""
sello_sap.py — (v10.4.96) Sello «SAP en producción» de la cabecera de la Consola: desde el 1 de enero de 2027 el
almacén trabaja con SAP (S/4HANA Cloud), igual que anuncia Catálogo Asignaciones. Dibujado con widgets de Tk, sin
imágenes (el antiguo assets/logo_sap.png nunca se pudo abrir). Los textos dependen del día (`textos_sello`, sin
tkinter): antes del 1 de enero, «llega el 1 de enero»; desde ese día, «en producción».

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as _dt
import tkinter as tk

INICIO_SAP = _dt.date(2027, 1, 1)
AZUL_SAP = "#0A6ED1"
FONDO = "#0B2440"
BORDE = "#C8A84B"


def textos_sello(hoy=None):
    """(estado, línea 1, línea 2) del sello según el día: antes del 1 de enero de 2027, el aviso de que llega; desde
    ese día, que está en producción."""
    hoy = hoy or _dt.date.today()
    if hoy < INICIO_SAP:
        return "pronto", "SAP LLEGA EL 1 DE ENERO", "Nuevo sistema de almacén · desde el 01/01/2027"
    return "produccion", "SAP EN PRODUCCIÓN", "Nuevo sistema de almacén · desde el 01/01/2027"


def crear_sello(padre, hoy=None):
    """Crea y devuelve el marco del sello (sin colocarlo: quien lo llama hace el pack)."""
    estado, linea1, linea2 = textos_sello(hoy)
    marco = tk.Frame(padre, bg=BORDE, padx=1, pady=1)          # borde dorado de 1 px
    dentro = tk.Frame(marco, bg=FONDO, padx=10, pady=6)
    dentro.pack(fill="both", expand=True)
    tk.Label(dentro, text="SAP", bg=AZUL_SAP, fg="#FFFFFF", font=("Segoe UI", 20, "bold"),
             padx=12, pady=2).pack(side="left", padx=(0, 12))
    textos = tk.Frame(dentro, bg=FONDO)
    textos.pack(side="left")
    fila = tk.Frame(textos, bg=FONDO)
    fila.pack(anchor="w")
    tk.Label(fila, text="●", bg=FONDO, fg="#27AE60" if estado == "produccion" else "#F0A500",
             font=("Segoe UI", 9)).pack(side="left", padx=(0, 4))
    tk.Label(fila, text=linea1, bg=FONDO, fg="#E8C96B", font=("Segoe UI", 11, "bold")).pack(side="left")
    tk.Label(textos, text=linea2, bg=FONDO, fg="#9CC3E6", font=("Segoe UI", 8)).pack(anchor="w", pady=(2, 0))
    tk.Label(textos, text="S/4HANA Cloud · Princess Hotels Canarias", bg=FONDO, fg="#4A6A8D",
             font=("Segoe UI", 7)).pack(anchor="w", pady=(1, 0))
    return marco
