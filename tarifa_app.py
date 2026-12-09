# -*- coding: utf-8 -*-
"""
tarifa_app.py  —  Ventana principal y punto de entrada
CREACIÓN REGISTRO INFO SAP — Central Compras Princess Canarias
Autor: Victor Alejandro Martin Andrade (VAMA)
(c) VAMA 2026

Punto de arranque: la clase App (ventana principal) se compone de los mixins de app/principal/
(interfaz, Acciones 1-6 y catálogo DALI). Aquí quedan __init__, la cabecera, el pie y APP_VERSION,
que tiene que seguir en este archivo (lo leen _bat_helper.py, build_exe.py y compilacion/version.py).
Estructura completa del proyecto: CLAUDE.md y README.md.
"""

import os
import tkinter as tk
import threading

from app.comun.tarifa_constants import (
    C_DARK, C_ACCENT, C_ACCENT2, C_ACCENT_DIM, C_BG, C_MUTED,
    SAP_LOGO_PNG,
)
from app.comun.tarifa_core import (
    resource_path, poner_icono_aplicacion,
    cargar_config, guardar_config,
)
from app.comun.credenciales import (
    migrar_credenciales_dali,
)

# ─── Versión de la aplicación ────────────────────────────────────────────────
APP_VERSION = "v 10.4.00"   # ← salto de versión: si es mayor que todas las Releases, la compilación la usa tal cual (compilacion/version.py)

# DALI_APP_API_BASE (URL del Worker de Catálogo Asignaciones) vive en app/comun/catalogo_web.py.
# ─────────────────────────────────────────────────────────────────────────────
from app.comun.estado_web import EstadoConexion
from app.comun.bloqueo_catalogo import BloqueoCatalogo
from app.comun.tarifa_core import FOLDER_RECURSOS
from app.principal.interfaz import InterfazApp
from app.ui import ventana_notas_version as notas_version
from app.principal.accion_organizar_dali import AccionOrganizarDali
from app.principal.accion_listado_dali import AccionListadoDali
from app.principal.accion_listado_sap import AccionListadoSap
from app.principal.catalogo_dali import CatalogoDali
from app.principal.accion_tarifa import AccionesTarifa
from app.principal.publicar_catalogo_web import PublicarCatalogoWeb
from app.principal.accion_asignar_sap import AccionAsignarSap
from app.principal.accion_rinfo_expres import AccionRinfoExpres


# (nov 2026, etapa 4) Los métodos de App están repartidos por temas en app/principal/ (mixins):
# interfaz, Acción 1 (organizar DALI), paso de ARTICULOS_DALI al catálogo (antes Acción 2), Acción 3 (listado SAP), catálogo
# DALI y Acciones 4/6 (tarifa). Aquí quedan __init__, la cabecera y el pie (usan APP_VERSION).
class App(InterfazApp, AccionOrganizarDali, AccionListadoDali, AccionListadoSap, CatalogoDali, AccionesTarifa,
          PublicarCatalogoWeb, AccionAsignarSap, AccionRinfoExpres, tk.Tk):
    # SAP_LOGO_PNG (ruta de assets/logo_sap.png) centralizado en tarifa_constants.py

    def __init__(self):
        super().__init__()
        self.title("CREACI\xd3N REGISTRO INFO SAP \u2014 Central Compras Princess Canarias")
        self.configure(bg=C_BG)
        self.resizable(True, True)
        self.minsize(820, 640)
        poner_icono_aplicacion(self)    # también el de la barra de tareas (antes salía la pluma de Tk)
        # (1 dic 2026, petición de Víctor) Botón derecho: copia la celda o, si está vacía, pega (toda la Consola)
        from app.ui import clic_derecho
        clic_derecho.activar(self)
        # (v10.2.50) La ventana principal no se enseña hasta iniciar sesión (ver _iniciar_sesion_consola).
        self.withdraw()
        self._credenciales_sesion = None
        self._sesion_dia = None             # (23 nov 2026) día del inicio de sesión: caduca cada día
        self.config_data       = cargar_config()
        # (nov 2026) Una contraseña de Catálogo Asignaciones antigua en claro se cifra
        # con DPAPI y se borra la copia en claro (ver credenciales.py).
        if migrar_credenciales_dali(self.config_data):
            guardar_config(self.config_data)
        # Memoria de sesión: una vez resuelto el aviso de catalogo-dali-completo.xlsx
        # desactualizado (Acción 2/3), no se repregunta hasta reiniciar la app.
        self._catalogo_verificado_sesion = False
        # Bloqueo global de catalogo-dali-completo.xlsx (2026-09-24): más de
        # una acción puede querer escribir este archivo a la vez (regenerarlo
        # tras Acciones 2/3, actualizar código proveedor al completar una
        # tarifa, o descargarlo fresco desde Catálogo Asignaciones) -- sin
        # protección, dos escrituras simultáneas pueden chocar y perder una
        # de las dos en silencio. Caso real que lo destapó: el usuario lanzó
        # Acción 3 justo cuando el cierre de una transformación aún estaba
        # escribiendo el código proveedor de esa tarifa en el catálogo.
        # (2 dic 2026, petición de Víctor) Además, entre Consolas de distintos PCs con la misma carpeta del proyecto:
        # BloqueoCatalogo se usa igual que el Lock y deja una marca en RECURSOS (app/comun/bloqueo_catalogo.py).
        self._carpeta_proyecto_txt = self.config_data.get("carpeta_proyecto", "")   # para leerla desde los hilos
        self._usuario_nombre = ""
        self._catalogo_lock = BloqueoCatalogo(
            carpeta_fn=lambda: (os.path.join(self._carpeta_proyecto_txt, FOLDER_RECURSOS)
                                if self._carpeta_proyecto_txt else ""),
            quien_fn=lambda: self._usuario_nombre,
            aviso_fn=lambda texto, nivel="INFO": self.log_consola(texto, nivel))
        # Etapa 6 (v10.2.50): envío a Catálogo Asignaciones de lo cambiado (ver publicar_catalogo_web.py).
        self._publicacion_web_estado = threading.Lock()
        self._publicacion_web_activa = False
        self._publicacion_web_pendiente = None
        # (13 nov 2026) La copia de la web (catalogo_web.json) la usan el envío y la bajada antes de las acciones
        self._cache_web_lock = threading.RLock()
        # (18 nov 2026) Estado de la conexión con Catálogo Asignaciones: indicador de la cabecera y aviso al fallar
        self._estado_web = EstadoConexion()
        self._carpeta_proyecto = tk.StringVar(
            value=self.config_data.get("carpeta_proyecto", ""))
        self._carpeta_proyecto.trace_add(
            "write", lambda *_a: setattr(self, "_carpeta_proyecto_txt", self._carpeta_proyecto.get().strip()))
        self._ruta_tarifa      = None
        self._ruta_resultado   = None
        self._logo_img         = None
        self._build_ui()
        # (v10.4.70) Errores sin capturar de los hilos y de Tk → consola y RECURSOS/consola_errores.txt
        self._instalar_registro_de_errores(APP_VERSION)
        self._centrar()
        # (v10.2.50) Inicio de sesión de Catálogo Asignaciones antes de usar la Consola; lo de abajo
        # (_tras_iniciar_sesion) se hace solo si entra.
        self.after(50, self._iniciar_sesion_consola)
        # (nov 2026) Actualización automática desde las Releases de GitHub (solo el .exe). Se comprueba también
        # antes de entrar (v10.2.50): si algún día el inicio de sesión fallara, la versión que lo arregle llegaría igual.
        self.after(3000, lambda: self._comprobar_actualizaciones(APP_VERSION))

    def _tras_iniciar_sesion(self):
        self.log_consola("Sistema iniciado. Listo para operar.", "SISTEMA")
        self.log_consola("Cargando configuraci\xf3n guardada...", "INFO")
        self._avisos_de_configuracion()
        if self._carpeta_proyecto.get():
            self.log_consola(f"Carpeta PROYECTO: {self._carpeta_proyecto.get()}", "INFO")
            self._actualizar_indicadores_sub()
            self.after(300, self._buscar)
        else:
            self.log_consola("No hay carpeta de proyecto configurada. Seleccione o cree una.", "WARN")
        # (v10.2.50) Si el proyecto todavía tiene «LISTADO CODIGOS DALI - SAP.xlsx», se pasa una vez al catálogo.
        threading.Thread(target=self._pasar_listado_al_catalogo, daemon=True, name="PasarListado").start()
        # (v10.2.86) La Acción 4 solo se activa si hay tarifas [INCOMPLETO]: se comprueba ahora y cada 10 s
        self.after(500, self._vigilar_incompletos)

    # ── HEADER ────────────────────────────────────────────────────────────
    def _build_header(self):
        hdr = tk.Frame(self, bg=C_DARK)
        hdr.pack(fill="x")

        # Franja dorada superior (3 px)
        tk.Frame(hdr, bg=C_ACCENT, height=3).pack(fill="x")

        contenido = tk.Frame(hdr, bg=C_DARK, pady=8, padx=16)
        contenido.pack(fill="x")

        # ── Logo ──────────────────────────────────────────────────────────
        try:
            from PIL import Image, ImageTk
            img = Image.open(resource_path("assets/logo.png"))   # va siempre dentro del .exe
            img    = img.resize((54, 58), Image.LANCZOS).convert("RGBA")
            bg_img = Image.new("RGBA", img.size, (6, 13, 24, 255))
            bg_img.paste(img, mask=img.split()[3])
            self._logo_img = ImageTk.PhotoImage(bg_img)
            tk.Label(contenido, image=self._logo_img,
                     bg=C_DARK, cursor="arrow").pack(side="left", padx=(0, 14))
        except Exception:
            tk.Label(contenido, text="P", bg=C_DARK, fg=C_ACCENT,
                     font=("Segoe UI", 22, "bold italic")).pack(side="left", padx=(0, 14))

        # ── Títulos ───────────────────────────────────────────────────────
        frm_titles = tk.Frame(contenido, bg=C_DARK)
        frm_titles.pack(side="left", fill="y")

        tk.Label(frm_titles,
                 text="CREACIÓN  REGISTRO  INFO  SAP",
                 bg=C_DARK, fg=C_ACCENT,
                 font=("Segoe UI", 13, "bold")).pack(anchor="w")
        tk.Label(frm_titles,
                 text="Central Compras  ·  Princess Canarias",
                 bg=C_DARK, fg="#6A90B8",
                 font=("Segoe UI", 9)).pack(anchor="w", pady=(1, 0))
        tk.Label(frm_titles,
                 text="Módulo: Gestión de Tarifas  —  DALI · SAP",
                 bg=C_DARK, fg=C_MUTED,
                 font=("Segoe UI", 8)).pack(anchor="w", pady=(1, 0))

        # ── Lado derecho: logo SAP + reloj ────────────────────────────────
        try:
            from PIL import Image as _Img, ImageTk as _ImgTk
            _sap_pil = _Img.open(SAP_LOGO_PNG).resize((72, 26), _Img.LANCZOS)
            _sap_bg  = _Img.new("RGBA", _sap_pil.size, (6, 13, 24, 255))
            (_sap_bg.paste(_sap_pil, mask=_sap_pil.split()[3])
             if _sap_pil.mode == "RGBA" else _sap_bg.paste(_sap_pil))
            self._sap_header_img = _ImgTk.PhotoImage(_sap_bg)
            tk.Label(contenido, image=self._sap_header_img,
                     bg=C_DARK, cursor="arrow").pack(side="right", padx=(14, 0))
        except Exception:
            tk.Label(contenido, text="SAP", bg="#1B4F8A", fg="#FFFFFF",
                     font=("Segoe UI", 10, "bold"), padx=8, pady=2).pack(
                         side="right", padx=(14, 0))

        # Reloj en vivo
        frm_clock = tk.Frame(contenido, bg=C_DARK)
        frm_clock.pack(side="right", fill="y", padx=(0, 6))
        self._lbl_clock = tk.Label(frm_clock, text="", bg=C_DARK, fg=C_ACCENT2,
                                    font=("Segoe UI", 18, "bold"), anchor="e")
        self._lbl_clock.pack(anchor="e")
        self._lbl_clock_date = tk.Label(frm_clock, text="", bg=C_DARK, fg=C_MUTED,
                                         font=("Segoe UI", 7), anchor="e")
        self._lbl_clock_date.pack(anchor="e")
        lbl_version = tk.Label(frm_clock, text=APP_VERSION, bg=C_DARK, fg=C_ACCENT2,
                               font=("Segoe UI", 10, "bold", "underline"), anchor="e")
        lbl_version.pack(anchor="e", pady=(3, 0))
        # (nov 2026) Al pulsar la versión se ven sus novedades (app/ui/ventana_notas_version.py)
        notas_version.hacer_pulsable(lbl_version, self, APP_VERSION)
        # (18 nov 2026) Estado de la conexión con Catálogo Asignaciones (lo pinta _pintar_indicador_web)
        self._lbl_web = tk.Label(frm_clock, text="", bg=C_DARK, fg=C_MUTED, font=("Segoe UI", 7), anchor="e")
        self._lbl_web.pack(anchor="e", pady=(2, 0))
        self._pintar_indicador_web()

        # Franja dorada inferior (2 px)
        tk.Frame(hdr, bg=C_ACCENT, height=2).pack(fill="x")
        self._tick_clock()

    # ── FOOTER ────────────────────────────────────────────────────────────
    def _build_footer(self):
        footer = tk.Frame(self, bg=C_DARK)
        footer.pack(fill="x", side="bottom")
        tk.Frame(footer, bg=C_ACCENT_DIM, height=1).pack(fill="x")
        frm_pie = tk.Frame(footer, bg=C_DARK, pady=4)
        frm_pie.pack(fill="x", padx=16)
        tk.Label(frm_pie,
                  text="🏨  Princess Hotels & Resorts  ·  Central de Compras Canarias",
                  bg=C_DARK, fg=C_ACCENT,
                  font=("Segoe UI", 8, "bold")).pack(side="left")
        lbl_pie = tk.Label(frm_pie,
                           text=f"© VAMA 2026  ·  Víctor Alejandro Martín Andrade  ·  {APP_VERSION}",
                           bg=C_DARK, fg=C_MUTED,
                           font=("Segoe UI", 8))
        lbl_pie.pack(side="right")
        notas_version.hacer_pulsable(lbl_pie, self, APP_VERSION)


# ---------------------------------------------------------
#  ENTRY POINT
# ---------------------------------------------------------
if __name__ == "__main__":
    app = App()
    app.mainloop()