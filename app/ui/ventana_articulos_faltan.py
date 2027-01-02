# -*- coding: utf-8 -*-
"""
ventana_articulos_faltan.py — (v10.4.96) Ventana de la Acción 1 cuando no hay un listado nuevo de artículos de DALI
en RECURSOS, con el mismo estilo que el resto de ventanas de la Consola (cabecera oscura, tarjetas y botones
dorados). Si hay un ARTICULOS_DALI.xlsx anterior, ofrece usarlo («usar»); si no, solo explica cómo descargarlo.
«Abrir RECURSOS» abre la carpeta para guardar ahí lo descargado. Textos en app/comun/articulos_faltan.py.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import tkinter as tk

from app.comun import articulos_faltan as AF
from app.comun.tarifa_constants import (
    C_ACCENT, C_ACCENT2, C_BORDER, C_CARD, C_DARK, C_ERROR, C_HOVER, C_MID, C_MUTED, C_SUCCESS, C_TEXT_LIGHT,
    FONT_BOLD, FONT_LABEL, FONT_TITLE,
)
from app.comun.tarifa_core import abrir_con_su_programa, cargar_icono_ventana


class VentanaArticulosFaltan(tk.Toplevel):
    def __init__(self, parent, faltan, carpeta_recursos, info_fecha=None, abrir=None):
        super().__init__(parent)
        self.resultado = None                      # "usar" o None
        self._recursos = carpeta_recursos
        self._abrir = abrir or abrir_con_su_programa   # sustituible en las pruebas
        self._t = AF.textos(info_fecha)
        self.title("Acción 1 · Organizar artículos DALI")
        self.configure(bg=C_MID)
        self.transient(parent)
        cargar_icono_ventana(self)
        self._construir(faltan)
        self.protocol("WM_DELETE_WINDOW", self._cancelar)
        self.bind("<Escape>", lambda _e: self._cancelar())
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(max(self.winfo_reqwidth(), 660), sw - 40)
        h = min(self.winfo_reqheight() + 10, sh - 60)
        self.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(5, (sh - h) // 4)}")
        self.grab_set()

    def _boton(self, padre, texto, comando, principal=False):
        return tk.Button(padre, text=texto, font=FONT_BOLD, relief="flat", cursor="hand2", command=comando,
                         fg=C_DARK if principal else C_TEXT_LIGHT, bg=C_ACCENT if principal else C_BORDER,
                         activebackground=C_ACCENT2 if principal else C_HOVER)

    def _tarjeta(self, titulo, color):
        marco = tk.Frame(self, bg=C_CARD)
        marco.pack(fill="x", padx=14, pady=(8, 0))
        tk.Frame(marco, bg=color, width=4).pack(side="left", fill="y")
        dentro = tk.Frame(marco, bg=C_CARD, padx=12, pady=8)
        dentro.pack(side="left", fill="both", expand=True)
        tk.Label(dentro, text=titulo, font=FONT_BOLD, fg=color, bg=C_CARD, anchor="w").pack(fill="x")
        return dentro

    def _construir(self, faltan):
        t = self._t
        hdr = tk.Frame(self, bg=C_DARK)
        hdr.pack(fill="x")
        tk.Frame(hdr, bg=C_ACCENT, height=3).pack(fill="x")
        cab = tk.Frame(hdr, bg=C_DARK, padx=16, pady=10)
        cab.pack(fill="x")
        tk.Label(cab, text="ACCIÓN 1  ·  ORGANIZAR ARTÍCULOS DALI", font=("Segoe UI", 8, "bold"), fg=C_MUTED,
                 bg=C_DARK, anchor="w").pack(fill="x")
        tk.Label(cab, text=t["titulo"], font=FONT_TITLE, fg=C_ACCENT, bg=C_DARK, anchor="w").pack(fill="x")
        tk.Label(cab, text=t["subtitulo"], font=FONT_LABEL, fg=C_TEXT_LIGHT, bg=C_DARK, anchor="w", justify="left",
                 wraplength=620).pack(fill="x", pady=(2, 0))

        # Lo que falta
        falta = self._tarjeta("✖  No se encuentran en RECURSOS", C_ERROR)
        for nombre, detalle in faltan:
            fila = tk.Frame(falta, bg=C_CARD)
            fila.pack(fill="x", anchor="w", pady=(2, 0))
            tk.Label(fila, text=f"•  {nombre}", font=FONT_BOLD, fg=C_TEXT_LIGHT, bg=C_CARD).pack(side="left")
            tk.Label(fila, text=f"  {detalle}", font=FONT_LABEL, fg=C_MUTED, bg=C_CARD).pack(side="left")

        # Cómo descargarlo (2 ene 2027: un solo informe ARTICULOS.htm con las 9 columnas, en este orden)
        como = self._tarjeta(f"📥  Cómo descargarlo de DALI (opción {AF.OPCION_DALI})", C_ACCENT)
        tk.Label(como, text="Un solo informe, ARTICULOS.htm, con estas 9 columnas y en este orden:", font=FONT_LABEL,
                 fg=C_TEXT_LIGHT, bg=C_CARD, anchor="w").pack(fill="x", pady=(4, 2))
        columnas = tk.Frame(como, bg=C_CARD)
        columnas.pack(fill="x")
        for i, grupo in enumerate((AF.COLUMNAS_HTM[:5], AF.COLUMNAS_HTM[5:])):
            col = tk.Frame(columnas, bg=C_CARD)
            col.pack(side="left", anchor="n", padx=(0 if i == 0 else 36, 0))
            for n, campo in enumerate(grupo, start=1 + 5 * i):
                tk.Label(col, text=f"{n}. {campo}", font=FONT_LABEL, fg=C_ACCENT2 if n > 6 else C_TEXT_LIGHT,
                         bg=C_CARD, anchor="w").pack(anchor="w")
        tk.Label(como, text="Guárdalo en RECURSOS con el nombre ARTICULOS.htm y vuelve a pulsar la Acción 1. También "
                            "valen, como antes, ARTICULOS1.xls (columnas 1 a 6) y ARTICULOS2.xls (código, descripción, "
                            "unidad y las columnas 7 a 9).", font=FONT_LABEL, fg=C_MUTED, bg=C_CARD, anchor="w",
                 justify="left", wraplength=600).pack(fill="x", pady=(6, 0))

        # El ARTICULOS_DALI.xlsx anterior, si lo hay
        if t["existente"]:
            exi = self._tarjeta("✔  Ya hay un listado anterior", C_SUCCESS)
            tk.Label(exi, text=t["existente"], font=FONT_BOLD, fg=C_TEXT_LIGHT, bg=C_CARD, anchor="w").pack(
                fill="x", pady=(2, 0))
            tk.Label(exi, text=t["pregunta"], font=FONT_LABEL, fg=C_TEXT_LIGHT, bg=C_CARD, anchor="w",
                     justify="left", wraplength=600).pack(fill="x", pady=(4, 0))

        abajo = tk.Frame(self, bg=C_MID, pady=12)
        abajo.pack(fill="x", padx=14)
        if t["existente"]:
            b = self._boton(abajo, "✔  Usar el existente y actualizar", self._usar, principal=True)
            b.pack(side="left", ipadx=12, ipady=4)
            b.focus_set()
        self._boton(abajo, "📁  Abrir RECURSOS", self._abrir_recursos).pack(side="left", padx=8, ipadx=10, ipady=4)
        self._boton(abajo, "Cancelar" if t["existente"] else "Cerrar", self._cancelar).pack(
            side="right", ipadx=14, ipady=4)

    def _usar(self):
        self.resultado = "usar"
        self.destroy()

    def _abrir_recursos(self):
        try:
            self._abrir(self._recursos)
        except OSError:
            pass  # noqa: BLE001 — si no se puede abrir la carpeta, la ruta ya está en la consola

    def _cancelar(self):
        self.resultado = None
        self.destroy()


def preguntar(parent, faltan, carpeta_recursos, info_fecha=None):
    """Abre la ventana, espera a que se cierre y devuelve "usar" o None."""
    ven = VentanaArticulosFaltan(parent, faltan, carpeta_recursos, info_fecha)
    parent.wait_window(ven)
    return ven.resultado
