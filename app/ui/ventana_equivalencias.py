# -*- coding: utf-8 -*-
"""
ventana_equivalencias.py — (v10.4.56) «Equivalencias DALI → SAP» de los artículos de una tarifa, al terminarla y
antes de crear el Registro Info.

Petición de Víctor (4 dic 2026): una ventana «muy curiosa, funcional y profesional» con código DALI, nombre DALI,
código SAP, nombre SAP y la equivalencia («Conversión DALI - SAP»), que siempre se pueda cambiar, y «también la
unidad de medida de ambos». Decisión de Víctor: sale siempre, con «Guardar y continuar» y «Continuar sin cambios».

La ventana solo recoge lo escrito: al pulsar «Guardar y continuar» deja en `self.cambios` {dali: valor o None} y se
cierra; la app lo guarda en el catálogo y en la web (App._guardar_equivalencias_tarifa). La lógica está en
app/comun/equivalencias_tarifa.py.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import tkinter as tk
from tkinter import messagebox, ttk

from app.comun import equivalencias_tarifa as EQ
from app.comun.tarifa_constants import (
    C_ACCENT, C_BG, C_DARK, C_PANEL, C_SUCCESS, C_TEXT, FONT_BOLD, FONT_LABEL, FONT_SMALL, FONT_SUB, FONT_TITLE,
)
from app.comun.tarifa_core import cargar_icono_ventana

TITULO = "Equivalencias DALI → SAP"
MAX_FILAS = 400
# (clave, título, ancho mínimo en píxeles, se estira)
COLUMNAS = (("dali", "CÓD. DALI", 70, False), ("nombre_dali", "NOMBRE DALI", 220, True),
            ("ud_dali", "UD. DALI", 62, False), ("flecha", "", 22, False), ("sap", "CÓD. SAP", 80, False),
            ("nombre_sap", "NOMBRE SAP", 220, True), ("ud_sap", "UD. SAP", 62, False),
            ("conversion", "EQUIVALENCIA", 104, False))
C_CAB_TABLA = "#1F3B5C"
C_FILA_PAR, C_FILA_IMPAR = "#FFFFFF", "#F2F6FB"
C_VACIA, C_CAMBIADA, C_MAL, C_FUERA = "#FFF1CC", "#DCEBFF", "#FBE0DD", "#ECECEC"
C_CHIP_TOTAL, C_CHIP_CON, C_CHIP_SIN, C_CHIP_CAMB = "#2C4A6E", "#1E7A46", "#B26A00", "#1F5FBF"
C_APAGADO_BG, C_APAGADO_FG = "#D5DBE3", "#4A5563"


class VentanaEquivalencias(tk.Toplevel):
    def __init__(self, parent, filas, ruta_tarifa="", al_cerrar=None, cargando=False):
        """cargando=True (v10.4.64): la ventana sale al momento con lo que trae la tarifa y las casillas bloqueadas;
        el nombre y la unidad SAP y la equivalencia llegan con completar(filas) cuando se ha leído el catálogo."""
        super().__init__(parent)
        # (v10.4.60, caso real: «sale primero una mini ventanita arriba a la izquierda… y después de unos segundos se
        # abre completamente») Oculta mientras se construye; sale ya con su tamaño y en el centro.
        self.withdraw()
        self.title(f"{TITULO} — revisar antes del Registro Info")
        self.configure(bg=C_BG)
        cargar_icono_ventana(self)
        self._ruta = ruta_tarifa
        self._al_cerrar = al_cerrar
        self._cargando = cargando
        self._error_carga = ""
        self._job_pintar = None
        self._celdas = {}
        self._orden = []
        self._poner_filas(filas)
        self.cambios = None            # {dali: valor o None} si se pulsa «Guardar y continuar»
        self._construir()
        self._refrescar()
        self.protocol("WM_DELETE_WINDOW", self._continuar_sin_cambios)
        self.bind("<Escape>", lambda _e: self._continuar_sin_cambios())
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(1240, sw - 40), min(760, sh - 80)
        self.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(5, (sh - h) // 4)}")
        # (v10.4.82, caso real: CADELSA, 21 dic 2026) La ventana quedó detrás de la Consola maximizada y la Consola
        # parecía colgada (la ventana tiene el grab). Ahora es hija de la Consola antes de salir (transient antes de
        # deiconify) y vuelve delante al completarse y cada vez que se activa la Consola (App._abrir_ventana_equivalencias).
        try:
            self.transient(parent)
        except tk.TclError:
            pass
        self.deiconify()
        self.traer_delante()
        try:
            self.grab_set()
        except tk.TclError:
            pass

    def traer_delante(self):
        """(v10.4.82) Pone la ventana delante de la Consola (y la saca si estaba minimizada u oculta)."""
        try:
            if not self.winfo_exists():
                return
            if self.state() in ("iconic", "withdrawn"):
                self.deiconify()
            self.lift()
            self.focus_force()
        except tk.TclError:
            pass

    def _poner_filas(self, filas):
        self._filas = list(filas)
        self._por_dali = {f["dali"]: f for f in self._filas}
        self._vars = {f["dali"]: tk.StringVar(value=EQ.mostrar(f["conversion"])) for f in self._filas}
        for dali, var in self._vars.items():
            var.trace_add("write", lambda *_a, d=dali: self._al_escribir(d))

    def completar(self, filas):
        """(v10.4.64) Llegan los datos del catálogo: se pinta otra vez la tabla, ya editable."""
        if not self.winfo_exists():
            return
        self._cargando = False
        self._poner_filas(filas)
        self._refrescar()
        self.traer_delante()          # (v10.4.82) por si mientras cargaba se puso otra ventana delante

    def error_de_carga(self, mensaje):
        """(v10.4.64) No se ha podido leer el catálogo: la ventana se queda solo para consultar y continuar."""
        if not self.winfo_exists():
            return
        self._cargando = False
        self._error_carga = mensaje
        self._refrescar()

    # ── Construcción ──────────────────────────────────────────────────────────────────────────────────────────
    def _construir(self):
        hdr = tk.Frame(self, bg=C_DARK, padx=16, pady=10)
        hdr.pack(fill="x")
        izq = tk.Frame(hdr, bg=C_DARK)
        izq.pack(side="left", fill="x", expand=True)
        tk.Label(izq, text="⚖  " + TITULO, bg=C_DARK, fg=C_ACCENT, font=FONT_TITLE).pack(anchor="w")
        nombre = os.path.basename(self._ruta) if self._ruta else ""
        tk.Label(izq, text=("Tarifa: " + nombre + "   ·   " if nombre else "") +
                 "Revisa la equivalencia de cada artículo antes de crear el Registro Info.",
                 bg=C_DARK, fg="#BDD5F0", font=FONT_SUB).pack(anchor="w")
        chips = tk.Frame(hdr, bg=C_DARK)
        chips.pack(side="right")
        self._chips = {}
        for clave, texto, color in (("total", "artículos", C_CHIP_TOTAL), ("con", "con equivalencia", C_CHIP_CON),
                                    ("sin", "sin equivalencia", C_CHIP_SIN), ("camb", "cambiadas", C_CHIP_CAMB)):
            caja = tk.Frame(chips, bg=color, padx=10, pady=3)
            caja.pack(side="left", padx=3)
            n = tk.Label(caja, text="0", bg=color, fg="white", font=("Segoe UI", 13, "bold"))
            n.pack()
            tk.Label(caja, text=texto, bg=color, fg="white", font=FONT_SMALL).pack()
            self._chips[clave] = n

        tk.Label(self, text="La equivalencia es la «Conversión DALI - SAP» del catálogo: un número (1, 1000, 0,7…) o "
                            "NO, o una fórmula como en Excel (=1000/12). Compara las dos unidades y cámbiala si no es "
                            "correcta; vacía = sin equivalencia. Intro pasa a la siguiente.", bg=C_BG, fg="#3A4A5E", font=FONT_LABEL, justify="left",
                 anchor="w", wraplength=1180).pack(fill="x", padx=16, pady=(8, 2))

        flt = tk.Frame(self, bg=C_BG)
        flt.pack(fill="x", padx=16, pady=(4, 6))
        tk.Label(flt, text="🔎 Buscar", bg=C_BG, fg=C_TEXT, font=FONT_BOLD).pack(side="left")
        self._var_buscar = tk.StringVar()
        tk.Entry(flt, textvariable=self._var_buscar, font=FONT_LABEL, width=28).pack(side="left", padx=(6, 14), ipady=2)
        self._var_buscar.trace_add("write", lambda *_a: self._refrescar())
        self._var_solo_sin = tk.BooleanVar(value=False)
        self._var_solo_sin_cb = tk.Checkbutton(flt, text="Solo las que no tienen equivalencia",
                                               variable=self._var_solo_sin, bg=C_BG, font=FONT_LABEL,
                                               command=self._refrescar)
        self._var_solo_sin_cb.pack(side="left")
        self._btn_uno = tk.Button(flt, font=FONT_SMALL, relief="flat", padx=10, command=self._poner_uno)
        self._btn_uno.pack(side="right")

        pie = tk.Frame(self, bg="#E9EEF5", padx=16, pady=10)
        pie.pack(fill="x", side="bottom")
        self._lbl_estado = tk.Label(pie, text="", bg="#E9EEF5", fg=C_TEXT, font=FONT_LABEL, anchor="w",
                                    justify="left", wraplength=560)
        self._lbl_estado.pack(side="left", fill="x", expand=True)
        tk.Button(pie, text="Continuar sin cambios", font=FONT_LABEL, relief="flat", bg="#D8DEE8", padx=12, pady=4,
                  cursor="hand2", command=self._continuar_sin_cambios).pack(side="right", padx=(8, 0))
        self._btn_guardar = tk.Button(pie, font=FONT_BOLD, relief="flat", padx=14, pady=4, command=self._guardar)
        self._btn_guardar.pack(side="right")

        caja = tk.Frame(self, bg=C_BG)
        caja.pack(fill="both", expand=True, padx=12, pady=(0, 6))
        self._canvas = tk.Canvas(caja, bg=C_PANEL, highlightthickness=1, highlightbackground="#C9D3DF")
        barra = ttk.Scrollbar(caja, orient="vertical", command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=barra.set)
        barra.pack(side="right", fill="y")
        self._canvas.pack(side="left", fill="both", expand=True)
        self._rejilla = tk.Frame(self._canvas, bg=C_PANEL)
        vent = self._canvas.create_window((0, 0), window=self._rejilla, anchor="nw")
        self._rejilla.bind("<Configure>", lambda _e: self._canvas.configure(scrollregion=self._canvas.bbox("all")))
        self._canvas.bind("<Configure>", lambda e: self._canvas.itemconfig(vent, width=e.width))
        for col, (_c, _t, ancho, estira) in enumerate(COLUMNAS):
            self._rejilla.columnconfigure(col, weight=1 if estira else 0, minsize=ancho)
        from app.ui import rueda_raton
        rueda_raton.activar(self, self._canvas)      # (v10.4.60) en cualquier sitio de la ventana

    # ── Tabla ─────────────────────────────────────────────────────────────────────────────────────────────────
    def _visibles(self):
        texto = self._var_buscar.get().strip().casefold()
        salida = []
        for f in self._filas:
            if self._var_solo_sin.get() and f["conversion"] is not None:
                continue
            if texto and texto not in " ".join(str(f[k]) for k in ("dali", "nombre_dali", "sap", "nombre_sap")
                                               ).casefold():
                continue
            salida.append(f)
        return salida

    def _celda(self, fila, col, texto, fondo, centrar=False, negrita=False, color=C_TEXT):
        """Celda de solo lectura que se puede seleccionar y copiar (el botón derecho copia, como en toda la Consola)."""
        e = tk.Entry(self._rejilla, font=FONT_BOLD if negrita else FONT_LABEL, fg=color, bg=fondo, relief="flat",
                     bd=0, width=1, readonlybackground=fondo, justify="center" if centrar else "left")
        e.insert(0, texto)
        e.configure(state="readonly")
        e.grid(row=fila, column=col, padx=0, pady=0, sticky="nsew", ipady=3)
        return e

    LOTE_INICIAL = 40          # (v10.4.64) filas que se pintan de golpe; el resto, por tandas sin congelar la ventana
    LOTE = 60

    def _refrescar(self):
        if self._job_pintar is not None:
            try:
                self.after_cancel(self._job_pintar)
            except tk.TclError:
                pass
            self._job_pintar = None
        for w in self._rejilla.winfo_children():
            w.destroy()
        self._celdas, self._orden = {}, []
        for col, (_c, titulo, _a, _e) in enumerate(COLUMNAS):
            tk.Label(self._rejilla, text=titulo, font=FONT_BOLD, fg="white", bg=C_CAB_TABLA, pady=5).grid(
                row=0, column=col, sticky="nsew")
        visibles = self._visibles()[:MAX_FILAS]
        if not visibles:
            tk.Label(self._rejilla, text="No hay artículos con este filtro.", bg=C_PANEL, fg="#666",
                     font=FONT_LABEL).grid(row=1, column=0, columnspan=len(COLUMNAS), pady=20)
        self._pintar_desde(visibles, 0, self.LOTE_INICIAL, len(self._visibles()))
        self._canvas.yview_moveto(0)
        self._actualizar()

    def _pintar_desde(self, visibles, desde, cuantas, total):
        hasta = min(len(visibles), desde + cuantas)
        for i in range(desde, hasta):
            self._pintar_fila(i + 1, visibles[i])
        if hasta < len(visibles):
            self._job_pintar = self.after(1, lambda: self._pintar_desde(visibles, hasta, self.LOTE, total))
            return
        self._job_pintar = None
        if total > MAX_FILAS:
            tk.Label(self._rejilla, text=f"… y {total - MAX_FILAS} más: usa el buscador para verlos.",
                     bg=C_PANEL, fg="#A15C00", font=FONT_SMALL).grid(row=MAX_FILAS + 1, column=0,
                                                                     columnspan=len(COLUMNAS), sticky="w", padx=6)

    def pintando(self):
        """True mientras quedan filas por pintar (para las pruebas)."""
        return self._job_pintar is not None

    def _pintar_fila(self, i, f):
        dali = f["dali"]
        fondo = C_FUERA if not f["en_catalogo"] else (C_FILA_PAR if i % 2 == 0 else C_FILA_IMPAR)
        self._celda(i, 0, str(dali).zfill(6), fondo, centrar=True, negrita=True, color="#1F3B5C")
        self._celda(i, 1, f["nombre_dali"], fondo)
        self._celda(i, 2, f["ud_dali"], fondo, centrar=True, negrita=True)
        tk.Label(self._rejilla, text="⇄", bg=fondo, fg="#8A9BB0", font=FONT_BOLD).grid(row=i, column=3,
                                                                                     sticky="nsew")
        self._celda(i, 4, f["sap"], fondo, centrar=True, negrita=True, color="#1E5631")
        if self._cargando:
            self._celda(i, 5, "cargando…", fondo, color="#777777")
        elif f["nombre_sap"]:
            self._celda(i, 5, f["nombre_sap"], fondo)
        elif not f["en_catalogo"]:
            self._celda(i, 5, "(no está en el catálogo)", fondo, color="#777777")
        elif f["sap"]:     # (v10.4.58) código SAP sin sus datos: faltan los listados de SAP al día
            self._celda(i, 5, "(sin datos SAP: descarga los listados de SAP y pulsa la Acción 2)", fondo,
                        color="#A15C00")
        else:
            self._celda(i, 5, "", fondo)
        self._celda(i, 6, f["ud_sap"], fondo, centrar=True, negrita=True)
        ent = tk.Entry(self._rejilla, textvariable=self._vars[dali], font=("Segoe UI", 10, "bold"), width=1,
                       justify="center", relief="solid", bd=1)
        ent.grid(row=i, column=7, padx=4, pady=2, sticky="nsew")
        if not f["en_catalogo"] or self._cargando:
            ent.configure(state="disabled")
        for tecla, paso in (("<Return>", 1), ("<KP_Enter>", 1), ("<Down>", 1), ("<Up>", -1)):
            ent.bind(tecla, lambda _e, d=dali, s=paso: self._siguiente(d, s))
        ent.bind("<FocusIn>", lambda _e, w=ent: self._ver_fila(w), add="+")   # también con Tab
        ent.bind("<FocusOut>", lambda _e, d=dali: self._resolver_formula(d), add="+")   # (v10.4.62)
        self._celdas[dali] = ent
        self._orden.append(dali)
        self._pintar(dali)

    def _filas_visibles(self):
        """Códigos DALI en pantalla, en orden (para las pruebas y las capturas del manual)."""
        return list(self._orden)

    def _resolver_formula(self, dali):
        """(v10.4.62) Como en Excel: al pulsar Intro o salir de la casilla, una fórmula («=1000/12») se sustituye por su
        resultado. Si no vale, se queda escrita (en rojo) y abajo se dice por qué."""
        var = self._vars.get(dali)
        if var is None or not EQ.es_formula(var.get()):
            return
        try:
            resultado = EQ.calcular_formula(var.get())
        except ValueError:
            return
        var.set(EQ.mostrar(resultado))

    def _siguiente(self, dali, paso):
        self._resolver_formula(dali)
        if dali not in self._orden:
            return "break"
        i = self._orden.index(dali) + paso
        if 0 <= i < len(self._orden):
            celda = self._celdas[self._orden[i]]
            celda.focus_set()
            celda.select_range(0, "end")
            self._ver_fila(celda)
        return "break"

    def _ver_fila(self, celda):
        """(v10.4.60, caso real: «cuando llego al final de abajo de la ventana no se mueven las líneas y el cursor se
        pierde») La tabla acompaña a la casilla con el foco."""
        from app.ui import rueda_raton
        try:
            rueda_raton.mantener_visible(self._canvas, self._rejilla, celda)
        except tk.TclError:
            pass

    # ── Escribir ──────────────────────────────────────────────────────────────────────────────────────────────
    def _escritos(self):
        return {d: v.get() for d, v in self._vars.items()}

    def _al_escribir(self, dali):
        self._pintar(dali)
        self._actualizar()

    def _pintar(self, dali):
        ent = self._celdas.get(dali)
        if ent is None:
            return
        f = self._por_dali[dali]
        if not f["en_catalogo"]:
            ent.configure(disabledbackground=C_FUERA)
            return
        texto = self._vars[dali].get()
        try:
            valor = EQ.validar(texto)
        except ValueError:
            ent.configure(bg=C_MAL, fg="#8B1E14")
            return
        if valor != f["conversion"]:
            ent.configure(bg=C_CAMBIADA, fg="#0D3C8C")
        elif valor is None:
            ent.configure(bg=C_VACIA, fg=C_TEXT)
        else:
            ent.configure(bg="white", fg=C_TEXT)

    def _actualizar(self):
        escritos = self._escritos()
        camb = EQ.cambios(self._filas, escritos)
        malos = {d: m for d, m in EQ.errores(escritos).items() if self._por_dali[d]["en_catalogo"]}
        quedan = [f for f in self._filas if f["en_catalogo"]]
        con = 0
        for f in quedan:
            try:
                con += EQ.validar(escritos[f["dali"]]) is not None
            except ValueError:
                pass
        self._chips["total"].configure(text=str(len(self._filas)))
        self._chips["con"].configure(text=str(con))
        self._chips["sin"].configure(text=str(len(quedan) - con))
        self._chips["camb"].configure(text=str(len(camb)))
        uno = self._candidatas_uno()
        self._btn_uno.configure(text=f"Poner 1 donde la unidad es la misma ({len(uno)})",
                                state="normal" if uno else "disabled", bg="#DCE6F2" if uno else C_APAGADO_BG,
                                fg=C_TEXT if uno else C_APAGADO_FG, cursor="hand2" if uno else "arrow")
        fuera = len(self._filas) - len(quedan)
        if self._cargando or self._error_carga:      # (v10.4.64)
            for clave in ("con", "sin", "camb"):
                self._chips[clave].configure(text="…" if self._cargando else "–")
            self._lbl_estado.configure(
                text=("⏳ Leyendo el nombre y la unidad SAP y las equivalencias del catálogo…" if self._cargando
                      else f"✘ No se ha podido leer el catálogo ({self._error_carga}). Pulsa «Continuar sin "
                           "cambios»; podrás revisarlas en la próxima tarifa."),
                fg="#555555" if self._cargando else "#B03A2E")
            self._btn_guardar.configure(text="✔  Guardar y continuar (0)", state="disabled", bg=C_APAGADO_BG,
                                        fg=C_APAGADO_FG, disabledforeground=C_APAGADO_FG, cursor="arrow")
            return
        if malos:
            d, m = next(iter(malos.items()))
            texto = f"✘ DALI {str(d).zfill(6)}: {m}." + (f"  (y {len(malos) - 1} más)" if len(malos) > 1 else "")
            self._lbl_estado.configure(text=texto, fg="#B03A2E")
        elif camb:
            self._lbl_estado.configure(text=f"{len(camb)} equivalencia(s) cambiada(s): se guardan en "
                                            "catalogo-dali-completo.xlsx y en Catálogo Asignaciones.", fg="#0D3C8C")
        else:
            texto = "Sin cambios. Pulsa «Continuar sin cambios» si todas son correctas."
            if fuera:
                texto += f"  {fuera} artículo(s) no están en el catálogo (en gris): no se pueden guardar."
            self._lbl_estado.configure(text=texto, fg=C_TEXT)
        activo = bool(camb) and not malos
        self._btn_guardar.configure(text=f"✔  Guardar y continuar ({len(camb)})")
        if activo:
            self._btn_guardar.configure(state="normal", bg=C_SUCCESS, fg="white", cursor="hand2")
        else:
            self._btn_guardar.configure(state="disabled", bg=C_APAGADO_BG, fg=C_APAGADO_FG,
                                        disabledforeground=C_APAGADO_FG, cursor="arrow")

    def _candidatas_uno(self):
        salida = []
        for f in self._filas:
            if f["en_catalogo"] and EQ.misma_unidad(f) and not self._vars[f["dali"]].get().strip():
                salida.append(f["dali"])
        return salida

    def _poner_uno(self):
        for dali in self._candidatas_uno():
            self._vars[dali].set("1")

    # ── Botones ───────────────────────────────────────────────────────────────────────────────────────────────
    def _guardar(self):
        escritos = self._escritos()
        if EQ.errores({d: t for d, t in escritos.items() if self._por_dali[d]["en_catalogo"]}):
            return
        camb = EQ.cambios(self._filas, escritos)
        if not camb:
            return
        self.cambios = camb
        self._cerrar()

    def _continuar_sin_cambios(self):
        camb = EQ.cambios(self._filas, self._escritos())
        if camb and not messagebox.askyesno(
                TITULO, f"Has cambiado {len(camb)} equivalencia(s) y no se han guardado.\n\n"
                        "¿Continuar sin guardarlas?", icon="warning", parent=self):
            return
        self.cambios = None
        self._cerrar()

    def _cerrar(self):
        try:
            self.grab_release()
        except tk.TclError:
            pass
        self.destroy()
        if self._al_cerrar:
            self._al_cerrar(self.cambios)
