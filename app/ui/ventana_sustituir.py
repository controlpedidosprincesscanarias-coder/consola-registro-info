# -*- coding: utf-8 -*-
"""
ventana_sustituir.py — «Sustituir materiales» del RINFO exprés (Acción 7; v10.4.46, petición de Víctor, 4 dic 2026:
«la idea son 4 materiales, 2 nuevos y 2 a retirar, se sustituyen entre sí»).

Un solo RINFO: los materiales con Registro Info salen (baja desde la fecha del cambio en los hoteles marcados) y los
que no lo tienen entran (Registro Info nuevo con su precio desde esa fecha). La ventana solo recoge los datos y los
devuelve con `generar(peticion)`; la lógica está en app/comun/rinfo_expres.py y el archivo lo escribe el RINFO
completo (GeneradorDesdeExistente), ver app/principal/accion_rinfo_expres.py.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as _dt
import tkinter as tk

from app.comun import rinfo_expres as RX
from app.comun.datos_tarifa import CENTROS_TARIFA
from app.comun.selector_fecha import boton_calendario, campo_con_calendario
from app.comun.tarifa_constants import (
    C_ACCENT, C_BG, C_DARK, C_ERROR, C_SUCCESS, C_TEXT, FONT_BOLD, FONT_LABEL, FONT_SMALL, FONT_SUB, FONT_TITLE,
)
from app.comun.tarifa_core import ajustar_geometria_pantalla, cargar_icono_ventana

C_SALE, C_ENTRA = "#FBE3E1", "#E3F4EA"


class VentanaSustituir(tk.Toplevel):
    def __init__(self, parent, datos, generar, hoy=None, al_generar=None):
        super().__init__(parent)
        self.title("Sustituir materiales — RINFO exprés")
        self.configure(bg=C_BG)
        cargar_icono_ventana(self)
        self._datos, self._generar, self._al_generar = datos, generar, al_generar
        self._sus = datos["sustituir"]
        self._hoy = hoy or _dt.date.today()
        self._var_ini = tk.StringVar(value=RX.fmt_fecha(self._hoy))
        self._var_fin = tk.StringVar(value=RX.fmt_fecha(RX.fin_propuesto_sustitucion(self._sus["salen"], self._hoy)))
        self._var_tel = tk.StringVar(value=self._sus.get("telefono") or "")
        self._precio = {}
        for mat, info in self._sus["entran"].items():
            ref = info.get("precio_ref")
            self._precio[mat] = tk.StringVar(value=RX.fmt_precio(ref) if ref else "")
        marcados = set(RX.centros_de_los_que_salen(self._sus["salen"])) or {c for _s, c, _n in CENTROS_TARIFA}
        self._hotel = {c: tk.BooleanVar(value=c in marcados) for _s, c, _n in CENTROS_TARIFA}
        self._construir()
        for var in [self._var_ini, self._var_fin, self._var_tel, *self._precio.values(), *self._hotel.values()]:
            var.trace_add("write", lambda *_a: self._refrescar())
        self._refrescar()
        ajustar_geometria_pantalla(self, 760)
        try:
            self.transient(parent)
            self.grab_set()
        except tk.TclError:
            pass

    # ── Construcción ──────────────────────────────────────────────────────────────────────────────────────────
    def _construir(self):
        hdr = tk.Frame(self, bg=C_DARK, padx=16, pady=10)
        hdr.pack(fill="x")
        tk.Label(hdr, text="🔁  Sustituir materiales", bg=C_DARK, fg=C_ACCENT, font=FONT_TITLE).pack(anchor="w")
        tk.Label(hdr, text="En un solo RINFO: los que salen se dan de baja y los que entran se dan de alta, desde el "
                           "mismo día.", bg=C_DARK, fg="#BDD5F0", font=FONT_SUB).pack(anchor="w")

        pie = tk.Frame(self, bg="#E9EEF5", padx=16, pady=10)
        pie.pack(fill="x", side="bottom")
        self._lbl_resumen = tk.Label(pie, text="", bg="#E9EEF5", fg=C_TEXT, font=FONT_LABEL, justify="left",
                                     wraplength=480, anchor="w")
        self._lbl_resumen.pack(side="left", fill="x", expand=True)
        tk.Button(pie, text="Cancelar", font=FONT_LABEL, relief="flat", bg="#D8DEE8", padx=12,
                  command=self.destroy).pack(side="right", padx=(8, 0))
        from app.ui.ventana_rinfo_expres import estado_boton
        self._estado_boton = estado_boton
        self._btn_generar = tk.Button(pie, text="🔁  Generar RINFO", font=FONT_BOLD, bg=C_SUCCESS, fg="white",
                                      relief="flat", padx=14, pady=4, cursor="hand2", command=self._pulsar_generar)
        self._btn_generar.pack(side="right")

        cuerpo = tk.Frame(self, bg=C_BG, padx=16, pady=10)
        cuerpo.pack(fill="both", expand=True)
        tk.Label(cuerpo, text=f"Proveedor: {self._datos.get('nombre', '')}  [{self._datos.get('proveedor', '')}]   ·   "
                              f"Purchasing: «{(self._datos.get('purchasing') or ('', ''))[1]}»",
                 bg=C_BG, fg="#285FA8", font=FONT_BOLD, anchor="w").pack(fill="x")

        tk.Label(cuerpo, text="Salen (se marcan para borrado en SAP desde el día del cambio)", bg=C_BG, fg=C_TEXT,
                 font=FONT_BOLD).pack(anchor="w", pady=(10, 2))
        self._filas_salen, self._ent_precio = [], {}
        for mat, info in self._sus["salen"].items():
            actual = None
            for periodos in (info.get("periodos") or {}).values():
                actual = actual or RX.precio_vigente(periodos, self._hoy)
            texto = f"🗑  {mat}  {info.get('texto', '')}" + (f"   (ahora {RX.fmt_precio(actual['precio'])} €)"
                                                             if actual else "")
            lbl = tk.Label(cuerpo, text=texto, bg=C_SALE, fg="#8B1E14", font=FONT_SMALL, anchor="w", padx=8, pady=2)
            lbl.pack(fill="x", pady=1)
            self._filas_salen.append(lbl)

        tk.Label(cuerpo, text="Entran (Registro Info nuevo; escribe su precio)", bg=C_BG, fg=C_TEXT,
                 font=FONT_BOLD).pack(anchor="w", pady=(10, 2))
        for mat, info in self._sus["entran"].items():
            fila = tk.Frame(cuerpo, bg=C_ENTRA, padx=8, pady=2)
            fila.pack(fill="x", pady=1)
            um = f" ({info['um']})" if info.get("um") else ""
            tk.Label(fila, text=f"🆕  {mat}  {info.get('texto', '')}{um}", bg=C_ENTRA, fg="#1E5631",
                     font=FONT_SMALL, anchor="w").pack(side="left", fill="x", expand=True)
            tk.Label(fila, text="€", bg=C_ENTRA, font=FONT_BOLD).pack(side="right")
            self._ent_precio[mat] = tk.Entry(fila, textvariable=self._precio[mat], width=9, justify="right",
                                             font=("Segoe UI", 10))
            self._ent_precio[mat].pack(side="right", padx=(6, 2))

        ff = tk.Frame(cuerpo, bg=C_BG)
        ff.pack(fill="x", pady=(12, 0))
        tk.Label(ff, text="Día del cambio", bg=C_BG, font=FONT_BOLD).pack(side="left")
        self._ent_ini = tk.Entry(ff, textvariable=self._var_ini, width=11, font=("Segoe UI", 11))
        self._ent_ini.pack(side="left", padx=(6, 2))
        boton_calendario(ff, self._var_ini, formato=RX.fmt_fecha, bg=C_BG, font=("Segoe UI", 11)).pack(side="left")
        tk.Label(ff, text="   precios nuevos hasta", bg=C_BG, font=FONT_BOLD).pack(side="left")
        self._ent_fin = tk.Entry(ff, textvariable=self._var_fin, width=11, font=("Segoe UI", 11))
        self._ent_fin.pack(side="left", padx=(6, 2))
        boton_calendario(ff, self._var_fin, formato=RX.fmt_fecha, bg=C_BG, font=("Segoe UI", 11)).pack(side="left")
        campo_con_calendario(self._ent_ini, self._var_ini, formato=RX.fmt_fecha)
        campo_con_calendario(self._ent_fin, self._var_fin, formato=RX.fmt_fecha)
        tk.Label(cuerpo, text="Los que salen dejan de valer la víspera del día del cambio; los que entran empiezan ese "
                              "día.", bg=C_BG, fg="#555", font=FONT_SMALL).pack(anchor="w")

        fh = self._frm_hoteles = tk.Frame(cuerpo, bg=C_BG)
        fh.pack(fill="x", pady=(10, 0))
        tk.Label(fh, text="Hoteles", bg=C_BG, font=FONT_BOLD).pack(side="left", padx=(0, 6))
        for sigla, centro, _n in CENTROS_TARIFA:
            tk.Checkbutton(fh, text=sigla, variable=self._hotel[centro], bg=C_BG, font=FONT_SMALL).pack(side="left")

        ft = tk.Frame(cuerpo, bg=C_BG)
        ft.pack(fill="x", pady=(10, 0))
        tk.Label(ft, text="Teléfono del proveedor", bg=C_BG, font=FONT_BOLD).pack(side="left")
        tk.Entry(ft, textvariable=self._var_tel, width=14, font=("Segoe UI", 10)).pack(side="left", padx=(6, 0))

    # ── Datos ─────────────────────────────────────────────────────────────────────────────────────────────────
    def peticion(self):
        inicio, fin = RX.leer_fecha(self._var_ini.get()), RX.leer_fecha(self._var_fin.get())
        precios = {m: RX.leer_precio(v.get()) for m, v in self._precio.items()}
        centros = [c for _s, c, _n in CENTROS_TARIFA if self._hotel[c].get()]
        errores, avisos = RX.validar_sustitucion(inicio, fin, precios, centros, self._hoy)
        return {"modo": "sustituir", "datos": self._datos, "inicio": inicio, "fin": fin, "centros": centros,
                "precios": precios, "telefono": self._var_tel.get().strip()}, errores, avisos

    def _refrescar(self):
        pet, errores, avisos = self.peticion()
        self._estado_boton(self._btn_generar, not errores, C_SUCCESS)
        if errores:
            self._lbl_resumen.config(text="✗ " + " ".join(errores), fg=C_ERROR)
            return
        texto = (f"Salen {len(self._sus['salen'])} y entran {len(pet['precios'])} material(es) el "
                 f"{RX.fmt_fecha(pet['inicio'])}, en {len(pet['centros'])} hotel(es).")
        if avisos:
            texto += "  ⚠ " + " ".join(avisos)
        self._lbl_resumen.config(text=texto, fg=C_TEXT)

    def _pulsar_generar(self):
        pet, errores, _avisos = self.peticion()
        if errores:
            self._refrescar()
            return
        self.destroy()
        if self._al_generar:
            self._al_generar()
        self._generar(pet)
