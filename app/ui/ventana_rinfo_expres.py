# -*- coding: utf-8 -*-
"""
ventana_rinfo_expres.py — Acción 7, «RINFO exprés» (petición de Víctor, 1 dic 2026): un RINFO con solo uno o
varios materiales de un proveedor, para una oferta puntual o para corregir un precio mal cargado.

Una ventana en tres pasos:
  1. Materiales: se escriben o pegan los códigos SAP; cada uno sale como una etiqueta (✔ del proveedor, ✘ de otro
     proveedor o sin Registro Info). Si no hay Purchasing, el aviso de siempre con «Descargar el Purchasing de SAP»
     y «Crear desde cero».
  2. Qué hacer y la LÍNEA DE TIEMPO: «Oferta puntual», «Corregir un precio» (se pulsa la barra del periodo) o
     «Precio nuevo desde una fecha»; fechas con atajos; un precio por material para todos los hoteles, con la opción
     de poner otro en alguno; arriba «Ahora en SAP» y abajo «Quedará en SAP», que cambia al momento.
  3. Resumen y «Generar RINFO exprés».

La lógica está en app/comun/rinfo_expres.py (sin tkinter, con pruebas). La ventana no lee archivos: recibe
`buscar(codigos)` (se llama en un hilo) y `generar(peticion)`, y `descargar(nombre_proveedor)` para la ayuda de SAP.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as _dt
import threading
import tkinter as tk

from app.comun import rinfo_expres as RX
from app.comun.selector_fecha import boton_calendario, campo_con_calendario  # (3 dic 2026) calendario de las fechas
from app.comun.datos_tarifa import CENTROS_TARIFA
from app.comun.tarifa_constants import (
    C_ACCENT, C_BG, C_DARK, C_ERROR, C_SUCCESS, C_TEXT, FONT_BOLD, FONT_LABEL, FONT_SMALL, FONT_SUB,
    FONT_TITLE,
)
from app.comun.tarifa_core import ajustar_geometria_pantalla, cargar_icono_ventana

TITULO = "RINFO exprés"
MODOS = (("oferta", "🏷️  Oferta puntual", "Un precio entre dos fechas; al acabar vuelve el precio anterior."),
         ("corregir", "🛠️  Corregir un precio", "Pulsa en la línea de tiempo el periodo mal cargado."),
         ("nuevo", "➡️  Precio nuevo desde una fecha", "El precio nuevo empieza ese día; el anterior se cierra."))
C_ETIQ_OK, C_ETIQ_MAL = "#E3F4EA", "#FBE3E1"
C_BARRA, C_BARRA_TXT = "#5B86B8", "#FFFFFF"
C_NUEVO, C_REANUDA, C_PISTA = "#F0A500", "#A9C6E8", "#E6EBF2"
C_APAGADO_BG, C_APAGADO_FG = "#C9D1DB", "#4E5A66"   # botón desactivado: legible (en Windows el gris sobre verde no se lee)
ANCHO_SIGLA, ALTO_FILA = 96, 22
MESES = ("ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic")


def estado_boton(boton, activo, color):
    """(2 dic 2026, caso real en Windows: «los botones verdes no se leen») Activo, con su color y texto blanco;
    desactivado, gris claro con el texto oscuro, para que se lea."""
    if activo:
        boton.config(state="normal", bg=color, fg="white", cursor="hand2")
    else:
        boton.config(state="disabled", bg=C_APAGADO_BG, fg=C_APAGADO_FG, disabledforeground=C_APAGADO_FG,
                     cursor="arrow")


class VentanaRinfoExpres(tk.Toplevel):
    def __init__(self, parent, buscar, generar, descargar=None, hoy=None, texto_inicial="", telefono=None,
                 reactivar=None):
        super().__init__(parent)
        self.title(TITULO)
        self.configure(bg=C_BG)
        cargar_icono_ventana(self)
        self._buscar, self._generar, self._descargar = buscar, generar, descargar
        # (v10.4.48) reactivar(parent, bajas, (código, nombre del proveedor)): la guía de SAP para quitar la marca de
        # borrado de los dados de baja
        self._reactivar = reactivar
        # (2 dic 2026, petición de Víctor) telefono(nombre_sap, codigo_sap) → (teléfono, de dónde sale): se llama en un
        # hilo cada vez que cambia el proveedor elegido desde cero
        self._buscar_telefono = telefono
        self._tel_pedido = None
        self._hoy = hoy or _dt.date.today()
        self._datos = None              # lo que devuelve buscar()
        self._modo = tk.StringVar(value="oferta")
        self._var_ini, self._var_fin = tk.StringVar(), tk.StringVar()
        self._var_tel = tk.StringVar()
        self._mat_activo = tk.StringVar()
        self._precio = {}               # material → StringVar (precio para todos los hoteles)
        self._por_hotel = {}            # material → BooleanVar
        self._precio_hotel = {}         # (material, centro) → StringVar
        self._hotel_on = {}             # (material, centro) → BooleanVar
        self._cero = {}                 # material → StringVar: qué hacer con un precio 0 (RX.CERO_*; "" sin elegir)
        self._periodo_elegido = None
        self._pendiente = None
        self._construir()
        if texto_inicial:
            self._var_codigos.set(texto_inicial)
        ajustar_geometria_pantalla(self, 980)
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.after(50, lambda: self._ent_codigos.focus_set())

    # ── Construcción ──────────────────────────────────────────────────────────────────────────────────────────
    def _construir(self):
        hdr = tk.Frame(self, bg=C_DARK, padx=16, pady=10)
        hdr.pack(fill="x")
        tk.Label(hdr, text="⚡  RINFO exprés", bg=C_DARK, fg=C_ACCENT, font=FONT_TITLE).pack(anchor="w")
        tk.Label(hdr, text="Ofertas puntuales y correcciones de precio de uno o varios materiales, sin rehacer el "
                           "RINFO entero.", bg=C_DARK, fg="#BDD5F0", font=FONT_SUB).pack(anchor="w")

        # Paso 3 (se coloca antes que el cuerpo para que siempre se vea)
        pie = tk.Frame(self, bg="#E9EEF5", padx=16, pady=10)
        pie.pack(fill="x", side="bottom")
        self._lbl_resumen = tk.Label(pie, text="", bg="#E9EEF5", fg=C_TEXT, font=FONT_LABEL, justify="left",
                                     wraplength=700, anchor="w")
        self._lbl_resumen.pack(side="left", fill="x", expand=True)
        tk.Button(pie, text="Cancelar", font=FONT_LABEL, relief="flat", bg="#D8DEE8", padx=12,
                  command=self.destroy).pack(side="right", padx=(8, 0))
        self._btn_generar = tk.Button(pie, text="⚡  Generar RINFO exprés", font=FONT_BOLD, bg=C_SUCCESS, fg="white",
                                      relief="flat", padx=14, pady=4, cursor="hand2", state="disabled",
                                      command=self._pulsar_generar)
        self._btn_generar.pack(side="right")
        estado_boton(self._btn_generar, False, C_SUCCESS)

        cuerpo = tk.Frame(self, bg=C_BG, padx=16, pady=10)
        cuerpo.pack(fill="both", expand=True)

        # Paso 1
        self._titulo_paso(cuerpo, "1", "Materiales (códigos SAP del mismo proveedor)")
        f1 = tk.Frame(cuerpo, bg=C_BG)
        f1.pack(fill="x")
        self._var_codigos = tk.StringVar()
        self._ent_codigos = tk.Entry(f1, textvariable=self._var_codigos, font=("Segoe UI", 11))
        self._ent_codigos.pack(side="left", fill="x", expand=True, ipady=3)
        self._ent_codigos.bind("<Return>", lambda _e: self._lanzar_busqueda())
        self._btn_buscar = tk.Button(f1, text="Buscar", font=FONT_BOLD, bg="#285FA8", fg="white", relief="flat",
                                     padx=14, cursor="hand2", command=self._lanzar_busqueda)
        self._btn_buscar.pack(side="left", padx=(8, 0))
        tk.Label(cuerpo, text="Puedes pegar varios, separados por comas o en líneas distintas.", bg=C_BG,
                 fg="#777", font=FONT_SMALL).pack(anchor="w")
        self._frm_etiquetas = tk.Frame(cuerpo, bg=C_BG)
        self._frm_etiquetas.pack(fill="x", pady=(6, 0))
        self._lbl_purchasing = tk.Label(cuerpo, text="", bg=C_BG, fg="#285FA8", font=FONT_BOLD, justify="left",
                                        wraplength=920, anchor="w")
        self._lbl_purchasing.pack(fill="x")
        self._frm_aviso = tk.Frame(cuerpo, bg=C_BG)
        self._frm_aviso.pack(fill="x")

        # Paso 2 (se enseña al encontrar los materiales)
        self._frm_paso2 = tk.Frame(cuerpo, bg=C_BG)
        self._construir_paso2(self._frm_paso2)

    def _titulo_paso(self, padre, numero, texto):
        f = tk.Frame(padre, bg=C_BG)
        f.pack(fill="x", pady=(6, 4))
        tk.Label(f, text=f" {numero} ", bg=C_ACCENT, fg=C_DARK, font=FONT_BOLD).pack(side="left")
        tk.Label(f, text=f"  {texto}", bg=C_BG, fg=C_TEXT, font=FONT_BOLD).pack(side="left")

    def _construir_paso2(self, padre):
        self._titulo_paso(padre, "2", "Qué quieres hacer")
        fm = tk.Frame(padre, bg=C_BG)
        fm.pack(fill="x")
        self._btn_modo = {}
        for clave, texto, ayuda in MODOS:
            b = tk.Radiobutton(fm, text=texto, variable=self._modo, value=clave, indicatoron=False,
                               font=FONT_BOLD, padx=10, pady=6, bg="#DCE4EF", selectcolor=C_ACCENT,
                               relief="flat", cursor="hand2", command=self._cambiar_modo)
            b.pack(side="left", padx=(0, 6))
            self._btn_modo[clave] = b
        self._lbl_ayuda_modo = tk.Label(padre, text=MODOS[0][2], bg=C_BG, fg="#555", font=FONT_SMALL)
        self._lbl_ayuda_modo.pack(anchor="w", pady=(2, 4))

        ff = tk.Frame(padre, bg=C_BG)
        ff.pack(fill="x")
        tk.Label(ff, text="Desde", bg=C_BG, font=FONT_BOLD).pack(side="left")
        self._ent_ini = tk.Entry(ff, textvariable=self._var_ini, width=11, font=("Segoe UI", 10), justify="center")
        self._ent_ini.pack(side="left", padx=(4, 0))
        # (v10.4.32, petición de Víctor, 3 dic 2026) calendario para elegir las fechas: 📅 o pulsando en la casilla
        self._btn_cal_ini = boton_calendario(ff, self._var_ini, formato=RX.fmt_fecha, bg=C_BG, font=("Segoe UI", 11))
        self._btn_cal_ini.pack(side="left", padx=(0, 8))
        tk.Label(ff, text="hasta", bg=C_BG, font=FONT_BOLD).pack(side="left")
        self._ent_fin = tk.Entry(ff, textvariable=self._var_fin, width=11, font=("Segoe UI", 10), justify="center")
        self._ent_fin.pack(side="left", padx=(4, 0))
        self._btn_cal_fin = boton_calendario(ff, self._var_fin, formato=RX.fmt_fecha, bg=C_BG, font=("Segoe UI", 11))
        self._btn_cal_fin.pack(side="left", padx=(0, 12))
        campo_con_calendario(self._ent_ini, self._var_ini, formato=RX.fmt_fecha)
        campo_con_calendario(self._ent_fin, self._var_fin, formato=RX.fmt_fecha)
        for texto, fn in (("Hoy → fin de mes", self._atajo_mes), ("Mes que viene", self._atajo_mes_siguiente),
                          ("Hasta fin de año", self._atajo_anio)):
            tk.Button(ff, text=texto, font=FONT_SMALL, relief="flat", bg="#E2E8F0", padx=6, cursor="hand2",
                      command=fn).pack(side="left", padx=(0, 4))
        # (1 dic 2026) Desde cero: el proveedor SAP, a la vista y a elegir si no está claro
        self._frm_prov = tk.Frame(padre, bg=C_BG)
        tk.Label(self._frm_prov, text="Proveedor SAP", bg=C_BG, font=FONT_BOLD).pack(side="left")
        self._var_prov = tk.StringVar()
        from tkinter import ttk
        self._cmb_prov = ttk.Combobox(self._frm_prov, textvariable=self._var_prov, state="readonly", width=48)
        self._cmb_prov.pack(side="left", padx=(6, 8))
        # (2 dic 2026, petición de Víctor) o por su código SAP, buscándolo en Proveedores.xlsx de RECURSOS
        tk.Label(self._frm_prov, text="o código SAP", bg=C_BG, font=FONT_BOLD).pack(side="left")
        self._var_cod_prov = tk.StringVar()
        self._ent_cod_prov = tk.Entry(self._frm_prov, textvariable=self._var_cod_prov, width=10, font=FONT_LABEL)
        self._ent_cod_prov.pack(side="left", padx=(6, 8))
        self._var_cod_prov.trace_add("write", lambda *_a: self._proveedor_por_codigo())
        self._lbl_prov = tk.Label(self._frm_prov, text="", bg=C_BG, font=FONT_SMALL)
        self._lbl_prov.pack(side="left")
        self._var_prov.trace_add("write", lambda *_a: (self._marcar_proveedor_elegido(), self._telefono_del_elegido(),
                                                       self._programar_refresco()))
        self._frm_tel = tk.Frame(ff, bg=C_BG)
        tk.Label(self._frm_tel, text="   Teléfono del proveedor", bg=C_BG, font=FONT_BOLD).pack(side="left")
        tk.Entry(self._frm_tel, textvariable=self._var_tel, width=12, font=("Segoe UI", 10)).pack(side="left",
                                                                                                padx=4)
        self._lbl_tel = tk.Label(self._frm_tel, text="", bg=C_BG, fg="#555", font=FONT_SMALL)
        self._lbl_tel.pack(side="left")
        for v in (self._var_ini, self._var_fin):
            v.trace_add("write", lambda *_a: self._programar_refresco())

        self._frm_mats = tk.Frame(padre, bg=C_BG)
        self._frm_mats.pack(fill="x", pady=(8, 2))
        self._frm_material = tk.Frame(padre, bg=C_BG)
        self._frm_material.pack(fill="x")

        lin = tk.Frame(padre, bg="white", highlightbackground="#C8D2E0", highlightthickness=1)
        lin.pack(fill="both", expand=True, pady=(8, 0))
        self._cv = tk.Canvas(lin, bg="white", height=300, highlightthickness=0)
        barra = tk.Scrollbar(lin, orient="vertical", command=self._cv.yview)
        self._cv.configure(yscrollcommand=barra.set)
        barra.pack(side="right", fill="y")
        self._cv.pack(side="left", fill="both", expand=True)
        self._cv.bind("<MouseWheel>", lambda e: self._cv.yview_scroll(int(-e.delta / 120), "units"))
        self._cv.bind("<Configure>", lambda _e: self._programar_refresco())

    # ── Paso 1: buscar ────────────────────────────────────────────────────────────────────────────────────────
    def _lanzar_busqueda(self):
        codigos = RX.parsear_codigos(self._var_codigos.get())
        if not codigos:
            self._lbl_purchasing.config(text="Escribe al menos un código SAP.", fg=C_ERROR)
            return
        self._btn_buscar.config(state="disabled", text="Buscando…")
        self._lbl_purchasing.config(text="Buscando en los Purchasing de TARIFAS…", fg="#285FA8")
        caja = {}
        hilo = threading.Thread(target=lambda: caja.update(r=self._buscar_seguro(codigos)), daemon=True)
        hilo.start()

        def esperar():
            if hilo.is_alive():
                self.after(120, esperar)
                return
            self._btn_buscar.config(state="normal", text="Buscar")
            self.mostrar(caja.get("r"))
        self.after(120, esperar)

    def _buscar_seguro(self, codigos):
        try:
            return self._buscar(codigos)
        except Exception as e:  # noqa: BLE001
            return {"error": str(e)}

    def mostrar(self, datos):
        """Pinta el resultado de buscar() (se puede llamar directamente, p. ej. desde las pruebas)."""
        self._mostrar(datos)
        self._ajustar_alto()

    def _ajustar_alto(self):
        """(1 dic 2026, caso real v10.4.08) La ventana crece si lo de dentro no cabe: el aviso «sin Purchasing» con
        «Crear desde cero» quedaba escondido debajo del pie y no dejaba avanzar."""
        self.update_idletasks()
        necesita = self.winfo_reqheight()
        if necesita > self.winfo_height():
            alto = min(necesita + 10, self.winfo_screenheight() - 80)
            self.geometry(f"{self.winfo_width()}x{alto}+{self.winfo_x()}+{max(0, min(self.winfo_y(), 20))}")

    def _mostrar(self, datos):
        self._datos = datos or {}
        for w in self._frm_etiquetas.winfo_children() + self._frm_aviso.winfo_children():
            w.destroy()
        # Un marco que se queda sin nada dentro conserva su alto en Tk: se le pide 1 px para que no deje un hueco
        self._frm_etiquetas.configure(height=1)
        self._frm_aviso.configure(height=1)
        if self._datos.get("error"):
            self._lbl_purchasing.config(text=f"No se ha podido buscar: {self._datos['error']}", fg=C_ERROR)
            return
        for cod, info in self._datos.get("detalle", {}).items():
            self._etiqueta(f"✔ {cod}  {info.get('texto', '')}", True)
        for cod, otro in self._datos.get("otro_proveedor", {}).items():
            self._etiqueta(f"✘ {cod}  es de otro proveedor ({otro}): no se puede mezclar", False)
        for cod in self._datos.get("fuera", []):
            self._etiqueta(f"✘ {cod}  no está en el Purchasing elegido: descarga uno más reciente", False)
        bajas = self._datos.get("bajas") or {}
        for cod in self._datos.get("de_baja", []):
            if cod in bajas:
                self._etiqueta_baja(cod, bajas[cod])
            else:
                self._etiqueta(f"✘ {cod}  dado de baja en SAP en todos los hoteles: reactívalo antes en SAP", False)
        if bajas and self._reactivar:
            self._btn_reactivar = tk.Button(
                self._frm_etiquetas, text="🔧  Cómo quitar la marca de borrado en SAP", font=FONT_BOLD,
                relief="flat", padx=10, bg="#8B1E14", fg="white", cursor="hand2",
                command=lambda b=dict(bajas): self._reactivar(
                    self, b, (self._datos.get("proveedor", ""), self._datos.get("nombre", ""))))
            self._btn_reactivar.pack(anchor="w", pady=(2, 4))
        for cod in self._datos.get("con_escalas", []):
            self._etiqueta(f"✘ {cod}  tiene escalado de precio en SAP: hazlo con el RINFO completo", False)
        sin = self._datos.get("sin_registro", [])
        modo_cero = self._datos.get("modo") == "cero"
        if not modo_cero:
            for cod in sin:
                self._etiqueta(f"✘ {cod}  sin Registro Info en ningún Purchasing", False)
        pur = self._datos.get("purchasing")
        if pur and not modo_cero:
            fecha = pur[2].strftime("%d/%m/%Y %H:%M") if pur[2] else ""
            self._lbl_purchasing.config(
                text=f"Proveedor: {self._datos.get('nombre', '')}   ·   Purchasing: «{pur[1]}» ({fecha})", fg="#285FA8")
            for linea in self._datos.get("avisos_purchasing", []):
                tk.Label(self._frm_aviso, text="⚠  " + linea, bg="#FFF1D6", fg="#7A4B00", font=FONT_SMALL,
                         justify="left", wraplength=920, anchor="w", padx=8, pady=3).pack(fill="x", pady=(2, 0))
        elif not modo_cero:
            self._lbl_purchasing.config(text="", fg="#285FA8")
        if not modo_cero and "sustituir" in self._datos:
            self._aviso_sustituir()
        if not self._datos.get("detalle") and sin and not modo_cero:
            self._aviso_sin_purchasing()
            self._frm_paso2.pack_forget()
            estado_boton(self._btn_generar, False, C_SUCCESS)
            self._lbl_resumen.config(text="")
            return
        if modo_cero:
            self._lbl_purchasing.config(
                text="🆕 Registro Info nuevo, desde cero · proveedor en el catálogo: "
                     f"{self._datos.get('proveedor_dali') or self._datos.get('nombre') or 'sin proveedor asignado en DALI'}",
                fg="#1A7A40")
            self._frm_tel.pack(side="left")
            self._var_tel.set(self._datos.get("telefono", ""))
            self._preparar_proveedor()
        else:
            self._frm_tel.pack_forget()
            self._frm_prov.pack_forget()
        if self._datos.get("detalle"):
            self._preparar_paso2()

    def _preparar_proveedor(self):
        lista = self._datos.get("candidatos_proveedor") or []
        self._opciones_prov = {f"{n}  [{c or 'sin código'}]   ({p} %)": (n, c) for p, n, c in lista}
        self._cmb_prov.configure(values=list(self._opciones_prov))
        elegido = self._datos.get("proveedor_elegido")
        self._var_prov.set(list(self._opciones_prov)[elegido] if elegido is not None and lista else "")
        self._var_cod_prov.set("")
        if not self._datos.get("proveedor_dali"):     # (v10.4.66) el artículo no tiene proveedor en DALI
            self._lbl_prov.config(text="Sin proveedor asignado en DALI: escribe el código SAP del proveedor",
                                  fg=C_ERROR)
        elif not lista:
            self._lbl_prov.config(text="Ninguno parecido: escribe su código SAP", fg=C_ERROR)
        elif elegido is None:
            self._lbl_prov.config(text="Hay varios parecidos: elige el bueno o escribe su código", fg=C_ERROR)
        else:
            self._lbl_prov.config(text="✔ encontrado en Proveedores.xlsx", fg="#1E5631")
        if self._datos.get("telefono_de"):
            self._lbl_purchasing.config(text=self._lbl_purchasing.cget("text")
                                        + f"   ·   teléfono de «{self._datos['telefono_de']}»")
        self._frm_prov.pack(fill="x", pady=(4, 0), before=self._frm_mats)

    def _proveedor_por_codigo(self):
        """El proveedor escrito por su código SAP: si está en Proveedores.xlsx se elige; si no, no hay ninguno
        elegido (no se genera con un proveedor que no corresponde)."""
        codigo = self._var_cod_prov.get().strip()
        if not codigo or not self._datos:
            return
        encontrado = RX.proveedor_por_codigo(self._datos.get("proveedores_sap") or [], codigo)
        if not encontrado:
            self._var_prov.set("")
            self._lbl_prov.config(text=f"✘ El código {codigo} no está en Proveedores.xlsx (RECURSOS)", fg=C_ERROR)
            return
        nombre, cod = encontrado
        clave = next((k for k, v in self._opciones_prov.items() if v[1] == cod), None)
        if clave is None:
            clave = f"{nombre}  [{cod}]   (por código)"
            self._opciones_prov[clave] = (nombre, cod)
            self._cmb_prov.configure(values=list(self._opciones_prov))
        self._var_prov.set(clave)
        self._lbl_prov.config(text="✔ código encontrado en Proveedores.xlsx", fg="#1E5631")

    def _telefono_del_elegido(self):
        """Busca en un hilo el teléfono del proveedor elegido y lo pone (vacío si no lo encuentra, para escribirlo)."""
        prov = self.proveedor_elegido()
        if not prov or not self._buscar_telefono or (self._datos or {}).get("modo") != "cero":
            return
        if prov == self._tel_pedido:
            return
        self._tel_pedido = prov
        self._lbl_tel.config(text="buscando…", fg="#555")

        resultado = []

        def hilo():                              # sin tocar Tk desde el hilo: el principal lo recoge sondeando
            try:
                resultado.append(self._buscar_telefono(*prov))
            except Exception:  # noqa: BLE001
                resultado.append(("", ""))

        def recoger():
            try:
                if not self.winfo_exists():
                    return
            except tk.TclError:
                return
            if not resultado:
                self.after(100, recoger)
                return
            self._poner_telefono(prov, *resultado[0])
        threading.Thread(target=hilo, daemon=True, name="TelefonoProveedor").start()
        self.after(100, recoger)

    def _poner_telefono(self, prov, tel, origen):
        if not self.winfo_exists() or prov != self.proveedor_elegido():
            return                               # entretanto se eligió otro: manda su búsqueda
        self._var_tel.set(tel or "")
        if tel:
            self._lbl_tel.config(text=f"de «{origen}»" if origen else "", fg="#555")
        else:
            self._lbl_tel.config(text="no encontrado: escríbelo", fg=C_ERROR)

    def _marcar_proveedor_elegido(self):
        if self.proveedor_elegido() and self._lbl_prov.cget("fg") == C_ERROR and getattr(self, "_opciones_prov", None):
            self._lbl_prov.config(text="✔ elegido", fg="#1E5631")

    def proveedor_elegido(self):
        return getattr(self, "_opciones_prov", {}).get(self._var_prov.get())

    def _etiqueta(self, texto, ok):
        tk.Label(self._frm_etiquetas, text=texto, bg=C_ETIQ_OK if ok else C_ETIQ_MAL,
                 fg="#1E5631" if ok else "#8B1E14", font=FONT_SMALL, padx=8, pady=2, anchor="w").pack(
            fill="x", pady=1)

    def _etiqueta_baja(self, cod, baja):
        """(v10.4.48, petición de Víctor) El material dado de baja con su Registro Info (en un campo de solo lectura:
        el botón derecho lo copia) y los hoteles donde está bloqueado, para quitar la marca en SAP."""
        fila = tk.Frame(self._frm_etiquetas, bg=C_ETIQ_MAL, padx=8, pady=2)
        fila.pack(fill="x", pady=1)
        que = "Registro Info marcado para borrado" if baja.get("entero") else "dado de baja en todos los hoteles"
        tk.Label(fila, text=f"✘ {cod}  {baja.get('texto', '')} — {que} · Registro Info", bg=C_ETIQ_MAL,
                 fg="#8B1E14", font=FONT_SMALL).pack(side="left")
        var = tk.StringVar(value=baja.get("registro") or "?")
        ent = tk.Entry(fila, textvariable=var, width=max(len(var.get()) + 2, 8), font=("Segoe UI", 9, "bold"),
                       state="readonly", readonlybackground="white", fg="#8B1E14", relief="flat", justify="center")
        ent.pack(side="left", padx=(4, 4))
        ent._var = var
        centros = baja.get("centros") or []
        if centros:
            # (v10.4.50, caso real: con los 10 hoteles la lista no cabía y se cortaba por la izquierda) Solo las siglas
            sigla = {c: s for s, c, _n in CENTROS_TARIFA}
            texto = (f"en sus {len(centros)} hoteles" if len(centros) == len(CENTROS_TARIFA)
                     else "hoteles " + " ".join(sigla.get(c, c) for c in centros))
            tk.Label(fila, text=texto, bg=C_ETIQ_MAL, fg="#8B1E14", font=FONT_SMALL, anchor="w").pack(side="left")
        self._ent_registros = getattr(self, "_ent_registros", {})
        self._ent_registros[cod] = ent

    def _aviso_sin_purchasing(self):
        """Lo mismo que al crear un RINFO sin Purchasing: descargarlo de SAP o crear el Registro Info desde cero."""
        caja = tk.Frame(self._frm_aviso, bg="#8B5A00", padx=12, pady=8)
        caja.pack(fill="x", pady=(6, 0))
        nombre = self._datos.get("nombre", "")
        sin = self._datos.get("sin_registro", [])
        de_baja = self._datos.get("de_baja", [])
        if self._datos.get("purchasing"):
            # (v10.4.50, caso real 10100154 / 10104167) Hay Purchasing, pero los que se piden no tienen Registro Info
            # (y los demás ya están dados de baja): no es que falte el Purchasing.
            titulo = f"⚠  Sin Registro Info en el Purchasing: {', '.join(sin)}"
            texto = ((f"{', '.join(de_baja)} ya {'está' if len(de_baja) == 1 else 'están'} dado"
                      f"{'' if len(de_baja) == 1 else 's'} de baja en SAP en todos sus hoteles: no hace falta "
                      "retirarlo en este RINFO. " if de_baja else "")
                     + "«Crear desde cero» da de alta un Registro Info nuevo. Si crees que sí lo tiene en SAP, "
                       "descarga de nuevo el Purchasing y vuelve a buscar.")
        else:
            titulo = "⚠  No se encontró Purchasing Info Records con estos materiales"
            texto = ((f"Proveedor en el catálogo: {nombre}. " if nombre else "")
                     + "Descárgalo de SAP y guárdalo en TARIFAS, o crea el Registro Info desde cero.")
        tk.Label(caja, text=titulo, bg="#8B5A00", fg="white", font=FONT_BOLD, wraplength=900,
                 justify="left").pack(anchor="w")
        tk.Label(caja, text=texto, bg="#8B5A00", fg="#FFD99A", font=FONT_SMALL, wraplength=900,
                 justify="left").pack(anchor="w")
        fb = tk.Frame(caja, bg="#8B5A00")
        fb.pack(fill="x", pady=(6, 0))
        tk.Button(fb, text="📥  Descargar el Purchasing de SAP", font=FONT_BOLD, relief="flat", padx=10,
                  cursor="hand2", command=lambda: self._descargar and self._descargar(nombre)).pack(side="left")
        boton_cero = tk.Button(fb, text="🆕  Crear desde cero", font=FONT_BOLD, relief="flat", padx=10,
                               bg="#1A7A40", fg="white", cursor="hand2", command=self._crear_desde_cero)
        boton_cero.pack(side="left", padx=(8, 0))
        if not self._datos.get("cero"):
            estado_boton(boton_cero, False, "#1A7A40")
            tk.Label(caja, text=self._datos.get("motivo_sin_cero", ""), bg="#8B5A00", fg="#FFD99A",
                     font=FONT_SMALL, wraplength=900, justify="left").pack(anchor="w", pady=(4, 0))

    def _aviso_sustituir(self):
        """(v10.4.46, petición de Víctor, 4 dic 2026) Unos con Registro Info y otros sin él: se ofrece sustituirlos en
        un solo RINFO (los que tienen Registro Info salen y los demás entran)."""
        caja = tk.Frame(self._frm_aviso, bg="#1F4E79", padx=12, pady=8)
        caja.pack(fill="x", pady=(6, 0))
        tk.Label(caja, text="🔁  ¿Se sustituyen entre sí?", bg="#1F4E79", fg="white", font=FONT_BOLD).pack(anchor="w")
        tk.Label(caja, text="Los que tienen Registro Info (✔) salen y los que no lo tienen (✘) entran en su lugar, en "
                            "un solo RINFO y desde el mismo día.", bg="#1F4E79", fg="#D6E6F7", font=FONT_SMALL,
                 wraplength=900, justify="left").pack(anchor="w")
        self._btn_sustituir = tk.Button(caja, text="🔁  Sustituir materiales", font=FONT_BOLD, relief="flat",
                                        padx=10, bg=C_SUCCESS, fg="white", cursor="hand2",
                                        command=self._abrir_sustituir)
        self._btn_sustituir.pack(anchor="w", pady=(6, 0))
        if not self._datos.get("sustituir"):
            estado_boton(self._btn_sustituir, False, C_SUCCESS)
            tk.Label(caja, text=self._datos.get("motivo_sin_sustituir", ""), bg="#1F4E79", fg="#FFD99A",
                     font=FONT_SMALL, wraplength=900, justify="left").pack(anchor="w", pady=(4, 0))

    def _abrir_sustituir(self):
        from app.ui.ventana_sustituir import VentanaSustituir

        def cerrar_expres():
            consola = self._root()
            self.destroy()
            try:
                consola.lift()
                consola.focus_force()
            except tk.TclError:
                pass
        return VentanaSustituir(self, self._datos, self._generar, hoy=self._hoy, al_generar=cerrar_expres)

    def _crear_desde_cero(self):
        datos = dict(self._datos.get("cero") or {})
        datos["modo"] = "cero"
        for w in self._frm_aviso.winfo_children():
            w.destroy()
        self.mostrar(datos)

    # ── Paso 2 ────────────────────────────────────────────────────────────────────────────────────────────────
    def _preparar_paso2(self):
        det = self._datos["detalle"]
        if not self._frm_paso2.winfo_ismapped():
            self._frm_paso2.pack(fill="both", expand=True)
            self._agrandar()
        for w in self._frm_mats.winfo_children():
            w.destroy()
        for mat, info in det.items():
            self._precio.setdefault(mat, tk.StringVar())
            self._por_hotel.setdefault(mat, tk.BooleanVar(value=False))
            self._cero.setdefault(mat, tk.StringVar(value=""))
            for centro in self._centros_de(mat):
                # (1 dic 2026, decisión de Víctor) también desde cero, los 10 hoteles marcados (se pueden desmarcar)
                self._hotel_on.setdefault((mat, centro), tk.BooleanVar(value=True))
                self._precio_hotel.setdefault((mat, centro), tk.StringVar())
        if len(det) > 1:
            tk.Label(self._frm_mats, text="Material:", bg=C_BG, font=FONT_BOLD).pack(side="left")
            for mat in det:
                tk.Radiobutton(self._frm_mats, text=mat, variable=self._mat_activo, value=mat, indicatoron=False,
                               font=FONT_SMALL, padx=8, pady=3, bg="#DCE4EF", selectcolor="#BFD3EE",
                               relief="flat", command=self._pintar_material).pack(side="left", padx=(4, 0))
        self._mat_activo.set(next(iter(det)))
        if not self._var_ini.get():
            self._aplicar_fechas(*RX.fechas_por_modo(self._modo.get(), self._hoy, self._periodos_ref()))
        self._pintar_material()

    def _agrandar(self):
        """Al aparecer el paso 2 la ventana se hace alta (la línea de tiempo necesita sitio), sin salirse de la
        pantalla."""
        self.update_idletasks()
        alto = min(self.winfo_screenheight() - 80, 900)
        ancho = max(self.winfo_width(), min(self.winfo_screenwidth() - 40, 1000))
        x = max(0, min(self.winfo_x(), self.winfo_screenwidth() - ancho))
        self.geometry(f"{ancho}x{alto}+{x}+{max(0, min(self.winfo_y(), 20))}")

    def _centros_de(self, mat):
        info = self._datos["detalle"][mat]
        if self._datos.get("modo") == "cero":
            return [c for _s, c, _n in CENTROS_TARIFA]
        return list(info.get("centros") or [])

    def _periodos_ref(self, mat=None):
        mat = mat or self._mat_activo.get()
        info = (self._datos or {}).get("detalle", {}).get(mat) or {}
        periodos = info.get("periodos", {})
        for centro in self._centros_de(mat) if mat else []:
            if periodos.get(centro):
                return periodos[centro]
        return []

    def _pintar_material(self):
        mat = self._mat_activo.get()
        info = self._datos["detalle"][mat]
        for w in self._frm_material.winfo_children():
            w.destroy()
        actual = RX.precio_vigente(self._periodos_ref(mat), self._hoy)
        ref = actual["precio"] if actual else info.get("precio_ref")
        um = (actual or {}).get("um") or info.get("um") or ""
        fila = tk.Frame(self._frm_material, bg=C_BG)
        fila.pack(fill="x")
        tk.Label(fila, text=f"{mat}  {info.get('texto', '')}", bg=C_BG, fg=C_TEXT, font=("Segoe UI", 10, "bold")
                 ).pack(side="left")
        tk.Label(fila, text=(f"   precio actual {RX.fmt_precio(ref)} €" + (f"/{um}" if um else "")) if ref else
                 "   sin precio vigente", bg=C_BG, fg="#555", font=FONT_LABEL).pack(side="left")
        fila2 = tk.Frame(self._frm_material, bg=C_BG)
        fila2.pack(fill="x", pady=(4, 0))
        tk.Label(fila2, text="Precio nuevo", bg=C_BG, font=FONT_BOLD).pack(side="left")
        ent = tk.Entry(fila2, textvariable=self._precio[mat], width=10, font=("Segoe UI", 11), justify="right")
        ent.pack(side="left", padx=(6, 2))
        tk.Label(fila2, text="€", bg=C_BG, font=FONT_BOLD).pack(side="left")
        self._lbl_cambio = tk.Label(fila2, text="", bg=C_BG, font=FONT_BOLD)
        self._lbl_cambio.pack(side="left", padx=(8, 16))
        if self._datos.get("modo") != "cero":   # desde cero, un precio por material (como en una tarifa)
            tk.Checkbutton(fila2, text="Precio distinto en algún hotel", variable=self._por_hotel[mat], bg=C_BG,
                           font=FONT_SMALL, command=self._pintar_material).pack(side="left")
        # (2 dic 2026, petición y decisión de Víctor) Con un precio 0, se pregunta qué se quiere: marcar el material
        # para borrado en SAP en esos hoteles o un periodo con precio 0. Sale solo al escribir un 0 (_refrescar).
        self._fila2 = fila2
        self._frm_cero = tk.Frame(self._frm_material, bg="#FFF1D6", padx=8, pady=3)
        tk.Label(self._frm_cero, text="Precio 0:", bg="#FFF1D6", fg="#7A4B00", font=FONT_BOLD).pack(side="left")
        for valor, texto in ((RX.CERO_BORRAR, "🗑 Marcar para borrado en SAP"), (RX.CERO_PRECIO, "Precio 0,00 €")):
            tk.Radiobutton(self._frm_cero, text=texto, variable=self._cero[mat], value=valor, bg="#FFF1D6",
                           font=FONT_SMALL, command=self._programar_refresco).pack(side="left", padx=(8, 0))
        hoteles = tk.Frame(self._frm_material, bg=C_BG)
        hoteles.pack(fill="x", pady=(4, 0))
        sigla = {c: s for s, c, _n in CENTROS_TARIFA}
        for centro in self._centros_de(mat):
            caja = tk.Frame(hoteles, bg=C_BG)
            caja.pack(side="left", padx=(0, 6))
            tk.Checkbutton(caja, text=sigla.get(centro, centro), variable=self._hotel_on[(mat, centro)], bg=C_BG,
                           font=FONT_BOLD, command=self._programar_refresco).pack(side="left")
            if self._por_hotel[mat].get():
                tk.Entry(caja, textvariable=self._precio_hotel[(mat, centro)], width=6, font=FONT_SMALL,
                         justify="right").pack(side="left")
        for var in [self._precio[mat]] + [self._precio_hotel[(mat, c)] for c in self._centros_de(mat)]:
            if not getattr(var, "_vigilada", False):
                var.trace_add("write", lambda *_a: self._programar_refresco())
                var._vigilada = True
        ent.focus_set()
        self._programar_refresco()

    def _precios_material(self, mat):
        """{centro: precio | None} de los hoteles marcados."""
        base = RX.leer_precio(self._precio[mat].get())
        salida = {}
        for centro in self._centros_de(mat):
            if not self._hotel_on[(mat, centro)].get():
                continue
            propio = RX.leer_precio(self._precio_hotel[(mat, centro)].get()) if self._por_hotel[mat].get() else None
            salida[centro] = propio if propio is not None else base
        return salida

    # Atajos de fechas y modos
    def _aplicar_fechas(self, ini, fin):
        self._var_ini.set(RX.fmt_fecha(ini))
        self._var_fin.set(RX.fmt_fecha(fin))

    def _atajo_mes(self):
        self._aplicar_fechas(self._hoy, RX.fin_de_mes(self._hoy))

    def _atajo_mes_siguiente(self):
        ini = RX.fin_de_mes(self._hoy) + RX.DIA
        self._aplicar_fechas(ini, RX.fin_de_mes(ini))

    def _atajo_anio(self):
        self._aplicar_fechas(RX.leer_fecha(self._var_ini.get()) or self._hoy, _dt.date(self._hoy.year, 12, 31))

    def _cambiar_modo(self):
        modo = self._modo.get()
        self._lbl_ayuda_modo.config(text=next(a for c, _t, a in MODOS if c == modo))
        self._periodo_elegido = None
        if self._datos and self._datos.get("detalle"):
            self._aplicar_fechas(*RX.fechas_por_modo(modo, self._hoy, self._periodos_ref()))

    # ── Línea de tiempo ───────────────────────────────────────────────────────────────────────────────────────
    def _programar_refresco(self):
        if self._pendiente is None:
            self._pendiente = self.after(60, self._refrescar)

    def _refrescar(self):
        self._pendiente = None
        if not self._datos or not self._datos.get("detalle"):
            return
        mat = self._mat_activo.get()
        ini, fin = RX.leer_fecha(self._var_ini.get()), RX.leer_fecha(self._var_fin.get())
        precios = self._precios_material(mat)
        info = self._datos["detalle"][mat]
        actual = RX.precio_vigente(self._periodos_ref(mat), self._hoy)
        ref = actual["precio"] if actual else info.get("precio_ref")
        base = RX.leer_precio(self._precio[mat].get())
        c = RX.cambio(ref, base)
        if hasattr(self, "_lbl_cambio") and self._lbl_cambio.winfo_exists():
            self._lbl_cambio.config(
                text="" if c is None else (f"{'▲' if c > 0 else '▼'} {abs(c) * 100:.0f} %"),
                fg=C_ERROR if RX.es_cambio_grande(ref, base) else ("#1E5631" if c is not None and c < 0 else "#7A4B00"))
        frm = getattr(self, "_frm_cero", None)
        if frm is not None and frm.winfo_exists():
            con_cero = self._datos.get("modo") != "cero" and any(p == 0 for p in precios.values())
            if con_cero and not frm.winfo_ismapped():
                frm.pack(fill="x", pady=(4, 0), after=self._fila2)
            elif not con_cero and frm.winfo_ismapped():
                frm.pack_forget()
        self._dibujar(mat, ini, fin, precios)
        self._actualizar_resumen()

    def _dibujar(self, mat, ini, fin, precios):
        cv = self._cv
        cv.delete("all")
        ancho = max(cv.winfo_width(), 600)
        periodos = self._datos["detalle"][mat].get("periodos", {})
        centros = [c for c in self._centros_de(mat) if self._hotel_on[(mat, c)].get()] or self._centros_de(mat)
        desde, hasta = RX.rango_linea_tiempo(ini, fin, self._hoy)
        dias = max((hasta - desde).days, 1)
        x0, x1 = ANCHO_SIGLA + 6, ancho - 10

        # Los hoteles con los mismos periodos y el mismo precio nuevo van en una sola fila
        grupos = RX.agrupar_hoteles(periodos, {c: precios.get(c) for c in centros}, centros)

        def x(d):
            d = min(max(d, desde), hasta)
            return x0 + (x1 - x0) * (d - desde).days / dias

        y = 6
        for m in RX.meses_entre(desde, hasta):
            cv.create_line(x(m), y + 14, x(m), 1000, fill="#EEF1F5")
            cv.create_text(x(m) + 3, y + 6, text=f"{MESES[m.month - 1]} {m.year % 100:02d}", anchor="w",
                           fill="#667", font=FONT_SMALL)
        if desde <= self._hoy <= hasta:
            cv.create_line(x(self._hoy), y + 14, x(self._hoy), 1000, fill=C_ERROR, dash=(2, 3))
            cv.create_text(x(self._hoy) + 3, y + 18, text="hoy", anchor="w", fill=C_ERROR, font=FONT_SMALL)
        y += 22
        previa = RX.vista_previa(periodos, {c: precios.get(c) for c in centros if c in precios}, ini, fin)
        if self._cero.get(mat) is not None and self._cero[mat].get() == RX.CERO_BORRAR and ini:
            for c in centros:
                if precios.get(c) == 0:
                    previa[c] = RX.calcular_baja(periodos.get(c, []), ini)

        def bloque(titulo, filas_fn):
            nonlocal y
            cv.create_text(6, y + 6, text=titulo, anchor="w", font=FONT_BOLD, fill=C_TEXT)
            y += 16
            for grupo in grupos:
                centro = grupo[0]
                cv.create_text(6, y + ALTO_FILA / 2, text=RX.etiqueta_hoteles(grupo), anchor="w", font=FONT_BOLD,
                               fill="#334")
                cv.create_rectangle(x0, y + 3, x1, y + ALTO_FILA - 3, fill=C_PISTA, outline="")
                filas_fn(centro, y)
                y += ALTO_FILA
            y += 8

        def ahora(centro, yy):
            for p in periodos.get(centro, []):
                a, b = p["inicio"] or RX.SIN_INICIO, p["fin"] or RX.SIN_FIN
                if b < desde or a > hasta:
                    continue
                tag = f"p{centro}_{p['id']}"
                cv.create_rectangle(x(a), yy + 3, x(b) + 1, yy + ALTO_FILA - 3, fill=C_BARRA, outline="white",
                                    tags=(tag, "periodo"))
                if x(b) - x(a) > 46:
                    cv.create_text((x(a) + x(b)) / 2, yy + ALTO_FILA / 2, text=f"{RX.fmt_precio(p['precio'])} €",
                                   fill=C_BARRA_TXT, font=FONT_SMALL, tags=(tag, "periodo"))
                cv.tag_bind(tag, "<Button-1>", lambda _e, per=p: self._elegir_periodo(per))
            if ini and fin and fin >= ini:
                cv.create_rectangle(x(ini), yy + 1, x(fin) + 1, yy + ALTO_FILA - 1, outline=C_NUEVO, width=2,
                                    dash=(4, 2))

        def quedara(centro, yy):
            tramos = previa.get(centro)
            lista = tramos["resultado"] if tramos else [
                (p["inicio"] or RX.SIN_INICIO, p["fin"] or RX.SIN_FIN, p["precio"], "igual")
                for p in periodos.get(centro, [])]
            if tramos and tramos.get("baja"):
                cv.create_rectangle(x(ini), yy + 3, x1, yy + ALTO_FILA - 3, fill="#FBE3E1", outline=C_ERROR,
                                    dash=(3, 2))
                cv.create_text(x(ini) + 6, yy + ALTO_FILA / 2, text="🗑 marcado para borrado", anchor="w",
                               fill=C_ERROR, font=FONT_SMALL)
            for a, b, precio, tipo in lista:
                if b < desde or a > hasta:
                    continue
                color = {"nuevo": C_NUEVO, "reanuda": C_REANUDA}.get(tipo, C_BARRA)
                cv.create_rectangle(x(a), yy + 3, x(b) + 1, yy + ALTO_FILA - 3, fill=color, outline="white")
                if x(b) - x(a) > 46:
                    texto = f"{RX.fmt_precio(precio)} €" + (" (vuelve)" if tipo == "reanuda" and
                                                            x(b) - x(a) > 90 else "")
                    cv.create_text((x(a) + x(b)) / 2, yy + ALTO_FILA / 2, text=texto,
                                   fill=C_DARK if tipo != "igual" and tipo != "recortado" else C_BARRA_TXT,
                                   font=FONT_SMALL)

        bloque("Ahora en SAP" + ("   (pulsa el periodo a corregir)" if self._modo.get() == "corregir" else ""),
               ahora)
        bloque("Quedará en SAP", quedara)
        ley = [(C_BARRA, "precio que ya hay"), (C_NUEVO, "precio nuevo"), (C_REANUDA, "vuelve el precio anterior")]
        xx = 6
        for color, texto in ley:
            cv.create_rectangle(xx, y, xx + 12, y + 10, fill=color, outline="")
            cv.create_text(xx + 16, y + 5, text=texto, anchor="w", font=FONT_SMALL, fill="#445")
            xx += 30 + 7 * len(texto)
        cv.config(scrollregion=(0, 0, ancho, y + 20))

    def _elegir_periodo(self, periodo):
        if self._modo.get() != "corregir":
            return
        self._periodo_elegido = periodo
        self._aplicar_fechas(*RX.fechas_por_modo("corregir", self._hoy, None, periodo))

    # ── Paso 3 ────────────────────────────────────────────────────────────────────────────────────────────────
    def peticion(self):
        """Lo que se va a generar: {"modo", "materiales": {mat: {"inicio", "fin", "precios"}}, "telefono", ...}
        y (errores, avisos)."""
        ini, fin = RX.leer_fecha(self._var_ini.get()), RX.leer_fecha(self._var_fin.get())
        materiales, todos = {}, {}
        for mat in (self._datos or {}).get("detalle", {}):
            precios = self._precios_material(mat)
            for c, p in precios.items():
                todos[(mat, c)] = p
            if precios:
                materiales[mat] = {"inicio": ini, "fin": fin, "precios": precios,
                                   "precio": RX.leer_precio(self._precio[mat].get()),
                                   "cero": (self._cero[mat].get() or None) if mat in self._cero else None}
        errores, avisos = RX.validar(ini, fin, todos, self._hoy)
        prov = None
        if (self._datos or {}).get("modo") == "cero":
            prov = self.proveedor_elegido()
            if not prov:
                errores.append("Elige el proveedor SAP.")
        modo_cero = (self._datos or {}).get("modo") == "cero"
        for mat, cfg in materiales.items():
            if any(p == 0 for p in cfg["precios"].values()):
                if modo_cero:
                    errores.append(f"{mat}: desde cero el precio tiene que ser mayor que 0 (no hay nada que borrar).")
                elif not cfg["cero"]:
                    errores.append(f"{mat}: precio 0, elige «Marcar para borrado» o «Precio 0,00 €».")
            elif cfg["cero"]:
                cfg["cero"] = None
        for mat in materiales:
            info = self._datos["detalle"][mat]
            ref = (RX.precio_vigente(self._periodos_ref(mat), self._hoy) or {}).get("precio") or info.get(
                "precio_ref")
            if RX.es_cambio_grande(ref, RX.leer_precio(self._precio[mat].get())):
                avisos.append(f"{mat}: el precio cambia más de un 30 % sobre el actual. Revisa que esté bien escrito.")
        return {"modo": self._datos.get("modo", "existente"), "materiales": materiales,
                "telefono": self._var_tel.get().strip(), "datos": self._datos, "proveedor_sap": prov,
                "tipo": self._modo.get()}, errores, avisos

    def _actualizar_resumen(self):
        pet, errores, avisos = self.peticion()
        if errores:
            self._lbl_resumen.config(text="✘  " + "  ".join(errores), fg=C_ERROR)
            estado_boton(self._btn_generar, False, C_SUCCESS)
            return
        plan = {}
        for mat, cfg in pet["materiales"].items():
            periodos = self._datos["detalle"][mat].get("periodos", {})
            for centro, tr in RX.vista_previa(periodos, cfg["precios"], cfg["inicio"], cfg["fin"]).items():
                plan[(mat, centro)] = tr
        r = RX.resumen_cambios(plan)
        texto = (f"Se generará un RINFO con {r['materiales']} material(es) y {r['hoteles']} hotel(es): "
                 f"{r['nuevas']} periodo(s) nuevo(s)")
        if r["cambiadas"] or r["quitadas"]:
            texto += f", {r['cambiadas']} recortado(s) y {r['quitadas']} sustituido(s)"
        texto += "."
        if avisos:
            texto += "\n⚠  " + "\n⚠  ".join(avisos)
        self._lbl_resumen.config(text=texto, fg="#8A5A00" if avisos else C_TEXT)
        estado_boton(self._btn_generar, True, C_SUCCESS)

    def _pulsar_generar(self):
        pet, errores, _avisos = self.peticion()
        if errores:
            self._actualizar_resumen()
            return
        consola = self._root()
        self.destroy()
        try:                     # (v10.4.28) la Consola se queda delante, en su estado, al cerrar esta ventana
            consola.lift()
            consola.focus_force()
        except tk.TclError:
            pass
        self._generar(pet)
