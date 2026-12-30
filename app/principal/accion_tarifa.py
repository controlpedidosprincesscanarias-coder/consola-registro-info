# -*- coding: utf-8 -*-
"""
accion_tarifa.py
Acciones 4 y 6 — Generar la TARIFA final, procesar los archivos [INCOMPLETO]/INC
(transformación, SAP sin descripción, reinscripción SAP) y crear el Registro Info SAP.

Mixin de App (tarifa_app.py): sus métodos se usan como self.metodo(). Separado de tarifa_app.py
en la etapa 4 (nov 2026) sin cambiar el código.
Central Compras Princess Canarias · La idea y el desarrollo de la aplicación son de
Víctor Alejandro Martín Andrade (VAMA).
"""

import os
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
import threading
from app.comun import incompletos
from app.comun.sap_helpers import comprobar_cerrado_en_excel
from app.comun.tarifa_core import (
    TARIFA_NAME,
    FOLDER_TARIFAS,
    abrir_con_su_programa,
)
from app.ui.tarifa_dialogs import (
    VentanaSAPFaltantes,
)


class AccionesTarifa:

    # ── (22 nov 2026, petición de Víctor) Acción 6: Generar plantilla Tarifa desde RINFO ──────────────────
    def _generar_plantilla_desde_rinfo(self):
        """Acción 6 (antes «Generar Listado Tarifa Proveedor Vacía», en construcción). Ventana para arrastrar o
        elegir un RINFO o Purchasing Info Records; las plantillas se generan en segundo plano (lógica en
        app/comun/plantilla_rinfo.py y app/tarifas/plantilla_tarifa.py)."""
        from app.ui.ventana_plantilla_rinfo import VentanaPlantillaRinfo
        carpeta = self._carpeta_proyecto.get().strip()
        if not carpeta:
            messagebox.showwarning("Sin proyecto", "Seleccione primero la carpeta del Proyecto.")
            return
        carpeta_tarifas = os.path.join(carpeta, FOLDER_TARIFAS)
        if not os.path.isdir(carpeta_tarifas):
            messagebox.showwarning("Sin carpeta TARIFAS", f"No se encontró la carpeta TARIFAS/ en:\n{carpeta}")
            return
        self.log_consola("Iniciando: Generar plantilla Tarifa desde RINFO…", "INFO")
        VentanaPlantillaRinfo(self, carpeta_tarifas,
                              lambda rutas: threading.Thread(
                                  target=self._generar_plantillas_rinfo, args=(rutas, carpeta, carpeta_tarifas),
                                  daemon=True).start())

    def _generar_plantillas_rinfo(self, rutas, carpeta, carpeta_tarifas):
        """En un hilo: lee cada archivo, prepara las tarifas (una por proveedor y grupo de hoteles con los mismos
        precios) y las escribe en TARIFAS. Todo a la consola; ventana solo si no se pudo generar ninguna."""
        from app.comun import catalogo_local as _cl
        from app.comun import plantilla_rinfo as PR
        from app.tarifas.plantilla_tarifa import escribir_plantilla
        self.after(0, lambda: self._barra.indeterminate("Generando plantillas…"))
        generadas, fallos = [], []
        try:
            catalogo = {}
            ruta_cat = _cl.localizar_catalogo(carpeta or None, carpeta_tarifas)
            if ruta_cat:
                try:
                    catalogo = PR.mapa_catalogo(_cl.filas_formato_listado(ruta_cat))
                except Exception as e:  # noqa: BLE001
                    self.log_consola(f"  ⚠ No se pudo leer el catálogo ({e}): los códigos DALI quedarán vacíos.",
                                     "WARN")
            else:
                self.log_consola("  ⚠ catalogo-dali-completo.xlsx no encontrado: los códigos DALI quedarán vacíos "
                                 "y la descripción y el formato serán los de SAP.", "WARN")
            for ruta in rutas:
                nombre = os.path.basename(ruta)
                self.log_consola(f"Leyendo {nombre}…", "INFO")
                try:
                    datos = PR.leer_purchasing(ruta)
                except PR.NoEsPurchasing as e:
                    self.log_consola(f"  ✗ {nombre} no es un RINFO ni un Purchasing Info Records: {e}", "ERROR")
                    fallos.append(nombre)
                    continue
                except Exception as e:  # noqa: BLE001
                    self.log_consola(f"  ✗ No se pudo leer {nombre}: {e}", "ERROR")
                    fallos.append(nombre)
                    continue
                self._avisos_plantilla_rinfo(datos["avisos"])
                existentes = os.listdir(carpeta_tarifas)
                plantillas = PR.preparar_plantillas(datos, catalogo, existentes=existentes)
                # (23 nov 2026) «Código:» como en la TARIFA final: el del proveedor en DALI, si hay una tarifa suya
                for pl in plantillas:
                    cod_dali = PR.codigo_dali_de_tarifas(carpeta_tarifas, pl["proveedor"])
                    if cod_dali not in (None, ""):
                        pl["codigo"] = cod_dali
                    else:
                        self.log_consola(f"  · «{pl['proveedor']}» no tiene TARIFA final en TARIFAS: en «Código:» va "
                                         f"el código de SAP ({pl['codigo']}), no el de DALI.", "INFO")
                if not plantillas:
                    self.log_consola(f"  ⚠ {nombre} no tiene ningún precio vigente: no se genera ninguna plantilla.",
                                     "WARN")
                    fallos.append(nombre)
                    continue
                for pl in plantillas:
                    try:
                        escribir_plantilla(pl, carpeta_tarifas)
                    except Exception as e:  # noqa: BLE001
                        self.log_consola(f"  ✗ No se pudo guardar «{pl['nombre_archivo']}»: {e}", "ERROR")
                        fallos.append(pl["nombre_archivo"])
                        continue
                    generadas.append(pl["nombre_archivo"])
                    sin_dali = sum(1 for f in pl["filas"] if not f["dali"])
                    self.log_consola(
                        f"  ✔ {pl['nombre_archivo']}: {len(pl['filas'])} artículos, hoteles "
                        f"{', '.join(pl['siglas'])}, teléfono {pl['telefono'] or '(sin teléfono)'}"
                        + (f"; {sin_dali} sin código DALI en el catálogo" if sin_dali else "") + ".", "OK")
        except Exception as e:  # noqa: BLE001 — en un hilo: que no muera en silencio
            self.log_consola(f"Error al generar las plantillas: {e}", "ERROR")
        if generadas:
            self.log_consola(f"Plantillas generadas en TARIFAS: {len(generadas)}. Envíelas a los proveedores; "
                             "cuando las devuelvan con el PRECIO NUEVO, úselas en «Crear / Actualizar Registro "
                             "Info SAP».", "OK")
            self.after(0, lambda: self._barra.completado(f"{len(generadas)} plantilla(s) generada(s)"))
        else:
            self.after(0, lambda: self._barra.reset("Sin plantillas"))
            self.after(0, lambda: messagebox.showerror(
                "Generar plantilla Tarifa desde RINFO",
                "No se ha podido generar ninguna plantilla. Revise la consola: el archivo tiene que ser un RINFO o "
                "un Purchasing Info Records con precios vigentes."))

    # ── (v10.4.68) PRECIO NUEVO de la plantilla de la Acción 6 al catálogo y a Catálogo Asignaciones ───────────
    def _precio_nuevo_al_catalogo(self, ruta_tarifa, nombres_proveedor=(), fechas=None):
        """Al guardar un RINFO hecho con una plantilla de la Acción 6 devuelta por el proveedor, el PRECIO NUEVO
        pasa al catálogo y a la web en los artículos DALI de la tarifa cuyo Proveedor Asignado es el de la tarifa
        (`nombres_proveedor`: nombre SAP y nombre de la tarifa; vale el que se parezca al 90 %). Sin PRECIO NUEVO,
        el catálogo no cambia. Con `fechas` (las confirmadas en el RINFO), todos los precios de la tarifa van a la web con
        ellas (24 dic 2026). Trabaja en su propio hilo (lo llaman los generadores del RINFO al terminar)."""
        threading.Thread(target=self._precio_nuevo_al_catalogo_hilo,
                         args=(ruta_tarifa, tuple(n for n in nombres_proveedor if n), fechas), daemon=True).start()

    def _precio_nuevo_al_catalogo_hilo(self, ruta_tarifa, nombres_proveedor, fechas=None):
        from app.comun import catalogo_local
        from app.comun import datos_tarifa as DT
        from app.comun import precios_periodo as PP
        from app.comun.rinfo_expres import fmt_precio
        from app.rinfo.comun_rinfo import UMBRAL_SIMILITUD, _similitud
        from app.comun import asignaciones_locales as AL
        try:
            r = PP.rango(fechas)
            # (30 dic 2026, decisión de Víctor) Tarifa con solo algunos hoteles marcados: los artículos cuyo proveedor
            # asignado no es el de la tarifa van a Catálogo Asignaciones como asignación local de esos hoteles, y no al
            # catálogo general (los del mismo proveedor siguen como siempre: una tarifa de la Acción 6 marca solo los
            # hoteles con Registro Info, también la del proveedor general).
            hoteles = DT.leer_datos_tarifa(ruta_tarifa)["siglas"]
            local = AL.es_local(hoteles)
            nuevos = DT.precios_nuevos(ruta_tarifa)
            todos = DT.precios_nuevos(ruta_tarifa, todas=True) if r else []
            if not nuevos and not todos and not local:
                return
            carpeta_tarifas = os.path.dirname(os.path.abspath(ruta_tarifa))
            ruta = catalogo_local.localizar_catalogo(carpeta_tarifas=carpeta_tarifas)
            if not ruta:
                self.log_consola("  ⚠ No está RECURSOS/catalogo-dali-completo.xlsx: el PRECIO NUEVO no se ha pasado "
                                 "al catálogo ni a Catálogo Asignaciones.", "WARN")
                return

            def _norm(v):
                return " ".join(str(v or "").upper().split())

            def mismo(prov):
                return bool(prov) and any(_norm(prov) == _norm(n) or _similitud(_norm(n), _norm(prov)) >= UMBRAL_SIMILITUD
                                          for n in nombres_proveedor)

            if nuevos:
                self.log_consola(f"PRECIO NUEVO de {os.path.basename(ruta_tarifa)}: {len(nuevos)} línea(s) "
                                 "al catálogo y a Catálogo Asignaciones.", "INFO")
            self._adquirir_lock_catalogo_con_aviso()
            try:
                catalogo = catalogo_local.leer_catalogo(ruta)
                if local:
                    enviados = self._asignacion_local_de_tarifa(ruta_tarifa, hoteles, r, catalogo, mismo, ruta)
                    nuevos = [x for x in nuevos if AL.clave_dali(x[0]) not in enviados]
                    todos = [x for x in todos if AL.clave_dali(x[0]) not in enviados]
                    if not nuevos and not todos:
                        return
                cambios, omitidos = DT.precio_nuevo_para_catalogo(catalogo, nuevos, mismo)
                casados = []
                DT.precio_nuevo_para_catalogo(catalogo, todos, mismo, casados)
                for sap, dali, motivo in omitidos:
                    self.log_consola(f"  ⚠ SAP {sap or '—'}" + (f" (DALI {dali})" if dali else "") +
                                     f" {motivo}: su precio en el catálogo no cambia.", "WARN")
                if cambios and not PP.vale_hoy(r):
                    self.log_consola(f"  └ {len(cambios)} precio(s) nuevo(s), {PP.texto_fechas(r)}: el catálogo sigue con "
                                     "el de hoy y Catálogo Asignaciones pondrá cada uno en su fecha.", "INFO")
                    cambios = {}
                elif nuevos and not cambios and not omitidos:
                    self.log_consola("  Catálogo: ya tenía esos precios.", "INFO")
                if not cambios and not casados:
                    return
                try:
                    if cambios:
                        catalogo_local.escribir_campos(ruta, {(int(d) if d.isdigit() else d): {"precio": c["precio"]}
                                                              for d, c in cambios.items()})
                except PermissionError:
                    self.log_consola("  ⚠ catalogo-dali-completo.xlsx está abierto en Excel: el PRECIO NUEVO no se ha "
                                     "pasado al catálogo ni a Catálogo Asignaciones. Ciérralo y vuelve a crear el "
                                     "Registro Info.", "WARN")
                    return
            finally:
                self._catalogo_lock.release()
            for dali, c in cambios.items():
                antes = fmt_precio(c["antes"]) + " €" if c["antes"] is not None else "sin precio"
                self.log_consola(f"  └ Catálogo: DALI {dali} (SAP {c['sap']}) {antes} → {fmt_precio(c['precio'])} €",
                                 "OK")
            PP.anotar_pendientes(os.path.dirname(ruta), [
                PP.fila(d, prov, precio, r, archivo=os.path.basename(ruta_tarifa)) for d, prov, precio in casados])
            self._publicar_catalogo_web("PRECIO NUEVO de la plantilla (Acción 6)" if nuevos else
                                        "fechas de los precios del Registro Info")
        except Exception as e:  # noqa: BLE001 — el RINFO ya está guardado: solo se avisa
            self.log_consola(f"  ⚠ No se pudo pasar el PRECIO NUEVO al catálogo: {e}", "WARN")

    def _asignacion_local_de_tarifa(self, ruta_tarifa, hoteles, r, catalogo, mismo_proveedor, ruta_catalogo):
        """(30 dic 2026) Al guardar el RINFO de una tarifa con solo algunos hoteles marcados, deja apuntado el envío a
        Catálogo Asignaciones, como asignación local de esos hoteles, de sus artículos cuyo proveedor asignado en el
        catálogo no es el de la tarifa (app/comun/asignaciones_locales.py), y lanza el envío. Devuelve los códigos DALI
        enviados (`clave_dali`), que ya no van al catálogo general. Se llama desde el hilo de _precio_nuevo_al_catalogo,
        con el catálogo ya leído."""
        from app.comun import asignaciones_locales as AL
        from app.comun import precios_periodo as PP
        nombre = os.path.basename(ruta_tarifa)
        siglas = ", ".join(hoteles)
        proveedor, filas = AL.leer_tarifa(ruta_tarifa)
        asignado = {AL.clave_dali(k): d.get("proveedor") for k, d in catalogo}
        generales = {AL.clave_dali(f["codigo_dali"]) for f in filas if mismo_proveedor(asignado.get(AL.clave_dali(f["codigo_dali"])))}
        filas = [f for f in filas if AL.clave_dali(f["codigo_dali"]) not in generales]
        if not filas:
            return set()          # todos son ya de ese proveedor (o no hay ninguno): tarifa general, como siempre
        if not proveedor:
            self.log_consola(f"  ⚠ {nombre}: no se ha encontrado «Proveedor:»: no se crea la asignación local para "
                             f"{siglas}. Cárgala en «Importar asignación local».", "WARN")
            return set()
        if not r:
            self.log_consola(f"  ⚠ {nombre}: sin las fechas del Registro Info no se puede crear la asignación local para "
                             f"{siglas} en Catálogo Asignaciones. Cárgala en «Importar asignación local».", "WARN")
            return set()
        AL.anotar(os.path.dirname(ruta_catalogo), AL.envio(proveedor, hoteles, r, filas, nombre))
        self.log_consola(f"Tarifa de {proveedor} solo para {siglas}: {len(filas)} artículo(s) a Catálogo Asignaciones "
                         f"como asignación local, {PP.texto_fechas(r)}. El catálogo general y el resto de hoteles no "
                         "cambian." + (f" Los {len(generales)} que ya tienen a {proveedor} como proveedor asignado "
                                       "siguen en el precio general." if generales else ""), "INFO")
        self._publicar_catalogo_web(f"asignación local de {proveedor} ({siglas})")
        return {AL.clave_dali(f["codigo_dali"]) for f in filas}

    @staticmethod
    def _registros_info_para_tarifa(carpeta_tarifas):
        """(22 nov 2026, petición de Víctor, opción 1B) Para la columna REGISTRO INFO de la TARIFA final: busca en
        TARIFAS el Purchasing del proveedor igual que «Crear / Actualizar Registro Info SAP» (por el nombre de C2,
        el más parecido y, a igual parecido, el más reciente) y devuelve sus Registros Info por código SAP."""
        def buscar(nombre_proveedor):
            from app.rinfo.comun_rinfo import _buscar_purchasing_compatible
            from app.comun.plantilla_rinfo import datos_proveedor_de
            pur = _buscar_purchasing_compatible(str(nombre_proveedor or ""), carpeta_tarifas)
            if not pur:
                return None
            datos = datos_proveedor_de(pur["ruta"], pur.get("proveedor_purchasing"))
            return {"mapa": datos.get("registros", {}), "telefono": datos.get("telefono", ""),   # (23 nov 2026)
                    "archivo": pur.get("archivo"), "fecha": pur.get("fecha")}
        return buscar

    def _avisos_plantilla_rinfo(self, av):
        """Lo que no sale en las plantillas, a la consola (en WARN lo que conviene revisar)."""
        if av["borrados"]:
            self.log_consola(f"  · {len(av['borrados'])} material(es) con el Registro Info marcado para borrar: no "
                             "salen.", "INFO")
        if av["centros_borrados"]:
            self.log_consola(f"  · {av['centros_borrados']} centro(s) marcados para borrar: no salen en esos "
                             "hoteles.", "INFO")
        if av["caducados"]:
            mats = sorted({m for m, _c in av["caducados"]})
            self.log_consola(f"  · {len(av['caducados'])} precio(s) caducados, sin precio vigente ni futuro "
                             f"(materiales: {', '.join(mats[:15])}{'…' if len(mats) > 15 else ''}): no salen en "
                             "ese hotel.", "INFO")
        if av["escalas"]:
            mats = sorted(av["escalas"])
            self.log_consola(f"  ⚠ {len(mats)} material(es) con escalado de precio en SAP: en la plantilla va el "
                             f"precio base. Revíselos: {', '.join(mats[:15])}{'…' if len(mats) > 15 else ''}.",
                             "WARN")
        if av["centros_desconocidos"]:
            self.log_consola(f"  ⚠ Centros que no son de los 10 hoteles de Canarias (no salen): "
                             f"{', '.join(sorted(av['centros_desconocidos']))}.", "WARN")
    # ── ACCIÓN 6 — Crear nuevo Registro Info SAP ──────────────
    def _crear_registro_sap(self):
        """
        Acción 4 (antes 6) — Muestra todos los archivos [INCOMPLETO] de la carpeta TARIFAS/
        (excluyendo los que empiecen por RINFO) y abre el seleccionado en Excel
        para edición manual.
        """
        carpeta = self._carpeta_proyecto.get().strip()
        if not carpeta:
            messagebox.showwarning("Sin proyecto",
                                   "Seleccione primero la carpeta del Proyecto.")
            return
        carpeta_tarifas = os.path.join(carpeta, FOLDER_TARIFAS)
        if not os.path.isdir(carpeta_tarifas):
            messagebox.showwarning("Sin carpeta TARIFAS",
                                   f"No se encontró la carpeta TARIFAS/ en:\n{carpeta}")
            return

        # ── Buscar archivos [INCOMPLETO] (excluyendo RINFO): app/comun/incompletos.py ──────────────
        archivos_inc = incompletos.listar(carpeta_tarifas)

        if not archivos_inc:
            messagebox.showinfo(
                "Sin archivos incompletos",
                "No se encontraron archivos [INCOMPLETO] en la carpeta TARIFAS/.\n\n"
                "Cuando existan tarifas con códigos SAP pendientes o líneas duplicadas,\n"
                "aparecerán aquí para su revisión manual.")
            return

        self._ventana_accion6_incompletos(archivos_inc)

    def _ventana_accion6_incompletos(self, archivos):
        """
        Ventana de Acción 6: lista archivos [INCOMPLETO] y abre el seleccionado en Excel.
        """
        SEL_PURPLE = "#7B4FA6"
        SEL_FG     = "#FFFFFF"
        LIST_BG    = "#FFFFFF"
        LIST_FG    = "#1A1A2E"
        LIST_ALT   = "#F5F5FA"
        HDR_BG     = "#1E1E2E"
        INFO_BG    = "#FFF8E7"
        INFO_FG    = "#7A5800"
        INFO_BDR   = "#E8C84B"

        top = tk.Toplevel(self)
        top.title("Acción 4 — Archivos incompletos para edición manual")
        top.configure(bg=HDR_BG)
        top.resizable(True, True)
        top.minsize(700, 460)
        top.grab_set()

        # ── Cabecera ──────────────────────────────────────────────────────
        frm_hdr = tk.Frame(top, bg=HDR_BG, padx=18, pady=14)
        frm_hdr.pack(fill="x")
        frm_icon = tk.Frame(frm_hdr, bg=HDR_BG)
        frm_icon.pack(fill="x")
        tk.Label(frm_icon, text="✏️",
                 bg=HDR_BG, fg="#FFFFFF",
                 font=("Segoe UI", 20)).pack(side="left", padx=(0, 10))
        frm_tit = tk.Frame(frm_icon, bg=HDR_BG)
        frm_tit.pack(side="left")
        tk.Label(frm_tit,
                 text="Edición manual de tarifas incompletas",
                 bg=HDR_BG, fg="#FFFFFF",
                 font=("Segoe UI", 13, "bold")).pack(anchor="w")
        tk.Label(frm_tit,
                 text="Seleccione un archivo para abrirlo en Excel y editarlo manualmente.",
                 bg=HDR_BG, fg="#AAAACC",
                 font=("Segoe UI", 9)).pack(anchor="w", pady=(2, 0))

        # ── Panel informativo ─────────────────────────────────────────────
        frm_info = tk.Frame(top, bg=INFO_BG,
                            highlightbackground=INFO_BDR,
                            highlightthickness=1,
                            padx=14, pady=10)
        frm_info.pack(fill="x", padx=14, pady=(8, 0))
        tk.Label(frm_info,
                 text="ℹ  Instrucciones de uso",
                 bg=INFO_BG, fg=INFO_FG,
                 font=("Segoe UI", 9, "bold"),
                 anchor="w").pack(anchor="w")
        tk.Label(frm_info,
                 text=(
                     "1.  Seleccione el archivo y pulse  «Abrir en Excel».\n"
                     "2.  Revise el archivo: elimine líneas duplicadas e introduzca\n"
                     "     los códigos SAP que estén pendientes.\n"
                     "3.  Guarde y cierre el archivo en Excel.\n"
                     "4.  Ejecute de nuevo  Acción 3  para comprobación y validación final."
                 ),
                 bg=INFO_BG, fg=INFO_FG,
                 font=("Segoe UI", 8),
                 justify="left",
                 anchor="w").pack(anchor="w", pady=(4, 0))

        # ── Botones (side=bottom) ─────────────────────────────────────────
        frm_btn = tk.Frame(top, bg=HDR_BG, padx=14, pady=10)
        frm_btn.pack(fill="x", side="bottom")

        def _abrir(_evt=None):
            sel = tv.selection()
            if not sel:
                messagebox.showwarning("Sin selección",
                                       "Seleccione un archivo para continuar.",
                                       parent=top)
                return
            idx = _iids.index(sel[0])
            ruta = archivos[idx]["ruta"]
            self.log_consola(
                f"Acción 4 — Abriendo en Excel: {os.path.basename(ruta)}", "INFO")
            try:
                abrir_con_su_programa(ruta)
            except Exception as _e:
                messagebox.showerror("Error al abrir",
                                     f"No se pudo abrir el archivo:\n{_e}",
                                     parent=top)
                return
            # (13 nov 2026) Lo siguiente se hace en Excel: se suelta el modo modal y se cierra esta ventana, para que
            # Excel quede delante a la primera (antes había que pulsar dos veces).
            self.log_consola("   └ Edítalo en Excel, guárdalo y ciérralo; después, Acción 3.", "INFO")
            try:
                top.grab_release()
            except tk.TclError:
                pass
            top.after(200, top.destroy)

        def _cerrar(_evt=None):
            top.destroy()

        tk.Button(frm_btn,
                  text="Cerrar",
                  bg="#3A3A55", fg="#DDDDEE",
                  font=("Segoe UI", 10),
                  relief="flat", padx=16, pady=6,
                  cursor="hand2",
                  command=_cerrar).pack(side="right", padx=(6, 0))
        tk.Button(frm_btn,
                  text="✏️  Abrir en Excel",
                  bg=SEL_PURPLE, fg="#FFFFFF",
                  font=("Segoe UI", 10, "bold"),
                  relief="flat", padx=18, pady=6,
                  cursor="hand2",
                  command=_abrir).pack(side="right")

        top.bind("<Return>", _abrir)
        top.bind("<Escape>", _cerrar)

        # ── Lista ─────────────────────────────────────────────────────────
        frm_list = tk.Frame(top, bg=LIST_BG, bd=1, relief="solid")
        frm_list.pack(fill="both", expand=True, padx=14, pady=(8, 0))

        style = ttk.Style(top)
        _sn = "Ac6Inc.Treeview"
        style.theme_use("clam")
        style.configure(_sn,
                        background=LIST_BG,
                        foreground=LIST_FG,
                        fieldbackground=LIST_BG,
                        rowheight=28,
                        font=("Segoe UI", 10),
                        borderwidth=0, relief="flat")
        style.configure(f"{_sn}.Heading",
                        background="#EEEEF5",
                        foreground="#555566",
                        font=("Segoe UI", 9, "bold"),
                        relief="flat", borderwidth=0)
        style.map(_sn,
                  background=[("selected", SEL_PURPLE)],
                  foreground=[("selected", SEL_FG)])

        tv = ttk.Treeview(frm_list,
                          columns=("nombre", "fecha"),
                          show="headings",
                          selectmode="browse",
                          style=_sn)
        tv.heading("nombre", text="Archivo [INCOMPLETO]")
        tv.heading("fecha",  text="Última modificación")
        tv.column("nombre", stretch=True,  anchor="w", minwidth=360)
        tv.column("fecha",  stretch=False, anchor="e", width=170)

        vsb = ttk.Scrollbar(frm_list, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        tv.pack(side="left", fill="both", expand=True)

        tv.tag_configure("even", background=LIST_BG,  foreground=LIST_FG)
        tv.tag_configure("odd",  background=LIST_ALT, foreground=LIST_FG)

        _iids = []
        for i, a in enumerate(archivos):
            tag = "odd" if i % 2 else "even"
            iid = tv.insert("", "end",
                            values=(f"⚠  {a['nombre']}", a["fecha"]),
                            tags=(tag,))
            _iids.append(iid)

        if _iids:
            tv.selection_set(_iids[0])
            tv.focus(_iids[0])

        tv.bind("<Double-Button-1>", _abrir)

        # ── Centrar ───────────────────────────────────────────────────────
        _w, _h = 740, 490
        _sw = top.winfo_screenwidth()
        _sh = top.winfo_screenheight()
        top.geometry(f"{_w}x{_h}+{(_sw-_w)//2}+{max(60, (_sh-_h)//3)}")

    def _procesar(self):
        carpeta = self._carpeta_proyecto.get().strip()
        carpeta_tarifas = os.path.join(carpeta, FOLDER_TARIFAS) if carpeta else ""

        # ── PRIORIDAD 1: TARIFA.xls disponible → flujo normal ───────
        if self._ruta_tarifa and os.path.isfile(self._ruta_tarifa):
            self._ejecutar_transformacion()
            return

        # (v10.4.56, petición de Víctor: «tampoco quiero que la Acción 3 abra los Excel pendientes de renombrar, esto
        # solo desde el apartado Estado de TARIFA.xls») Se quitó la «PRIORIDAD 1b» de la v10.4.46.

        # ── PRIORIDAD 2: archivos *[dd-mm-yyyy].xlsx con [INCOMPLETO] ──
        # Reglas de visualización:
        #   • Si empieza por RINFO  → NO mostrar
        #   • Si empieza por INC    → mostrar SÍ, pero omitir "INC " en la descripción
        #   • Si NO contiene [INCOMPLETO] → NO mostrar
        # El archivo seleccionado se trata siempre como flujo INC (reinscripción SAP).
        import re as _re_proc
        _patron_fecha = _re_proc.compile(r'.+\[\d{2}-\d{2}-\d{4}\].*\.xlsx$', _re_proc.IGNORECASE)
        _archivos_inc = []
        if os.path.isdir(carpeta_tarifas):
            try:
                for _entry in sorted(os.scandir(carpeta_tarifas),
                                     key=lambda e: e.name.lower()):
                    _nombre = _entry.name
                    _nu     = _nombre.upper()
                    if (not _entry.is_file()
                            or not _patron_fecha.match(_nombre)
                            or _nu.startswith("RINFO")
                            or "[INCOMPLETO]" not in _nu):
                        continue
                    _ts    = _entry.stat().st_mtime
                    _fecha = datetime.fromtimestamp(_ts).strftime("%d-%m-%Y %H:%M")
                    # Nombre para mostrar: sin extensión y sin prefijo "INC "
                    _nd = os.path.splitext(_nombre)[0]
                    if _nd.upper().startswith("INC "):
                        _nd = _nd[4:].strip()
                    _archivos_inc.append({
                        "nombre_archivo": _nombre,
                        "nombre_display":  _nd,
                        "ruta":            _entry.path,
                        "fecha_mod":       _fecha,
                    })
            except PermissionError:
                pass

        if _archivos_inc:
            self.log_consola(
                f"Acción 3: {len(_archivos_inc)} archivo(s) [INCOMPLETO] disponibles "
                f"para procesar.", "INFO")
            _ruta_sel = self._elegir_inc_para_procesar(_archivos_inc)
            if _ruta_sel:
                self._ruta_resultado = _ruta_sel
                self._ejecutar_reinscripcion_sap_desde_inc(_ruta_sel)
            return

        # ── Sin archivos procesables → avisar ────────────────────────
        messagebox.showwarning(
            "Sin archivo",
            f"No se encontró {TARIFA_NAME} en la carpeta TARIFAS/\n\n"
            "Tampoco se encontraron archivos de tarifa [INCOMPLETO] con formato\n"
            "   * [dd-mm-yyyy].xlsx\n\n"
            "Coloca el archivo .xls del proveedor en:\n"
            f"  {carpeta_tarifas}\n\n"
            "Luego pulsa  🔍 Buscar TARIFA.xls  para localizarlo.")

    def _elegir_inc_para_procesar(self, archivos):
        """
        Diálogo modal de selección de tarifa [INCOMPLETO] para Acción 4.
        Estilo idéntico a VentanaSeleccionTarifaRI (Acción 6): lista blanca,
        selección en morado, botones en esquina inferior derecha.
        Devuelve la ruta del archivo elegido o None si se cancela.
        """
        SEL_PURPLE = "#7B4FA6"   # morado Acción 6
        SEL_FG     = "#FFFFFF"
        LIST_BG    = "#FFFFFF"
        LIST_FG    = "#1A1A2E"
        LIST_ALT   = "#F5F5FA"
        HDR_BG     = "#1E1E2E"   # cabecera oscura igual que Acción 6

        sel = {"ruta": None}

        top = tk.Toplevel(self)
        top.title("Acción 3 — Seleccionar tarifa a procesar")
        top.configure(bg=HDR_BG)
        top.resizable(True, True)
        top.minsize(620, 380)
        top.grab_set()

        # ── Cabecera (estilo Acción 6) ────────────────────────────
        frm_hdr = tk.Frame(top, bg=HDR_BG, padx=18, pady=14)
        frm_hdr.pack(fill="x")

        frm_icon_title = tk.Frame(frm_hdr, bg=HDR_BG)
        frm_icon_title.pack(fill="x")
        tk.Label(frm_icon_title, text="📋",
                 bg=HDR_BG, fg="#FFFFFF",
                 font=("Segoe UI", 20)).pack(side="left", padx=(0, 10))
        frm_titles = tk.Frame(frm_icon_title, bg=HDR_BG)
        frm_titles.pack(side="left")
        tk.Label(frm_titles,
                 text="Procesar tarifa [INCOMPLETO]",
                 bg=HDR_BG, fg="#FFFFFF",
                 font=("Segoe UI", 13, "bold")).pack(anchor="w")
        tk.Label(frm_titles,
                 text="Seleccione el archivo de tarifa que desea reinscribir con códigos SAP:",
                 bg=HDR_BG, fg="#AAAACC",
                 font=("Segoe UI", 9)).pack(anchor="w", pady=(2, 0))

        # ── Botones (esquina inferior derecha, estilo Acción 6) ───
        # Se empaquetan ANTES que la lista para que siempre queden visibles
        frm_btn = tk.Frame(top, bg=HDR_BG, padx=14, pady=10)
        frm_btn.pack(fill="x", side="bottom")

        def _confirmar(_evt=None):
            focused = tv.selection()
            if not focused:
                messagebox.showwarning(
                    "Sin selección",
                    "Selecciona un archivo de la lista para continuar.",
                    parent=top)
                return
            idx = _iids.index(focused[0])
            sel["ruta"] = archivos[idx]["ruta"]
            top.destroy()

        def _cancelar(_evt=None):
            top.destroy()

        tk.Button(frm_btn,
                  text="Cancelar",
                  bg="#3A3A55", fg="#DDDDEE",
                  font=("Segoe UI", 10),
                  relief="flat", padx=16, pady=6,
                  cursor="hand2",
                  command=_cancelar).pack(side="right", padx=(6, 0))
        tk.Button(frm_btn,
                  text="✔  Seleccionar",
                  bg=SEL_PURPLE, fg="#FFFFFF",
                  font=("Segoe UI", 10, "bold"),
                  relief="flat", padx=18, pady=6,
                  cursor="hand2",
                  command=_confirmar).pack(side="right")

        top.bind("<Return>",  _confirmar)
        top.bind("<Escape>",  _cancelar)

        # ── Contenedor lista (fondo blanco) — se empaqueta después de botones ──
        frm_list = tk.Frame(top, bg=LIST_BG,
                            bd=1, relief="solid",
                            padx=0, pady=0)
        frm_list.pack(fill="both", expand=True,
                      padx=14, pady=(10, 0))

        # Treeview con dos columnas: nombre | fecha_mod
        style = ttk.Style(top)
        _style_name = "AccINC.Treeview"
        style.theme_use("clam")
        style.configure(_style_name,
                        background=LIST_BG,
                        foreground=LIST_FG,
                        fieldbackground=LIST_BG,
                        rowheight=28,
                        font=("Segoe UI", 10),
                        borderwidth=0,
                        relief="flat")
        style.configure(f"{_style_name}.Heading",
                        background=LIST_BG,
                        foreground="#888899",
                        font=("Segoe UI", 9),
                        relief="flat",
                        borderwidth=0)
        style.map(_style_name,
                  background=[("selected", SEL_PURPLE)],
                  foreground=[("selected", SEL_FG)])

        tv = ttk.Treeview(frm_list,
                          columns=("nombre", "fecha"),
                          show="headings",
                          selectmode="browse",
                          style=_style_name)
        tv.heading("nombre", text="Archivo")
        tv.heading("fecha",  text="Modificado")
        tv.column("nombre", stretch=True,  anchor="w", minwidth=300)
        tv.column("fecha",  stretch=False, anchor="e", width=160)

        vsb = ttk.Scrollbar(frm_list, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        tv.pack(side="left",   fill="both", expand=True)

        # Rellenar filas — nombre_display ya tiene INC eliminado
        _iids = []
        for i, a in enumerate(archivos):
            iid = tv.insert("", "end",
                            values=(a["nombre_display"], a["fecha_mod"]),
                            tags=("odd" if i % 2 else "even",))
            _iids.append(iid)
            # Guardar índice en el iid para recuperar ruta
        style.configure(_style_name, rowheight=28)
        tv.tag_configure("odd",  background=LIST_ALT)
        tv.tag_configure("even", background=LIST_BG)

        # Pre-seleccionar primera fila
        if _iids:
            tv.selection_set(_iids[0])
            tv.focus(_iids[0])

        # bind doble clic aquí, tras crear tv
        tv.bind("<Double-Button-1>", _confirmar)

        # ── Centrar: horizontal centrado, vertical en tercio superior ─
        _w, _h = 680, 420
        self.update_idletasks()
        _sw = top.winfo_screenwidth()
        _sh = top.winfo_screenheight()
        _px = (_sw - _w) // 2
        _py = max(60, (_sh - _h) // 3)   # tercio superior de la pantalla
        top.geometry(f"{_w}x{_h}+{_px}+{_py}")

        self.wait_window(top)
        return sel["ruta"]

    def _ejecutar_transformacion(self):
        self._habilitar_btn_procesar(False)
        self._btn_buscar.config(state="disabled")
        self._habilitar_btn_resultado(False)
        # (23 nov 2026, petición de Víctor) La barra en marcha (amarilla) desde el primer momento: antes seguía en
        # verde «TARIFA.xls localizada» mientras se traía lo de la web y se leía el catálogo, y parecía bloqueada.
        self._barra.indeterminate("Trayendo lo cambiado en Catálogo Asignaciones...")

        def proceso():
            # (13 nov 2026) Antes de leer el catálogo, lo cambiado en la web (SAP, precio, código de proveedor)
            self._traer_cambios_web("generar la TARIFA (Acción 3)")
            self.after(0, lambda: self._barra.indeterminate("Preparando la TARIFA..."))
            try:
                from app.tarifas.transformar_tarifa import transformar
            except ImportError:
                self.after(0, lambda: messagebox.showerror(
                    "M\xf3dulo no encontrado",
                    "No se encontr\xf3 transformar_tarifa.py junto al ejecutable."))
                self.after(0, lambda: self._habilitar_btn_procesar(True))
                self.after(0, lambda: self._btn_buscar.config(state="normal"))
                return

            self.consola.separador("INICIO DE TRANSFORMACI\xd3N")
            self.log_consola(f"Archivo fuente: {self._ruta_tarifa}", "INFO")
            self.after(0, lambda: self._barra.indeterminate("Procesando..."))

            TOTAL_PASOS  = 22
            pasos_hechos = [0]

            def log_con_progreso(msg, nivel=">>"):
                self.log_consola(msg, nivel)
                if msg.startswith("Paso "):
                    pasos_hechos[0] += 1
                    p = pasos_hechos[0]
                    self.after(0, lambda pp=p: self._barra.set(
                        pp, TOTAL_PASOS, f"Paso {pp} de {TOTAL_PASOS}..."))

            try:
                resultado = transformar(self._ruta_tarifa, log_fn=log_con_progreso,
                                        registros_info=self._registros_info_para_tarifa(
                                            os.path.dirname(self._ruta_tarifa)))
                # V10+: transformar devuelve (ruta_salida, _analisis)
                if isinstance(resultado, tuple):
                    ruta_salida, _analisis = resultado
                else:
                    ruta_salida, _analisis = resultado, {}

                self._ruta_resultado = ruta_salida
                self.log_consola(f"Archivo .xlsx generado: {os.path.basename(ruta_salida)}", "OK")

                # ── Informe de duplicados ────────────────────
                _dup_sap  = _analisis.get("dup_sap",  [])
                _dup_dali = _analisis.get("dup_dali", [])
                _falt_sap = _analisis.get("faltantes_sap", [])
                _sin_desc_und_prev = _analisis.get("sin_desc_und", [])

                # ── Enganche del catálogo DALI completo (2026-09-22) ──
                # Mismo criterio que decide si el archivo lleva [INCOMPLETO]
                # en _finalizar_y_guardar(): solo se actualiza el catálogo
                # cuando la tarifa queda lista a la primera (sin duplicados,
                # sin descripciones/unidades SAP pendientes) -- si la
                # transformación sale [INCOMPLETO], el catálogo se actualizará
                # más tarde, al corregirla y procesarla vía Acción 4/6.
                if not (_dup_sap or _dup_dali or _sin_desc_und_prev):
                    if self._catalogo_reciente_o_confirmar():
                        self._actualizar_codigo_proveedor_catalogo(ruta_salida)
                self.after(0, lambda: self._barra.completado("Transformaci\xf3n completada"))

                if _dup_sap or _dup_dali:
                    _lineas_dup = []
                    if _dup_sap:
                        self.log_consola(
                            f"  \u26a0  {len(_dup_sap)} c\xf3digo(s) SAP duplicados: "
                            + ", ".join(str(d) for d in _dup_sap[:10])
                            + (" ..." if len(_dup_sap) > 10 else ""), "WARN")
                        _lineas_dup.append(
                            f"\u2022  SAP: {len(_dup_sap)} c\xf3digo(s) duplicados \u00fanicos\n"
                            "   " + ", ".join(str(d) for d in _dup_sap[:10])
                            + (" ..." if len(_dup_sap) > 10 else ""))
                    if _dup_dali:
                        self.log_consola(
                            f"  \u26a0  {len(_dup_dali)} c\xf3digo(s) DALI duplicados: "
                            + ", ".join(str(d) for d in _dup_dali[:10])
                            + (" ..." if len(_dup_dali) > 10 else ""), "WARN")
                        _lineas_dup.append(
                            f"\u2022  DALI: {len(_dup_dali)} c\xf3digo(s) duplicados \u00fanicos\n"
                            "   " + ", ".join(str(d) for d in _dup_dali[:10])
                            + (" ..." if len(_dup_dali) > 10 else ""))
                else:
                    self.log_consola("  \u2714  Sin duplicados en SAP ni DALI.", "OK")

                self.consola.separador("FIN DE TRANSFORMACI\xd3N")
                self._ruta_tarifa = None
                self.after(0, lambda: self._set_estado(False, reset_resultado=False))
                self.after(10, lambda: self._habilitar_btn_resultado(True))

                # ── Mensaje resumen con duplicados ───────────
                _hay_warn = bool(_dup_sap or _dup_dali or _sin_desc_und_prev)

                # Ruta abreviada: mostrar solo las últimas 3 partes de la ruta
                _partes_ruta = ruta_salida.replace("\\", "/").split("/")
                _ruta_corta  = ("...\\" + "\\".join(_partes_ruta[-3:])
                                if len(_partes_ruta) > 3 else ruta_salida)
                _nombre_arch = os.path.basename(ruta_salida)

                _msg_ok = (
                    f"✔  Archivo generado correctamente:\n"
                    f"   {_nombre_arch}\n"
                    f"   {_ruta_corta}"
                )

                # (1 dic 2026, petición de Víctor: «pienso que este aviso ya no es necesario, las nuevas versiones
                # tienen info y ventanas mucho más informativas») Ya no sale la ventana «Completado con
                # advertencias»: los duplicados y los artículos sin descripción ya están en la consola (y el
                # [INCOMPLETO], con qué hacer), la ventana de SAP faltantes se abre sola y la Acción 4 se enciende.
                for _linea in _msg_ok.split("\n"):
                    if _linea.strip():
                        self.log_consola(f"  {_linea.strip()}", "OK")
                if _hay_warn:
                    self.log_consola(
                        "  ⚠  En el archivo, los duplicados van en ROJO y los artículos sin descripción ni unidad SAP "
                        "en AMARILLO. Se corrige con la Acción 4 (o la ventana de SAP faltantes) y volviendo a pasar "
                        "la Acción 3.", "WARN")
                # (v10.4.56, petición de Víctor) Lista a la primera (sin [INCOMPLETO]): revisar las equivalencias
                if not _falt_sap and "[INCOMPLETO]" not in os.path.basename(ruta_salida).upper():
                    self._revisar_equivalencias_tarifa(ruta_salida)

                # ── SAP faltantes → preguntar al usuario ─────
                if _falt_sap:
                    self.log_consola(
                        f"  \u26a0  {len(_falt_sap)} c\xf3digo(s) DALI sin SAP asignado.", "WARN")
                    for _f, _d in _falt_sap[:5]:
                        self.log_consola(f"      DALI {str(_d).zfill(6)}", "WARN")
                    if len(_falt_sap) > 5:
                        self.log_consola(
                            f"      ... y {len(_falt_sap) - 5} m\xe1s", "WARN")

                    # Leer descripcion y formato de cada fila faltante desde el xlsx generado
                    # Estructura del xlsx: A=SAP, B=COD_DALI, C=COD_PROV, D=DESCRIPCION, E=FORMATO
                    _descripciones = {}   # {cod_dali: (descripcion_str, formato_str)}
                    _desc_fila = {}       # (v10.4.36) {fila: (descripcion_str, formato_str)}
                    try:
                        from openpyxl import load_workbook as _lw
                        _wb_tmp = _lw(ruta_salida, read_only=True, data_only=True)
                        _ws_tmp = _wb_tmp.active
                        for _frow, _dcod in _falt_sap:
                            _desc_val   = _ws_tmp.cell(_frow, 4).value   # col D = DESCRIPCION
                            _format_val = _ws_tmp.cell(_frow, 5).value   # col E = FORMATO
                            _descripciones[_dcod] = (
                                str(_desc_val).strip()   if _desc_val   else "",
                                str(_format_val).strip() if _format_val else ""
                            )
                            _desc_fila[_frow] = _descripciones[_dcod]
                        _wb_tmp.close()
                    except Exception as _e_desc:
                        self.log_consola(f"  [INFO] No se pudo leer descripciones: {_e_desc}", "INFO")

                    # Catálogo completo (v10.2.50: ya no hay LISTADO CODIGOS DALI - SAP): RECURSOS del
                    # proyecto o, si no, el de la carpeta padre de la del .xls.
                    from app.comun import catalogo_local as _cl
                    _carpeta_xls = (os.path.dirname(os.path.abspath(self._ruta_resultado))
                                    if self._ruta_resultado else None)
                    _ruta_listado = _cl.localizar_catalogo(self._carpeta_proyecto.get().strip() or None,
                                                           _carpeta_xls)
                    if _ruta_listado:
                        self.log_consola(f"  [DIAG] ✔ Catálogo: {_ruta_listado}", "OK")
                    else:
                        self.log_consola("  [DIAG] ✘ catalogo-dali-completo.xlsx no encontrado.", "WARN")

                    # Construir mensaje para el diálogo de elección
                    _msg_falt = (
                        f"Se encontraron {len(_falt_sap)} c\xf3digo(s) DALI sin c\xf3digo SAP asignado:\n\n"
                        + "\n".join(
                            f"  \u2022  DALI {str(d).zfill(6)}  {_descripciones.get(d, ('',''))[0][:40]}"
                            for _, d in _falt_sap[:10])
                        + (f"\n  ... y {len(_falt_sap)-10} m\xe1s" if len(_falt_sap) > 10 else "")
                        + "\n\n\xbfC\xf3mo deseas introducir los c\xf3digos SAP?"
                    )

                    if _ruta_listado:
                        def _mostrar_dialogo_sap(
                                falt=_falt_sap, rl=_ruta_listado, msg=_msg_falt,
                                descs=_descripciones, rs=ruta_salida,
                                dups=bool(_dup_sap or _dup_dali), descs_fila=_desc_fila):
                            from tkinter import messagebox
                            resp = messagebox.askyesnocancel(
                                "C\xf3digos SAP faltantes",
                                msg + "\n\n"
                                "[S\xcd]       \u2192  Introducir ahora desde la aplicaci\xf3n\n"
                                "[NO]       \u2192  Modificar directamente en el Excel\n"
                                "[CANCELAR] \u2192  Ignorar por ahora",
                                icon="warning")
                            if resp is True:
                                # Abrir ventana de entrada SAP
                                ven = VentanaSAPFaltantes(
                                    self, falt, rl,
                                    consola_fn=self.log_consola,
                                    descripciones=descs,
                                    descripciones_fila=descs_fila,
                                    ruta_tarifa=rs,
                                    # (18 nov 2026) como la Acción 8: completa también los datos SAP
                                    catalogo_refresh_fn=self._completar_datos_sap_tras_asignar)
                                self.wait_window(ven)
                                if ven.guardado:   # (13 nov 2026) ¿faltan los listados de SAP actualizados?
                                    self._avisar_listados_sap(list(ven.nuevos_sap.values()))

                                # ── Tras cerrar la ventana: comprobar si
                                #    se completaron todos y no hay duplicados
                                if ven.guardado:
                                    _todos_completados = (ven.escritos_en_tarifa == len(falt))
                                    # (v10.4.36) si se quitaron filas repetidas, los duplicados se vuelven a contar
                                    _sin_duplicados    = (not dups if ven.quedan_duplicados is None
                                                          else not ven.quedan_duplicados)
                                    if _todos_completados and _sin_duplicados:
                                        # Renombrar eliminando [INCOMPLETO]
                                        try:
                                            _dir  = os.path.dirname(rs)
                                            _base = os.path.basename(rs)
                                            import re as _re
                                            _nuevo = _re.sub(
                                                r'\[INCOMPLETO\]\s*', '', _base,
                                                flags=_re.IGNORECASE).strip()
                                            _ruta_nueva = os.path.join(_dir, _nuevo)
                                            if _nuevo != _base:
                                                if os.path.exists(_ruta_nueva):
                                                    os.remove(_ruta_nueva)
                                                    self.log_consola(
                                                        f"  🗑 Sustituido archivo final anterior: {_nuevo}",
                                                        "INFO")
                                                comprobar_cerrado_en_excel(rs)   # (13 nov 2026)
                                                os.rename(rs, _ruta_nueva)
                                                self._ruta_resultado = _ruta_nueva
                                                self.log_consola(
                                                    f"  ✔ Archivo renombrado → {_nuevo}", "OK")
                                                # ── Enganche del catálogo DALI completo (2026-09-23) ──
                                                # Mismo criterio que en el flujo principal de
                                                # transformar(): al quedar la tarifa lista aquí
                                                # (todos los SAP completados, sin duplicados) hay
                                                # que actualizar también el código proveedor del
                                                # catálogo -- antes este camino (VentanaSAPFaltantes
                                                # dentro de Acción 4) no lo hacía.
                                                if self._catalogo_reciente_o_confirmar():
                                                    self._actualizar_codigo_proveedor_catalogo(_ruta_nueva)
                                                # (20 nov 2026) Sin ventana «Tarifa completada»: a la consola
                                                self.log_consola("  ✔ Todos los códigos SAP completados y sin duplicados.", "OK")
                                                self.log_consola("  ✔ TARIFA PREPARADA PARA CREAR O MODIFICAR REGISTRO INFO SAP.", "OK")
                                                self._revisar_equivalencias_tarifa(_ruta_nueva)   # (v10.4.56)
                                        except Exception as _e_ren:
                                            self.log_consola(
                                                f"  ✘ Error al renombrar: {_e_ren}", "WARN")
                                    else:
                                        _motivos = []
                                        if not _todos_completados:
                                            _pendientes = len(falt) - ven.escritos_en_tarifa
                                            _motivos.append(
                                                f"{_pendientes} código(s) SAP aún pendiente(s)")
                                        if not _sin_duplicados:
                                            _motivos.append("existen duplicados en el archivo")
                                        self.log_consola(
                                            f"  ⚠ Archivo mantiene [INCOMPLETO]: "
                                            + "; ".join(_motivos), "WARN")
                            elif resp is False:
                                # Abrir el Excel directamente
                                # (v10.4.70) Sin «start» con shell=True: una ruta con «&» (p. ej. «A & B») rompía el comando.
                                try:
                                    abrir_con_su_programa(rl)
                                except Exception as _e:  # noqa: BLE001
                                    self.log_consola(f"  ⚠ No se pudo abrir {rl}: {_e}", "WARN")
                                messagebox.showinfo(
                                    "Modificar en Excel",
                                    f"Se abri\xf3 el archivo:\n{rl}\n\n"
                                    "Cuando hayas a\xf1adido los c\xf3digos SAP:\n"
                                    "  1. Actualiza el archivo Productos en RECURSOS.\n"
                                    "  2. Ejecuta de nuevo Acci\xf3n 2 (Actualizar materiales SAP).\n"
                                    "  3. Ejecuta de nuevo Acci\xf3n 3 (Procesar y generar TARIFA).")
                            # resp is None → ignorar
                        self.after(200, _mostrar_dialogo_sap)
                    else:
                        # No se encontró el listado → solo avisar
                        def _avisar_sin_listado(falt=_falt_sap):
                            from tkinter import messagebox
                            messagebox.showwarning(
                                "C\xf3digos SAP faltantes",
                                f"{len(falt)} c\xf3digo(s) DALI no tienen SAP asignado.\n\n"
                                "No se encontr\xf3 RECURSOS/catalogo-dali-completo.xlsx.\n"
                                "Ejecuta la Acci\xf3n 1 (o desc\xe1rgalo de Cat\xe1logo Asignaciones) y vuelve a intentarlo.")
                        self.after(200, _avisar_sin_listado)



            except Exception as e:
                self.log_consola(f"ERROR durante la transformación: {e}", "ERROR")
                self.after(0, lambda: self._barra.reset("Error en la transformación"))
                self.after(0, lambda err=str(e): messagebox.showerror(
                    "Error en el procesado",
                    f"Se produjo un error:\n{err}"))
            finally:
                self.after(0, lambda: self._habilitar_btn_procesar(True))
                self.after(0, lambda: self._btn_buscar.config(state="normal"))

        threading.Thread(target=proceso, daemon=True).start()

    def _ventana_sap_sin_desc(self, ssd_list):
        """
        Ventana modal personalizada para avisar de artículos con CÓDIGO SAP
        pero sin DESCRIPCIÓN ni UNIDAD en el LISTADO DALI-SAP.
        Incluye enlace clicable a SAP S/4HANA Cloud.
        """
        import webbrowser

        URL_SAP   = "https://my405727.s4hana.cloud.sap/ui#Shell-home"
        HDR_BG    = "#1E1E2E"
        BODY_BG   = "#F7F7FB"
        WARN_BG   = "#FFF8E7"
        WARN_BDR  = "#E8C84B"
        WARN_FG   = "#7A5800"
        LINK_FG   = "#1565C0"
        LINK_HOV  = "#0D47A1"
        BTN_BG    = "#C0392B"
        BTN_FG    = "#FFFFFF"
        TEXT_FG   = "#1A1A2E"
        MUTED_FG  = "#555577"

        top = tk.Toplevel(self)
        top.title("Acción 3 — Productos SAP sin descripción/unidad")
        top.configure(bg=HDR_BG)
        top.resizable(False, False)
        top.grab_set()

        # ── Cabecera ──────────────────────────────────────────────────
        frm_hdr = tk.Frame(top, bg=HDR_BG, padx=20, pady=14)
        frm_hdr.pack(fill="x")

        tk.Label(frm_hdr, text="⚠", bg=HDR_BG, fg="#E8C84B",
                 font=("Segoe UI", 22)).pack(side="left", padx=(0, 12))

        frm_titles = tk.Frame(frm_hdr, bg=HDR_BG)
        frm_titles.pack(side="left")
        tk.Label(frm_titles,
                 text="Productos SAP sin descripción ni unidad",
                 bg=HDR_BG, fg="#FFFFFF",
                 font=("Segoe UI", 12, "bold")).pack(anchor="w")
        tk.Label(frm_titles,
                 text="El listado de Productos SAP en RECURSOS está incompleto o desactualizado",
                 bg=HDR_BG, fg="#AAAACC",
                 font=("Segoe UI", 8)).pack(anchor="w", pady=(2, 0))

        # ── Cuerpo ────────────────────────────────────────────────────
        frm_body = tk.Frame(top, bg=BODY_BG, padx=20, pady=16)
        frm_body.pack(fill="both", expand=True)

        # Lista de artículos afectados
        _n = len(ssd_list)
        tk.Label(frm_body,
                 text=f"Se encontraron {_n} artículo(s) con CÓDIGO SAP asignado\n"
                      "pero sin DESCRIPCIÓN ni UNIDAD SAP en el catálogo:",
                 bg=BODY_BG, fg=TEXT_FG,
                 font=("Segoe UI", 9), justify="left", anchor="w").pack(anchor="w")

        frm_lista = tk.Frame(frm_body, bg="#EEEEF5", padx=10, pady=8,
                             highlightbackground="#CCCCDD", highlightthickness=1)
        frm_lista.pack(fill="x", pady=(6, 12))
        for _, cd, cs in ssd_list[:10]:
            tk.Label(frm_lista,
                     text=f"  •  DALI {str(cd).zfill(6)}   →   SAP {cs}",
                     bg="#EEEEF5", fg=TEXT_FG,
                     font=("Courier New", 9), anchor="w").pack(anchor="w")
        if _n > 10:
            tk.Label(frm_lista,
                     text=f"  ... y {_n - 10} artículo(s) más",
                     bg="#EEEEF5", fg=MUTED_FG,
                     font=("Segoe UI", 8, "italic"), anchor="w").pack(anchor="w")

        # ── Panel de descarga ─────────────────────────────────────────
        frm_warn = tk.Frame(frm_body, bg=WARN_BG, padx=14, pady=10,
                            highlightbackground=WARN_BDR, highlightthickness=1)
        frm_warn.pack(fill="x", pady=(0, 10))

        tk.Label(frm_warn,
                 text="📥  Descargue el listado actualizado de Productos desde SAP:",
                 bg=WARN_BG, fg=WARN_FG,
                 font=("Segoe UI", 9, "bold"), anchor="w").pack(anchor="w")

        # Enlace clicable
        lbl_link = tk.Label(frm_warn,
                            text=URL_SAP,
                            bg=WARN_BG, fg=LINK_FG,
                            font=("Segoe UI", 9, "underline"),
                            cursor="hand2", anchor="w")
        lbl_link.pack(anchor="w", pady=(4, 6))

        def _abrir_url(e=None):
            webbrowser.open(URL_SAP)

        lbl_link.bind("<Button-1>", _abrir_url)
        lbl_link.bind("<Enter>", lambda e: lbl_link.config(fg=LINK_HOV))
        lbl_link.bind("<Leave>", lambda e: lbl_link.config(fg=LINK_FG))

        tk.Label(frm_warn,
                 text="Guarde el archivo descargado en la carpeta  RECURSOS/  del proyecto.",
                 bg=WARN_BG, fg=WARN_FG,
                 font=("Segoe UI", 8), anchor="w").pack(anchor="w")

        # ── Pasos a seguir ────────────────────────────────────────────
        tk.Frame(frm_body, bg="#DDDDEE", height=1).pack(fill="x", pady=(4, 10))

        tk.Label(frm_body,
                 text="⚙️  Si ya ha descargado y guardado el archivo en RECURSOS/:",
                 bg=BODY_BG, fg=TEXT_FG,
                 font=("Segoe UI", 9, "bold"), anchor="w").pack(anchor="w")

        for paso, txt in [
            ("1.", "Ejecute  Acción 2  — Actualizar listado materiales SAP"),
            ("2.", "Ejecute  Acción 3  — Procesar y generar TARIFA"),
        ]:
            frm_paso = tk.Frame(frm_body, bg=BODY_BG)
            frm_paso.pack(anchor="w", padx=(10, 0), pady=1)
            tk.Label(frm_paso, text=paso, bg=BODY_BG, fg=LINK_FG,
                     font=("Segoe UI", 9, "bold"), width=3).pack(side="left")
            tk.Label(frm_paso, text=txt, bg=BODY_BG, fg=TEXT_FG,
                     font=("Segoe UI", 9)).pack(side="left")

        # ── Botón cerrar ──────────────────────────────────────────────
        frm_btn = tk.Frame(top, bg=HDR_BG, padx=16, pady=10)
        frm_btn.pack(fill="x", side="bottom")

        tk.Button(frm_btn, text="  Entendido  ",
                  bg=BTN_BG, fg=BTN_FG,
                  font=("Segoe UI", 10, "bold"),
                  relief="flat", padx=20, pady=6,
                  cursor="hand2",
                  command=top.destroy).pack(side="right")

        # ── Centrar en pantalla ───────────────────────────────────────
        top.update_idletasks()
        _w = 560
        _h = top.winfo_reqheight()
        _sw = top.winfo_screenwidth()
        _sh = top.winfo_screenheight()
        _px = (_sw - _w) // 2
        _py = max(60, (_sh - _h) // 3)
        top.geometry(f"{_w}x{_h}+{_px}+{_py}")

        top.bind("<Return>", lambda e: top.destroy())
        top.bind("<Escape>", lambda e: top.destroy())
        self.wait_window(top)

    def _leer_tabla_cruce_listado_sap(self):
        """
        PASOS 1+2 (extraídos de _ejecutar_reinscripcion_sap_desde_inc,
        Acción 4): localiza LISTADO CODIGOS DALI-SAP (raíz o RECURSOS)
        y construye la tabla de cruce DALI → (SAP, desc_sap, unidad_sap).

        Devuelve (ruta_listado, tabla_listado) si todo va bien, o
        (None, None) si el LISTADO no se encuentra o no se puede leer
        -- en ambos casos ya deja el aviso hecho (log + barra.reset +
        messagebox.showerror); el llamador solo necesita comprobar
        `if ruta_listado is None: return` sin repetir esa lógica.
        """
        from app.comun import catalogo_local as _cl

        # ── 1. Localizar el catálogo (v10.2.50: ya no hay LISTADO CODIGOS DALI-SAP) ──
        _ruta_listado = _cl.localizar_catalogo(self._carpeta_proyecto.get().strip() or None)
        if not _ruta_listado:
            self.log_consola("catalogo-dali-completo.xlsx no encontrado.", "ERROR")
            self.after(0, lambda: self._barra.reset("Catálogo no encontrado"))
            self.after(0, lambda: messagebox.showerror(
                "Catálogo no encontrado",
                "❌  No se encontró el archivo\n"
                "   RECURSOS/catalogo-dali-completo.xlsx\n\n"
                "Ejecute la Acción 1 (o descárguelo de Catálogo Asignaciones)\n"
                "y vuelva a intentarlo."))
            return None, None

        self.log_consola(f"  └ Catálogo: {os.path.basename(_ruta_listado)}", "OK")

        # ── 2. Leer tabla DALI → (SAP, desc_sap, unidad_sap) ─────
        self.log_consola("Construyendo tabla de cruce desde el catálogo...", "INFO")
        _tabla_listado = {}   # {cod_dali_int: (cod_sap, desc_sap, unidad_sap)}
        try:
            _n_lst = 0
            for _row in _cl.filas_formato_listado(_ruta_listado):   # misma forma que el antiguo LISTADO
                _v_a = _row[0] if _row else None   # col A: DALI
                _v_d = _row[3] if len(_row) > 3 else None  # col D: SAP
                _v_e = _row[4] if len(_row) > 4 else None  # col E: DESC SAP
                _v_f = _row[6] if len(_row) > 6 else None  # col G: UNIDAD SAP
                if _v_a is None:
                    continue
                try:
                    _k = int(float(str(_v_a).strip()))
                except (ValueError, TypeError):
                    continue
                _cod_sap  = None
                if _v_d is not None and str(_v_d).strip() not in ("", "0", "None"):
                    try:
                        _cod_sap = int(float(str(_v_d).strip()))
                    except (ValueError, TypeError):
                        _cod_sap = str(_v_d).strip()
                _desc_sap  = str(_v_e).strip() if _v_e is not None else ""
                _unid_sap  = str(_v_f).strip() if _v_f is not None else ""
                _tabla_listado[_k] = (_cod_sap, _desc_sap, _unid_sap)
                _n_lst += 1
            self.log_consola(f"  └ {_n_lst} entradas leídas del catálogo.", "OK")
        except Exception as _e_lst:
            self.log_consola(f"Error leyendo el catálogo: {_e_lst}", "ERROR")
            self.after(0, lambda: self._barra.reset("Error leyendo el catálogo"))
            self.after(0, lambda err=str(_e_lst): messagebox.showerror(
                "Error al leer el catálogo", err))
            return None, None

        return _ruta_listado, _tabla_listado


    def _log_resumen_reinscripcion(self, _actualizados, _sin_sap,
                                   _sin_en_lista, _sap_sin_desc,
                                   _dup_sap, _dup_dali):
        """
        PASO 6 (extraído de _ejecutar_reinscripcion_sap_desde_inc,
        Acción 4): vuelca en el log el resumen de la reinscripción SAP
        (aplicados, sin SAP, no encontrados en el LISTADO, SAP sin
        descripción/unidad, duplicados SAP/DALI), marca la barra como
        completada y habilita el botón de ver resultado. Los mismos
        parámetros que antes eran variables sueltas del bucle -- se
        mantienen los nombres tal cual para no arriesgar una fuga al
        extraer (ver HISTORIAL, filas_prod en el punto 2 del roadmap).
        Efecto de solo lectura sobre esos datos; no devuelve nada.
        """
        # ── 6. Log resumen ─────────────────────────────────────────
        self.log_consola(
            f"  └ {_actualizados} SAP aplicados  |  "
            f"{len(_sin_sap)} DALI sin SAP  |  "
            f"{len(_sin_en_lista)} DALI no en listado  |  "
            f"{len(_sap_sin_desc)} SAP sin desc/unidad", "INFO")
        if _dup_sap:
            self.log_consola(
                f"  ⚠  {len(_dup_sap)} SAP duplicados: "
                + ", ".join(str(d) for d in _dup_sap[:10])
                + (" ..." if len(_dup_sap) > 10 else ""), "WARN")
        if _dup_dali:
            self.log_consola(
                f"  ⚠  {len(_dup_dali)} DALI duplicados: "
                + ", ".join(str(d) for d in _dup_dali[:10])
                + (" ..." if len(_dup_dali) > 10 else ""), "WARN")
        if _sin_en_lista:
            self.log_consola(
                f"  ⚠  {len(_sin_en_lista)} DALI no encontrados en el catálogo: "
                + ", ".join(str(d).zfill(6) for d in _sin_en_lista[:10])
                + (" ..." if len(_sin_en_lista) > 10 else ""), "WARN")

        self.after(0, lambda: self._barra.indeterminate("Finalizando..."))
        self.after(0, lambda: self._habilitar_btn_resultado(True))
        self.consola.separador("FIN REINSCRIPCIÓN SAP")

        if _sap_sin_desc:
            self.log_consola(
                f"  ⚠  {len(_sap_sin_desc)} SAP con código pero sin descripción/unidad: "
                + ", ".join(f"SAP {str(s).zfill(6)}" for _, _, s in _sap_sin_desc[:10])
                + (" ..." if len(_sap_sin_desc) > 10 else ""), "WARN")


    def _reaplicar_sap_y_guardar_inc(self, ruta_inc, _tabla_listado,
                                     _barra_finalizada):
        """
        PASOS 3+4+5 (extraídos de _ejecutar_reinscripcion_sap_desde_inc,
        Acción 4): abre el archivo INC, reaplica el código SAP y la
        descripción concatenada fila a fila según `_tabla_listado`
        (construida por _leer_tabla_cruce_listado_sap(), PASOS 1+2),
        reevalúa duplicados SAP/DALI sobre el resultado, y guarda el
        archivo -- exactamente lo mismo que hacía el bloque inline
        original, solo que ahora vive en un método propio.

        `_barra_finalizada` es el mismo dict mutable de proceso() en
        _ejecutar_reinscripcion_sap_desde_inc (ver _barra_finalizada["v"]
        en ese método) -- se pasa por referencia para que los dos
        caminos de error de aquí (abrir/guardar) lo marquen igual que
        antes, sin duplicar esa lógica de seguridad en dos sitios.

        Devuelve (_actualizados, _sin_sap, _sin_en_lista, _sap_sin_desc,
        _dup_sap, _dup_dali) si todo va bien, o None si no se pudo
        abrir o guardar el archivo -- en ambos casos ya deja el aviso
        hecho (log + barra.reset + messagebox.showerror); el llamador
        solo necesita comprobar `if resultado is None: return`.
        """
        from openpyxl import load_workbook as _lw
        from openpyxl.styles import PatternFill

        # ── 3. Abrir INC en escritura y re-aplicar SAP + DESC ────
        self.log_consola("Aplicando SAP y descripciones al archivo INC...", "INFO")
        self.after(0, lambda: self._barra.indeterminate("Reescribiendo SAP y DESC..."))

        try:
            wb_inc = _lw(ruta_inc, rich_text=False)
            ws_inc = wb_inc.active
            # Desproteger por si acaso
            ws_inc.protection.sheet   = False
            ws_inc.protection.enabled = False
        except Exception as _e_open:
            self.log_consola(f"Error abriendo INC: {_e_open}", "ERROR")
            self.after(0, lambda: self._barra.reset("Error abriendo INC"))
            _barra_finalizada["v"] = True
            self.after(0, lambda err=str(_e_open): messagebox.showerror(
                "Error al abrir INC", err))
            return None

        _actualizados  = 0   # filas donde SAP se escribió (tenía valor en LISTADO)
        _sin_sap       = []  # [(fila, cod_dali)] sin SAP en LISTADO
        _sin_en_lista  = []  # códigos DALI del INC no encontrados en el LISTADO
        _sap_sin_desc  = []  # [(fila, cod_dali, cod_sap)] con SAP pero sin desc+unidad

        # Estilos para marcar faltantes en amarillo (igual que transformar_tarifa)
        _AMARILLO = PatternFill(fill_type="solid", fgColor="FFFF00")
        _SIN_FILL = PatternFill(fill_type=None)

        for _row in ws_inc.iter_rows(min_row=8):
            if not _row or len(_row) < 2:
                continue
            _cell_a = _row[0]   # col A: CODIGO SAP
            _cell_b = _row[1]   # col B: CODIGO DALI
            _cell_d = _row[3] if len(_row) > 3 else None  # col D: DESCRIPCION

            _v_b = _cell_b.value if _cell_b else None
            if _v_b is None:
                continue
            try:
                _cod_dali = int(float(str(_v_b).strip()))
            except (ValueError, TypeError):
                continue

            _fila = _cell_a.row

            if _cod_dali not in _tabla_listado:
                _sin_en_lista.append(_cod_dali)
                # Borrar SAP por si tenía un valor anterior incorrecto
                _cell_a.value = None
                continue

            _cod_sap, _desc_sap, _unid_sap = _tabla_listado[_cod_dali]

            # ── Sobreescribir col A (SAP) ─────────────────────────
            _cell_a.value = _cod_sap  # None si no tiene SAP en el listado

            # ── Sobreescribir col D (DESCRIPCION concatenada) ─────
            if _cell_d is not None:
                if _desc_sap or _unid_sap:
                    if _desc_sap and _unid_sap:
                        _nueva_desc = _desc_sap + " - " + _unid_sap
                    else:
                        _nueva_desc = (_desc_sap or _unid_sap).strip()
                else:
                    # Sin datos SAP: mantener descripción DALI original
                    _nueva_desc = None
                if _nueva_desc is not None:
                    _cell_d.value = _nueva_desc

            # ── Marcar faltantes en amarillo en col A ─────────────
            if _cod_sap is None:
                _sin_sap.append((_fila, _cod_dali))
                _cell_a.fill = _AMARILLO
            else:
                _actualizados += 1
                _cell_a.fill  = _SIN_FILL  # quitar amarillo previo
                # ── Detectar SAP presente pero sin desc ni unidad ─
                if not _desc_sap and not _unid_sap:
                    _sap_sin_desc.append((_fila, _cod_dali, _cod_sap))

        # ── 4. Re-evaluar duplicados SAP ──────────────────────────
        _vistos_sap  = {}
        _dup_sap     = []
        _vistos_dali = {}
        _dup_dali    = []
        for _row2 in ws_inc.iter_rows(min_row=8, values_only=False):
            if not _row2 or len(_row2) < 2:
                continue
            _va = _row2[0].value if _row2[0] else None
            _vb = _row2[1].value if len(_row2) > 1 else None
            if _vb is None:
                continue
            try:
                _cd = int(float(str(_vb).strip()))
            except (ValueError, TypeError):
                continue
            if _va is not None and str(_va).strip() not in ("", "0", "None"):
                try:
                    _cs = int(float(str(_va).strip()))
                    if _cs in _vistos_sap:
                        if _cs not in _dup_sap:
                            _dup_sap.append(_cs)
                    else:
                        _vistos_sap[_cs] = _row2[0].row
                except (ValueError, TypeError):
                    pass
            if _cd in _vistos_dali:
                if _cd not in _dup_dali:
                    _dup_dali.append(_cd)
            else:
                _vistos_dali[_cd] = _row2[0].row if _row2[0] else 0

        # ── 4b. (22 nov 2026) REGISTRO INFO de los códigos SAP que se acaban de poner ──
        #  Solo en tarifas con la columna (las de antes no la tienen) y sin tocar lo ya escrito.
        try:
            from app.comun.datos_tarifa import CAB_REGISTRO_INFO, COL_REGISTRO_INFO
            if str(ws_inc.cell(7, COL_REGISTRO_INFO).value or "").strip().upper() == CAB_REGISTRO_INFO:
                _enc = self._registros_info_para_tarifa(os.path.dirname(ruta_inc))(ws_inc["C2"].value)
                if _enc and _enc.get("telefono"):   # (23 nov 2026) teléfono de C4 si falta, para revisarlo
                    from app.tarifas.transformar_tarifa import poner_telefono_del_purchasing
                    poner_telefono_del_purchasing(ws_inc, _enc, lambda m, n=">>": self.log_consola(m, n))
                if _enc and _enc.get("mapa"):
                    from app.comun.plantilla_rinfo import rellenar_registros_info
                    _n_reg = rellenar_registros_info(ws_inc, _enc["mapa"])
                    if _n_reg:
                        self.log_consola(f"  REGISTRO INFO: {_n_reg} completado(s) con el Purchasing "
                                         f"«{_enc.get('archivo', '')}».", "OK")
        except Exception as _e_reg:  # noqa: BLE001 — nunca para la reinscripción
            self.log_consola(f"  ⚠ No se pudo completar la columna REGISTRO INFO: {_e_reg}", "WARN")

        # ── 5. Guardar INC actualizado ─────────────────────────────
        try:
            wb_inc.save(ruta_inc)
            wb_inc.close()
        except Exception as _e_save:
            self.log_consola(f"Error guardando INC: {_e_save}", "ERROR")
            self.after(0, lambda: self._barra.reset("Error al guardar"))
            _barra_finalizada["v"] = True
            self.after(0, lambda err=str(_e_save): messagebox.showerror(
                "Error al guardar INC", err))
            return None


        return (_actualizados, _sin_sap, _sin_en_lista, _sap_sin_desc,
                _dup_sap, _dup_dali)


    def _gestionar_faltantes_o_finalizar_inc(self, ruta_inc, _ruta_listado,
                                             _actualizados, _sin_sap,
                                             _sap_sin_desc, _dup_sap,
                                             _dup_dali, _barra_finalizada):
        """
        PASO 7 (extraído de _ejecutar_reinscripcion_sap_desde_inc,
        Acción 4, el más delicado de trocear por las closures anidadas
        que dependen de variables de esta misma llamada -- por eso se
        extrajo el bloque COMPLETO tal cual estaba, en vez de partirlo
        en piezas más pequeñas, para no arriesgar una fuga de alguna
        de esas capturas): si quedan códigos DALI sin SAP asignado,
        abre (con self.after, no bloqueante) el diálogo
        VentanaSAPFaltantes para introducirlos o abre el Excel para
        edición manual; si no hay faltantes, comprueba duplicados y
        descripciones vacías, renombra el archivo quitando
        [INCOMPLETO]/"INC " cuando todo está limpio, y engancha la
        actualización del catálogo DALI completo
        (_actualizar_codigo_proveedor_catalogo()) en ese caso.

        `_barra_finalizada` es el mismo dict mutable de proceso() en
        _ejecutar_reinscripcion_sap_desde_inc -- se pasa por
        referencia para que los distintos caminos de este método
        (con/sin faltantes, con/sin duplicados, error al renombrar)
        lo marquen igual que antes; la red de seguridad del finally
        exterior sigue cubriendo cualquier camino no contemplado aquí
        (p.ej. diálogo cancelado, "abrir en Excel" sin guardar).

        No devuelve nada -- efecto por log/mensajes/renombrado/barra,
        igual que el bloque original.
        """
        from openpyxl import load_workbook as _lw

        # ── 7. Si aún hay faltantes → abrir VentanaSAPFaltantes ──
        _hay_dups = bool(_dup_sap or _dup_dali)

        if _sin_sap:
            self.log_consola(
                f"  ⚠  {len(_sin_sap)} código(s) DALI sin SAP asignado en el catálogo.",
                "WARN")

            # Leer descripciones para el diálogo
            _descripciones = {}
            _desc_fila_inc = {}   # (v10.4.36) {fila: (descripcion, formato)}
            try:
                wb_d2 = _lw(ruta_inc, read_only=True, data_only=True)
                ws_d2 = wb_d2.active
                for _frow, _dcod in _sin_sap:
                    _descripciones[_dcod] = (
                        str(ws_d2.cell(_frow, 4).value or "").strip(),
                        str(ws_d2.cell(_frow, 5).value or "").strip(),
                    )
                    _desc_fila_inc[_frow] = _descripciones[_dcod]
                wb_d2.close()
            except Exception as exc:  # noqa: BLE001 — la ventana sale igual, sin las descripciones
                # (v10.4.74) Antes se callaba y la ventana salía sin descripciones sin decir por qué.
                self.log_consola(
                    f"  ⚠  No se pudieron leer las descripciones de la tarifa para la ventana ({exc}).", "WARN")

            def _mostrar_dialogo_inc(
                    falt=_sin_sap, rl=_ruta_listado,
                    descs=_descripciones, ri=ruta_inc,
                    dups=_hay_dups, n_act=_actualizados, descs_fila=_desc_fila_inc):

                _msg = (
                    f"✔  {n_act} código(s) SAP aplicados correctamente.\n\n"
                    f"⚠  {len(falt)} código(s) DALI aún sin SAP en el catálogo:\n\n"
                    + "\n".join(
                        f"  •  DALI {str(d).zfill(6)}  "
                        f"{descs.get(d, ('',''))[0][:40]}"
                        for _, d in falt[:10])
                    + (f"\n  ... y {len(falt)-10} más" if len(falt) > 10 else "")
                    + "\n\n¿Cómo deseas introducir los códigos SAP faltantes?"
                )
                resp = messagebox.askyesnocancel(
                    "Códigos SAP faltantes",
                    _msg + "\n\n"
                    "[SÍ]       →  Introducir ahora desde la aplicación\n"
                    "[NO]       →  Modificar directamente en el Excel\n"
                    "[CANCELAR] →  Ignorar por ahora",
                    icon="warning")

                if resp is True:
                    ven = VentanaSAPFaltantes(
                        self, falt, rl,
                        consola_fn=self.log_consola,
                        descripciones=descs,
                        descripciones_fila=descs_fila,
                        ruta_tarifa=ri,
                        # (18 nov 2026) como la Acción 8: completa también los datos SAP
                        catalogo_refresh_fn=self._completar_datos_sap_tras_asignar)
                    self.wait_window(ven)
                    if ven.guardado:   # (13 nov 2026) ¿faltan los listados de SAP actualizados?
                        self._avisar_listados_sap(list(ven.nuevos_sap.values()))

                    if ven.guardado and ven.escritos_en_tarifa >= 1:
                        _todos = (ven.escritos_en_tarifa == len(falt))
                        if ven.quedan_duplicados is not None:   # (v10.4.36) se quitaron filas repetidas
                            dups = ven.quedan_duplicados
                        try:
                            import re as _re2
                            _dir  = os.path.dirname(ri)
                            _base = os.path.basename(ri)
                            if _todos and not dups:
                                # Completado: eliminar [INCOMPLETO] Y prefijo INC
                                _nuevo = _re2.sub(
                                    r'\[INCOMPLETO\]\s*', '', _base,
                                    flags=_re2.IGNORECASE).strip()
                                _nuevo = _re2.sub(
                                    r'^INC\s+', '', _nuevo,
                                    flags=_re2.IGNORECASE).strip()
                            else:
                                _nuevo = _base
                                if not _nuevo.upper().startswith("INC "):
                                    _nuevo = "INC " + _nuevo
                            _ruta_nueva = os.path.join(_dir, _nuevo)
                            if _nuevo != _base:
                                if os.path.exists(_ruta_nueva):
                                    os.remove(_ruta_nueva)
                                    self.log_consola(
                                        f"  🗑 Sustituido archivo anterior: {_nuevo}", "INFO")
                                comprobar_cerrado_en_excel(ri)   # (13 nov 2026)
                                os.rename(ri, _ruta_nueva)
                                self._ruta_resultado = _ruta_nueva
                                self.log_consola(
                                    f"  ✔ Archivo renombrado → {_nuevo}", "OK")
                            if _todos and not dups:
                                if self._catalogo_reciente_o_confirmar():
                                    self._actualizar_codigo_proveedor_catalogo(_ruta_nueva)
                                self.after(0, lambda: self._barra.completado(
                                    "Reinscripción SAP completada"))
                                _barra_finalizada["v"] = True
                                # (19 nov 2026, petición de Víctor) Sin ventana: va al log (y el envío a la web
                                # tiene su propia ventana).
                                self.log_consola("  ✔ Todos los códigos SAP completados y sin duplicados.", "OK")
                                self.log_consola("  ✔ TARIFA PREPARADA PARA CREAR O MODIFICAR REGISTRO INFO SAP.", "OK")
                                self._revisar_equivalencias_tarifa(_ruta_nueva)   # (v10.4.56)
                            else:
                                # Aún quedan duplicados o códigos sin completar:
                                # el catálogo NO se toca todavía (no está lista),
                                # pero la barra debe cerrar aquí -- si no, se queda
                                # colgada en "Finalizando..." indefinidamente.
                                self.after(0, lambda: self._barra.reset(
                                    "Revisar duplicados/pendientes"))
                                _barra_finalizada["v"] = True
                        except Exception as _e_ren:
                            self.log_consola(
                                f"  ✘ Error al renombrar: {_e_ren}", "WARN")
                            self.after(0, lambda: self._barra.reset("Error al renombrar"))
                            _barra_finalizada["v"] = True

                elif resp is False:
                    # (v10.4.70) Sin «start» con shell=True: una ruta con «&» (p. ej. «A & B») rompía el comando.
                    try:
                        abrir_con_su_programa(ri)
                    except Exception as _e:  # noqa: BLE001
                        self.log_consola(f"  ⚠ No se pudo abrir {ri}: {_e}", "WARN")

            self.after(200, _mostrar_dialogo_inc)

            # ── Avisar sobre SAP con código pero sin desc/unidad ─
            if _sap_sin_desc:
                def _avisar_sap_sin_desc(
                        ssd=_sap_sin_desc, rl=_ruta_listado):
                    self._ventana_sap_sin_desc(ssd)
                self.after(500, _avisar_sap_sin_desc)

        else:
            # Sin faltantes SAP — comprobar duplicados, desc vacías y renombrar si procede
            _hay_inc = bool(_dup_sap or _dup_dali or _sap_sin_desc)
            _msg_fin = (
                f"✔  {_actualizados} código(s) SAP aplicados.\n"
                f"✔  Descripciones SAP actualizadas desde el catálogo.\n"
            )
            if _dup_sap:
                _msg_fin += (
                    f"\n⚠  {len(_dup_sap)} SAP duplicado(s): "
                    + ", ".join(str(d) for d in _dup_sap[:10]) + "\n"
                )
            if _dup_dali:
                _msg_fin += (
                    f"\n⚠  {len(_dup_dali)} DALI duplicado(s): "
                    + ", ".join(str(d) for d in _dup_dali[:10]) + "\n"
                )
            if _sap_sin_desc:
                _msg_fin += (
                    f"\n⚠  {len(_sap_sin_desc)} SAP con código pero sin descripción/unidad:\n"
                    + "\n".join(
                        f"   DALI {str(d).zfill(6)}  →  SAP {str(s).zfill(8)}"
                        for _, d, s in _sap_sin_desc[:10])
                    + (" ..." if len(_sap_sin_desc) > 10 else "")
                    + "\n\nLa columna D no ha podido actualizarse para estos artículos.\n"
                    "Ejecute la Acción 2 para completar la descripción y la unidad SAP en el catálogo y de nuevo la Acción 3.\n"
                )
            if not _hay_inc:
                # Sin faltantes, sin duplicados y sin desc vacías → renombrar eliminando INC y [INCOMPLETO]
                try:
                    import re as _re_sf
                    _dir_sf  = os.path.dirname(ruta_inc)
                    _base_sf = os.path.basename(ruta_inc)
                    _nuevo_sf = _re_sf.sub(
                        r'\[INCOMPLETO\]\s*', '', _base_sf,
                        flags=_re_sf.IGNORECASE).strip()
                    _nuevo_sf = _re_sf.sub(
                        r'^INC\s+', '', _nuevo_sf,
                        flags=_re_sf.IGNORECASE).strip()
                    _ruta_sf = os.path.join(_dir_sf, _nuevo_sf)
                    if _nuevo_sf != _base_sf:
                        if os.path.exists(_ruta_sf):
                            os.remove(_ruta_sf)
                            self.log_consola(
                                f"  🗑 Sustituido archivo final anterior: {_nuevo_sf}",
                                "INFO")
                        comprobar_cerrado_en_excel(ruta_inc)   # (13 nov 2026)
                        os.rename(ruta_inc, _ruta_sf)
                        self._ruta_resultado = _ruta_sf
                        self.log_consola(
                            f"  ✔ Archivo renombrado → {_nuevo_sf}", "OK")
                        _msg_fin += (
                            f"\n✔  Archivo renombrado a:\n   {_nuevo_sf}\n\n"
                            "\n✔  TARIFA PREPARADA PARA CREAR O MODIFICAR REGISTRO INFO SAP."
                        )
                        if self._catalogo_reciente_o_confirmar():
                            self._actualizar_codigo_proveedor_catalogo(_ruta_sf)
                        self._revisar_equivalencias_tarifa(_ruta_sf)   # (v10.4.56)
                    else:
                        _msg_fin += "\n✔  TARIFA PREPARADA PARA CREAR O MODIFICAR REGISTRO INFO SAP."
                        if self._catalogo_reciente_o_confirmar():
                            self._actualizar_codigo_proveedor_catalogo(ruta_inc)
                        self._revisar_equivalencias_tarifa(ruta_inc)   # (v10.4.56)
                except Exception as _e_ren_sf:
                    self.log_consola(
                        f"  ✘ Error al renombrar: {_e_ren_sf}", "WARN")
                    # (13 nov 2026) Antes decía «TARIFA PREPARADA» aunque no se hubiera podido quitar [INCOMPLETO]
                    _msg_fin += f"\n⚠  No se ha quitado [INCOMPLETO]: {_e_ren_sf}"
                self.after(0, lambda: self._barra.completado(
                    "Reinscripción SAP completada"))
                _barra_finalizada["v"] = True
            else:
                # Duplicados o SAP sin desc/unidad detectados desde el
                # principio (sin necesidad de abrir VentanaSAPFaltantes):
                # el archivo se queda [INCOMPLETO], pero la barra debe
                # cerrar aquí igualmente -- si no, se queda colgada en
                # "Finalizando..." indefinidamente.
                self.after(0, lambda: self._barra.reset(
                    "Revisar duplicados/pendientes"))
                _barra_finalizada["v"] = True
            # (19 nov 2026, petición de Víctor) Si todo ha ido bien no sale ventana: el resumen va al log y lo que
            # cambia en la web sale en «Cambios para Catálogo Asignaciones». Solo se avisa si hay algo que revisar.
            # (1 dic 2026, petición de Víctor) Tampoco con advertencias: todo a la consola, lo que hay que revisar
            # en amarillo (WARN).
            for _linea in _msg_fin.split("\n"):
                if _linea.strip():
                    self.log_consola(f"  {_linea.strip()}", "WARN" if "⚠" in _linea else "OK")

            # ── Avisar sobre SAP con código pero sin desc/unidad ─
            if _sap_sin_desc:
                def _avisar_sap_sin_desc_else(ssd=_sap_sin_desc):
                    self._ventana_sap_sin_desc(ssd)
                self.after(300, _avisar_sap_sin_desc_else)


    def _ejecutar_reinscripcion_sap_desde_inc(self, ruta_inc):
        """
        Acción 4 — Opción INC (sobreescritura completa).

        Re-aplica desde el LISTADO CODIGOS DALI-SAP todos los códigos SAP
        (col A del xlsx tarifa) y la columna de descripción concatenada
        (col D = DESCRIPCION SAP + " " + UNIDAD SAP del listado) como si
        fuera la primera vez que se procesa el archivo.

        Esto garantiza que:
          • Cualquier código SAP que el usuario haya actualizado en el
            LISTADO quede reflejado en el INC.
          • Las descripciones SAP actualizadas en el LISTADO sustituyan
            a las anteriores en el INC.
          • Se detecten nuevos faltantes (filas donde el LISTADO no tiene
            SAP asignado para el DALI correspondiente).

        Estructura del xlsx INC (generado por transformar_tarifa):
          Col A → CODIGO SAP   (se sobreescribe desde col D del LISTADO)
          Col B → CODIGO DALI  (clave de cruce)
          Col C → COD PROVEEDOR
          Col D → DESCRIPCION  (se sobreescribe: desc_sap + " " + unidad_sap)
          Col E → FORMATO
          Col F → PRECIO
          Col G → DESCUENTO
          Datos desde fila 8; filas 1-7 = cabecera.

        Estructura del LISTADO CODIGOS DALI-SAP:
          Col A → CODIGO DALI  (clave de cruce)
          Col D → CODIGO SAP
          Col E → DESCRIPCION SAP
          Col G → UNIDAD SAP
          Datos desde fila 8.
        (mapeo actualizado 2026-08: tras insertar las 3 columnas nuevas
        F, K, L en LISTADO CODIGOS DALI-SAP, la antigua col F (UNIDAD SAP)
        se desplazó a la col G; este método se quedó leyendo la F antigua
        -- que ahora es "Texto UM (expl.)", no la unidad -- corregido
        2026-09 al auditar el punto 4 del roadmap)

        NOTA (2026-09-21): esta acción NO llama a _confirmar_catalogo_
        actualizado() -- a petición del usuario, Acción 4 nunca debe
        ofrecer descargar/actualizar el catálogo, porque es un proceso
        de CARGA de datos (escribe en catalogo-dali-completo.xlsx el
        código proveedor de la tarifa concreta que se está procesando);
        descargar una copia fresca aquí borraría esa actualización que
        Acciones 2/3 acaban de dejar hecha en la misma sesión de trabajo.
        """
        self._habilitar_btn_procesar(False)
        self._btn_buscar.config(state="disabled")
        self._habilitar_btn_resultado(False)

        self._barra.indeterminate("Trayendo lo cambiado en Catálogo Asignaciones...")   # (23 nov 2026) ver arriba

        def proceso():
            _barra_finalizada = {"v": False}   # red de seguridad, ver finally: más abajo
            self._traer_cambios_web("la reinscripción SAP")   # (13 nov 2026) lo cambiado en la web, antes de leer
            try:
                self.consola.separador("REINSCRIPCIÓN SAP DESDE EL CATÁLOGO (archivo INC)")
                self.log_consola(f"Archivo INC: {os.path.basename(ruta_inc)}", "INFO")
                self.after(0, lambda: self._barra.indeterminate("Leyendo el catálogo..."))

                _ruta_listado, _tabla_listado = self._leer_tabla_cruce_listado_sap()
                if _ruta_listado is None:
                    return


                _resultado_reaplicar = self._reaplicar_sap_y_guardar_inc(
                    ruta_inc, _tabla_listado, _barra_finalizada)
                if _resultado_reaplicar is None:
                    return
                (_actualizados, _sin_sap, _sin_en_lista, _sap_sin_desc,
                 _dup_sap, _dup_dali) = _resultado_reaplicar


                self._log_resumen_reinscripcion(
                    _actualizados, _sin_sap, _sin_en_lista, _sap_sin_desc,
                    _dup_sap, _dup_dali)


                self._gestionar_faltantes_o_finalizar_inc(
                    ruta_inc, _ruta_listado, _actualizados, _sin_sap,
                    _sap_sin_desc, _dup_sap, _dup_dali, _barra_finalizada)


            except Exception as e:
                self.log_consola(f"ERROR en reinscripción SAP: {e}", "ERROR")
                self.after(0, lambda: self._barra.reset("Error en reinscripción SAP"))
                _barra_finalizada["v"] = True
                self.after(0, lambda err=str(e): messagebox.showerror(
                    "Error", f"Se produjo un error:\n{err}"))
            finally:
                if not _barra_finalizada["v"]:
                    # Red de seguridad: ningún punto de salida anterior marcó
                    # un estado final de la barra (p.ej. diálogo de faltantes
                    # cancelado, o "abrir en Excel" sin guardar) -- se cierra
                    # aquí para no dejarla colgada indefinidamente en
                    # "Finalizando...".
                    self.after(0, lambda: self._barra.reset("Proceso finalizado"))
                self.after(0, lambda: self._habilitar_btn_procesar(True))
                self.after(0, lambda: self._btn_buscar.config(state="normal"))

        threading.Thread(target=proceso, daemon=True).start()

    # ── (v10.4.56, petición de Víctor, 4 dic 2026) Equivalencias DALI → SAP al terminar la tarifa ─────────────────
    def _revisar_equivalencias_tarifa(self, ruta_tarifa):
        """Al quedar la TARIFA lista (sin [INCOMPLETO]) y antes de crear el Registro Info, enseña siempre la ventana
        «Equivalencias DALI → SAP» (decisión de Víctor) con código, nombre y unidad de DALI y de SAP y la
        «Conversión DALI - SAP», que se puede cambiar. Se puede llamar desde cualquier hilo: lee los archivos en uno
        propio y abre la ventana en el principal."""
        if not ruta_tarifa:
            return
        # (v10.4.58, petición de Víctor: «debería salir después de actualizar los datos, para que salgan completos»)
        # Si se están completando los datos SAP (cruce tras «Códigos SAP faltantes» o la Acción 2 tras la guía de los
        # listados), la ventana espera a que terminen: la lanza _datos_sap_fin.
        from app.principal import datos_sap_en_marcha
        if datos_sap_en_marcha.en_marcha_o_esperar(self, ruta_tarifa):
            self.log_consola("  ⏳ Equivalencias: la ventana saldrá cuando terminen de completarse los datos SAP.",
                             "INFO")
            self._eq_barra_empezar("Completando los datos SAP; después, las equivalencias…")
            return
        self._eq_barra_empezar("Preparando la revisión de equivalencias…")

        def leer():
            # (v10.4.64, petición de Víctor: «que la carga de la ventana sea más rápida») La ventana sale al momento
            # con lo que trae la tarifa; los datos del catálogo se leen después (lectura rápida) y se rellenan.
            from app.comun import catalogo_local, equivalencias_tarifa as EQ
            try:
                ruta_cat = catalogo_local.localizar_catalogo(self._carpeta_proyecto_txt or None,
                                                             os.path.dirname(os.path.abspath(ruta_tarifa)))
                if not ruta_cat:
                    self.log_consola("  ⚠ Equivalencias: no se ha encontrado RECURSOS/catalogo-dali-completo.xlsx; "
                                     "no se pueden revisar.", "WARN")
                    self._eq_barra_terminar()
                    return
                codigos = EQ.codigos_de_tarifa(ruta_tarifa)
                if not codigos:
                    self._eq_barra_terminar()
                    return
            except Exception as e:  # noqa: BLE001 — la tarifa ya está lista: esto nunca la para
                self.log_consola(f"  ⚠ Equivalencias: no se han podido leer ({e}).", "WARN")
                self._eq_barra_terminar()
                return
            previas = EQ.filas_ventana(codigos, {})
            self.after(0, lambda: self._abrir_ventana_equivalencias(previas, ruta_tarifa, ruta_cat, cargando=True))
            try:
                with self._catalogo_lock:
                    catalogo = EQ.leer_catalogo_para_ventana(ruta_cat, [c[0] for c in codigos])
                filas = EQ.filas_ventana(codigos, catalogo)
            except Exception as e:  # noqa: BLE001
                self.log_consola(f"  ⚠ Equivalencias: no se ha podido leer el catálogo ({e}).", "WARN")
                self.after(0, lambda err=str(e): self._completar_ventana_equivalencias(None, err))
                return
            total, con, sin, _ = EQ.resumen(filas)
            self.log_consola(f"  ⚖ Equivalencias de la tarifa: {total} artículo(s), {con} con equivalencia y {sin} "
                             "sin ella. Revísalas en la ventana «Equivalencias DALI → SAP».", "INFO")
            self.after(0, lambda: self._completar_ventana_equivalencias(filas))

        threading.Thread(target=leer, daemon=True).start()

    def _completar_ventana_equivalencias(self, filas, error=None):
        v = getattr(self, "_ventana_equivalencias", None)
        if v is None:
            return
        try:
            if error:
                v.error_de_carga(error)
            else:
                v.completar(filas)
        except tk.TclError:
            pass

    def _abrir_ventana_equivalencias(self, filas, ruta_tarifa, ruta_cat, cargando=False):
        from app.ui.ventana_equivalencias import VentanaEquivalencias

        def al_cerrar(cambios):
            self._ventana_equivalencias = None
            if not cambios:
                self.log_consola("  ✔ Equivalencias revisadas, sin cambios.", "OK")
                self._eq_barra_terminar()
                return
            self._eq_barra_rotular("Guardando las equivalencias en el catálogo y en Catálogo Asignaciones…")

            def guardar():
                try:
                    self._guardar_equivalencias_tarifa(ruta_cat, cambios)
                finally:
                    self._eq_barra_terminar()
            threading.Thread(target=guardar, daemon=True).start()

        self._eq_barra_rotular("Revisa las equivalencias en su ventana…")
        self._ventana_equivalencias = VentanaEquivalencias(self, filas, ruta_tarifa=ruta_tarifa, al_cerrar=al_cerrar,
                                                           cargando=cargando)
        self._eq_enganchar_consola()

    def _eq_enganchar_consola(self):
        """(v10.4.82, caso real: CADELSA, 21 dic 2026: la ventana quedó detrás de la Consola maximizada y la Consola
        «no avanzaba») Mientras la ventana de equivalencias está abierta, al activar o restaurar la Consola la ventana
        vuelve delante. Se engancha una sola vez."""
        if getattr(self, "_eq_consola_enganchada", False):
            return
        self._eq_consola_enganchada = True
        try:
            for evento in ("<FocusIn>", "<Map>", "<Button-1>"):
                self.bind(evento, self._eq_traer_delante, add="+")
        except (tk.TclError, AttributeError):    # sin ventana (pruebas con object.__new__)
            self._eq_consola_enganchada = False

    def _eq_traer_delante(self, _evento=None):
        v = getattr(self, "_ventana_equivalencias", None)
        if v is None:
            return
        try:
            if v.winfo_exists():
                self.after_idle(v.traer_delante)
        except tk.TclError:
            pass

    def _guardar_equivalencias_tarifa(self, ruta_cat, cambios):
        """(En un hilo) Escribe las equivalencias cambiadas en el catálogo y las fija en Catálogo Asignaciones. Si la
        web no se alcanza, quedan pendientes y se envían antes de la próxima sincronización."""
        from app.comun import catalogo_local, equivalencias_tarifa as EQ, equivalencias_web as EW
        log = self.log_consola
        recursos = os.path.dirname(ruta_cat)
        with self._lock_cache_web():          # que la sincronización de un envío no las pise mientras tanto
            while True:
                try:
                    with self._catalogo_lock:
                        escritas, no_estan = catalogo_local.escribir_campos(
                            ruta_cat, {d: {"conversion": EW.para_excel(v)} for d, v in cambios.items()})
                    break
                except PermissionError:
                    otra = self._ejecutar_en_hilo_principal_y_esperar(lambda: messagebox.askretrycancel(
                        "Equivalencias DALI → SAP",
                        "catalogo-dali-completo.xlsx está abierto en Excel y no se pueden guardar las "
                        f"{len(cambios)} equivalencia(s).\n\nCiérralo y pulsa «Reintentar».", icon="warning"))
                    if not otra:
                        log(f"  ⚠ Equivalencias: no se han guardado {len(cambios)} cambio(s) (catálogo abierto en "
                            "Excel).", "WARN")
                        return
                except Exception as e:  # noqa: BLE001
                    log(f"  ✘ Equivalencias: no se han podido guardar en el catálogo ({e}).", "ERROR")
                    return
            for d in no_estan:
                cambios.pop(d, None)
            log(f"  ✔ Equivalencias: {escritas} guardada(s) en catalogo-dali-completo.xlsx.", "OK")
            for d, v in sorted(cambios.items()):
                log(f"      DALI {str(d).zfill(6)} → {EQ.mostrar(v) or '(vacía)'}", "INFO")
            EQ.anotar_pendientes(recursos, cambios)
            self._enviar_equivalencias_pendientes(recursos)

    # ── (v10.4.58, petición de Víctor: «controlar mejor la barra para que cubra todo el proceso nuevo») ───────────
    def _eq_barra_empezar(self, texto):
        """La barra sigue en marcha desde que la tarifa queda lista hasta que se cierran (y guardan) las
        equivalencias; su «completado» llega al final."""
        if getattr(self, "_eq_barra_activa", False):
            self._eq_barra_rotular(texto)
            return
        self._eq_barra_activa = True
        ocupar = getattr(self, "_barra_ocupar", None)
        if ocupar:
            ocupar(texto)

    def _eq_barra_rotular(self, texto):
        barra = getattr(self, "_barra", None)
        if barra is not None and hasattr(barra, "rotular"):
            try:
                self.after(0, lambda: barra.rotular(texto))
            except Exception:  # noqa: BLE001 — sin ventana (pruebas)
                pass

    def _eq_barra_terminar(self):
        if not getattr(self, "_eq_barra_activa", False):
            return
        self._eq_barra_activa = False
        barra = getattr(self, "_barra", None)
        if barra is None or not hasattr(barra, "liberar"):
            return

        def fin():
            barra.completado("TARIFA preparada para crear el Registro Info")
            barra.liberar()
        try:
            self.after(0, fin)
        except Exception:  # noqa: BLE001
            pass
