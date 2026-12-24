# -*- coding: utf-8 -*-
"""
accion_rinfo_expres.py — Acción 7, «RINFO exprés» (petición de Víctor, 1 dic 2026): un RINFO con solo uno o varios
materiales de un proveedor, para cargar una oferta puntual o corregir un precio mal cargado.

Une la ventana (app/ui/ventana_rinfo_expres.py), la lógica (app/comun/rinfo_expres.py) y el archivo
(app/rinfo/generador_expres.py). Si no hay Purchasing con esos materiales, se avisa como al crear un RINFO y se
ofrece descargarlo de SAP o crearlo desde cero (decisión 5): «desde cero» prepara una TARIFA mínima con los datos del
catálogo y pasa por el RINFO de siempre (CreadorRINFO), con las fechas, los hoteles y el teléfono de la ventana.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as _dt
import os
import tempfile
import threading
from tkinter import messagebox

from app.comun import rinfo_expres as RX
from app.comun.datos_tarifa import CENTROS_TARIFA
from app.comun.tarifa_core import FOLDER_RECURSOS, FOLDER_TARIFAS


class AccionRinfoExpres:

    def _rinfo_expres(self):
        """Botón 7."""
        carpeta = self._carpeta_proyecto.get().strip()
        if not carpeta or not os.path.isdir(os.path.join(carpeta, FOLDER_TARIFAS)):
            messagebox.showwarning("Sin proyecto", "Seleccione primero la carpeta del Proyecto (con TARIFAS).")
            return
        from app.ui.ventana_rinfo_expres import VentanaRinfoExpres
        self._rx_carpeta = carpeta          # la búsqueda va en un hilo: sin leer variables de Tk desde él
        self.log_consola("Acción 7 — RINFO exprés: escribe los códigos SAP en la ventana.", "INFO")
        VentanaRinfoExpres(self, buscar=self._rx_buscar, generar=self._rx_generar, descargar=self._rx_descargar,
                           telefono=self._rx_telefono_de, reactivar=self._rx_reactivar)

    # ── Buscar (en un hilo, lo llama la ventana) ──────────────────────────────────────────────────────────────
    def _rx_buscar(self, codigos):
        carpeta = self._rx_carpeta
        self._rx_cero = None
        tarifas = os.path.join(carpeta, FOLDER_TARIFAS)
        loc = RX.localizar(tarifas, codigos)
        datos = {"purchasing": loc["purchasing"], "proveedor": loc["proveedor"], "nombre": loc["nombre"],
                 "otro_proveedor": loc["otro_proveedor"], "sin_registro": loc["sin_registro"],
                 "fuera": loc["fuera"], "detalle": {}, "con_escalas": [], "de_baja": [], "avisos_purchasing": []}
        if loc["purchasing"]:
            self._rx_ultimo_purchasing = loc["purchasing"][0]     # (v10.4.60) su fecha, en la guía de reactivar
            det = RX.leer_detalle(loc["purchasing"][0], list(loc["encontrados"]))
            datos["con_escalas"] = [m for m, d in det.items() if d["escalas"]]
            # (v10.4.48) Dados de baja en todos sus hoteles: también los que tienen el Registro Info entero marcado
            # (H1 AJ), que leer_detalle no devuelve; con su número de Registro Info y los hoteles bloqueados.
            try:
                datos["bajas"] = RX.leer_bajas(loc["purchasing"][0], list(loc["encontrados"]))
            except Exception:  # noqa: BLE001 — sin el detalle, el aviso de siempre
                datos["bajas"] = {}
            datos["de_baja"] = [m for m in loc["encontrados"]
                                if m in datos["bajas"] or (m in det and not det[m]["escalas"] and not det[m]["centros"])]
            datos["detalle"] = {m: d for m, d in det.items() if not d["escalas"] and d["centros"]}
            datos["avisos_purchasing"] = self._rx_avisos_purchasing(tarifas, loc)
        if not datos["detalle"] and loc["sin_registro"]:
            datos.update(self._rx_datos_desde_cero(carpeta, loc["sin_registro"]))
        elif datos["detalle"] and loc["sin_registro"]:
            datos.update(self._rx_datos_sustituir(carpeta, datos, loc["sin_registro"]))
        return datos

    def _rx_datos_sustituir(self, carpeta, datos, nuevos):
        """(v10.4.46, petición de Víctor, 4 dic 2026: «2 nuevos y 2 a retirar, se sustituyen entre sí») Con materiales
        con Registro Info y otros sin él: lo que hace falta para «Sustituir materiales» en un solo RINFO, o el motivo
        por el que no se puede. Los que entran se dan de alta como desde cero (datos del catálogo)."""
        from app.rinfo.comun_rinfo import UMBRAL_SIMILITUD, _similitud
        cero = self._rx_datos_desde_cero(carpeta, nuevos)
        if not cero.get("cero"):
            return {"sustituir": None, "motivo_sin_sustituir": cero.get("motivo_sin_cero", "")}
        prov_dali = cero["cero"].get("proveedor_dali") or ""
        nombre_sap = datos.get("nombre") or ""
        if _similitud(prov_dali.strip().upper(), nombre_sap.strip().upper()) < UMBRAL_SIMILITUD:
            return {"sustituir": None, "motivo_sin_sustituir": (
                f"Los que entran tienen en el catálogo otro proveedor («{prov_dali}») que el del Purchasing "
                f"(«{nombre_sap}»): para sustituirlos tienen que ser del mismo proveedor.")}
        telefono = next((i.get("telefono") for i in datos["detalle"].values() if i.get("telefono")), "") \
            or cero["cero"].get("telefono", "")
        return {"sustituir": {"salen": datos["detalle"], "entran": cero["cero"]["detalle"], "telefono": telefono,
                              "proveedor_dali": prov_dali}, "motivo_sin_sustituir": ""}

    def _rx_avisos_purchasing(self, tarifas, loc):
        from app.comun import comprobar_purchasing as CP
        try:
            posteriores = CP.rinfo_posteriores(tarifas, loc["purchasing"][0], loc["proveedor"], loc["nombre"])
        except Exception:  # noqa: BLE001
            return []
        if not posteriores:
            return []
        nombre, fecha = posteriores[0]
        return [f"Hay un RINFO de este proveedor guardado después que el Purchasing: «{nombre}», "
                f"{fecha:%d/%m/%Y %H:%M}. Si ya lo importaste en SAP, este Purchasing no lo refleja: descárgalo de "
                "nuevo antes de seguir (si no, SAP puede contestar «Ya existe el registro Info de compras…»)."]

    def _rx_datos_desde_cero(self, carpeta, codigos):
        """Para el aviso «sin Purchasing»: el proveedor (del catálogo y de Proveedores.xlsx) y lo que hace falta para
        «Crear desde cero», o el motivo por el que no se puede."""
        from app.comun import catalogo_local
        from app.rinfo.comun_rinfo import ARCHIVO_PROV, ARCHIVO_TEMPLATE, UMBRAL_SIMILITUD, _similitud
        salida = {"cero": None, "motivo_sin_cero": ""}
        ruta_cat = catalogo_local.ruta_catalogo(carpeta)
        try:
            encontrados, faltan = RX.datos_desde_catalogo(catalogo_local.leer_catalogo(ruta_cat), codigos)
        except Exception as e:  # noqa: BLE001
            salida["motivo_sin_cero"] = f"No se ha podido leer el catálogo ({e})."
            return salida
        if faltan:
            salida["motivo_sin_cero"] = (
                f"Para crearlo desde cero, el código SAP tiene que estar asignado a su artículo DALI en el catálogo: "
                f"{', '.join(faltan)} no lo está. Asígnalo con la Acción 5 (o en Catálogo Asignaciones) y vuelve a "
                "buscar: del artículo salen el IGIC, el grupo de compras, la descripción y la unidad que pide SAP.")
            return salida
        proveedores = {i["proveedor"] for i in encontrados.values() if i["proveedor"]}
        if len(proveedores) > 1:
            salida["motivo_sin_cero"] = ("Para crearlo desde cero, todos los materiales tienen que ser del mismo "
                                         f"proveedor en el catálogo (hay {len(proveedores)}).")
            return salida
        # (v10.4.66, caso real 10101644, 16 dic 2026: «no me deja avanzar desde cero») Si el artículo no tiene
        # Proveedor Asignado en DALI, se sigue igual: el proveedor SAP se elige en la ventana por su código.
        prov_dali = proveedores.pop() if proveedores else ""
        salida["nombre"] = prov_dali
        recursos = os.path.join(carpeta, FOLDER_RECURSOS)
        if not os.path.isfile(os.path.join(recursos, ARCHIVO_TEMPLATE)):
            salida["motivo_sin_cero"] = (f"Para crearlo desde cero hace falta «{ARCHIVO_TEMPLATE}» en RECURSOS (el "
                                         "Purchasing original de SAP, como en «Crear / Actualizar Registro Info SAP»).")
            return salida
        # (1 dic 2026, petición de Víctor) El proveedor SAP se ve y se elige en la ventana (si hay varios parecidos o
        # ninguno, a mano) y el teléfono sale de su última TARIFA en TARIFAS.
        ruta_prov = os.path.join(recursos, ARCHIVO_PROV)
        filas_prov = []
        if os.path.isfile(ruta_prov):
            import openpyxl
            try:
                wb = openpyxl.load_workbook(ruta_prov, read_only=True, data_only=True)
                try:
                    filas_prov = [(f[0], f[1] if len(f) > 1 else "") for f in wb.active.iter_rows(values_only=True)
                                  if f and f[0]]
                finally:
                    wb.close()
            except Exception:  # noqa: BLE001
                filas_prov = []
        cand = (RX.candidatos_proveedor(filas_prov, prov_dali, _similitud, UMBRAL_SIMILITUD) if prov_dali
                else {"lista": [], "elegido": None})      # sin proveedor en DALI no hay con qué comparar
        elegido = cand["lista"][cand["elegido"]] if cand["elegido"] is not None else None
        nombre_sap, codigo_sap = (elegido[1], elegido[2]) if elegido else (prov_dali, "")
        telefono = ""
        ultima = RX.ultima_tarifa_de(os.path.join(carpeta, FOLDER_TARIFAS), prov_dali) if prov_dali else None
        if ultima:
            from app.comun import datos_tarifa as DT
            try:
                telefono = DT.leer_datos_tarifa(ultima).get("telefono") or ""
            except Exception:  # noqa: BLE001
                telefono = ""
        detalle = {cod: {"texto": i["texto"], "um": i["um"], "precio_ref": i["precio_ref"], "centros": [],
                         "periodos": {}, "dali": i["dali"], "cod_prov": i["cod_prov"]}
                   for cod, i in encontrados.items()}
        salida["cero"] = self._rx_cero = {"detalle": detalle, "nombre": nombre_sap, "proveedor": codigo_sap,
                          "proveedor_dali": prov_dali, "telefono": telefono,
                          "telefono_de": os.path.basename(ultima) if telefono else "",
                          "candidatos_proveedor": cand["lista"], "proveedor_elegido": cand["elegido"],
                          # (2 dic 2026, petición de Víctor) para elegirlo por su código SAP en la ventana
                          "proveedores_sap": [(str(n).strip(), RX._txt(c)) for n, c in filas_prov]}
        return salida

    def _rx_telefono_de(self, nombre_sap, codigo_sap):
        """(2 dic 2026, petición de Víctor) El teléfono del proveedor SAP elegido desde cero: (teléfono, de dónde).
        1) si es el proveedor de DALI, el de su última TARIFA (el que ya se proponía); 2) el de la hoja 1 (AD) del
        Purchasing más reciente de TARIFAS con ese código de proveedor; 3) el de la última TARIFA con su nombre.
        ("", "") si no hay. Se llama en un hilo."""
        from app.rinfo.comun_rinfo import UMBRAL_SIMILITUD, _similitud
        tarifas = os.path.join(self._rx_carpeta, FOLDER_TARIFAS)
        cero = getattr(self, "_rx_cero", None) or {}
        dali = cero.get("proveedor_dali") or ""
        if dali and cero.get("telefono") and _similitud(str(nombre_sap or "").strip().upper(),
                                                         dali.strip().upper()) >= UMBRAL_SIMILITUD:
            return cero["telefono"], cero.get("telefono_de") or ""
        if codigo_sap:
            for ruta, nombre, _f in RX.purchasings_de(tarifas):
                try:
                    tel = RX.telefono_en_purchasing(ruta, codigo_sap)
                except Exception:  # noqa: BLE001
                    tel = ""
                if tel:
                    return tel, nombre
        ultima = RX.ultima_tarifa_de(tarifas, nombre_sap)
        if ultima:
            from app.comun import datos_tarifa as DT
            try:
                tel = DT.leer_datos_tarifa(ultima).get("telefono") or ""
            except Exception:  # noqa: BLE001
                tel = ""
            if tel:
                return tel, os.path.basename(ultima)
        return "", ""

    def _rx_reactivar(self, parent, bajas, proveedor):
        """(v10.4.48) La guía de SAP para quitar la marca de borrado (la del RINFO completo), con los Registros Info."""
        from app.rinfo.ventanas_rinfo import VentanaMaterialesParaReactivar
        self.log_consola("RINFO exprés: cómo quitar la marca de borrado en SAP de "
                         + ", ".join(f"{m} (Registro Info {b['registro'] or '?'})" for m, b in bajas.items()) + ".",
                         "INFO")
        return VentanaMaterialesParaReactivar(parent, {m: b["registro"] for m, b in bajas.items()},
                                              {m: b["texto"] for m, b in bajas.items()},
                                              {m: b["centros"] for m, b in bajas.items()}, proveedor=proveedor,
                                              purchasing=getattr(self, "_rx_ultimo_purchasing", None))

    def _rx_descargar(self, nombre_proveedor):
        from app.rinfo.ventanas_rinfo import VentanaInstruccionesSAP
        self.log_consola("RINFO exprés: cómo descargar el Purchasing de SAP.", "INFO")
        VentanaInstruccionesSAP(self, nombre_proveedor or "")

    # ── Generar ───────────────────────────────────────────────────────────────────────────────────────────────
    def _rx_generar(self, peticion):
        if peticion["modo"] == "sustituir":
            self._rx_generar_sustituir(peticion)
            return
        if peticion["modo"] == "cero":
            self._rx_generar_desde_cero(peticion)
            return
        self._barra.indeterminate("Generando el RINFO exprés...")
        threading.Thread(target=lambda: self._rx_generar_existente(peticion), daemon=True,
                         name="RinfoExpres").start()

    def _rx_generar_existente(self, peticion):
        from app.rinfo import generador_expres as GX
        datos = peticion["datos"]
        tarifas = os.path.join(self._rx_carpeta, FOLDER_TARIFAS)
        ruta_pur, nombre_pur, _f = datos["purchasing"]
        nombre = RX.nombre_archivo(tarifas, datos.get("nombre") or datos.get("proveedor"), _dt.date.today())
        destino = os.path.join(tarifas, nombre)
        self.consola.separador("RINFO EXPRÉS")
        self.log_consola(f"Purchasing: {nombre_pur} · proveedor {datos.get('nombre', '')} "
                         f"[{datos.get('proveedor', '')}]", "INFO")
        try:
            r = GX.generar(ruta_pur, destino, peticion["materiales"],
                           log=lambda m, n="INFO": self.log_consola(m, n))
        except Exception as e:  # noqa: BLE001
            self.log_consola(f"No se ha podido generar el RINFO exprés: {e}", "ERROR")
            self.after(0, lambda: self._barra.reset("Error en el RINFO exprés"))
            self.after(0, lambda err=str(e): messagebox.showerror("RINFO exprés", f"No se ha podido generar:\n\n{err}"))
            return
        sigla = {c: s for s, c, _n in CENTROS_TARIFA}
        for (mat, centro), tramos in sorted(r["plan"].items()):
            partes = [f"{RX.fmt_fecha(a)}–{RX.fmt_fecha(b) if b < RX.SIN_FIN else '…'} {RX.fmt_precio(p)} €"
                      + {"nuevo": " (nuevo)", "reanuda": " (vuelve)", "recortado": " (recortado)"}.get(t, "")
                      for a, b, p, t in tramos["resultado"] if t != "igual"]
            if tramos.get("baja"):
                partes.append("🗑 marcado para borrado en SAP" + (" (también en la hoja 1: todos sus hoteles)"
                                                                  if mat in r.get("bajas_h1", ()) else ""))
            self.log_consola(f"  {mat} {sigla.get(centro, centro)}: " + " · ".join(partes), "OK")
        for aviso in r["avisos"]:
            self.log_consola(f"  ⚠ {aviso}", "WARN")
        s = r["resumen"]
        self.log_consola(f"✔ Generado: {nombre} — {s['materiales']} material(es), {s['hoteles']} hotel(es), "
                         f"{s['nuevas']} periodo(s) nuevo(s), {s['cambiadas']} recortado(s), "
                         f"{s['quitadas']} sustituido(s)" + (f", {s['bajas']} material(es) y hotel(es) marcados para "
                                                              f"borrado" if s.get("bajas") else "")
                         + ". Revísalo e impórtalo en SAP.", "OK")
        vuelven = {mat for (mat, _c), t in r["plan"].items() if any(x[3] == "reanuda" for x in t["resultado"])}
        self._rx_precio_al_catalogo(peticion, nombre_sap=datos.get("nombre"), vuelven=vuelven)
        self.consola.separador("FIN RINFO EXPRÉS")
        self.after(0, lambda: self._barra.completado("RINFO exprés generado"))

    def _rx_generar_desde_cero(self, peticion):
        """Sin Purchasing: una TARIFA mínima con los datos del catálogo y el RINFO de siempre (CreadorRINFO)."""
        import tkinter as tk
        from app.rinfo.creador_rinfo import CreadorRINFO
        datos = peticion["datos"]
        tarifas = os.path.join(self._rx_carpeta, FOLDER_TARIFAS)
        mats = peticion["materiales"]
        primero = next(iter(mats.values()))
        ini, fin = primero["inicio"], primero["fin"]
        centros = []
        for cfg in mats.values():
            for c in cfg["precios"]:
                if c not in centros:
                    centros.append(c)
        centros.sort(key=lambda c: RX.ORDEN_CENTRO.get(c, 99))
        nombres = {c: n for _s, c, n in CENTROS_TARIFA}
        filas = []
        for mat, cfg in mats.items():
            d = datos["detalle"][mat]
            precio = next(iter(cfg["precios"].values()))
            filas.append((mat, d.get("dali"), d.get("cod_prov"), d.get("texto"), d.get("um"), precio))
        if peticion.get("proveedor_sap"):          # el elegido en la ventana
            datos = dict(datos)
            datos["nombre"], datos["proveedor"] = peticion["proveedor_sap"]
        # (2 dic 2026, caso real: se eligió otro proveedor y el archivo salió con el nombre del propuesto) El nombre
        # del archivo y de la TARIFA mínima, el del proveedor SAP elegido en la ventana.
        nombre_prov = datos.get("nombre") or datos.get("proveedor_dali")
        # El precio del catálogo es el del proveedor asignado en DALI: solo se cambia si el elegido es ese mismo
        from app.rinfo.comun_rinfo import UMBRAL_SIMILITUD, _similitud
        dali = datos.get("proveedor_dali") or ""
        mismo_que_catalogo = bool(dali) and _similitud(str(nombre_prov or "").strip().upper(),
                                                       dali.strip().upper()) >= UMBRAL_SIMILITUD
        limpio = RX.nombre_archivo("", nombre_prov, _dt.date.today(), existe=lambda _r: False)[len("RINFO "):]
        ruta_mini = os.path.join(tempfile.mkdtemp(prefix="rinfo_expres_"), limpio)
        RX.escribir_mini_tarifa(ruta_mini, nombre_prov, filas, ini, fin)
        self.consola.separador("RINFO EXPRÉS (desde cero)")
        self.log_consola(f"Registro Info nuevo para {len(filas)} material(es) de {datos.get('nombre')} "
                         f"[{datos.get('proveedor') or 'sin código SAP'}], del {RX.fmt_fecha(ini)} al "
                         f"{RX.fmt_fecha(fin)}, hoteles {', '.join(c for c in centros)}.", "INFO")
        if not datos.get("proveedor"):
            self.log_consola("  ⚠ El proveedor no está en Proveedores.xlsx: el RINFO sale sin su código SAP "
                             "(revísalo antes de importarlo).", "WARN")
        oculta = tk.Toplevel(self)      # CreadorRINFO cierra su ventana al acabar: una oculta, no la principal
        oculta.withdraw()
        CreadorRINFO(oculta, ruta_mini, os.path.basename(ruta_mini), datos.get("nombre"), datos.get("proveedor"),
                     tarifas, app_root=self, telefono_proveedor=peticion.get("telefono") or None,
                     fecha_inicio=ini.strftime("%d.%m.%Y"), fecha_fin=fin.strftime("%d.%m.%Y"),
                     centros_activos=[(c, nombres.get(c, c)) for c in centros],
                     al_terminar=lambda _ruta: self._rx_precio_al_catalogo(
                         peticion, proveedor_dali=dali if mismo_que_catalogo else None,
                         nombre_sap=datos.get("nombre")))

    def _rx_generar_sustituir(self, peticion):
        """(v10.4.46) Un solo RINFO: el RINFO completo (GeneradorDesdeExistente) con una copia del Purchasing que solo
        tiene los que salen (baja sin preguntar desde la fecha del cambio en los hoteles marcados) y una TARIFA mínima
        con los que entran (alta con su precio desde esa fecha). El precio del catálogo: los que salen a 0 y los que
        entran con el suyo, como en el exprés."""
        from app.rinfo.generador_existente import GeneradorDesdeExistente
        datos = peticion["datos"]
        sus = datos["sustituir"]
        tarifas = os.path.join(self._rx_carpeta, FOLDER_TARIFAS)
        ini, fin, centros = peticion["inicio"], peticion["fin"], peticion["centros"]
        nombres = {c: n for _s, c, n in CENTROS_TARIFA}
        ruta_pur, nombre_pur, _f = datos["purchasing"]
        filas = []
        for mat, precio in peticion["precios"].items():
            d = sus["entran"][mat]
            filas.append((mat, d.get("dali"), d.get("cod_prov"), d.get("texto"), d.get("um"), precio))
        nombre_mini = RX.nombre_mini_sustitucion(tarifas, datos.get("nombre") or datos.get("proveedor"),
                                                 _dt.date.today())
        ruta_mini = os.path.join(tempfile.mkdtemp(prefix="rinfo_sustituir_"), nombre_mini)
        RX.escribir_mini_tarifa(ruta_mini, datos.get("nombre"), filas, ini, fin)
        salen = sorted(sus["salen"])
        self.consola.separador("RINFO EXPRÉS — SUSTITUIR MATERIALES")
        self.log_consola(f"Proveedor {datos.get('nombre', '')} [{datos.get('proveedor', '')}] · Purchasing "
                         f"{nombre_pur}. Desde el {RX.fmt_fecha(ini)}, en {', '.join(centros)}:", "INFO")
        self.log_consola(f"  Salen (baja): {', '.join(salen)}", "INFO")
        self.log_consola("  Entran: " + ", ".join(f"{m} a {RX.fmt_precio(p)} €" for m, p in peticion["precios"].items())
                         + f", hasta el {RX.fmt_fecha(fin)}", "INFO")
        materiales_cat = {m: {"precios": {c: 0 for c in centros}, "cero": RX.CERO_BORRAR, "baja_desde": ini} for m in salen}
        materiales_cat.update({m: {"precios": {c: p for c in centros}, "precio": p, "cero": None, "inicio": ini, "fin": fin}
                               for m, p in peticion["precios"].items()})
        GeneradorDesdeExistente(
            self, ruta_mini, nombre_mini, datos.get("nombre"), datos.get("proveedor"),
            {"ruta": ruta_pur, "archivo": nombre_pur}, tarifas, app_root=self,
            telefono_proveedor=peticion.get("telefono") or None,
            fecha_inicio=ini.strftime("%d.%m.%Y"), fecha_fin=fin.strftime("%d.%m.%Y"),
            centros_activos=[(c, nombres.get(c, c)) for c in centros],
            materiales_purchasing=salen, bajas_decididas=salen,
            al_terminar=lambda _ruta: self._rx_precio_al_catalogo(
                {"tipo": "nuevo", "materiales": materiales_cat}, nombre_sap=datos.get("nombre")))

    # ── Precio al catálogo y a Catálogo Asignaciones (2 dic 2026, petición y decisión de Víctor) ───────────────
    def _rx_precio_al_catalogo(self, peticion, nombre_sap=None, proveedor_dali=None, vuelven=()):
        """El precio general pasa al catálogo y a la web, solo en los artículos DALI de ese código SAP cuyo Proveedor
        Asignado es el del exprés. Se llama desde un hilo.

        (24 dic 2026, decisión de Víctor) Va con sus fechas (app/comun/precios_periodo.py): al Excel, solo si vale hoy.
        La «Oferta puntual», y un precio tras el que en SAP vuelve el anterior (`vuelven`), van solo a la web, que lo
        enseña en sus fechas y después vuelve al de antes; una oferta de solo algunos hoteles no se manda."""
        from app.comun import catalogo_local
        from app.comun import precios_periodo as PP
        from app.rinfo.comun_rinfo import UMBRAL_SIMILITUD, _similitud
        hoy = _dt.date.today()
        tipo = peticion.get("tipo")
        excel, solo_web, fechas = {}, {}, {}
        for mat, cfg in peticion["materiales"].items():
            baja = cfg.get("cero") == RX.CERO_BORRAR
            r = PP.rango((cfg.get("baja_desde") or hoy, PP.SIN_FIN) if baja else (cfg.get("inicio"), cfg.get("fin")))
            oferta = not baja and (tipo not in RX.TIPOS_PRECIO_CATALOGO or mat in vuelven)
            if oferta and not self._rx_todos_los_hoteles(peticion, mat, cfg):
                self.log_consola(f"  {mat}: precio de solo algunos hoteles durante unas fechas: el del catálogo y el de "
                                 "Catálogo Asignaciones no cambian.", "INFO")
                continue
            fechas[mat] = (r, "oferta" if oferta else "tarifa")
            (excel if not oferta and PP.vale_hoy(r, hoy) else solo_web)[mat] = cfg
        if not fechas:
            return
        ruta = catalogo_local.localizar_catalogo(self._rx_carpeta)
        if not ruta:
            self.log_consola("  ⚠ No está RECURSOS/catalogo-dali-completo.xlsx: el precio no se ha pasado al catálogo "
                             "ni a Catálogo Asignaciones.", "WARN")
            return

        def _norm(v):
            return str(v or "").strip().upper()

        if proveedor_dali:
            def mismo(prov):
                return _norm(prov) == _norm(proveedor_dali)
        else:
            def mismo(prov):
                return bool(prov) and _similitud(_norm(prov), _norm(nombre_sap)) >= UMBRAL_SIMILITUD

        self._catalogo_lock.acquire()
        try:
            catalogo, casados = catalogo_local.leer_catalogo(ruta), []
            cambios, omitidos = RX.precios_para_catalogo(catalogo, excel, "nuevo", mismo, casados)
            omitidos += RX.precios_para_catalogo(catalogo, solo_web, "nuevo", mismo, casados)[1]
            for mat, dali, motivo in omitidos:
                self.log_consola(f"  ⚠ {mat}" + (f" (DALI {dali})" if dali else "") + f" {motivo}: su precio en el "
                                 "catálogo no cambia.", "WARN")
            if not cambios and excel and not omitidos:
                self.log_consola("  Catálogo: ya tenía esos precios.", "INFO")
            con_fechas = [(mat, dali, prov, precio) for mat, dali, prov, precio in casados if fechas[mat][0]]
            if not cambios and not con_fechas:
                return
            try:
                if cambios:
                    catalogo_local.escribir_campos(ruta, {(int(d) if d.isdigit() else d): {"precio": c["precio"]}
                                                          for d, c in cambios.items()})
            except PermissionError:
                self.log_consola("  ⚠ catalogo-dali-completo.xlsx está abierto en Excel: el precio no se ha pasado al "
                                 "catálogo ni a Catálogo Asignaciones. Ciérralo y vuelve a generar el exprés.", "WARN")
                return
        finally:
            self._catalogo_lock.release()
        for dali, c in cambios.items():
            antes = RX.fmt_precio(c["antes"]) + " €" if c["antes"] is not None else "sin precio"
            self.log_consola(f"  └ Catálogo: DALI {dali} (SAP {c['sap']}) {antes} → {RX.fmt_precio(c['precio'])} €",
                             "OK")
        for mat, dali, _prov, precio in con_fechas:
            if mat in solo_web:
                r, clase = fechas[mat]
                self.log_consola(f"  └ Catálogo Asignaciones: DALI {dali} (SAP {mat}) {RX.fmt_precio(precio)} € "
                                 f"{PP.texto_fechas(r)}" + ("; después vuelve el precio anterior." if clase == "oferta"
                                                            else "."), "OK")
        PP.anotar_pendientes(os.path.dirname(ruta), [PP.fila(dali, prov, precio, *fechas[mat], archivo="RINFO exprés")
                                                     for mat, dali, prov, precio in con_fechas])
        self._publicar_catalogo_web("RINFO exprés (Acción 7)")

    @staticmethod
    def _rx_todos_los_hoteles(peticion, mat, cfg):
        """True si el precio es el mismo en todos los hoteles donde está el material: el catálogo enseña uno solo."""
        info = ((peticion.get("datos") or {}).get("detalle") or {}).get(mat) or {}
        precios = cfg.get("precios") or {}
        return len(set(precios.values())) <= 1 and set(info.get("centros") or ()) <= set(precios)
