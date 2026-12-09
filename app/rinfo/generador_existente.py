# -*- coding: utf-8 -*-
"""
generador_existente.py
GeneradorDesdeExistente: genera el RINFO a partir de un «Purchasing Info Records» existente
(el orquestador _ejecutar() y sus pasos 1–12; ver HISTORIAL_REORGANIZACION_RINFO.md).

Separado de crear_registro_info.py en la etapa 4 (nov 2026) sin cambiar el código.
(v10.4.72) Repartido por temas, también sin cambiar el código: la clase hereda los pasos de
generador_hoja1.py, generador_hoja2.py, generador_hoja3.py, generador_heredados_h3.py y generador_bajas.py;
aquí quedan el orquestador _ejecutar(), la lectura del Purchasing y la tarifa, la preparación del archivo y el
resumen final. Un paso nuevo va al módulo de su hoja.
Central Compras Princess Canarias · La idea y el desarrollo de la aplicación son de
Víctor Alejandro Martín Andrade (VAMA).
"""

import os
import re
import shutil
import datetime as _dt_mod
import openpyxl
from tkinter import messagebox
from app.comun import datos_tarifa as DT
from app.comun.catalogo_local import abrir_como_listado
from app.comun.sap_helpers import normalizar_codigo_sap
from app.rinfo.comun_rinfo import (
    _ocultar_sin_tocar_la_consola,
    HOJA_TARIFA,
    AVISO_SIN_UNIDAD,
    _CENTROS_LIST,
    _localizar_ruta_listado_dali,
    _localizar_ruta_productos,
    _materiales_sin_unidad,
    _log,
    _parchear_column_dimension,
    _postprocesar_para_sap,
    _restaurar_column_dimension,
    _safe_after,
)
from app.rinfo.ventanas_rinfo import VentanaConfirmacionGenerado, VentanaMaterialesParaReactivar
from app.rinfo.generador_hoja1 import GeneradorHoja1
from app.rinfo.generador_hoja2 import GeneradorHoja2
from app.rinfo.generador_hoja3 import GeneradorHoja3
from app.rinfo.generador_heredados_h3 import (  # noqa: F401  (_EstadoIndicesH3: reexportado)
    GeneradorHeredadosH3,
    _EstadoIndicesH3,
)
from app.rinfo.generador_bajas import GeneradorBajas


class GeneradorDesdeExistente(GeneradorHoja1, GeneradorHoja2, GeneradorHoja3, GeneradorHeredadosH3, GeneradorBajas):
    """
    Genera un nuevo archivo XLSX basado en un Purchasing Info Records existente,
    añadiendo al final solo los materiales de la tarifa que no están en el
    Purchasing (cruce col A tarifa vs col E Purchasing).

    Los materiales nuevos reciben exactamente el mismo relleno de columnas
    que en la creación desde cero (CreadorRINFO).
    """

    HOJA_PRINCIPAL = "Info general p.reg.info"
    HOJA_2         = "Datos org.compr.p.reg.info"
    HOJA_3         = "Det.precios p.registros info"

    # ── Columnas de valor fijo obligatorio SAP en Hoja 2 ──────────────────────
    #   ÚNICO punto de la clase donde se definen estos literales. Cualquier
    #   cambio de valor por defecto se hace aquí y en ningún otro sitio;
    #   _escribir_fijas_h2_fila() y _normalizar_obligatorios_fila_h2() son los
    #   dos únicos métodos autorizados a escribir estas columnas.
    #
    #   Se aplican tanto a filas realmente nuevas (forzadas, ver
    #   _escribir_fijas_h2_fila) como al saneado de filas heredadas que
    #   llegaron incompletas desde el Purchasing original (solo si vienen
    #   vacías, ver _normalizar_obligatorios_fila_h2).
    COLUMNAS_FIJAS_H2 = {
        2:  "0",              # B  Tipo registro
        3:  "Normal",         # C  Desc. categoría
        4:  "IC00",           # D  Org. compras
        13: 1.0,               # M  Cant. pedido estándar
        14: 1,                  # N  Plazo entrega días
        19: "X",                 # S  Verif. factura EM
        23: 0.0,                  # W  Cant. pedido máxima
        24: 0.0,                   # X  Cant. mínima pedido
        30: 0.0,                    # AD Tolerancia exceso %
        31: 0.0,                     # AE Tolerancia faltas %
        32: "1",                      # AF Control fecha precio
        36: "01.01.1900",              # AJ Inic.val.tipo impos.
    }
    # AF (32) no aplica a filas marcadas para borrado.
    COLUMNAS_FIJAS_H2_EXCLUIR_BORRADO = {32}

    # Columnas que SOLO se fuerzan al crear una fila realmente nueva.
    # Nunca deben tocarse al normalizar una heredada: forzar AO en una
    # fila que ya existía la marcaría incorrectamente como "Nueva" ante SAP.
    #
    # AUDITORÍA 2026-08 (manual SAP "Crear Registros Info", punto 3.1.2):
    # se eliminó la escritura de AK (37, "Entrega ilimitada permitida") en
    # Hoja2. El manual detalla explícitamente todas las columnas fijas de
    # la segunda pestaña (A, B, C, D/E, F/G, H/I, J/K, L, M, N, S, W/X,
    # AD/AE, AF, AH, AJ, AO) y AK no figura entre ellas. Se retira por no
    # estar respaldada por el manual; si en el futuro se confirma con SAP/
    # central que es necesaria, reintroducir aquí con la referencia exacta
    # del punto del manual que la ampare.
    COLUMNAS_FIJAS_H2_SOLO_NUEVA = {
        41: "X",   # AO Nueva
    }

    def __init__(self, parent_ventana, ruta_tarifa: str, nombre_archivo: str,
                 nombre_sap: str, codigo_sap: str,
                 purchasing: dict, carpeta_tarifas: str, app_root=None,
                 telefono_proveedor=None, fecha_inicio=None, fecha_fin=None,
                 centros_activos=None, materiales_purchasing=None,
                 bajas_decididas=None, al_terminar=None):
        # (v10.4.46, «Sustituir materiales» del RINFO exprés) materiales_purchasing: solo
        # esos materiales del Purchasing entran en el RINFO (los demás se quitan de la
        # copia); bajas_decididas: los que se dan de baja sin preguntar (ventana «sin
        # tarifa»); al_terminar(ruta): se llama con el RINFO ya guardado.
        self._materiales_purchasing = set(materiales_purchasing) if materiales_purchasing else None
        self._bajas_decididas     = set(bajas_decididas) if bajas_decididas is not None else None
        self._al_terminar         = al_terminar
        self._parent              = parent_ventana
        self._ruta_tarifa         = ruta_tarifa
        self._nombre_archivo      = nombre_archivo
        self._nombre_sap          = nombre_sap
        self._codigo_sap          = codigo_sap
        self._purchasing          = purchasing
        self._carpeta_tarifas     = carpeta_tarifas
        self._app_root            = app_root
        self._telefono_proveedor  = telefono_proveedor
        self._fecha_inicio        = fecha_inicio or "01.01.2025"
        self._fecha_fin           = fecha_fin    or "31.12.2030"
        self._centros_activos     = centros_activos or list(_CENTROS_LIST)

        import threading
        threading.Thread(target=self._ejecutar, daemon=True).start()

    # ── Barra de progreso ─────────────────────────────────────────────────────
    def _barra(self, modo: str, texto: str = "", v: int = 0, total: int = 100):
        app = self._app_root
        if app is None or not hasattr(app, "_barra"):
            app = self._parent
            for _ in range(8):
                if hasattr(app, "_barra"):
                    break
                app = getattr(app, "master", None) or getattr(app, "_parent", None)
                if app is None:
                    return
        if not hasattr(app, "_barra"):
            return
        barra = app._barra
        try:
            if modo == "indeterminate":
                app.after(0, lambda t=texto: barra.indeterminate(t))
            elif modo == "set":
                app.after(0, lambda: barra.set(v, total, texto))
            elif modo == "completado":
                app.after(0, lambda t=texto: barra.completado(t))
            elif modo == "reset":
                app.after(0, lambda t=texto: barra.reset(t))
        except Exception:  # noqa: BLE001 — la barra solo informa; con la ventana cerrada no hay barra
            pass

    # ── UTILIDADES COMPARTIDAS ────────────────────────────────────────────────

    def _cargar_listado_dali(self):
        """
        Localiza y carga el LISTADO CODIGOS DALI - SAP.xlsx.
        Devuelve un dict {clave_SAP: (desc_sap, unidad, grp_prod, desc_grp,
                                      ind_imp, grp_comp, desc_grp_comp)}
        o {} si no se encuentra o hay error.

        Mapeo de columnas (actualizado 2026-08: tras insertar las 3
        columnas nuevas F, K, L en LISTADO CODIGOS DALI-SAP, lo que había
        se desplazó: antigua F/G/H/I -> G/H/I/J, antigua J/K -> M/N):
            E (desc SAP), G (unidad), H (grp productos), I (desc grp),
            J (indicador impuestos / IGIC), M (grupo compras),
            N (desc grupo compras)

        FALLBACK A Productos.xlsx (añadido 2026-09-18, caso real registro
        5300002798): el LISTADO se construye cruzando cada código DALI con
        su código SAP -- si un material SAP nunca se vinculó a un código
        DALI (típicamente: material descatalogado y sustituido por otro,
        o duplicado que quedó huérfano), el LISTADO no tiene ninguna fila
        para él, y toda sincronización de UM que dependa de este
        diccionario (ver _sincronizar_um_hoja1/_sincronizar_um_hoja3) se
        salta silenciosamente por "sin match" -- dejando una UM obsoleta
        que SAP rechaza igualmente al procesar el registro, incluso si es
        una baja ("Por favor, adecúe la UM-base y el factor de
        conversión"). Tras cargar el LISTADO, se completa con
        Productos.xlsx (maestro de materiales SAP/MM03, indexado por
        código SAP, sin necesitar ningún cruce DALI) para cualquier
        código SAP que no haya aparecido en el LISTADO. Solo se puede
        rellenar así desc_sap/unidad/grp_prod/desc_grp: ind_imp (IGIC) y
        grupo de compras dependen de la SUBFAMILIA del lado DALI (tablas
        TABLA_IGIC_GRUPO_COMPRAS/TABLA_SUBFAMILIA_GRUPO_COMPRAS en
        tarifa_app.py), que no existe para un material sin código DALI
        -- esos dos campos quedan vacíos igual que antes del fallback.
        El LISTADO manda siempre que tenga la entrada; Productos.xlsx
        solo rellena los huecos que el LISTADO deja vacíos.
        """
        ruta = _localizar_ruta_listado_dali(
            self._carpeta_tarifas, getattr(self, "_carpeta_proyecto", None), self._parent)
        if ruta is None:
            _log(self._parent,
                 "catalogo-dali-completo.xlsx no encontrado — "
                 "columnas de cruce quedarán vacías.", "WARN")
            return {}

        diccionario = {}
        try:
            wb_l = abrir_como_listado(ruta)   # catálogo con forma de LISTADO (v10.2.50)
            ws_l = wb_l.active
            for row in ws_l.iter_rows(min_row=8, values_only=True):
                if not row or len(row) < 4 or row[3] is None:
                    continue
                raw = row[3]
                if isinstance(raw, float):
                    raw = int(raw)
                clave = str(raw).strip()
                if not clave:
                    continue
                desc_sap   = str(row[4]).strip()  if len(row) > 4  and row[4]  is not None else ""
                unidad     = str(row[6]).strip()  if len(row) > 6  and row[6]  is not None else ""
                grp_prod   = str(row[7]).strip()  if len(row) > 7  and row[7]  is not None else ""
                desc_grp   = str(row[8]).strip()  if len(row) > 8  and row[8]  is not None else ""
                ind_imp    = str(row[9]).strip()  if len(row) > 9  and row[9]  is not None else ""
                grp_comp   = str(row[12]).strip() if len(row) > 12 and row[12] is not None else ""
                desc_grp_c = str(row[13]).strip() if len(row) > 13 and row[13] is not None else ""
                diccionario[clave] = (desc_sap, unidad, grp_prod, desc_grp,
                                      ind_imp, grp_comp, desc_grp_c)
            wb_l.close()
            _log(self._parent,
                 f"Catálogo DALI-SAP cargado: {len(diccionario)} entradas.", "INFO")
        except Exception as e:
            _log(self._parent, f"Error al leer el catálogo: {e}", "ERROR")
            return diccionario

        # ── Fallback a Productos.xlsx para materiales sin cruce DALI ──────
        ruta_prod = _localizar_ruta_productos(
            self._carpeta_tarifas, getattr(self, "_carpeta_proyecto", None), self._parent)
        if ruta_prod is None:
            _log(self._parent,
                 "Productos.xlsx no encontrado — materiales sin cruce DALI "
                 "no tendrán respaldo (UM podría quedar sin sincronizar).", "WARN")
            return diccionario

        n_respaldo = 0
        try:
            from app.comun import lector_excel   # (v10.4.66) python-calamine, unas 9 veces más rápido
            for row in lector_excel.filas(ruta_prod, min_row=2):
                if not row or len(row) < 2 or row[1] is None:
                    continue
                raw = row[1]
                if isinstance(raw, float):
                    raw = int(raw)
                clave = str(raw).strip()
                if not clave or clave in diccionario:
                    continue   # el LISTADO ya tiene esta clave: no se toca
                desc_sap = str(row[2]).strip() if len(row) > 2 and row[2] is not None else ""
                grp_prod = str(row[5]).strip() if len(row) > 5 and row[5] is not None else ""
                unidad   = str(row[8]).strip() if len(row) > 8 and row[8] is not None else ""
                desc_grp = str(row[6]).strip() if len(row) > 6 and row[6] is not None else ""
                if not unidad:
                    continue   # Productos.xlsx tampoco tiene UM: no hay nada útil que aportar
                diccionario[clave] = (desc_sap, unidad, grp_prod, desc_grp, "", "", "")
                n_respaldo += 1
            if n_respaldo:
                _log(self._parent,
                     f"Productos.xlsx — {n_respaldo} material(es) sin cruce DALI "
                     f"completados como respaldo (desc./UM/grupo; sin IGIC ni "
                     f"grupo de compras, que dependen del cruce DALI).", "OK")
        except Exception as e:
            _log(self._parent,
                 f"Error al leer Productos.xlsx (respaldo omitido): {e}", "WARN")

        return diccionario

    def _cargar_precios_tarifa(self):
        """
        Carga el diccionario {clave_SAP: precio} desde col A y col F de la tarifa.
        """
        dic = {}
        try:
            wb_t = openpyxl.load_workbook(
                self._ruta_tarifa, read_only=True, data_only=True)
            hoja_t = (wb_t[HOJA_TARIFA]
                      if HOJA_TARIFA in wb_t.sheetnames
                      else wb_t.active)
            # (22 nov 2026) Con la columna PRECIO NUEVO de la plantilla de revisión de precios (Acción 6), manda
            # el precio del proveedor donde esté relleno (datos_tarifa.precios_tarifa).
            dic, n_nuevos = DT.precios_tarifa(hoja_t)
            wb_t.close()
            _log(self._parent,
                 f"Precios tarifa cargados: {len(dic)} entradas.", "INFO")
            if n_nuevos:
                _log(self._parent,
                     f"  {n_nuevos} de ellos son el PRECIO NUEVO que ha rellenado el proveedor.", "OK")
        except Exception as e:
            _log(self._parent, f"Error al leer precios tarifa: {e}", "WARN")
        return dic

 # ── ORQUESTADOR PRINCIPAL ─────────────────────────────────────────────────

    def _quedarse_con_materiales(self, wb):
        """(v10.4.46, «Sustituir materiales» del RINFO exprés) Con `materiales_purchasing`, quita de la copia las filas
        de los demás materiales (hojas 1-3) y toda la hoja 4 (las escalas van unidas a la numeración de la hoja 3,
        como en el RINFO exprés). El Purchasing original no se toca y sigue siendo la base de la estructura OOXML."""
        materiales = getattr(self, "_materiales_purchasing", None)
        if not materiales:
            return
        from app.comun import rinfo_expres as RX
        from app.rinfo.generador_expres import COL_MAT, _filtrar
        for hoja in (RX.HOJA_1, RX.HOJA_2, RX.HOJA_3, RX.HOJA_4):
            if hoja not in wb.sheetnames:
                continue
            n = _filtrar(wb[hoja], COL_MAT[hoja], materiales, todas=(hoja == RX.HOJA_4))
            _log(self._parent, f"  {hoja}: {n} fila(s) de otros materiales quitadas (solo "
                               f"{', '.join(sorted(materiales))}).", "INFO")

    def _preparar_archivo_destino(self):
        """
        Pasos 1-3 de _ejecutar: construye el nombre del RINFO destino
        (RINFO <nombre_base_tarifa>.xlsx, con la fecha de la tarifa
        sustituida por la de hoy), copia el Purchasing existente a esa
        ruta, lo abre con openpyxl y valida que contiene la hoja
        principal.

        Devuelve (wb, ws, ruta_nuevo, nombre_nuevo) si todo va bien.

        Devuelve None si algo falla — en ese caso, este método ya se ha
        encargado de mostrar el messagebox de error, loguear, resetear la
        barra de progreso y (si aplica) intentar eliminar el fichero a
        medio copiar/abrir. El llamador (_ejecutar) solo necesita
        comprobar "if resultado is None: return".
        """
        # ── 1. Nombre del archivo destino ─────────────────────────────────────
        # Regla idéntica a CreadorRINFO: RINFO <nombre_base_tarifa>.xlsx
        # El nombre base ya contiene la fecha de la tarifa, e.g.:
        #   "PROVEEDOR X [01-01-2025]"  →  "RINFO PROVEEDOR X [01-01-2025].xlsx"
        # El nombre base de la tarifa contiene la fecha de vigencia de la tarifa.
        # Se reemplaza por la fecha del día en que se genera el RINFO.
        nombre_base_tarifa = os.path.splitext(self._nombre_archivo)[0]
        fecha_hoy          = _dt_mod.date.today().strftime("%d-%m-%Y")
        nombre_base  = re.sub(r'\[\d{2}-\d{2}-\d{4}\]', f'[{fecha_hoy}]',
                               nombre_base_tarifa)
        nombre_nuevo = f"RINFO {nombre_base}.xlsx"
        ruta_nuevo   = os.path.join(self._carpeta_tarifas, nombre_nuevo)

        _log(self._parent,
             f"Generando archivo desde Purchasing: {nombre_nuevo}", "INFO")
        self._barra("set", "Preparando archivo base...", 5, 100)

        # ── 2. Copiar el Purchasing existente al destino ──────────────────────
        ruta_purchasing = self._purchasing["ruta"]
        try:
            shutil.copy2(ruta_purchasing, ruta_nuevo)
        except Exception as e:
            self._parent.after(0, lambda err=str(e): messagebox.showerror(
                "Error al copiar archivo base",
                f"No se pudo copiar el Purchasing Info Records:\n\n{err}",
                parent=self._parent))
            _log(self._parent, f"Error al copiar Purchasing: {e}", "ERROR")
            self._barra("reset", "Error al copiar archivo base")
            _safe_after(self._parent, lambda: _ocultar_sin_tocar_la_consola(self._parent))
            return None

        # ── 3. Abrir el archivo copiado ───────────────────────────────────────
        init_original = _parchear_column_dimension()
        try:
            wb = openpyxl.load_workbook(ruta_nuevo)
        except Exception as e:
            _restaurar_column_dimension(init_original)
            self._parent.after(0, lambda err=str(e): messagebox.showerror(
                "Error al abrir archivo base",
                f"No se pudo abrir el Purchasing Info Records copiado:\n\n{err}",
                parent=self._parent))
            _log(self._parent, f"Error al abrir Purchasing copiado: {e}", "ERROR")
            self._barra("reset", "Error al abrir archivo base")
            self._intentar_eliminar(ruta_nuevo)
            _safe_after(self._parent, lambda: _ocultar_sin_tocar_la_consola(self._parent))
            return None
        finally:
            _restaurar_column_dimension(init_original)

        if self.HOJA_PRINCIPAL not in wb.sheetnames:
            self._parent.after(0, lambda: messagebox.showerror(
                "Hoja no encontrada",
                f"La hoja «{self.HOJA_PRINCIPAL}» no existe en el Purchasing base.",
                parent=self._parent))
            _log(self._parent,
                 f"Hoja principal no encontrada en: {self._purchasing['archivo']}",
                 "ERROR")
            self._barra("reset", "Hoja no encontrada en Purchasing")
            wb.close()
            self._intentar_eliminar(ruta_nuevo)
            _safe_after(self._parent, lambda: _ocultar_sin_tocar_la_consola(self._parent))
            return None

        ws = wb[self.HOJA_PRINCIPAL]
        return wb, ws, ruta_nuevo, nombre_nuevo

    def _leer_purchasing_y_tarifa(self, wb, ws, ruta_nuevo):
        """Pasos 4-6 (extraido de _ejecutar): lee los materiales ya
        presentes en Hoja1 col E del Purchasing, limpia el campo NUEVO
        residual en las 3 hojas (Hoja1 AK / Hoja2 AO / Hoja3 Z), lee la
        tarifa nueva (col A/C) y calcula los materiales sin match (a
        insertar). Tambien construye self._fila_h1_por_codigo, usado mas
        adelante en el paso 4c y en el paso 6c.

        Devuelve la tupla (codigos_existentes, codigos_tarifa,
        codigos_tarifa_set, nuevos, ultima_fila_datos, max_id_col_a), o
        None si falla la lectura de la tarifa -- en ese caso ya deja el
        archivo destino limpio y el error mostrado al usuario, igual que
        hacia el bloque inline (mismo contrato que _preparar_archivo_destino).
        """
        # ── 4. Leer materiales ya presentes en col E del Purchasing ───────────
        self._barra("set", "Leyendo materiales del Purchasing...", 20, 100)
        codigos_existentes = set()
        _max_id_col_a      = 0   # máximo ID numérico de col A (Hoja 1) en filas heredadas
        ultima_fila_datos  = 1

        for fila in ws.iter_rows(min_row=2, values_only=False):
            val_e = fila[4].value if len(fila) > 4 else None   # col E = índice 4
            if val_e is not None:
                raw = val_e
                raw = normalizar_codigo_sap(raw)
                codigos_existentes.add(str(raw).strip())
                # Punto C: capturar max correlativo de posición (col A).
                # Col A puede contener:
                #   · Correlativo simple (1, 2, 3, …) — asignado por este código
                #   · Número de registro SAP real (530000xxxx, 10 dígitos) — asignado por SAP
                # Si col A contiene un ID SAP real (> 9999), no es un correlativo
                # de posición y no debe usarse como offset: SAP lo asigna en la
                # carga. En ese caso, el offset se deriva de n_filas_heredadas.
                val_a_scan = fila[0].value
                if val_a_scan is not None:
                    try:
                        _id_num = int(float(str(val_a_scan).strip()))
                        if 0 < _id_num <= 9999:   # solo correlativos de posición
                            if _id_num > _max_id_col_a:
                                _max_id_col_a = _id_num
                    except (ValueError, TypeError):
                        pass
                ultima_fila_datos = fila[4].row

        _log(self._parent,
             f"  Purchasing: {len(codigos_existentes)} material(es) existente(s), "
             f"última fila con datos en col E = {ultima_fila_datos}.",
             "INFO")
        self._audit["n_heredados"]   = len(codigos_existentes)
        self._audit["max_id_col_a"]  = _max_id_col_a
        self._audit["centros_activos"] = list(self._centros_activos)

        # ── Mapa general código → fila Hoja 1 (TODOS los heredados) ───────────
        # Se usa en varios puntos posteriores del flujo (marcado de NUEVO=X
        # ante cambios reales en paso 6c, baja por "sin tarifa", etc.).
        # Solo se guarda la primera fila encontrada para cada código.
        self._fila_h1_por_codigo: dict = {}
        for fila_row in ws.iter_rows(min_row=2):
            val_e = fila_row[4].value if len(fila_row) > 4 else None
            if val_e is None:
                continue
            raw = val_e
            raw = normalizar_codigo_sap(raw)
            clave = str(raw).strip()
            if clave and clave not in self._fila_h1_por_codigo:
                self._fila_h1_por_codigo[clave] = fila_row[4].row

        # ── 4b. Limpiar campo NUEVO en todas las filas heredadas ──────────────
        #
        #  Regla SAP PIR: NUEVO = "X" SOLO en registros que se crean por primera
        #  vez. Las filas que ya existen en SAP (las que vienen del Purchasing
        #  descargado) no deben llevar NUEVO = "X"; si lo tuvieran (valor residual
        #  de la exportación SAP), SAP produciría el error ME807
        #  «Registro info ya existe» o generaría condiciones duplicadas.
        #
        #  Se limpian tres hojas:
        #    · Hoja 1 col AK (37) — «Nueva»
        #    · Hoja 2 col AO (41) — «Nueva»
        #    · Hoja 3 col Z  (26) — «Nueva»
        #
        #  Solo se toca .value = None — el formato de celda no se modifica.
        #  Las filas nuevas que se insertarán en pasos posteriores recibirán
        #  NUEVO = "X" de forma normal.

        n_nuevo_limpiados_h1 = 0
        for fila_row in ws.iter_rows(min_row=2):
            celda_nuevo = fila_row[36] if len(fila_row) > 36 else None  # col AK (índice 36, 0-based)
            if celda_nuevo is not None and celda_nuevo.value == "X":
                celda_nuevo.value = None
                n_nuevo_limpiados_h1 += 1

        n_nuevo_limpiados_h2 = 0
        if self.HOJA_2 in wb.sheetnames:
            for fila_row in wb[self.HOJA_2].iter_rows(min_row=2):
                celda_nuevo = fila_row[40] if len(fila_row) > 40 else None  # col AO (índice 40, 0-based)
                if celda_nuevo is not None and celda_nuevo.value == "X":
                    celda_nuevo.value = None
                    n_nuevo_limpiados_h2 += 1

        n_nuevo_limpiados_h3 = 0
        if self.HOJA_3 in wb.sheetnames:
            for fila_row in wb[self.HOJA_3].iter_rows(min_row=2):
                celda_nuevo = fila_row[25] if len(fila_row) > 25 else None  # col Z (índice 25, 0-based)
                if celda_nuevo is not None and celda_nuevo.value == "X":
                    celda_nuevo.value = None
                    n_nuevo_limpiados_h3 += 1

        _log(self._parent,
             f"  Campo NUEVO limpiado en filas heredadas: "
             f"H1 col AK = {n_nuevo_limpiados_h1} | "
             f"H2 col AO = {n_nuevo_limpiados_h2} | "
             f"H3 col Z  = {n_nuevo_limpiados_h3} "
             f"(las filas nuevas recibirán X en pasos posteriores).", "OK")

        # ── 5. Leer col A y C de la tarifa ────────────────────────────────────
        self._barra("set", "Leyendo materiales de la tarifa...", 35, 100)
        codigos_tarifa = []
        try:
            wb_tarifa = openpyxl.load_workbook(
                self._ruta_tarifa, read_only=True, data_only=True)
            hoja_t = (wb_tarifa[HOJA_TARIFA]
                      if HOJA_TARIFA in wb_tarifa.sheetnames
                      else wb_tarifa.active)
            for fila in hoja_t.iter_rows(min_row=8, min_col=1,
                                          max_col=3, values_only=True):
                cod_sap  = fila[0]
                cod_prov = fila[2]
                if cod_sap is None:
                    continue
                cod_sap = normalizar_codigo_sap(cod_sap)
                cod_sap_str = str(cod_sap).strip()
                if cod_prov is not None:
                    cod_prov = normalizar_codigo_sap(cod_prov)
                    cod_prov_str = str(cod_prov).strip()
                else:
                    cod_prov_str = None
                codigos_tarifa.append((cod_sap_str, cod_prov_str))
            wb_tarifa.close()
        except Exception as e:
            _log(self._parent, f"Error al leer tarifa: {e}", "ERROR")
            wb.close()
            self._intentar_eliminar(ruta_nuevo)
            self._parent.after(0, lambda err=str(e): messagebox.showerror(
                "Error al leer tarifa",
                f"No se pudieron leer los materiales de la tarifa:\n\n{err}",
                parent=self._parent))
            self._barra("reset", "Error al leer tarifa")
            _safe_after(self._parent, lambda: _ocultar_sin_tocar_la_consola(self._parent))
            return None

        # ── 6. Filtrar solo materiales sin match ──────────────────────────────
        self._barra("set", "Cruzando materiales...", 50, 100)
        nuevos = [(c, p) for c, p in codigos_tarifa if c not in codigos_existentes]

        _log(self._parent,
             f"  Tarifa: {len(codigos_tarifa)} material(es) total | "
             f"Con match: {len(codigos_tarifa) - len(nuevos)} | "
             f"Sin match (a insertar): {len(nuevos)}", "INFO")

        # ── 6b. Marcar baja materiales heredados SIN match en tarifa ──────────
        #
        #  Los materiales que existen en el Purchasing (col E Hoja 1) pero NO
        #  tienen correspondencia en la tarifa activa se consideran "sin tarifa".
        #  Para cada uno se consulta la col J (Fin validez, índice 1-based=10)
        #  de la Hoja 3 (Det.precios p.registros info):
        #
        #    · Fecha < hoy  →  se marca automáticamente Hoja1 col AJ (36) = "X"
        #    · Fecha vigente →  se acumula en lista para que el usuario decida
        #                        mediante la ventana VentanaSinTarifa.
        #
        #  Se busca la primera aparición de cada código en la Hoja 3; si un
        #  material no tiene fila en Hoja 3, se omite sin marcar.

        self._barra("set", "Comprobando materiales sin tarifa...", 53, 100)

        # Construir set de códigos SAP de la tarifa para cruce rápido
        codigos_tarifa_set = {c for c, _ in codigos_tarifa}

        return (codigos_existentes, codigos_tarifa, codigos_tarifa_set,
                nuevos, ultima_fila_datos, _max_id_col_a)

    def _ejecutar(self):
        """Orquesta la generación del nuevo archivo en hilo secundario."""

        _log(self._parent,
             f"GeneradorDesdeExistente: teléfono={self._telefono_proveedor!r}  "
             f"inicio={self._fecha_inicio}  fin={self._fecha_fin}  "
             f"centros={[c for c,_ in self._centros_activos]}", "INFO")

        # Diccionario de auditoría — se rellena a lo largo del proceso y se
        # vuelca en el bloque de validación SAP previo al guardado (paso 10d).
        self._audit: dict = {
            "centros_activos":     [],   # lista de (cod, nom)
            "n_heredados":         0,    # materiales preexistentes en Purchasing
            "n_nuevos":            0,    # materiales insertados desde tarifa
            "n_omitidos_dup_h2":   0,    # filas H2 saltadas por duplicado funcional
            "n_omitidos_dup_h3":   0,    # filas H3 saltadas por duplicado funcional
            "n_borrado_h2":        0,    # filas H2 marcadas para borrado (centros inactivos)
            "n_sin_tarifa":        0,    # materiales heredados sin precio en tarifa
            "n_solapamientos":     0,    # períodos cerrados por solapamiento
            "n_gaps":              0,    # pares (clave_pir) con gap de cobertura
            "n_reducciones":       0,    # períodos con reducción de vigencia
            "n_absorbidos":        0,    # períodos heredados absorbidos (validez cero)
            "n_tramos_reconstruidos": 0, # tramos posteriores recreados (heredado engloba nueva)
            "centros_sin_ext":     [],   # centros activos sin ninguna fila nueva (H2 vacía)
            "max_id_col_a":        0,    # mayor ID heredado en col A Hoja 1
            "gaps_detalle":        {},   # clave_pir → gap_dias (máximo)
            "solap_detalle":       {},   # clave_pir → str_cierre
            # ── Resumen NUEVO/cambios reales (regla NUEVO solo si hay cambio) ──
            "materiales_baja":           set(),  # códigos con AJ=X (para borrar)
            "materiales_modificados":    set(),  # códigos heredados con cambio real (precio/fecha)
            "materiales_sin_cambios":    set(),  # códigos heredados sin ningún cambio
        }

        # ── Pasos 1-3: nombre, copia y apertura del archivo destino ──────────
        #    Extraído a _preparar_archivo_destino() — ver ese método para el
        #    detalle línea a línea (idéntico al que había aquí antes).
        _resultado_prep = self._preparar_archivo_destino()
        if _resultado_prep is None:
            return
        wb, ws, ruta_nuevo, nombre_nuevo = _resultado_prep
        self._quedarse_con_materiales(wb)

        # ── Pasos 4-6: leer Purchasing, limpiar NUEVO, leer tarifa ───────────
        #    Extraido a _leer_purchasing_y_tarifa() -- ver ese metodo para el
        #    detalle linea a linea (identico al que habia aqui antes).
        _resultado_lectura = self._leer_purchasing_y_tarifa(wb, ws, ruta_nuevo)
        if _resultado_lectura is None:
            return
        (codigos_existentes, codigos_tarifa, codigos_tarifa_set,
         nuevos, ultima_fila_datos, _max_id_col_a) = _resultado_lectura


        # ── 4c. Limpiar marca AJ=X heredada en materiales que SI continuan ───
        #    Extraido a _limpiar_marca_aj_heredados() -- ver ese metodo para
        #    el detalle linea a linea (identico al que habia aqui antes).
        sin_tarifa = self._limpiar_marca_aj_heredados(
            wb, ws, codigos_existentes, codigos_tarifa_set)

        # ── 6b-bis: Propagar borrado H1 → H2 y H3 ────────────────────────────
        #    Extraido a _propagar_borrado_h1_a_h2_h3() -- ver ese metodo para
        #    el detalle linea a linea (identico al que habia aqui antes).
        self._propagar_borrado_h1_a_h2_h3(wb, ws)


        # ── 7. Cargar diccionarios auxiliares ─────────────────────────────────
        self._barra("indeterminate", "Cargando datos auxiliares...")
        diccionario = self._cargar_listado_dali()
        dic_tarifa  = self._cargar_precios_tarifa()

        # ── 6c. Actualizar fechas (y precio si cambia) en Hoja 3 ──────────────
        #    Extraido a _actualizar_h3_heredados() -- ver ese metodo para el
        #    detalle linea a linea (identico al que habia aqui antes).
        _absorbidas_con_tarifa = self._actualizar_h3_heredados(
            wb, ws, codigos_existentes, codigos_tarifa, dic_tarifa)

        # ── 8. Insertar materiales nuevos al final de Hoja 1 ─────────────────
        self._barra("set", "Insertando nuevos materiales en Hoja 1...", 60, 100)
        primera_fila_nueva = ultima_fila_datos + 1

        # Punto C: si _max_id_col_a == 0 significa que col A contiene IDs SAP
        # reales (no correlativos de posición) o la hoja está vacía.
        # En ese caso los nuevos materiales siempre reciben correlativos 1, 2, 3, …
        # empezando desde 1 (offset = 0), ya que SAP asigna sus propios IDs reales
        # en la carga y los heredados conservan los suyos intactos.
        # Si col A SÍ tenía correlativos (1..N), _max_id_col_a = N y los nuevos
        # continúan desde N+1.
        # En ambos casos col A de los heredados NO se modifica.
        _id_offset_efectivo = _max_id_col_a if _max_id_col_a > 0 else 0
        self._rellenar_h1_nuevas_filas(ws, primera_fila_nueva, nuevos, diccionario,
                                           id_offset=_id_offset_efectivo)

        insertados = len(nuevos)
        self._audit["n_nuevos"] = insertados
        _log(self._parent,
             f"  {insertados} material(es) insertado(s) en Hoja1 "
             f"a partir de fila {primera_fila_nueva}.",
             "OK")
        # (18 nov 2026) Un material nuevo sin unidad de medida lo rechaza SAP: avisarlo antes de cargar
        _sin_um = _materiales_sin_unidad([c for c, _p in nuevos], diccionario)
        self._audit["nuevos_sin_unidad"] = _sin_um
        if _sin_um:
            _log(self._parent, "  " + AVISO_SIN_UNIDAD.format(n=len(_sin_um), lista=", ".join(_sin_um)), "WARN")

        # ── 9. Añadir filas nuevas a Hoja 2 ───────────────────────────────────
        self._barra("set", "Rellenando Hoja 2 (Datos org.compr.)...", 72, 100)
        filas_h2_nuevas = self._rellenar_h2_nuevas_filas(
            wb, nuevos, primera_fila_nueva, diccionario,
            codigos_tarifa_set=codigos_tarifa_set)

        # ── 9b. Recuperar absorbidos con tarifa ───────────────────────────────
        #   Materiales cuya fila en H3 fue eliminada por absorción total pero
        #   que siguen activos en la tarifa nueva necesitan una fila nueva en
        #   H2 y H3. Sin este paso quedan con GAP de cobertura de precio.
        if _absorbidas_con_tarifa:
            filas_recuperadas = self._generar_filas_absorbidas_con_tarifa(
                wb, _absorbidas_con_tarifa, diccionario)
            filas_h2_nuevas = list(filas_h2_nuevas) + filas_recuperadas
            _log(self._parent,
                 f"  Recuperados/generados: {len(filas_recuperadas)} fila(s) de "
                 f"H2/H3 generadas para {len(_absorbidas_con_tarifa)} PIR(s) "
                 f"con tarifa activa (absorbidos totalmente, con solapamiento "
                 f"parcial cuyo período viejo se acortó, o sin ninguna fila "
                 f"previa en Hoja 3).", "OK")

        # ── 10. Añadir filas nuevas a Hoja 3 ──────────────────────────────────
        self._barra("set", "Rellenando Hoja 3 (Det. precios)...", 83, 100)
        primera_fila_nueva_h3 = self._rellenar_h3_nuevas_filas(wb, filas_h2_nuevas, diccionario, dic_tarifa)

        # ── 10a-bis. Avisar de los registros que el Purchasing traía ──────────
        #    marcados para borrado (ver _avisar_materiales_reactivados_bloqueados
        #    para el detalle). Confirmado en real, dos veces, con el caso
        #    MELOCOTON/FRAN Y CHEMI (2026-09-30): ni limpiar la marca y dejar
        #    el número real, ni renumerar como registro Nuevo, consiguen que
        #    SAP acepte la carga -- responde "Ya existe el registro Info de
        #    compras" comparando por proveedor+material+organización de
        #    compras, no por el número que lleve la fila del Excel. Es una
        #    regla de SAP que ninguna carga masiva puede sortear; hace falta
        #    reactivarlo a mano en SAP (transacción "Marcar reg.info de
        #    compra para borrar", desmarcando sus dos casillas). Por eso la
        #    app ya NO intenta renumerar ni marcar Nueva -- solo limpia AJ/AN
        #    (paso 4c) y avisa con claridad de cuáles necesitan esa gestión
        #    manual, para no generar una carga que SAP va a rechazar seguro.
        self._avisar_materiales_reactivados_bloqueados(wb)

        # ── 10a. Ajustar coherencia de fechas en Hoja 3 (heredados repetidos) ─
        #   Garantiza que la col J (Fin validez) de cada tarifa heredada termine
        #   el día anterior al inicio de la siguiente tarifa del mismo mat.+centro.
        #   Las filas marcadas como Nueva (actualización vigente) conservan sus
        #   fechas. También aplica a filas con Indicador borrado (col Y = 'X').
        #   Se pasa primera_fila_nueva_h3 para que el ajuste sepa qué filas
        #   pertenecen al batch actual y nunca las modifique.
        self._barra("set", "Ajustando coherencia de fechas en Hoja 3...", 85, 100)
        _log(self._parent, "Ajustando coherencia fechas col J en Hoja 3 (heredados)...", "INFO")
        self._audit["n_sin_tarifa"] = len(sin_tarifa)
        self._ajustar_fechas_fin_h3(wb, primera_fila_nueva_h3)

        # ── 10b. Escribir teléfono en col AD de TODAS las filas de Hoja 1 ─────
        #   Se aplica tanto a los materiales preexistentes como a los nuevos.
        self._barra("set", "Escribiendo teléfono proveedor (Hoja 1)...", 87, 100)
        _log(self._parent, "Aplicando teléfono proveedor en Hoja 1 (col AD)...", "INFO")
        self._aplicar_telefono_hoja1(ws)

        # ── 10b2. Escribir fechas I/J en TODAS las filas de Hoja 1 ───────────
        #   Se aplica tanto a los materiales preexistentes como a los nuevos.
        #   Garantiza que las filas heredadas del Purchasing quedan con las
        #   fechas de vigencia correctas de esta tarifa.
        _log(self._parent, "Aplicando fechas vigencia en Hoja 1 (cols I/J)...", "INFO")
        self._aplicar_fechas_hoja1(ws)

        # ── 10b3. Sincronizar UM en TODAS las filas de Hoja 1 (cols N/P) ─────
        #   Corrige la Unidad de medida de las filas heredadas si el LISTADO
        #   CODIGOS DALI-SAP (alimentado desde Productos.xlsx/MM03) trae un
        #   valor distinto. NO marca AK: en Hoja 1, AK="X" le indica a SAP
        #   que CREE un registro nuevo, y en una fila heredada la col A ya
        #   contiene el ID real existente — marcarla como Nueva provocaría
        #   el error "Ya existe el registro Info de compras NNNNNNNNNN" y
        #   dejaría la fila sin procesar. SAP recoge el cambio de N/P al
        #   modificar el registro existente, igual que ya hace con teléfono
        #   (10b) y fechas (10b2).
        self._barra("set", "Sincronizando UM en Hoja 1 (cols N/P)...", 88, 100)
        _log(self._parent, "Sincronizando UM en Hoja 1 (cols N/P) frente al catálogo...", "INFO")
        self._sincronizar_um_hoja1(ws, diccionario)

        # ── 10c. Replicar formato de última fila existente a las filas nuevas ──
        #   primera_fila_nueva es la primera fila insertada en este proceso.
        #   El método usará primera_fila_nueva - 1 como referencia de formato,
        #   garantizando que las nuevas filas tienen el mismo estilo visual
        #   (azul claro, bordes, fuentes) que las preexistentes del Purchasing.
        self._barra("set", "Aplicando formato a filas nuevas en Hoja 1...", 90, 100)
        _log(self._parent,
             f"Replicando formato de fila {primera_fila_nueva - 1} "
             f"a filas nuevas ({primera_fila_nueva}+) en Hoja 1...", "INFO")
        self._aplicar_formato_plantilla_hoja1(ws, primera_fila_nueva)

        # ── 10d. Renumeración final col K Hoja3 (norma SAP) ─────────────────
        # DEBE ejecutarse DESPUÉS de todos los ajustes de fechas y eliminaciones
        # por absorción, para que la secuencia 1..N quede sin huecos.
        self._barra("set", "Renumerando col K Hoja3 (ID grupo cond.)...", 90, 100)
        self._renumerar_col_k_h3(wb)

        # ── 10d2. Sincronizar UM en TODAS las filas de Hoja 3 (cols R/S) ─────
        #   Mismo criterio que 10b3 (Hoja 1) e IGIC (Hoja 2): corrige la UM de
        #   las filas heredadas frente al LISTADO CODIGOS DALI-SAP y marca la
        #   fila como Nueva (Z) cuando corresponda.
        self._barra("set", "Sincronizando UM en Hoja 3 (cols R/S)...", 91, 100)
        _log(self._parent, "Sincronizando UM en Hoja 3 (cols R/S) frente al catálogo...", "INFO")
        self._sincronizar_um_hoja3(wb, diccionario)

        # ── 10e. Resumen de validación SAP previo al guardado ────────────────
        self._emitir_resumen_validacion_sap()

        # ── 11. Guardar ───────────────────────────────────────────────────────
        self._barra("set", "Guardando nuevo archivo...", 92, 100)
        try:
            wb.save(ruta_nuevo)
            wb.close()
            self._barra("set", "Adaptando estructura OOXML para SAP...", 95, 100)
            n_sst = _postprocesar_para_sap(ruta_nuevo, self._purchasing["ruta"])
            _log(self._parent,
                 f"Post-procesado SAP OK: sharedStrings ({n_sst} cadena(s)), "
                 f"estructura OOXML restaurada del Purchasing original.", "OK")
        except Exception as e:
            self._parent.after(0, lambda err=str(e): messagebox.showerror(
                "Error al guardar",
                f"No se pudo guardar el archivo:\n\n{nombre_nuevo}\n\n{err}",
                parent=self._parent))
            _log(self._parent, f"Error al guardar: {e}", "ERROR")
            self._barra("reset", "Error al guardar")
            self._intentar_eliminar(ruta_nuevo)
            _safe_after(self._parent, lambda: _ocultar_sin_tocar_la_consola(self._parent))
            return

        _log(self._parent,
             f"Archivo generado: {nombre_nuevo} "
             f"({insertados} material(es) nuevo(s) añadido(s))", "OK")
        self._barra("completado", f"Generado: {insertados} material(es) nuevo(s)")
        if getattr(self, "_al_terminar", None):
            try:
                self._al_terminar(ruta_nuevo)
            except Exception as e:  # noqa: BLE001 — el RINFO ya está guardado: solo se avisa
                _log(self._parent, f"⚠ Después de guardar el RINFO: {e}", "WARN")

        # ── 12. Confirmación final ────────────────────────────────────────────
        nom     = nombre_nuevo
        ruta    = ruta_nuevo
        n_sap   = self._nombre_sap
        c_sap   = self._codigo_sap
        n_exist = len(codigos_existentes)
        n_ins   = insertados

        def _mostrar():
            parent_root = self._parent._root()   # (v10.4.28) siempre la Consola
            VentanaConfirmacionGenerado(parent_root, nom, ruta, n_sap, c_sap,
                                        n_exist, n_ins,
                                        self._purchasing["archivo"])
            _materiales_bloqueados = getattr(
                self, "_materiales_registro_a_renumerar", None)
            if _materiales_bloqueados:
                VentanaMaterialesParaReactivar(
                    parent_root, _materiales_bloqueados,
                    getattr(self, "_materiales_registro_a_renumerar_desc", None),
                    getattr(self, "_materiales_centros_borrado", None),
                    proveedor=(c_sap, n_sap),
                    purchasing=(self._purchasing or {}).get("ruta"))   # (v10.4.60) su fecha

        _safe_after(self._parent, lambda: _ocultar_sin_tocar_la_consola(self._parent))
        _safe_after(self._parent, _mostrar, 80)

    # ── VALIDACIÓN SAP PREVIA AL GUARDADO ────────────────────────────────────

    def _emitir_resumen_validacion_sap(self) -> None:
        """
        Emite un bloque de validación SAP consolidado justo antes del guardado.
        Resume todos los avisos detectados durante el proceso para que el usuario
        pueda corregir manualmente antes de importar en SAP.

        Categorías emitidas:
          📊 RESUMEN NUEVO/BORRAR — registros sin cambios, modificados, nuevos
                               y marcados para borrar.
                               · Modificados  → Z=X en Hoja 3 (condición de
                                 precio/vigencia distinta a la heredada).
                                 Su fila de Hoja 1 NO se marca como Nueva,
                                 porque el material ya existía.
                               · Nuevos       → AK=X en Hoja 1 (y Z=X/AO=X en
                                 H3/H2). Solo materiales sin match en el
                                 Purchasing original.
          ⚠ SOLAPAMIENTOS   — períodos cerrados automáticamente (puede haber filas
                               nuevas pendientes de carga en SAP)
          ⚠ REGISTROS OMIT. — filas saltadas por duplicado funcional
          ⚠ GAPS DE VIGENCIA — días sin cobertura de precio entre períodos
          ⚠ CENTROS SIN EXT. — centros activos sin ninguna fila nueva en H2
        """
        a = self._audit
        _n_gaps_activos = max(0, a["n_gaps"] - a.get("gaps_corregidos", 0))
        hay_avisos = (
            a["n_solapamientos"] > 0 or
            a["n_omitidos_dup_h2"] > 0 or
            a["n_omitidos_dup_h3"] > 0 or
            _n_gaps_activos > 0 or
            a["n_reducciones"] > 0 or
            bool(a["centros_sin_ext"])
        )

        sep = "─" * 60
        _log(self._parent, sep, "INFO")
        _log(self._parent, "RESUMEN VALIDACIÓN SAP — previo al guardado", "INFO")
        _log(self._parent, sep, "INFO")

        # ── 📊 Resumen NUEVO/BORRAR (regla: NUEVO solo ante cambio real) ──────
        n_sin_cambios = len(a.get("materiales_sin_cambios", set()))
        n_modificados = len(a.get("materiales_modificados", set()))
        n_nuevos_resumen = a["n_nuevos"]
        n_borrar      = len(a.get("materiales_baja", set()))
        _log(self._parent,
             f"  📊 Registros sin cambios   : {n_sin_cambios}", "INFO")
        _log(self._parent,
             f"  📊 Registros modificados   : {n_modificados}  (Hoja3: Z=X)", "INFO")
        _log(self._parent,
             f"  📊 Registros nuevos        : {n_nuevos_resumen}  (Hoja1: AK=X)", "INFO")
        _log(self._parent,
             f"  📊 Registros para borrar   : {n_borrar}  (BORRAR=X, NUEVO vacío)", "INFO")

        # Estadísticas base
        _log(self._parent,
             f"  Materiales heredados : {a['n_heredados']}  |  "
             f"Materiales nuevos : {a['n_nuevos']}  |  "
             f"Sin tarifa : {a['n_sin_tarifa']}",
             "INFO")
        _log(self._parent,
             f"  ID col A — max heredado : {a['max_id_col_a'] or '(ninguno numérico)'}  |  "
             f"Nuevos IDs : {a['max_id_col_a']+1}–{a['max_id_col_a']+a['n_nuevos'] if a['n_nuevos'] else '—'}",
             "INFO")

        if not hay_avisos:
            _log(self._parent,
                 "  ✅ Sin incidencias detectadas. El archivo puede importarse en SAP.",
                 "OK")
            _log(self._parent, sep, "INFO")
            return

        # ── ⚠ Solapamientos ──────────────────────────────────────────────────
        if a["n_solapamientos"] > 0:
            detalle = "; ".join(
                f"{k[2]}|{k[3]} → cerrado {v}"
                for k, v in list(a["solap_detalle"].items())[:5]
            )
            sufijo = f"... (+{len(a['solap_detalle'])-5} más)" if len(a["solap_detalle"]) > 5 else ""
            _log(self._parent,
                 f"  ⚠ SOLAPAMIENTOS: {a['n_solapamientos']} período(s) cerrado(s) automáticamente. "
                 f"SAP recibirá la fila nueva en la siguiente importación. "
                 f"Detalle: {detalle}{sufijo}",
                 "WARN")

        # ── ⚠ Registros omitidos por duplicado ───────────────────────────────
        n_dup_total = a["n_omitidos_dup_h2"] + a["n_omitidos_dup_h3"]
        if n_dup_total > 0:
            _log(self._parent,
                 f"  ⚠ REGISTROS OMITIDOS: {n_dup_total} fila(s) saltada(s) por duplicado funcional "
                 f"(H2: {a['n_omitidos_dup_h2']}, H3: {a['n_omitidos_dup_h3']}). "
                 f"Sin impacto en SAP — la combinación PIR ya existe.",
                 "WARN")

        # ── ⚠ Gaps de vigencia ───────────────────────────────────────────────
        if a["n_gaps"] > 0:
            n_corr = a.get("gaps_corregidos", 0)
            n_activos_g = max(0, a["n_gaps"] - n_corr)
            top_gaps = sorted(a["gaps_detalle"].items(), key=lambda x: -x[1])[:3]
            detalle = "; ".join(f"{k[2]}|{k[3]} ({dias}d)" for k, dias in top_gaps)
            if n_activos_g == 0:
                _log(self._parent,
                     f"  ✅ GAPS: {a['n_gaps']} detectado(s) → todos corregidos "
                     f"por ajuste automático de fechas (paso 10a). Sin gaps activos.",
                     "OK")
            else:
                _log(self._parent,
                     f"  ⚠ GAPS VIGENCIA: {n_activos_g} activo(s) "
                     f"({n_corr} corregido(s) automáticamente). "
                     f"Puede causar errores en órdenes de compra SAP. Top: {detalle}",
                     "WARN")

        # ── ⚠ Reducciones de vigencia ────────────────────────────────────────
        if a["n_reducciones"] > 0:
            _log(self._parent,
                 f"  ⚠ REDUCCIONES: {a['n_reducciones']} período(s) con J_nueva < J_anterior. "
                 f"La vigencia del precio se ha acortado respecto al Purchasing original.",
                 "WARN")

        # ── ⚠ Períodos absorbidos ────────────────────────────────────────────
        if a["n_absorbidos"] > 0:
            _log(self._parent,
                 f"  ✅ PERÍODOS ABSORBIDOS: {a['n_absorbidos']} fila(s) heredada(s) "
                 f"eliminadas directamente (nueva tarifa las engloba por completo). "
                 f"Hoja3 queda temporalmente consistente y sin períodos inválidos.",
                 "OK")

        # ── ⚠ Centros sin extensión ──────────────────────────────────────────
        if a["centros_sin_ext"]:
            _log(self._parent,
                 f"  ⚠ CENTROS SIN EXTENSIÓN: {a['centros_sin_ext']} — "
                 f"centros activos que no recibieron ninguna fila nueva en Hoja 2. "
                 f"Verificar si el material tiene cobertura para estos centros.",
                 "WARN")

        # ── ⚠ Materiales nuevos sin unidad de medida (18 nov 2026) ───────────
        _sin_um = a.get("nuevos_sin_unidad") or []
        if _sin_um:
            _log(self._parent,
                 f"  ⚠ SIN UNIDAD DE MEDIDA: {len(_sin_um)} material(es) nuevo(s) — SAP rechazará su registro info: "
                 f"{', '.join(_sin_um)}. Pasa la Acción 2 y vuelve a crear el Registro Info antes de cargarlo.",
                 "WARN")

        n_cat = sum([
            1 if a["n_solapamientos"] > 0 else 0,
            1 if n_dup_total > 0 else 0,
            1 if _n_gaps_activos > 0 else 0,
            1 if a["n_reducciones"] > 0 else 0,
            1 if a["n_absorbidos"] > 0 else 0,
            1 if a["centros_sin_ext"] else 0,
            1 if _sin_um else 0,
        ])
        _log(self._parent,
             f"  ── {n_cat} categoría(s) de aviso. Revisar antes de importar en SAP.",
             "WARN")
        _log(self._parent, sep, "INFO")

    def _intentar_eliminar(self, ruta: str):
        try:
            if os.path.isfile(ruta):
                os.remove(ruta)
        except OSError as exc:
            # (v10.4.74) Antes se callaba y quedaba en TARIFAS un RINFO a medias que parecía bueno.
            _log(self._parent,
                 f"  ⚠  No se pudo borrar el archivo a medias «{os.path.basename(ruta)}» ({exc}): "
                 "bórrelo a mano, no sirve para SAP.", "WARN")
