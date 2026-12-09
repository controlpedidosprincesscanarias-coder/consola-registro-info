# -*- coding: utf-8 -*-
"""
generador_hoja3.py
Hoja 3 («Det.precios p.registros info»): periodos nuevos, unidad de medida, fechas de fin, filas absorbidas y
numeración de la columna K.

Mixin de GeneradorDesdeExistente (app/rinfo/generador_existente.py), separado en la v10.4.72 sin cambiar el
código de ningún método (comprobado con la huella de cada método).

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.
"""

from app.comun.sap_helpers import (
    normalizar_codigo_sap,
    parsear_fecha_celda,
    formatear_fecha_dmy,
)
from app.rinfo.comun_rinfo import (
    _LogAgrupado,
    _eliminar_filas_agrupadas,
    _log,
    aplicar_formato_fila,
)


class GeneradorHoja3:
    """Parte de GeneradorDesdeExistente (v10.4.72): Hoja 3 («Det.precios p.registros info»): periodos nuevos,
    unidad de medida, fechas de fin, filas absorbidas y numeración de la columna K. Métodos copiados tal cual de
    generador_existente.py; se usan siempre como self.metodo()."""

    # ── RELLENO HOJA 3 (nuevas filas) ────────────────────────────────────────

    def _rellenar_h3_nuevas_filas(self, wb, filas_h2_nuevas: list,
                                   diccionario: dict,
                                   dic_tarifa: dict) -> int:
        """
        Añade al final de la Hoja 3 una fila por cada fila nueva de la Hoja 2.
        Devuelve el número de la primera fila nueva insertada (o None si no se
        insertó ninguna), para que el ajuste de coherencia sepa qué filas
        pertenecen al batch actual y no deben ser modificadas.
        """
        if self.HOJA_3 not in wb.sheetnames:
            _log(self._parent,
                 f"Hoja «{self.HOJA_3}» no encontrada — omitida.", "WARN")
            return

        if not filas_h2_nuevas:
            return None

        ws_h3 = wb[self.HOJA_3]

        # ── NORMA SAP — Col K "ID grupo condiciones" en Hoja3 ───────────────
        # SAP EXIGE que la columna K (ID grupo condiciones) contenga SIEMPRE
        # números enteros consecutivos comenzando en 1, sin huecos ni saltos.
        # La secuencia es GLOBAL para todas las filas de la hoja (fila 2 → 1,
        # fila 3 → 2, ...) y aplica POR IGUAL a materiales heredados y nuevos,
        # SIN ninguna distinción entre ellos.
        # Regla confirmada por SAP: 1, 2, 3 ... hasta la última fila con datos.
        # ─────────────────────────────────────────────────────────────────────
        # En este paso se reescriben las filas heredadas (1..N) antes de añadir
        # los nuevos (N+1, N+2...). Al final del proceso completo (después de
        # ajustes de fechas y eliminaciones por absorción) se ejecuta una
        # renumeración final para garantizar que no queden huecos.
        # ─────────────────────────────────────────────────────────────────────
        #
        # Deduplicación funcional H3 — clave completa PIR:
        #   proveedor|org|material|centro|desde|hasta
        # Se puebla primero con las filas heredadas y luego se comprueba en cada
        # fila nueva antes de escribirla. Blinda contra duplicados de cualquier
        # origen: distintas hojas, iteraciones o materiales repetidos en el input.
        _prov_str_h3 = str(self._codigo_sap).strip() if self._codigo_sap else ""
        _ORG_H3      = "IC00"
        _fi_str      = str(self._fecha_inicio).strip() if self._fecha_inicio else ""
        _ff_str      = str(self._fecha_fin).strip()    if self._fecha_fin    else ""
        _escritas_h3: set = set()   # "prov|org|mat|centro|desde|hasta"

        ultima_fila_h3 = 1
        contador_k_heredadas = 0

        for fila_row in ws_h3.iter_rows(min_row=2, min_col=1, max_col=11):
            val_a = fila_row[0].value   # col A
            val_f = fila_row[5].value if len(fila_row) > 5 else None  # col F Material
            if val_a is not None or val_f is not None:
                ultima_fila_h3 = fila_row[0].row
                contador_k_heredadas += 1
                # Reescribir K consecutivo incluyendo filas heredadas
                celda_k = fila_row[10]
                celda_k.value         = str(contador_k_heredadas)  # texto, no entero
                celda_k.data_type     = "s"                        # fuerza t="s" en XML → SAP lo lee como shared string
                celda_k.number_format = "@"                        # triangulito verde SAP
                # Registrar en set funcional para detectar duplicados en filas nuevas
                _val_e_h = fila_row[4].value if len(fila_row) > 4 else None  # E Centro
                _val_f_h = fila_row[5].value if len(fila_row) > 5 else None  # F Material
                _val_i_h = fila_row[8].value if len(fila_row) > 8 else None  # I Inicio
                _val_j_h = fila_row[9].value if len(fila_row) > 9 else None  # J Fin
                if _val_f_h is not None:
                    _rm = _val_f_h
                    _rm = normalizar_codigo_sap(_rm)
                    _clave_her_h3 = (
                        f"{_prov_str_h3}|{_ORG_H3}"
                        f"|{str(_rm).strip()}"
                        f"|{str(_val_e_h).strip() if _val_e_h is not None else ''}"
                        f"|{str(_val_i_h).strip() if _val_i_h is not None else ''}"
                        f"|{str(_val_j_h).strip() if _val_j_h is not None else ''}"
                    )
                    _escritas_h3.add(_clave_her_h3)

        # n_filas_h3_existentes = número de filas heredadas ya renumeradas (1..N)
        n_filas_h3_existentes = contador_k_heredadas

        siguiente_fila_h3 = ultima_fila_h3 + 1
        matches_listado   = 0
        matches_tarifa    = 0
        saltadas_dup_h3   = 0
        idx_escritura_h3  = 0   # filas efectivamente escritas (excluye duplicados)

        for idx_local, (reg_info, tipo_reg, desc_cat, org_comp,
                         centro, material, txt_mat, grp_art) in enumerate(filas_h2_nuevas):

            # Normalizar clave antes del guard para poder construirla
            if material is not None:
                _rm_h3 = material
                _rm_h3 = normalizar_codigo_sap(_rm_h3)
                _clave_mat_h3 = str(_rm_h3).strip()
            else:
                _clave_mat_h3 = ""
            _centro_h3 = str(centro).strip() if centro is not None else ""

            # ── Deduplicación funcional H3 (Punto B) ─────────────────────────
            # Clave: proveedor|org|material|centro|fecha_inicio|fecha_fin
            # Blinda contra duplicados de distintas hojas, iteraciones o
            # materiales repetidos en el input.
            _clave_h3_nueva = (
                f"{_prov_str_h3}|{_ORG_H3}"
                f"|{_clave_mat_h3}|{_centro_h3}"
                f"|{_fi_str}|{_ff_str}"
            )
            if _clave_h3_nueva in _escritas_h3:
                saltadas_dup_h3 += 1
                continue
            _escritas_h3.add(_clave_h3_nueva)

            fila_h3    = siguiente_fila_h3 + idx_escritura_h3
            idx_escritura_h3 += 1
            # ID grupo condiciones (col K): valor provisional que continúa la
            # secuencia tras los heredados. La renumeración final (_renumerar_col_k_h3)
            # ejecutada después de todos los ajustes garantiza la secuencia 1..N sin huecos.
            id_grupo_k = n_filas_h3_existentes + idx_escritura_h3

            # Normalizar clave (ya normalizada arriba; reasignamos para compatibilidad)
            if material is not None:
                raw_m = material
                raw_m = normalizar_codigo_sap(raw_m)
                clave_mat = str(raw_m).strip()
            else:
                clave_mat = ""

            # ── Valores copiados de Hoja2 ──────────────────────────────────────
            ws_h3.cell(row=fila_h3, column=1,  value=reg_info)   # A  Registro info
            ws_h3.cell(row=fila_h3, column=2,  value=tipo_reg)   # B  Tipo registro
            ws_h3.cell(row=fila_h3, column=3,  value=desc_cat)   # C  Desc. categoría
            ws_h3.cell(row=fila_h3, column=4,  value=org_comp)   # D  Org. compras
            ws_h3.cell(row=fila_h3, column=5,  value=centro)     # E  Centro
            ws_h3.cell(row=fila_h3, column=6,  value=material)   # F  Material
            ws_h3.cell(row=fila_h3, column=7,  value=txt_mat)    # G  Texto breve material
            ws_h3.cell(row=fila_h3, column=8,  value=grp_art)    # H  Grupo artículos

            # ── Valores fijos ──────────────────────────────────────────────────
            ws_h3.cell(row=fila_h3, column=9,  value=self._fecha_inicio)     # I  Inicio validez
            ws_h3.cell(row=fila_h3, column=10, value=self._fecha_fin)        # J  Fin validez
            _celda_k = ws_h3.cell(row=fila_h3, column=11)
            _celda_k.value         = str(id_grupo_k)   # texto, no entero
            _celda_k.data_type     = "s"               # fuerza t="s" en XML → SAP lo lee como shared string
            _celda_k.number_format = "@"               # K  ID grupo condiciones (entero consecutivo desde 1)
            ws_h3.cell(row=fila_h3, column=12, value="Condición base")       # L  Orden condiciones
            ws_h3.cell(row=fila_h3, column=13, value="PPR0")                 # M  Tipo condición
            ws_h3.cell(row=fila_h3, column=14, value="Precio bruto predet.") # N  Desc. clase cond.
            ws_h3.cell(row=fila_h3, column=16, value="EUR")                  # P  Unidad importe
            ws_h3.cell(row=fila_h3, column=17, value=1)                     # Q  Determinación precios
            ws_h3.cell(row=fila_h3, column=20, value="C")                    # T  Clase de cálculo
            ws_h3.cell(row=fila_h3, column=21, value="Cantidad")             # U  Desc. clase cálculo
            ws_h3.cell(row=fila_h3, column=22, value=1)                    # V  Numerador conversión
            ws_h3.cell(row=fila_h3, column=23, value=1)                    # W  Denominador conversión
            ws_h3.cell(row=fila_h3, column=24, value="No")                   # X  Escala
            ws_h3.cell(row=fila_h3, column=26, value="X")                    # Z  Nueva

            # ── Cruce LISTADO → R(18) y S(19) UNIDAD SAP ──────────────────────
            datos_listado = diccionario.get(clave_mat)
            if datos_listado:
                _, unidad, _, _, _, _, _ = datos_listado
                if unidad:
                    ws_h3.cell(row=fila_h3, column=18, value=unidad)  # R  Unidad det. precio
                    ws_h3.cell(row=fila_h3, column=19, value=unidad)  # S  Unidad medida base
                    matches_listado += 1

            # ── Cruce tarifa → O(15) PRECIO ────────────────────────────────────
            precio = dic_tarifa.get(clave_mat)
            if precio is not None:
                ws_h3.cell(row=fila_h3, column=15, value=precio)     # O  Cantidad (precio)
                matches_tarifa += 1

            # Copiar formato desde la última fila preexistente de Hoja3.
            # Garantiza que las nuevas filas tienen el mismo estilo visual
            # (fill, border, font) que las filas heredadas del Purchasing,
            # respetando el formato propio de Hoja3 (distinto al de Hoja1/2).
            fila_ref_h3 = max(2, siguiente_fila_h3 - 1)
            aplicar_formato_fila(ws_h3, fila_h3, "Det.precios p.registros info", fila_ref=fila_ref_h3)

        _n_escritas_h3 = idx_escritura_h3
        _log(self._parent,
             f"Hoja3 — {_n_escritas_h3} fila(s) nueva(s) añadida(s)"
             + (f", {saltadas_dup_h3} omitida(s) por duplicado funcional" if saltadas_dup_h3 else "")
             + f", K={n_filas_h3_existentes + 1}–{n_filas_h3_existentes + _n_escritas_h3}"
             f" (consecutivo global desde 1, entero),"
             f" I={self._fecha_inicio} / J={self._fecha_fin},"
             f" {matches_listado} cruces con el catálogo (R/S),"
             f" {matches_tarifa} cruces tarifa (O).", "OK")

        return siguiente_fila_h3

    # ── SINCRONIZACIÓN UM EN TODA HOJA 3 (cols R y S) ──────────────────────────

    def _sincronizar_um_hoja3(self, wb, diccionario: dict) -> None:
        """
        Sincroniza la Unidad de medida (col R «Unidad det. precio» y
        col S «Unidad medida base») en TODA la Hoja 3, incluidas las filas
        HEREDADAS del Purchasing existente.

        Mismo criterio que _sincronizar_um_hoja1 (Hoja 1, cols N/P): hasta
        ahora R/S solo se rellenaban al escribir filas realmente NUEVAS. Con
        este paso se recorren TODAS las filas con material, se compara R y S
        frente a la unidad del LISTADO CODIGOS DALI-SAP y, si difiere, se
        corrige.

        IMPORTANTE — igual que ocurría con AK en Hoja 1, la columna Z (26,
        «Nueva») de Hoja 3 NO es un simple indicador informativo: le dice a
        SAP que la condición de precio de esa fila es NUEVA. En una fila
        heredada, la col A ya contiene el registro info REAL existente en
        SAP (p.ej. 5300001868), con su condición de precio ya creada para
        esa organización/centro.

        MATIZ CONFIRMADO CON LOG REAL (v8.12.0): a diferencia de AK en
        Hoja 1, Z=X por sí solo SÍ es un mecanismo legítimo que SAP acepta
        con normalidad — es como _marcar_modificado() (más abajo) señala
        cambios reales de fecha/precio en filas heredadas cientos de veces
        por carga sin incidencias. El problema aparece SOLO cuando esa
        misma fila, en la misma pasada, tiene TAMBIÉN un cambio de UM
        (R/S): ahí SAP no puede conciliar "modificar in situ" con un
        cambio de unidad base y devuelve "Por favor, adecúe la UM-base y
        el factor de conversión". Esto se confirmó con el material 10103364:
        _marcar_modificado() ya había marcado Z=X en sus 10 filas de Hoja 3
        por un cambio genuino de Fin validez (nada que ver con la UM); al
        llegar aquí y corregir R/S de PI a KG en las mismas filas, dejar Z
        intacto (como hacía la versión anterior de este fix) no bastó: Z
        seguía en "X" desde el paso de fechas y el error persistió.

        Por eso esta sincronización, al corregir R/S en una fila heredada,
        FUERZA Z a vacío en esa fila — sobrescribiendo cualquier "X" que
        _marcar_modificado() haya dejado antes por fecha/precio.

        CORRECCIÓN (2026-10-06, caso real FRAN Y CHEMI / COCOS 10101648):
        este docstring afirmaba que, sin Z, "SAP recoge igualmente el cambio
        de fecha y de UM al modificar el registro existente". Es CIERTO para
        la UM, pero FALSO para fecha y precio: SAP ignora en silencio una
        modificación in situ de validez/precio sin Z=X. COCOS (condición
        antigua en KG, cabecera y LISTADO en PI) quedó sin precio de octubre
        en SAP (seguía 01.11.2025→30.11.2025 @1,20 tras cargar un RINFO con
        01.10→31.10 @1,35), y el único rastro era una línea de resumen.
        Por eso ahora cada fila afectada se registra y se emite un WARN
        agregado explícito: el cambio de fecha/precio de esas filas NO queda
        registrado en SAP y hay que resolverlo a mano.

        Filas ya marcadas con Indicador borrado (Y=25="X") se excluyen
        (revertido 2026-09-22, ver HISTORIAL y _sincronizar_um_hoja1):
        para materiales de baja, no se toca ningún valor heredado --
        solo se marcan para borrado donde corresponda. Cambiar la UM de
        un registro que ya existe en SAP sigue dando el error de UM-base
        aunque se vaya a borrar, salvo que el registro se elimine antes
        en SAP a mano -- no es algo con lo que se pueda contar en cada
        carga, así que la UM heredada se deja tal cual estaba.
        """
        if self.HOJA_3 not in wb.sheetnames:
            return

        ws_h3 = wb[self.HOJA_3]

        COL_F_MATERIAL_H3 = 6    # F  Material (código SAP)
        COL_R_UM_PRECIO    = 18  # R  Unidad det. precio
        COL_S_UM_BASE       = 19  # S  Unidad medida base
        COL_Y_H3_BORRADO    = 25  # Y  Indicador borrado
        COL_Z_H3_NUEVA      = 26  # Z  Nueva

        n_um_actualizados = 0
        n_z_forzados_vacio = 0
        z_perdidos: dict = {}   # {material: [(centro, inicio, fin, precio), ...]}

        for fila_row in ws_h3.iter_rows(min_row=2):
            if len(fila_row) < COL_S_UM_BASE:
                continue

            val_mat = fila_row[COL_F_MATERIAL_H3 - 1].value \
                if len(fila_row) >= COL_F_MATERIAL_H3 else None
            if val_mat is None:
                continue

            fila_num = fila_row[0].row

            # No tocar filas ya marcadas con indicador de borrado --
            # ningún valor heredado se modifica en materiales de baja.
            val_y = fila_row[COL_Y_H3_BORRADO - 1].value \
                if len(fila_row) >= COL_Y_H3_BORRADO else None
            if val_y is not None and str(val_y).strip().upper() == "X":
                continue

            raw_m = val_mat
            raw_m = normalizar_codigo_sap(raw_m)
            clave_mat = str(raw_m).strip()

            datos_listado = diccionario.get(clave_mat)
            if not datos_listado:
                continue   # material sin match en LISTADO: no tocar lo existente

            unidad_correcta = (datos_listado[1] or "").strip() \
                if len(datos_listado) > 1 else ""
            if not unidad_correcta:
                continue   # LISTADO sin UM informada: no borrar lo que ya había

            val_r_actual = fila_row[COL_R_UM_PRECIO - 1].value \
                if len(fila_row) >= COL_R_UM_PRECIO else None
            val_s_actual = fila_row[COL_S_UM_BASE - 1].value \
                if len(fila_row) >= COL_S_UM_BASE else None
            val_r_str = str(val_r_actual).strip() if val_r_actual is not None else ""
            val_s_str = str(val_s_actual).strip() if val_s_actual is not None else ""

            if val_r_str == unidad_correcta and val_s_str == unidad_correcta:
                continue   # sin cambio — nada que sincronizar

            if val_r_str != unidad_correcta:
                ws_h3.cell(row=fila_num, column=COL_R_UM_PRECIO, value=unidad_correcta)
            if val_s_str != unidad_correcta:
                ws_h3.cell(row=fila_num, column=COL_S_UM_BASE, value=unidad_correcta)
            n_um_actualizados += 1

            # Forzar Z a vacío: si _marcar_modificado() ya lo había puesto a
            # "X" por un cambio de fecha/precio en esta misma fila, un
            # cambio de UM simultáneo hace que SAP rechace la carga con
            # "adecúe la UM-base y el factor de conversión". Se prioriza
            # que la carga no reviente sobre conservar el flag informativo.
            val_z_actual = fila_row[COL_Z_H3_NUEVA - 1].value \
                if len(fila_row) >= COL_Z_H3_NUEVA else None
            if val_z_actual is not None and str(val_z_actual).strip().upper() == "X":
                # OJO: ws_h3.cell(..., value=None) NO borra la celda — openpyxl
                # solo escribe si value is not None (ver Worksheet.cell()), así
                # que pasar None se ignora y deja la "X" anterior intacta. Hay
                # que coger la celda y asignar .value = None directamente.
                celda_z = ws_h3.cell(row=fila_num, column=COL_Z_H3_NUEVA)
                celda_z.value = None
                n_z_forzados_vacio += 1
                z_perdidos.setdefault(clave_mat, []).append((
                    fila_row[4].value,       # E centro
                    fila_row[8].value,       # I inicio
                    fila_row[9].value,       # J fin
                    fila_row[14].value))     # O precio
                if hasattr(self, "_audit"):
                    self._audit.get("materiales_modificados", set()).discard(clave_mat)
                _log(self._parent,
                     f"  H3 fila {fila_num} [material {clave_mat}]: UM "
                     f"R={val_r_str!r}/S={val_s_str!r} → {unidad_correcta!r} actualizado "
                     f"— Z forzada a vacío: el cambio de fecha/precio de esta fila "
                     f"NO se registrará en SAP (SAP ignora una modificación de "
                     f"validez/precio sin Z=X; combinada con el cambio de UM, Z=X "
                     f"rompe la carga).",
                     "WARN")
            else:
                _log(self._parent,
                     f"  H3 fila {fila_num} [material {clave_mat}]: UM "
                     f"R={val_r_str!r}/S={val_s_str!r} → {unidad_correcta!r} actualizado "
                     f"(sin tocar Z — SAP la recoge al modificar la condición existente).",
                     "INFO")

        if z_perdidos:
            _detalle_z = "; ".join(
                f"{m} (centro(s) {', '.join(sorted({str(c) for c, *_ in fs}))}; "
                f"{fs[0][1]}→{fs[0][2]} @ {fs[0][3]})"
                for m, fs in sorted(z_perdidos.items())[:15])
            _log(self._parent,
                 f"  ⚠ {len(z_perdidos)} material(es) con el cambio de fecha/PRECIO "
                 f"SIN REGISTRAR en SAP: la unidad de medida de su condición "
                 f"difiere de la del catálogo y, al corregirla en la misma fila, "
                 f"se ha quitado la marca Nueva para que la carga no falle -- SAP "
                 f"ignora una modificación de validez/precio sin esa marca, así "
                 f"que SU PRECIO NUEVO NO ESTARÁ VIGENTE tras cargar este RINFO. "
                 f"Hay que crear a mano esa condición en SAP (o corregir la UM "
                 f"antes): {_detalle_z}"
                 + (" …" if len(z_perdidos) > 15 else ""),
                 "WARN")

        if n_um_actualizados:
            _log(self._parent,
                 f"Hoja3 — UM sincronizada (R/S): {n_um_actualizados} fila(s) "
                 f"actualizada(s)" +
                 (f" ({n_z_forzados_vacio} con Z forzada a vacío por conflicto "
                  f"fecha+UM)." if n_z_forzados_vacio else "."), "OK")
        else:
            _log(self._parent,
                 "Hoja3 — UM (R/S): sin discrepancias frente al LISTADO.", "INFO")

        if hasattr(self, "_audit"):
            self._audit["n_um_h3_actualizados"] = n_um_actualizados
            self._audit["n_um_h3_z_forzados_vacio"] = n_z_forzados_vacio


    def _ajustar_fechas_fin_h3(self, wb, primera_fila_nueva: int | None = None) -> None:
        """
        Ajusta la columna J (Fin validez) de la Hoja 3 (Det.precios p.registros info)
        para materiales heredados repetidos por centro, eliminando solapamientos de fechas.

        Regla:
        - Las filas del batch actual (row >= primera_fila_nueva) NUNCA se modifican,
          aunque sí pueden actuar como referencia de «siguiente inicio» para ajustar
          las filas heredadas que las preceden.
        - Para el resto de registros del mismo material+centro, col J se calcula como
          (Inicio validez de la siguiente tarifa) - 1 día.
        - Si col Y (Indicador borrado) = 'X', también se aplica la misma lógica.
        - El objetivo es que no existan solapamientos de fechas entre tarifas del mismo
          material y centro.

        Parámetros:
            primera_fila_nueva : número de fila (1-based) a partir de la cual las filas
                                 pertenecen al batch actual y no deben modificarse.
                                 Si es None, no se excluye ninguna fila por número.

        Columnas (1-based):
            E=5  Centro
            F=6  Material
            I=9  Inicio de validez
            J=10 Fin validez
            Y=25 Indicador borrado
            Z=26 Nueva
        """
        import datetime as _dt_local

        HOJA_3 = "Det.precios p.registros info"
        if HOJA_3 not in wb.sheetnames:
            return

        ws_h3 = wb[HOJA_3]

        # Antes definida aquí mismo (12 líneas); consolidada en sap_helpers.py
        # junto con las otras 4 copias idénticas del proyecto (ver ese módulo).
        _parse_fecha = parsear_fecha_celda

        # Antes definida aquí mismo; consolidada en sap_helpers.py.
        _date_str = formatear_fecha_dmy

        # ── 1. Leer todas las filas de Hoja 3 relevantes ─────────────────────
        #
        #  PRIORIDAD 2 — Clave SAP PIR completa: (Registro_info, Org_compras, Material, Centro)
        #  columnas (A=1, D=4, E=5, F=6) → índices 0-based (0, 3, 4, 5).
        #
        #  Usar solo (material, centro) mezclaba registros de distintos proveedores
        #  u organizaciones, produciendo ajustes de fecha incorrectos o absorciones
        #  cruzadas entre PIRs independientes.
        filas_info = []
        for fila_row in ws_h3.iter_rows(min_row=2):
            if len(fila_row) < 26:
                continue
            val_a   = fila_row[0].value   # A  Registro info
            val_d   = fila_row[3].value   # D  Org. compras
            val_e   = fila_row[4].value   # E  Centro
            val_f   = fila_row[5].value   # F  Material
            val_i   = fila_row[8].value   # I  Inicio validez
            val_j   = fila_row[9].value   # J  Fin validez
            val_y   = fila_row[24].value  # Y  Indicador borrado
            val_z   = fila_row[25].value  # Z  Nueva
            if val_f is None and val_e is None:
                continue
            raw_m = val_f
            raw_m = normalizar_codigo_sap(raw_m)
            clave_pir = (
                str(val_a).strip() if val_a is not None else "",
                str(val_d).strip() if val_d is not None else "",
                str(raw_m).strip() if raw_m is not None else "",
                str(val_e).strip() if val_e is not None else "",
            )
            filas_info.append({
                "row":         fila_row[0].row,
                "clave_pir":   clave_pir,
                "inicio":      _parse_fecha(val_i),
                "fin":         _parse_fecha(val_j),
                "es_nueva":    (str(val_z).strip().upper() == "X") if val_z is not None else False,
                "ind_borrado": (str(val_y).strip().upper() == "X") if val_y is not None else False,
                "cell_j":      fila_row[9],
            })

        if not filas_info:
            return

        # ── 2. Agrupar por clave PIR completa (reg_info, org, material, centro) ──
        from collections import defaultdict
        grupos = defaultdict(list)
        for fi in filas_info:
            grupos[fi["clave_pir"]].append(fi)

        n_ajustes    = 0
        n_absorbidos = 0
        # Agrupadores de log: condensan las líneas repetitivas (una por
        # centro, hasta 10 por material) en una única línea resumen.
        _agr_omitidas   = _LogAgrupado(self._parent)
        _agr_absorbidos = _LogAgrupado(self._parent)
        _agr_fin_ajustado    = _LogAgrupado(self._parent)
        _agr_periodo_invalido = _LogAgrupado(self._parent)
        _agr_parcial = _LogAgrupado(self._parent)
        # Filas a eliminar (absorción total): se acumulan y se borran al final
        # en orden inverso para no desplazar índices durante la iteración.
        filas_a_eliminar_paso4: list[int] = []

        for clave_pir, registros in grupos.items():
            mat    = clave_pir[2]
            centro = clave_pir[3]
            # Solo procesar grupos con más de un registro, o con indicador borrado
            if len(registros) == 1 and not registros[0]["ind_borrado"]:
                continue

            # Ordenar por fecha de inicio (None al final).
            # En caso de empate, los registros nuevos (Z=X) van primero para
            # evitar que un heredado quede delante de una nueva tarifa con la
            # misma fecha y reciba un cierre anterior a su propio inicio.
            registros_ord = sorted(
                registros,
                key=lambda r: (r["inicio"] is None, r["inicio"], not r["es_nueva"])
            )

            # ── Identificar rangos de los períodos del batch actual (Z=X) ────
            # Distinción crítica entre dos tipos de absorción:
            #   · TOTAL   — nuevo_inicio <= viejo_inicio AND nuevo_fin >= viejo_fin
            #               El nuevo ENGLOBA completamente al heredado → ELIMINAR FILA.
            #   · PARCIAL — el nuevo solapa pero no engloba completamente → AJUSTAR FIN.
            rangos_nuevos = [
                (r["inicio"], r["fin"])
                for r in registros_ord
                if r["es_nueva"] and r["inicio"] is not None
            ]

            def _absorbido_total(reg) -> bool:
                """True si algún rango nuevo engloba COMPLETAMENTE al heredado.
                Condición: nuevo_inicio <= viejo_inicio AND nuevo_fin >= viejo_fin.
                Esto garantiza que el viejo no aporta ningún día de cobertura propio.
                """
                if reg["es_nueva"] or reg["inicio"] is None:
                    return False
                for (i_nueva, j_nueva) in rangos_nuevos:
                    # j_nueva=None significa vigencia abierta (engloba cualquier fin)
                    engloba_inicio = i_nueva <= reg["inicio"]
                    engloba_fin   = (j_nueva is None) or (
                        reg["fin"] is None or j_nueva >= reg["fin"]
                    )
                    if engloba_inicio and engloba_fin:
                        return True
                return False

            def _absorbido_parcial(reg) -> bool:
                """True si el inicio del período heredado cae dentro de algún rango nuevo
                pero NO es absorción total (el heredado tiene días fuera del nuevo rango).
                Solo se usa para el encadenado de J en el paso 3.
                """
                if reg["es_nueva"] or reg["inicio"] is None:
                    return False
                for (i_nueva, j_nueva) in rangos_nuevos:
                    if j_nueva is None:
                        if reg["inicio"] >= i_nueva:
                            return True
                    else:
                        if i_nueva <= reg["inicio"] <= j_nueva:
                            return True
                return False

            # ── 3. Para cada registro (excepto el último), ajustar J ─────────
            for i, reg in enumerate(registros_ord[:-1]):
                siguiente = registros_ord[i + 1]
                inicio_siguiente = siguiente["inicio"]
                if inicio_siguiente is None:
                    continue  # sin inicio en la siguiente, no se puede calcular

                fecha_fin_correcta = inicio_siguiente - _dt_local.timedelta(days=1)

                # REGLA CRÍTICA: las filas del batch actual nunca se modifican.
                # Solo pueden actuar como referencia de «siguiente inicio».
                if primera_fila_nueva is not None and reg["row"] >= primera_fila_nueva:
                    _agr_omitidas.registrar(
                        clave=("omitida_batch", mat, clave_pir[0], clave_pir[1]),
                        fila=reg["row"], centro=centro, nivel="INFO",
                        plantilla=("  H3 [{reg_info}|{org}|material {mat}]: "
                                   "omitida (fila nueva batch actual) — {resumen}."),
                        mat=mat, reg_info=clave_pir[0], org=clave_pir[1])
                    continue

                # GUARD: evitar periodo inválido (Inicio > Fin).
                # Ocurre cuando el registro siguiente tiene la misma fecha de
                # inicio que el actual (ej. heredado y nuevo coinciden en I).
                if reg["inicio"] is not None and fecha_fin_correcta < reg["inicio"]:
                    _agr_periodo_invalido.registrar(
                        clave=("periodo_invalido", mat, reg["inicio"], fecha_fin_correcta),
                        fila=reg["row"], centro=centro, nivel="WARN",
                        plantilla=("  H3 material {mat}: periodo inválido evitado — "
                                   "Inicio {inicio} > Fin calculado {fin_calc}. "
                                   "Filas omitidas — {resumen}."),
                        mat=mat, inicio=reg["inicio"], fin_calc=fecha_fin_correcta)
                    continue

                # Aplicar solo si hay diferencia (evita escrituras innecesarias)
                if reg["fin"] != fecha_fin_correcta:
                    reg["cell_j"].value = _date_str(fecha_fin_correcta)
                    n_ajustes += 1
                    _agr_fin_ajustado.registrar(
                        clave=("fin_ajustado", mat, reg["fin"], fecha_fin_correcta, inicio_siguiente),
                        fila=reg["row"], centro=centro, nivel="INFO",
                        plantilla=("  H3 material {mat}: Fin validez ajustado "
                                   "{fin_ant} → {fin_nuevo} (inicio siguiente tarifa: "
                                   "{inicio_sig}) — {resumen}."),
                        mat=mat, fin_ant=reg["fin"], fin_nuevo=fecha_fin_correcta,
                        inicio_sig=inicio_siguiente)

            # ── 4. Gestionar períodos heredados absorbidos por la nueva tarifa ──
            #
            # El bucle anterior procesa hasta el penúltimo registro. Si el último
            # registro heredado (mayor I) cae dentro del rango de una fila nueva,
            # queda solapado sin que ningún paso lo corrija.
            # También pueden existir períodos intermedios absorbidos si la nueva
            # tarifa arranca antes de lo esperado (ej. I_nueva < I_heredado tardío).
            #
            # CASO A — Absorción TOTAL (nuevo engloba completamente al heredado):
            #   nuevo_inicio <= viejo_inicio AND nuevo_fin >= viejo_fin
            #   → ELIMINAR FILA directamente (se acumula para borrado en orden inverso).
            #   El heredado no aporta ningún día propio; eliminarlo es más limpio,
            #   SAP-correct y evita períodos inválidos (Fin < Inicio) en ME13/MEK3/BW.
            #
            # CASO B — Absorción PARCIAL (solapamiento pero no total):
            #   El heredado tiene días fuera del nuevo rango → AJUSTAR FIN (J = I - 1).
            #   Esta rama ya queda cubierta mayoritariamente por el paso 3 anterior;
            #   aquí se deja como salvaguarda para el último registro del grupo.
            for reg in registros_ord:
                if primera_fila_nueva is not None and reg["row"] >= primera_fila_nueva:
                    continue   # nunca tocar filas del batch actual

                if _absorbido_total(reg):
                    # CASO A — eliminar fila (se acumula, se borra al final en reversa)
                    filas_a_eliminar_paso4.append(reg["row"])
                    n_absorbidos += 1
                    _agr_absorbidos.registrar(
                        clave=("absorbido_total", mat, reg["inicio"], reg["fin"]),
                        fila=reg["row"], centro=centro, nivel="WARN",
                        plantilla=("  H3 material {mat}: período heredado TOTALMENTE "
                                   "ABSORBIDO — I={inicio} J={fin} cubierto por nueva "
                                   "tarifa. Filas marcadas para eliminar — {resumen}."),
                        mat=mat, inicio=reg["inicio"], fin=reg["fin"])

                elif _absorbido_parcial(reg):
                    # CASO B — solapamiento parcial: ajustar fin (salvaguarda)
                    j_ajustada = reg["inicio"] - _dt_local.timedelta(days=1)
                    if reg["fin"] != j_ajustada:
                        reg["cell_j"].value = _date_str(j_ajustada)
                        n_absorbidos += 1
                        _agr_parcial.registrar(
                            clave=("parcial", mat, reg["inicio"], reg["fin"], j_ajustada),
                            fila=reg["row"], centro=centro, nivel="WARN",
                            plantilla=("  H3 material {mat}: período heredado "
                                       "PARCIALMENTE solapado — J ajustada {fin_ant} → "
                                       "{fin_nuevo} (I={inicio} cae dentro del rango "
                                       "nuevo) — {resumen}."),
                            mat=mat, fin_ant=reg["fin"], fin_nuevo=j_ajustada, inicio=reg["inicio"])

        # Volcar el último grupo pendiente de cada agrupador (el bucle anterior
        # solo vuelca al cambiar de material; el último grupo se queda en buffer).
        _agr_omitidas.flush()
        _agr_absorbidos.flush()
        _agr_fin_ajustado.flush()
        _agr_periodo_invalido.flush()
        _agr_parcial.flush()

        # ── 5. Reconstruir tramos posteriores perdidos (heredado engloba nueva) ──
        #
        #  Caso "inverso": un período heredado [I_per, J_per] contiene POR
        #  COMPLETO a un rango de la tarifa nueva [I_nueva, J_nueva], es decir:
        #      I_nueva > I_per   Y   J_nueva < J_per   (ambos límites estrictos)
        #
        #  Ejemplo: heredado 01/01/2025-31/12/2025 a 10€, nueva tarifa
        #  01/04/2025-30/06/2025 a 12€ (promoción temporal). Los pasos 3 y 4
        #  anteriores cierran correctamente el tramo INICIAL del heredado
        #  (J_per = I_nueva - 1 → 01/01-31/03 a 10€) y la fila nueva cubre el
        #  tramo central (01/04-30/06 a 12€), pero el tramo FINAL
        #  (01/07-31/12 a 10€) desaparecía sin generar ninguna fila: se perdía
        #  histórico de precio para SAP (pedidos futuros, BW, auditoría).
        #
        #  Aquí se reconstruye copiando íntegra la fila heredada ORIGINAL
        #  (mismo Registro info / misma PIR, mismo precio) y ajustando solo
        #  las fechas I/J al tramo final. La fila se añade al final de la
        #  hoja — igual que el resto de filas nuevas del batch — y queda
        #  correctamente renumerada por _renumerar_col_k_h3, que se ejecuta
        #  después de este paso.
        filas_tail_a_crear: list[tuple] = []   # (fila_origen, f_inicio, f_fin, clave_pir)
        n_tramos_reconstruidos = 0

        for clave_pir, registros in grupos.items():
            if len(registros) == 1 and not registros[0]["ind_borrado"]:
                continue

            rangos_nuevos_grp = [
                (r["inicio"], r["fin"])
                for r in registros
                if r["es_nueva"] and r["inicio"] is not None
            ]
            if not rangos_nuevos_grp:
                continue

            for reg in registros:
                if reg["es_nueva"]:
                    continue
                if reg["inicio"] is None or reg["fin"] is None:
                    continue   # vigencia abierta o sin fechas: no hay tramo final que reconstruir
                if primera_fila_nueva is not None and reg["row"] >= primera_fila_nueva:
                    continue   # nunca tocar filas del batch actual

                for (i_nueva, j_nueva) in rangos_nuevos_grp:
                    if j_nueva is None:
                        continue   # nueva tarifa con vigencia abierta: no deja tramo posterior
                    if i_nueva > reg["inicio"] and j_nueva < reg["fin"]:
                        f_inicio_tail = j_nueva + _dt_local.timedelta(days=1)
                        f_fin_tail    = reg["fin"]
                        filas_tail_a_crear.append(
                            (reg["row"], f_inicio_tail, f_fin_tail, clave_pir)
                        )
                        n_tramos_reconstruidos += 1
                        break   # un tramo posterior por heredado es suficiente

        if filas_tail_a_crear:
            max_col = ws_h3.max_column
            for (fila_origen, f_inicio_tail, f_fin_tail, clave_pir) in filas_tail_a_crear:
                nueva_fila_num = ws_h3.max_row + 1
                for col_idx in range(1, max_col + 1):
                    ws_h3.cell(row=nueva_fila_num, column=col_idx).value = \
                        ws_h3.cell(row=fila_origen, column=col_idx).value
                ws_h3.cell(row=nueva_fila_num, column=9,  value=_date_str(f_inicio_tail))  # I Inicio validez
                ws_h3.cell(row=nueva_fila_num, column=10, value=_date_str(f_fin_tail))     # J Fin validez
                ws_h3.cell(row=nueva_fila_num, column=26, value="X")                        # Z marca NUEVO
                aplicar_formato_fila(ws_h3, nueva_fila_num, HOJA_3, fila_ref=fila_origen)
                _log(self._parent,
                     f"  H3 fila {nueva_fila_num} "
                     f"[{clave_pir[0]}|{clave_pir[1]}|{clave_pir[2]}|{clave_pir[3]}]: "
                     f"tramo POSTERIOR reconstruido — [{_date_str(f_inicio_tail)}"
                     f"→{_date_str(f_fin_tail)}] (la tarifa nueva quedaba englobada "
                     f"por el heredado; copiado desde fila {fila_origen}, mismo precio "
                     f"y Registro info).", "OK")
            _log(self._parent,
                 f"  H3: {n_tramos_reconstruidos} tramo(s) posterior(es) reconstruido(s) "
                 f"para no perder histórico de precio.", "OK")

        if hasattr(self, "_audit"):
            self._audit["n_tramos_reconstruidos"] = n_tramos_reconstruidos

        # ── Eliminar filas absorbidas totalmente (orden inverso) ─────────────
        # CRÍTICO: borrar en orden descendente para que los índices de fila
        # superiores no se desplacen al borrar las inferiores.
        if filas_a_eliminar_paso4:
            _eliminar_filas_agrupadas(ws_h3, filas_a_eliminar_paso4)
            _log(self._parent,
                 f"  H3: {len(filas_a_eliminar_paso4)} fila(s) absorbidas totalmente "
                 f"ELIMINADAS (filas: {sorted(filas_a_eliminar_paso4)}).", "INFO")

        resumen = (
            f"Hoja3 — coherencia fechas: "
            f"{n_ajustes} ajuste(s) de Fin validez (encadenado)"
        )
        if n_absorbidos:
            resumen += (
                f" | {n_absorbidos} período(s) heredado(s) ABSORBIDO(S) "
                f"({len(filas_a_eliminar_paso4)} fila(s) eliminadas, "
                f"{n_absorbidos - len(filas_a_eliminar_paso4)} fin ajustado)."
            )
        else:
            resumen += " | sin períodos absorbidos."
        if n_tramos_reconstruidos:
            resumen += f" | {n_tramos_reconstruidos} tramo(s) posterior(es) reconstruido(s)."

        _log(self._parent, resumen,
             "OK" if (n_ajustes or n_absorbidos or n_tramos_reconstruidos) else "INFO")
        # Paso 10a resuelve los gaps detectados en paso 6c: reportar al audit
        if hasattr(self, "_audit"):
            self._audit["gaps_corregidos"] = n_ajustes
            self._audit["n_absorbidos"]    = n_absorbidos

    # ── RECUPERACIÓN DE ABSORBIDOS CON TARIFA ────────────────────────────────

    def _generar_filas_absorbidas_con_tarifa(
            self, wb, absorbidas_con_tarifa: dict, diccionario: dict) -> list:
        """
        Para cada clave PIR (reg_info, org, material, centro) absorbida
        totalmente en el paso 6c que además tiene match en la tarifa activa,
        genera una fila nueva en Hoja 2 y devuelve la tupla correspondiente
        para que _rellenar_h3_nuevas_filas la escriba en Hoja 3.

        Sin este paso esos materiales quedan con GAP de cobertura: su período
        heredado fue eliminado pero la fila nueva del período actual no se
        crea porque el material ya existía en combinaciones_existentes de H2.

        Devuelve lista de tuplas con el formato de filas_h2_escritas:
            [(reg_info, tipo_reg, desc_cat, org_comp, centro, material,
              txt_mat, grp_art), ...]
        """
        if self.HOJA_2 not in wb.sheetnames or not absorbidas_con_tarifa:
            return []

        ws_h2 = wb[self.HOJA_2]
        ws_h1 = wb[self.HOJA_PRINCIPAL]

        # Última fila de H2 con dato (para añadir al final)
        ultima_fila_h2 = 1
        for fila_row in ws_h2.iter_rows(min_row=2):
            val_a = fila_row[0].value if len(fila_row) > 0 else None
            val_j = fila_row[9].value if len(fila_row) > 9 else None
            if val_a is not None or val_j is not None:
                ultima_fila_h2 = fila_row[0].row

        # Mapa material → reg_info (col A Hoja 1) — buscamos el reg_info
        # heredado de H1 para usarlo en las filas nuevas de H2/H3.
        reg_info_por_mat = {}
        for fila_row in ws_h1.iter_rows(min_row=2):
            val_e = fila_row[4].value if len(fila_row) > 4 else None
            val_a = fila_row[0].value if len(fila_row) > 0 else None
            if val_e is None:
                continue
            raw = val_e
            raw = normalizar_codigo_sap(raw)
            mat_str = str(raw).strip()
            if mat_str not in reg_info_por_mat:
                reg_info_por_mat[mat_str] = val_a

        centros_activos_set = {cod for cod, _ in self._centros_activos}

        # ── Combinaciones (material, centro) YA existentes en Hoja 2 ────────
        #    Antes, esta función escribía SIEMPRE una fila nueva en Hoja2
        #    para cada material×centro recibido, sin comprobar si ya existía
        #    una. Eso estaba bien para el caso "absorción total genuina" (el
        #    material pierde su período en H3 y necesita uno nuevo), pero
        #    creaba DUPLICADOS reales en Hoja2 para el caso "material con
        #    tarifa que nunca tuvo fila en H3" (ese material YA tenía su fila
        #    H2 correcta desde el Purchasing original — no necesitaba otra).
        #    H2 no lleva fechas/períodos (eso vive solo en H3), así que un
        #    material×centro que ya está en H2 nunca necesita una segunda fila
        #    ahí, se absorba o no su período en H3.
        _combinaciones_h2_existentes: set = set()
        for fila_row in ws_h2.iter_rows(min_row=2):
            val_f = fila_row[5].value if len(fila_row) > 5 else None   # col F – Centro
            val_j = fila_row[9].value if len(fila_row) > 9 else None   # col J – Material
            if val_j is None:
                continue
            _cod_centro_h2 = str(val_f).strip() if val_f is not None else ""
            _clave_mat_h2 = str(normalizar_codigo_sap(val_j)).strip()
            if _clave_mat_h2 and _cod_centro_h2:
                _combinaciones_h2_existentes.add((_clave_mat_h2, _cod_centro_h2))

        filas_recuperadas = []
        idx_escritura = 0

        # Deduplicar por (material, centro) para no generar dos filas del mismo PIR
        _ya_generado: set = set()

        # Acumulador para loguear agrupado por material al final del bucle,
        # en vez de una línea por cada combinación material×centro.
        _log_recuperados_por_mat: dict = {}

        for clave_pir in absorbidas_con_tarifa:
            reg_info_pir = clave_pir[0]
            material_pir = clave_pir[2]
            centro_pir   = clave_pir[3]

            # Solo centros activos
            if centro_pir not in centros_activos_set:
                continue

            dedup_key = (material_pir, centro_pir)
            if dedup_key in _ya_generado:
                continue
            _ya_generado.add(dedup_key)

            # Normalizar material a int si es posible
            try:
                mat_val = int(material_pir)
            except (ValueError, TypeError):
                mat_val = material_pir

            reg_info = reg_info_pir or reg_info_por_mat.get(material_pir, reg_info_pir)

            datos = diccionario.get(material_pir, ("", "", "", "", "", "", ""))
            desc_sap, unidad, grp_prod, desc_grp, ind_imp, grp_comp, desc_grp_c = datos

            # Nombre del centro
            nom_centro = next(
                (nom for cod, nom in self._centros_activos if cod == centro_pir),
                centro_pir
            )

            # ── Escribir fila nueva en Hoja 2 SOLO si no existe ya ───────────
            #    (ver comentario junto a _combinaciones_h2_existentes más arriba)
            _clave_h2_check = (str(material_pir).strip(), centro_pir)
            if _clave_h2_check not in _combinaciones_h2_existentes:
                fila_h2 = ultima_fila_h2 + 1 + idx_escritura
                idx_escritura += 1

                # Columnas específicas de esta fila (dependen del material/centro).
                ws_h2.cell(row=fila_h2, column=1,  value=reg_info)
                ws_h2.cell(row=fila_h2, column=5,  value="OC ISLAS CANANARIAS")
                ws_h2.cell(row=fila_h2, column=6,  value=centro_pir)
                ws_h2.cell(row=fila_h2, column=7,  value=nom_centro)
                ws_h2.cell(row=fila_h2, column=8,  value=grp_comp   or None)
                ws_h2.cell(row=fila_h2, column=9,  value=desc_grp_c or None)
                ws_h2.cell(row=fila_h2, column=10, value=mat_val)
                ws_h2.cell(row=fila_h2, column=11, value=desc_sap   or None)
                ws_h2.cell(row=fila_h2, column=12, value=grp_prod   or None)
                ws_h2.cell(row=fila_h2, column=34, value=ind_imp    or None)

                # Columnas de valor fijo obligatorio SAP — único punto de
                # escritura, ver COLUMNAS_FIJAS_H2.
                self._escribir_fijas_h2_fila(ws_h2, fila_h2)

                # Copiar formato desde última fila preexistente de Hoja 2
                fila_ref_h2 = max(2, ultima_fila_h2)
                aplicar_formato_fila(ws_h2, fila_h2,
                                     "Datos org.compr.p.reg.info", fila_ref=fila_ref_h2)

                _combinaciones_h2_existentes.add(_clave_h2_check)

                # Se agrupa el log por material (ver más abajo, tras el bucle) en
                # vez de loguear una línea por cada combinación material×centro
                # — con 50+ materiales × 10 centros esto podía llegar a cientos
                # de líneas.
                _log_recuperados_por_mat.setdefault(material_pir, []).append(
                    (centro_pir, fila_h2))
            else:
                # Ya existía la fila en Hoja2 (caso normal para "nunca tuvo
                # fila en H3"): no se duplica, solo se deja constancia en el
                # log agrupado de que este material×centro solo necesitó H3.
                _log_recuperados_por_mat.setdefault(material_pir, []).append(
                    (centro_pir, None))

            filas_recuperadas.append((
                reg_info,
                "0",
                "Normal",
                "IC00",
                centro_pir,
                mat_val,
                desc_sap or None,
                grp_prod or None,
            ))

        # ── Log agrupado por material (en vez de material×centro) ─────────
        for _mat_log, _pares in sorted(_log_recuperados_por_mat.items()):
            _centros_str  = ",".join(c for c, _ in _pares)
            _filas_nuevas = [f for _, f in _pares if f is not None]
            _n_ya_h2      = sum(1 for _, f in _pares if f is None)

            if _filas_nuevas:
                _f_ini, _f_fin = min(_filas_nuevas), max(_filas_nuevas)
                _rango_filas = (f"fila H2 {_f_ini}" if _f_ini == _f_fin
                                else f"filas H2 {_f_ini}-{_f_fin}")
                _detalle_h2 = f"{_rango_filas} generada(s)"
            else:
                _detalle_h2 = "ya existían en H2, sin duplicar"

            if _n_ya_h2 and _filas_nuevas:
                _detalle_h2 += f" ({_n_ya_h2} centro(s) ya en H2, sin duplicar)"

            _log(self._parent,
                 f"  Recuperado absorbido: mat={_mat_log} → {len(_pares)} "
                 f"centro(s) ({_centros_str}), {_detalle_h2} — Hoja3 "
                 f"(período {self._fecha_inicio}/{self._fecha_fin}).", "INFO")

        return filas_recuperadas

    # ── RENUMERACIÓN FINAL COL K HOJA 3 ─────────────────────────────────────

    def _renumerar_col_k_h3(self, wb) -> None:
        """
        Renumera la columna K ("ID grupo condiciones") de Hoja3 desde la fila 2
        hasta la última fila con datos, asignando valores enteros consecutivos
        comenzando en 1 (fila 2 → 1, fila 3 → 2, ...).

        NORMA SAP (confirmada): la col K DEBE ser siempre 1, 2, 3 ... sin huecos
        ni saltos, para TODOS los materiales (heredados y nuevos) sin distinción.
        Esta renumeración se ejecuta al final del proceso, después de todos los
        ajustes de fechas y eliminaciones por absorción, para garantizar que
        cualquier hueco generado por esas operaciones quede corregido.
        """
        if self.HOJA_3 not in wb.sheetnames:
            return
        ws_h3 = wb[self.HOJA_3]
        contador = 0
        for fila_row in ws_h3.iter_rows(min_row=2, min_col=1, max_col=11):
            # Considerar fila con datos si col A o col F tienen valor
            val_a = fila_row[0].value
            val_f = fila_row[5].value if len(fila_row) > 5 else None
            if val_a is not None or val_f is not None:
                contador += 1
                celda_k = fila_row[10]          # col K (índice 10, 0-based)
                celda_k.value         = str(contador)   # texto, no entero
                celda_k.data_type     = "s"             # fuerza t="s" en XML → SAP lo lee como shared string
                celda_k.number_format = "@"             # triangulito verde SAP
        _log(self._parent,
             f"Hoja3 col K — renumeración final: 1..{contador} "
             f"(norma SAP, consecutivo global sin huecos).", "OK")
