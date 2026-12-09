# -*- coding: utf-8 -*-
"""
generador_hoja2.py
Hoja 2 («Datos org.compr.p.reg.info»): columnas fijas obligatorias, bloques nuevos por centro, IGIC y
normalización.

Mixin de GeneradorDesdeExistente (app/rinfo/generador_existente.py), separado en la v10.4.72 sin cambiar el
código de ningún método (comprobado con la huella de cada método).

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.
"""

from app.comun.sap_helpers import normalizar_codigo_sap
from app.rinfo.comun_rinfo import _log, aplicar_formato_fila


class GeneradorHoja2:
    """Parte de GeneradorDesdeExistente (v10.4.72): Hoja 2 («Datos org.compr.p.reg.info»): columnas fijas
    obligatorias, bloques nuevos por centro, IGIC y normalización. Métodos copiados tal cual de
    generador_existente.py; se usan siempre como self.metodo()."""

    def _escribir_fijas_h2_fila(self, ws_h2, fila_num: int) -> None:
        """
        Escribe TODAS las columnas de valor fijo obligatorio SAP (incluidas
        AK/AO) en una fila NUEVA de Hoja2. Único punto de escritura para
        estos literales al crear una fila — usado tanto por el bloque de
        materiales nuevos como por el de absorbidos recuperados.
        """
        for col, valor in self.COLUMNAS_FIJAS_H2.items():
            ws_h2.cell(row=fila_num, column=col, value=valor)
        for col, valor in self.COLUMNAS_FIJAS_H2_SOLO_NUEVA.items():
            ws_h2.cell(row=fila_num, column=col, value=valor)

    def _normalizar_obligatorios_fila_h2(self, ws_h2, fila_num: int,
                                          es_borrado: bool) -> list:
        """
        Rellena en una fila HEREDADA de Hoja2 cualquier columna de valor fijo
        obligatorio que haya quedado vacía (heredada del Purchasing original),
        sin pisar valores ya existentes. AF se omite en filas de borrado.
        AK/AO nunca se tocan aquí — ver docstring de COLUMNAS_FIJAS_H2_SOLO_NUEVA.

        Devuelve la lista de columnas (1-based) que se han rellenado.
        """
        normalizadas = []
        for col, valor in self.COLUMNAS_FIJAS_H2.items():
            if es_borrado and col in self.COLUMNAS_FIJAS_H2_EXCLUIR_BORRADO:
                continue
            celda = ws_h2.cell(row=fila_num, column=col)
            if celda.value is None or str(celda.value).strip() == "":
                celda.value = valor
                normalizadas.append(col)
        return normalizadas


    def _leer_h1_para_expansion_h2(self, ws_h1):
        """
        PASO 2 (extraído de _rellenar_h2_nuevas_filas): lee TODOS los
        registros info y materiales de Hoja1 (heredados + nuevos, sin
        límite de fila artificial), excluyendo los marcados para borrado
        (AJ=X) -- no tiene sentido regenerar centros para un material que
        se va a dar de baja en esta misma carga.

        Devuelve filas_nuevas_h1: lista de (reg_info, material).
        """
        # ── PASO 2: Leer TODOS los registros info y materiales de Hoja 1 ──────
        #   (heredados + nuevos), sin límite de fila artificial.
        #
        #   No se puede usar «primera_fila_nueva_h1 + len(nuevos_h1) - 1» como
        #   tope porque cuando nuevos_h1 está vacío ese cálculo da exactamente la
        #   última fila heredada solo por casualidad numérica, y si hubiera filas
        #   en blanco intermedias o la numeración difiriera, se perderían materiales.
        #
        #   El guard de PASO 3 (_escritas_h2) filtra lo que ya existe correctamente
        #   en H2: materiales con todos sus centros cubiertos no generan filas nuevas;
        #   materiales con centros parciales o ausentes generan solo los que faltan.
        #   Esto resuelve el caso de Purchasing con H2 incompleta (filas con
        #   Centro="" o materiales sin ninguna fila en H2).
        #
        #   Se excluyen materiales con AJ=X en H1: no tiene sentido regenerar
        #   centros para un material que se va a dar de baja en esta misma carga.
        filas_nuevas_h1 = []
        for fila_row in ws_h1.iter_rows(min_row=2):
            reg_info = fila_row[0].value   # A
            material = fila_row[4].value   # E
            if material is None:
                continue
            # Excluir materiales marcados para borrado en H1 (col AJ = col 36)
            col_aj = fila_row[35].value if len(fila_row) > 35 else None
            if col_aj is not None and str(col_aj).strip().upper() == "X":
                continue
            filas_nuevas_h1.append((reg_info, material))

        return filas_nuevas_h1


    def _escribir_h2_bloques_nuevos(self, ws_h2, filas_nuevas_h1, ultima_fila_h2,
                                    _escritas_h2, combinaciones_existentes,
                                    diccionario, codigos_tarifa_set):
        """
        PASO 3 (extraído de _rellenar_h2_nuevas_filas): escribe las
        filas realmente nuevas de Hoja2, un bloque por cada centro
        activo, solo para materiales de la tarifa activa
        (codigos_tarifa_set) -- un material heredado MANTENIDO (sin AJ,
        pero ausente de la tarifa) no se expande a los demás centros,
        se conserva únicamente donde ya existía. Aplica deduplicación
        funcional por clave proveedor|org|material|centro.

        Devuelve filas_h2_escritas: lista de tuplas con los datos
        escritos, en el mismo formato que usa Hoja3 después (es el
        valor de retorno final de _rellenar_h2_nuevas_filas).
        """
        _prov_str = str(self._codigo_sap).strip() if self._codigo_sap else ""
        _ORG_H2   = "IC00"

        # ── PASO 3: Escribir filas nuevas (un bloque por cada centro activo) ───
        centros     = self._centros_activos
        NUM_BLOQUES = len(centros)
        n_nuevos    = len(filas_nuevas_h1)

        filas_h2_escritas  = []
        siguiente_fila_h2  = ultima_fila_h2 + 1
        idx_escritura      = 0          # desplazamiento relativo desde siguiente_fila_h2
        saltadas_duplicado = 0

        saltadas_sin_tarifa = 0
        for bloque, (cod_centro, nom_centro) in enumerate(centros):
            for reg_info, material in filas_nuevas_h1:

                # Normalizar clave de material para la comprobación
                if material is not None:
                    raw_m = material
                    raw_m = normalizar_codigo_sap(raw_m)
                    clave_mat = str(raw_m).strip()
                else:
                    clave_mat = ""

                # ── Filtro «solo materiales de tarifa se expanden» ───────────
                # Un material heredado MANTENIDO (sin AJ, pero ausente de la
                # tarifa activa) no debe recibir filas nuevas en centros donde
                # no existía: debe permanecer solo en su(s) centro(s) original(es)
                # (esos ya están cubiertos por combinaciones_existentes/PASO 1,
                # no por este bloque). Si no se pasó codigos_tarifa_set se
                # mantiene el comportamiento previo (expandir todo) por
                # compatibilidad con otros llamadores.
                if (codigos_tarifa_set is not None
                        and clave_mat not in codigos_tarifa_set):
                    saltadas_sin_tarifa += 1
                    continue

                # ── Deduplicación funcional (Punto B) ────────────────────────
                # Clave completa: proveedor|org|material|centro
                # Blinda contra duplicados de distintas hojas, iteraciones o
                # materiales repetidos en el input, no solo contra heredadas SAP.
                _clave_h2_nueva = f"{_prov_str}|{_ORG_H2}|{clave_mat}|{cod_centro}"
                if _clave_h2_nueva in _escritas_h2:
                    saltadas_duplicado += 1
                    continue
                _escritas_h2.add(_clave_h2_nueva)
                # Compatibilidad con check heredadas (por si se usa en otro punto)
                combinaciones_existentes.add((clave_mat, cod_centro))

                fila_h2 = siguiente_fila_h2 + idx_escritura
                idx_escritura += 1

                datos = diccionario.get(clave_mat, ("", "", "", "", "", "", ""))
                desc_sap, unidad, grp_prod, desc_grp, ind_imp, grp_comp, desc_grp_c = datos

                # Columnas específicas de esta fila (dependen del material/centro).
                ws_h2.cell(row=fila_h2, column=1,  value=reg_info)               # A  Registro info
                ws_h2.cell(row=fila_h2, column=5,  value="OC ISLAS CANANARIAS")  # E  Desc. org. compras
                ws_h2.cell(row=fila_h2, column=6,  value=cod_centro)             # F  Centro
                ws_h2.cell(row=fila_h2, column=7,  value=nom_centro)             # G  Nombre centro
                ws_h2.cell(row=fila_h2, column=8,  value=grp_comp   or None)    # H  Grupo compras
                ws_h2.cell(row=fila_h2, column=9,  value=desc_grp_c or None)    # I  Desc. grupo compras
                ws_h2.cell(row=fila_h2, column=10, value=material)               # J  Material
                ws_h2.cell(row=fila_h2, column=11, value=desc_sap   or None)    # K  Texto breve mat.
                ws_h2.cell(row=fila_h2, column=12, value=grp_prod   or None)    # L  Grupo artículos
                ws_h2.cell(row=fila_h2, column=34, value=ind_imp    or None)    # AH Indicador impuestos
                # col AN (40) queda vacía en filas nuevas — solo se escribe en heredadas descartadas

                # Columnas de valor fijo obligatorio SAP (B,C,D,M,N,S,W,X,AD,AE,
                # AF,AJ,AK,AO) — único punto de escritura, ver COLUMNAS_FIJAS_H2.
                self._escribir_fijas_h2_fila(ws_h2, fila_h2)

                # Copiar formato desde la última fila preexistente de Hoja2.
                # Garantiza que las nuevas filas tienen el mismo estilo visual
                # (fill, border, font) que las filas heredadas del Purchasing,
                # respetando el formato propio de Hoja2 (distinto al de Hoja1/3).
                fila_ref_h2 = max(2, siguiente_fila_h2 - 1)
                aplicar_formato_fila(ws_h2, fila_h2, "Datos org.compr.p.reg.info", fila_ref=fila_ref_h2)

                filas_h2_escritas.append((
                    reg_info,         # A → H3-A
                    "0",              # B → H3-B  tipo registro
                    "Normal",         # C → H3-C  desc. categoría
                    "IC00",           # D → H3-D  org. compras
                    cod_centro,       # F → H3-E  centro
                    material,         # J → H3-F  material
                    desc_sap or None, # K → H3-G  texto breve mat.
                    grp_prod or None, # L → H3-H  grupo artículos
                ))

        codigos_str = ", ".join(c for c, _ in centros)
        _log(self._parent,
             f"Hoja2 — {idx_escritura} fila(s) nueva(s) añadida(s) "
             f"({n_nuevos} material(es) evaluado(s) × {NUM_BLOQUES} bloques"
             f"{f', {saltadas_duplicado} omitida(s) por duplicado' if saltadas_duplicado else ''}"
             f"{f', {saltadas_sin_tarifa} omitida(s) por no estar en tarifa (heredado mantenido)' if saltadas_sin_tarifa else ''}) "
             f"— centros activos: {codigos_str}.", "OK")

        return filas_h2_escritas


    def _sincronizar_igic_h2(self, ws_h2, diccionario):
        """
        PASO 4 (extraído de _rellenar_h2_nuevas_filas): recorre TODA
        Hoja2 (heredadas + nuevas) y sincroniza el indicador de
        impuestos (AH) contra el LISTADO DALI-SAP -- antes solo se
        aplicaba a las filas nuevas del paso 3, dejando las heredadas
        con un IGIC obsoleto sin aviso. Si la fila corregida es
        heredada, se marca AO="X" para que SAP reprocese el cambio.
        Filas ya marcadas para borrado lógico (AN=X) se excluyen.
        No devuelve nada -- efecto directo sobre `ws_h2` y self._audit.
        """
        # ── PASO 4: Sincronizar IGIC (columna AH) en TODA Hoja2 ───────────────
        #
        #  Hasta ahora, el indicador de impuestos (AH) del LISTADO solo se
        #  aplicaba a las filas realmente NUEVAS (paso 3 de arriba). Las filas
        #  HEREDADAS del Purchasing se dejaban intactas aunque el LISTADO
        #  hubiera cambiado de IGIC para ese material — dejando un valor
        #  obsoleto en SAP sin ningún aviso ni corrección.
        #
        #  Ahora, con Hoja2 ya completa (heredadas + nuevas), se recorren
        #  TODAS las filas, se compara el IGIC actual con el del LISTADO y,
        #  si difiere, se actualiza. Si la fila corregida es HEREDADA (no
        #  estaba ya marcada como Nueva), se marca AO (41) = "X" para que SAP
        #  reprocese la fila y el cambio surta efecto — sin esta marca SAP no
        #  detectaría la modificación.
        #
        #  Filas ya marcadas para borrado lógico (AN=40="X") se excluyen: no
        #  tiene sentido corregir el IGIC de una fila que se va a dar de baja.
        COL_AH_H2          = 34   # AH — Indicador de impuestos
        COL_AO_H2          = 41   # AO — Nueva
        COL_AN_H2_BORRADO  = 40   # AN — Organización de compras marcada para borrado

        n_igic_actualizados    = 0
        n_igic_marcados_nuevo  = 0

        for fila_row in ws_h2.iter_rows(min_row=2):
            if len(fila_row) < COL_AH_H2:
                continue

            val_mat_sync = fila_row[9].value if len(fila_row) > 9 else None   # col J – Material
            if val_mat_sync is None:
                continue

            fila_num_sync = fila_row[0].row

            # No tocar filas ya marcadas para borrado lógico
            val_an_sync = fila_row[COL_AN_H2_BORRADO - 1].value \
                if len(fila_row) >= COL_AN_H2_BORRADO else None
            if val_an_sync is not None and str(val_an_sync).strip().upper() == "X":
                continue

            raw_m_sync = val_mat_sync
            raw_m_sync = normalizar_codigo_sap(raw_m_sync)
            clave_mat_sync = str(raw_m_sync).strip()

            datos_listado_sync = diccionario.get(clave_mat_sync)
            if not datos_listado_sync:
                continue   # material sin match en LISTADO: no tocar lo existente

            ind_imp_listado = (datos_listado_sync[4] or "").strip() \
                if len(datos_listado_sync) > 4 else ""
            if not ind_imp_listado:
                continue   # LISTADO sin IGIC informado: no borrar lo que ya había

            val_ah_actual = fila_row[COL_AH_H2 - 1].value if len(fila_row) >= COL_AH_H2 else None
            val_ah_actual_str = str(val_ah_actual).strip() if val_ah_actual is not None else ""

            if val_ah_actual_str == ind_imp_listado:
                continue   # sin cambio — nada que sincronizar

            ws_h2.cell(row=fila_num_sync, column=COL_AH_H2, value=ind_imp_listado)
            n_igic_actualizados += 1

            val_ao_actual = fila_row[COL_AO_H2 - 1].value if len(fila_row) >= COL_AO_H2 else None
            ya_marcada_nueva = str(val_ao_actual).strip().upper() == "X" \
                if val_ao_actual is not None else False

            if not ya_marcada_nueva:
                ws_h2.cell(row=fila_num_sync, column=COL_AO_H2, value="X")
                n_igic_marcados_nuevo += 1
                _log(self._parent,
                     f"  H2 fila {fila_num_sync} [material {clave_mat_sync}]: IGIC "
                     f"{val_ah_actual_str!r} → {ind_imp_listado!r} (heredado desactualizado) "
                     f"— marcada como Nueva para que SAP aplique el cambio.", "WARN")
            else:
                _log(self._parent,
                     f"  H2 fila {fila_num_sync} [material {clave_mat_sync}]: IGIC "
                     f"{val_ah_actual_str!r} → {ind_imp_listado!r} actualizado.", "INFO")

        if n_igic_actualizados:
            _log(self._parent,
                 f"Hoja2 — IGIC sincronizado: {n_igic_actualizados} fila(s) actualizada(s) "
                 f"({n_igic_marcados_nuevo} heredada(s) marcada(s) como Nueva para SAP).",
                 "OK")
        else:
            _log(self._parent, "Hoja2 — IGIC: sin discrepancias frente al catálogo.", "INFO")

        if hasattr(self, "_audit"):
            self._audit["n_igic_actualizados"] = n_igic_actualizados
            self._audit["n_igic_marcados_nuevo"] = n_igic_marcados_nuevo


    def _normalizar_obligatorios_h2_completo(self, ws_h2, diccionario):
        """
        PASO 5 (extraído de _rellenar_h2_nuevas_filas): recorre TODA
        Hoja2 (heredadas incluidas) y rellena columnas obligatorias que
        nunca pasan por el relleno de filas nuevas del paso 3 -- AF solo
        en filas activas, AJ en todas las filas con material (incluidas
        las de borrado, que SAP también exige), y AH en filas de borrado
        que quedaron sin indicador de impuestos (recuperado del LISTADO
        DALI-SAP, igual que en el paso 4). No devuelve nada -- efecto
        directo sobre `ws_h2` y self._audit.
        """
        COL_AH_H2          = 34   # AH — Indicador de impuestos
        COL_AN_H2_BORRADO  = 40   # AN — Organización de compras marcada para borrado

        # ── PASO 5: Normalizar obligatorios en TODA Hoja2 (heredadas incluidas) ───
        #   Las filas heredadas del Purchasing existente nunca pasan por el
        #   relleno de columnas obligatorias que sí reciben las filas nuevas
        #   (PASO 3 más arriba). Si el Purchasing original traía AF, AH o AJ
        #   vacías, se quedaban así para siempre, aunque la fila se tocara
        #   después en otros pasos (p. ej. marcada como Nueva por el sync
        #   de IGIC). Este paso cierra ese hueco para cualquier fila con
        #   material, sin pisar valores ya existentes.
        #
        #   Alcance por columna:
        #     · AF (32) — solo en filas ACTIVAS (no marcadas para borrado).
        #       No tiene sentido fijar el control de fecha del precio de una
        #       fila que se va a dar de baja.
        #     · AJ (36) — en TODAS las filas con material, estén o no
        #       marcadas para borrado (AN=X). SAP exige este campo también
        #       para procesar correctamente la baja del registro.
        #     · AH (34) — en filas marcadas para borrado (AN=X) que hayan
        #       quedado sin indicador de impuestos (el sync de IGIC del
        #       PASO 4 las excluye a propósito). Se recupera del LISTADO
        #       DALI-SAP igual que en el PASO 4; si el material no tiene
        #       entrada en el LISTADO no se inventa un valor y se deja
        #       constancia en el log.
        #
        #   AK (Entrega ilimitada) queda excluida a propósito: no es una
        #   columna de relleno obligatorio para filas heredadas.
        n_af_normalizadas  = 0
        n_aj_normalizadas  = 0
        n_ah_borrado_ok    = 0
        n_ah_borrado_fail  = 0

        for fila_row in ws_h2.iter_rows(min_row=2):
            val_j = fila_row[9].value if len(fila_row) > 9 else None
            if val_j is None:
                continue

            fila_num = fila_row[0].row
            val_an = fila_row[COL_AN_H2_BORRADO - 1].value \
                if len(fila_row) >= COL_AN_H2_BORRADO else None
            es_borrado = val_an is not None and str(val_an).strip().upper() == "X"

            # AF/AJ (columnas de valor fijo) — único punto de normalización,
            # ver COLUMNAS_FIJAS_H2 / _normalizar_obligatorios_fila_h2.
            cols_rellenadas = self._normalizar_obligatorios_fila_h2(
                ws_h2, fila_num, es_borrado)
            if 32 in cols_rellenadas:
                n_af_normalizadas += 1
            if 36 in cols_rellenadas:
                n_aj_normalizadas += 1

            # AH — solo filas de borrado que quedaron sin indicador de impuestos
            if es_borrado:
                celda_ah = fila_row[COL_AH_H2 - 1] if len(fila_row) >= COL_AH_H2 \
                    else ws_h2.cell(row=fila_num, column=COL_AH_H2)
                if celda_ah.value is None or str(celda_ah.value).strip() == "":
                    raw_m_borrado = val_j
                    raw_m_borrado = normalizar_codigo_sap(raw_m_borrado)
                    clave_mat_borrado = str(raw_m_borrado).strip()
                    datos_borrado = diccionario.get(clave_mat_borrado)
                    ind_imp_borrado = (datos_borrado[4] or "").strip() \
                        if datos_borrado and len(datos_borrado) > 4 else ""
                    if ind_imp_borrado:
                        ws_h2.cell(row=fila_num, column=COL_AH_H2, value=ind_imp_borrado)
                        n_ah_borrado_ok += 1
                    else:
                        n_ah_borrado_fail += 1
                        _log(self._parent,
                             f"  H2 fila {fila_num} [material {clave_mat_borrado}, borrado]: "
                             f"AH vacía y sin match en el catálogo DALI-SAP — no se pudo "
                             f"completar el indicador de impuestos.", "WARN")

        n_normalizadas = n_af_normalizadas + n_aj_normalizadas + n_ah_borrado_ok
        if n_normalizadas:
            _log(self._parent,
                 f"Hoja2 — Normalización obligatorios: {n_af_normalizadas} AF, "
                 f"{n_aj_normalizadas} AJ, {n_ah_borrado_ok} AH (borrado) "
                 f"rellenada(s)"
                 f"{f' | {n_ah_borrado_fail} AH (borrado) sin match en el catálogo' if n_ah_borrado_fail else ''}.",
                 "WARN")
        else:
            _log(self._parent,
                 "Hoja2 — Normalización obligatorios: sin huecos detectados "
                 "(AF/AJ/AH ya completas).", "INFO")

        if hasattr(self, "_audit"):
            self._audit["n_normalizadas_obligatorios_h2"] = n_normalizadas
            self._audit["n_ah_borrado_sin_listado"] = n_ah_borrado_fail


    def _rellenar_h2_nuevas_filas(self, wb, nuevos_h1: list,
                                   primera_fila_nueva_h1: int,
                                   diccionario: dict,
                                   codigos_tarifa_set: set = None) -> list:
        """
        Gestiona la Hoja 2 cuando se trabaja desde un Purchasing existente.

        Aplica tres reglas respecto al comportamiento «desde cero»:

        1. BORRADO LÓGICO — Filas heredadas del Purchasing cuyo centro (col F)
           NO está en self._centros_activos reciben el valor
           «Organización de compras marcada para borrado» en la col AN (40).
           La fila NO se elimina físicamente.

        2. ANTI-DUPLICADO — Para cada combinación (material, centro) que ya
           exista entre las filas heredadas NO se escribe una fila nueva,
           aunque el material figure en nuevos_h1.

        3. CREACIÓN POR BLOQUES — Para las combinaciones (material, centro)
           que sí son realmente nuevas se generan filas con la misma estructura
           que usa _rellenar_hoja2 en CreadorRINFO (un bloque por cada centro
           activo), pero SOLO para materiales presentes en la tarifa activa
           (codigos_tarifa_set). Un material heredado que el usuario decidió
           MANTENER en la ventana "sin tarifa" (AJ sin marcar, pero ausente
           de la tarifa) NO debe expandirse a los demás centros activos: debe
           conservarse únicamente en el/los centro(s) en que ya existía en el
           Purchasing heredado. Expandirlo a todos los centros seleccionados
           al inicio crearía PIRs nuevos en centros donde ese material nunca
           existió, lo cual es incorrecto — esa expansión por centro solo
           tiene sentido para materiales que vienen de la tarifa.

        Parámetros
        ----------
        nuevos_h1             : lista de (cod_sap_str, cod_prov_str|None)
        primera_fila_nueva_h1 : primera fila de datos nuevos en Hoja 1
        codigos_tarifa_set    : set de códigos SAP presentes en la tarifa activa.
                                 Determina qué materiales de Hoja 1 se expanden a
                                 todos los centros activos (PASO 3). Si es None,
                                 se conserva el comportamiento antiguo (expandir
                                 todos los materiales) por compatibilidad.

        Devuelve lista de tuplas con los datos escritos en H2 (para H3):
            [(reg_info, tipo_reg, desc_cat, org_comp, centro, material,
              txt_mat, grp_art), ...]
        """

        if self.HOJA_2 not in wb.sheetnames:
            _log(self._parent,
                 f"Hoja «{self.HOJA_2}» no encontrada — omitida.", "WARN")
            return []

        ws_h1 = wb[self.HOJA_PRINCIPAL]
        ws_h2 = wb[self.HOJA_2]

        centros_activos_set = {cod for cod, _ in self._centros_activos}

        (combinaciones_existentes, _escritas_h2, _claves_borrado_h2,
         ultima_fila_h2) = self._marcar_borrado_logico_y_escanear_h2(
            ws_h2, centros_activos_set)

        self._propagar_borrado_h2_a_h3(wb, _claves_borrado_h2)

        filas_nuevas_h1 = self._leer_h1_para_expansion_h2(ws_h1)

        filas_h2_escritas = self._escribir_h2_bloques_nuevos(
            ws_h2, filas_nuevas_h1, ultima_fila_h2, _escritas_h2,
            combinaciones_existentes, diccionario, codigos_tarifa_set)

        self._sincronizar_igic_h2(ws_h2, diccionario)

        self._normalizar_obligatorios_h2_completo(ws_h2, diccionario)

        return filas_h2_escritas
