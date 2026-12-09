# -*- coding: utf-8 -*-
"""
generador_hoja1.py
Hoja 1 («Info general p.reg.info») de los materiales nuevos: filas, unidad de medida, teléfono, fechas y formato
de la plantilla.

Mixin de GeneradorDesdeExistente (app/rinfo/generador_existente.py), separado en la v10.4.72 sin cambiar el
código de ningún método (comprobado con la huella de cada método).

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.
"""

from copy import copy
from app.comun.sap_helpers import normalizar_codigo_sap, ultima_fila_con_datos
from app.rinfo.comun_rinfo import (
    ESTRUCTURA_HOJAS,
    FECHA_FIN_FIJA_HOJA1,
    FECHA_INICIO_FIJA_HOJA1,
    _log,
    aplicar_formato_fila,
)


class GeneradorHoja1:
    """Parte de GeneradorDesdeExistente (v10.4.72): Hoja 1 («Info general p.reg.info») de los materiales nuevos:
    filas, unidad de medida, teléfono, fechas y formato de la plantilla. Métodos copiados tal cual de
    generador_existente.py; se usan siempre como self.metodo()."""

    # ── RELLENO HOJA 1 (nuevas filas) ────────────────────────────────────────

    def _rellenar_h1_nuevas_filas(self, ws, primera_fila: int,
                                   nuevos: list, diccionario: dict,
                                   id_offset: int = 0) -> None:
        """
        Escribe en Hoja 1 las filas correspondientes a los materiales nuevos,
        comenzando en primera_fila.

        nuevos : lista de (cod_sap_str, cod_prov_str|None)

        Col A (Registro info de compras):
            Se asignan valores consecutivos en texto con number_format="@"
            (triangulito verde SAP), continuando desde el maximo correlativo
            numerico ya presente en las filas preexistentes del Purchasing.
            Si no hay valores numericos previos en col A, la numeracion empieza
            en 1 — identica logica que _escribir_correlativos en CreadorRINFO.
        """
        # Fila de referencia para el formato: la ultima fila existente con datos
        # (primera_fila - 1). Si primera_fila == 2, no hay filas previas y se
        # usa la fila 2 como plantilla (comportamiento original).
        fila_ref_formato = max(2, primera_fila - 1)

        # ── Punto C: IDs col A para materiales nuevos ─────────────────────────
        # SAP usa el campo «Registro info de compras» (col A) como clave interna
        # del PIR. Si los nuevos materiales reciben IDs ya presentes en filas
        # heredadas, SAP puede rechazarlos (ME807) o sobreescribir registros
        # existentes de forma silenciosa.
        #
        # id_offset determina el punto de inicio:
        #   · Heredadas con correlativos 1..N (id_offset=N) → los nuevos reciben N+1, N+2, …
        #   · Heredadas con IDs SAP reales o hoja vacía (id_offset=0) → empieza en 1
        #     SAP asigna sus propios IDs en la carga; los correlativos 1, 2, 3... son
        #     solo marcadores de posición que SAP sustituye por IDs reales al importar.
        # La numeración preexistente (col A) se deja completamente intacta.
        _id_inicio = id_offset + 1
        _id_fin    = id_offset + len(nuevos)
        _log(self._parent,
             f"  Nuevos materiales: {len(nuevos)}. "
             f"Correlativos asignados (col A): {_id_inicio}–{_id_fin} "
             f"(continuando desde max heredado={id_offset}).",
             "INFO")

        for idx, (cod_sap_str, cod_prov_str) in enumerate(nuevos, start=1):
            fila = primera_fila + idx - 1

            # Aplicar formato desde la ultima fila existente (no desde fila 2)
            # para garantizar que los estilos coinciden con las filas anteriores.
            aplicar_formato_fila(ws, fila, self.HOJA_PRINCIPAL, fila_ref_formato)

            datos = diccionario.get(cod_sap_str,
                                     ("", "", "", "", "", "", ""))
            desc_sap, unidad, grp_prod, desc_grp, ind_imp, grp_comp, desc_grp_c = datos

            # Col A: ID que CONTINÚA desde el máximo heredado.
            # number_format "@" fuerza el triangulito verde SAP (texto forzado).
            celda_a = ws.cell(row=fila, column=1)
            celda_a.value         = str(id_offset + idx)   # continua: max+1, max+2, …
            celda_a.number_format = "@"
            ws.cell(row=fila, column=3,
                    value=self._codigo_sap if self._codigo_sap else None)   # C  código SAP proveedor
            ws.cell(row=fila, column=4,
                    value=self._nombre_sap)                                 # D  nombre SAP proveedor
            ws.cell(row=fila, column=5,
                    value=cod_sap_str)                                      # E  código SAP material
            ws.cell(row=fila, column=6,
                    value=desc_sap or None)                                 # F  descripción SAP
            ws.cell(row=fila, column=7,
                    value=grp_prod or None)                                 # G  grupo artículos
            ws.cell(row=fila, column=8,
                    value=desc_grp or None)                                 # H  desc. grupo artículos
            # I (col 9)  Disponible desde  → _aplicar_fechas_hoja1 (todas las filas)
            # J (col 10) Disponible hasta  → _aplicar_fechas_hoja1 (todas las filas)
            ws.cell(row=fila, column=14,
                    value=unidad or None)                                   # N  Unidad medida pedido
            ws.cell(row=fila, column=15,
                    value=1)                                                # O  Denominador conversión
            ws.cell(row=fila, column=16,
                    value=unidad or None)                                   # P  Unidad de medida
            ws.cell(row=fila, column=17,
                    value=1)                                                # Q  Numerador conversión
            if cod_prov_str:
                ws.cell(row=fila, column=28,
                        value=cod_prov_str)                                 # AB  Nº mat. proveedor
            # AD (col 30) Teléfono         → _aplicar_telefono_hoja1 (todas las filas)
            ws.cell(row=fila, column=37,
                    value="X")                                              # AK  Nueva

    # ── SINCRONIZACIÓN UM EN TODA HOJA 1 (cols N y P) ──────────────────────────

    def _sincronizar_um_hoja1(self, ws, diccionario: dict) -> None:
        """
        Sincroniza la Unidad de medida (col N «Unidad medida pedido» y
        col P «Unidad de medida») en TODA la Hoja 1, incluidas las filas
        HEREDADAS del Purchasing existente.

        Hasta ahora, N/P solo se rellenaban al escribir materiales realmente
        NUEVOS (ver _rellenar_h1_nuevas_filas). Las filas heredadas se dejaban
        con la UM que traía el Purchasing original, aunque el LISTADO CODIGOS
        DALI-SAP (que a su vez se alimenta de Productos.xlsx / MM03) hubiera
        cambiado de unidad para ese material — dejando una UM obsoleta o
        incoherente con la ficha de material en SAP (causa típica del error
        de UM base al cargar el registro de info).

        Ahora se recorren TODAS las filas con material, se compara N y P
        frente a la unidad del LISTADO y, si difiere, se corrige.

        IMPORTANTE — a diferencia de AO (Hoja2) y Z (Hoja3), la columna
        AK (37, «Nueva») de Hoja 1 NO es un simple indicador informativo:
        SAP la usa para decidir si debe CREAR un registro de info nuevo.
        En una fila heredada, la col A ya contiene el número real de
        registro de info existente en SAP (p.ej. 5300001809); si AK se
        marca "X" en esa fila, SAP intenta CREAR un registro con un ID
        que ya existe → error "Ya existe el registro Info de compras
        NNNNNNNNNN" y la fila queda sin procesar (la corrección de UM no
        llega a aplicarse). Por eso esta sincronización NUNCA toca AK:
        igual que _aplicar_telefono_hoja1 y _aplicar_fechas_hoja1, se
        limita a corregir el valor en las filas heredadas, que SAP ya
        recoge al modificar el registro existente (proceso "modificar",
        determinado por col A, no por AK).

        Las filas ya marcadas para borrado (AJ=36="X") se excluyen
        (revertido 2026-09-22, ver HISTORIAL): el 2026-09-18 se corrigió
        esta exclusión asumiendo que SAP no validaría la UM de un
        registro que se va a borrar -- un caso real (5300002798)
        demostró que sí la valida, así que se quitó la exclusión. Pero
        eso solo "funcionó" en ese caso concreto porque el usuario borró
        el registro en SAP a mano antes de recargar: cambiar la UM de un
        registro EXISTENTE (no ese caso puntual) sigue dando el mismo
        error, ya que SAP compara contra lo que ya tiene almacenado y no
        reconcilia un cambio de unidad vía carga masiva. La solución de
        fondo, más segura: para materiales de baja, NO tocar ningún
        valor heredado -- solo marcar para borrado donde corresponda
        (AJ/Y), dejando la UM tal cual estaba. Así se evita el error sin
        depender de borrar el registro en SAP cada vez.
        """
        COL_E_MATERIAL     = 5    # E  Material (código SAP)
        COL_N_UM_PEDIDO    = 14   # N  Unidad medida pedido
        COL_P_UM           = 16   # P  Unidad de medida
        COL_AJ_H1_BORRADO  = 36   # AJ Registro info marcado para borrado

        n_um_actualizados = 0

        for fila_row in ws.iter_rows(min_row=2):
            if len(fila_row) < COL_P_UM:
                continue

            val_mat = fila_row[COL_E_MATERIAL - 1].value \
                if len(fila_row) >= COL_E_MATERIAL else None
            if val_mat is None:
                continue

            fila_num = fila_row[0].row

            # No tocar filas ya marcadas para borrado -- ningún valor
            # heredado se modifica en materiales de baja, solo se marcan.
            val_aj = fila_row[COL_AJ_H1_BORRADO - 1].value \
                if len(fila_row) >= COL_AJ_H1_BORRADO else None
            if val_aj is not None and str(val_aj).strip().upper() == "X":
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

            val_n_actual = fila_row[COL_N_UM_PEDIDO - 1].value \
                if len(fila_row) >= COL_N_UM_PEDIDO else None
            val_p_actual = fila_row[COL_P_UM - 1].value \
                if len(fila_row) >= COL_P_UM else None
            val_n_str = str(val_n_actual).strip() if val_n_actual is not None else ""
            val_p_str = str(val_p_actual).strip() if val_p_actual is not None else ""

            if val_n_str == unidad_correcta and val_p_str == unidad_correcta:
                continue   # sin cambio — nada que sincronizar

            if val_n_str != unidad_correcta:
                ws.cell(row=fila_num, column=COL_N_UM_PEDIDO, value=unidad_correcta)
            if val_p_str != unidad_correcta:
                ws.cell(row=fila_num, column=COL_P_UM, value=unidad_correcta)
            n_um_actualizados += 1

            _log(self._parent,
                 f"  H1 fila {fila_num} [material {clave_mat}]: UM "
                 f"N={val_n_str!r}/P={val_p_str!r} → {unidad_correcta!r} actualizado "
                 f"(sin tocar AK — SAP la recoge al modificar el registro existente).",
                 "INFO")

        if n_um_actualizados:
            _log(self._parent,
                 f"Hoja1 — UM sincronizada (N/P): {n_um_actualizados} fila(s) "
                 f"actualizada(s).", "OK")
        else:
            _log(self._parent,
                 "Hoja1 — UM (N/P): sin discrepancias frente al LISTADO.", "INFO")

        if hasattr(self, "_audit"):
            self._audit["n_um_h1_actualizados"] = n_um_actualizados

    # ── TELÉFONO EN TODAS LAS FILAS DE HOJA 1 ────────────────────────────────

    def _aplicar_telefono_hoja1(self, ws) -> None:
        """
        Escribe el teléfono del proveedor en la columna AD (col 30) de la Hoja 1,
        desde la fila 2 hasta la última fila con valor en la columna E (Material).
        Se aplica a TODOS los materiales: tanto los preexistentes como los nuevos.
        Solo actúa si self._telefono_proveedor tiene valor.
        """
        telefono = getattr(self, "_telefono_proveedor", None)
        if not telefono:
            _log(self._parent,
                 "  Teléfono no indicado — col AD de Hoja1 sin cambios.", "INFO")
            return

        ultima_fila = ultima_fila_con_datos(ws, columna=5)

        if ultima_fila < 2:
            _log(self._parent,
                 "  Hoja1 sin datos en col E — teléfono no escrito.", "WARN")
            return

        for fila_num in range(2, ultima_fila + 1):
            ws.cell(row=fila_num, column=30).value = telefono  # AD  Nº teléfono proveedor

        _log(self._parent,
             f"  Teléfono proveedor (col AD) escrito en filas 2-{ultima_fila}: "
             f"«{telefono}».", "OK")

    # Fechas fijas para Hoja 1 (Info general): independientes de lo que pida el usuario.
    # Las fechas del usuario van exclusivamente en Hoja 3 (Det. precios), solo nuevos materiales.
    # Reutilizan las mismas constantes globales que CreadorRINFO (única fuente de verdad).
    _FECHA_INICIO_H1 = FECHA_INICIO_FIJA_HOJA1
    _FECHA_FIN_H1    = FECHA_FIN_FIJA_HOJA1

    def _aplicar_fechas_hoja1(self, ws) -> None:
        """
        Escribe las fechas fijas de disponibilidad en las columnas I (col 9) y
        J (col 10) de la Hoja 1, desde la fila 2 hasta la ultima fila con valor
        en la columna E (Material).

        Los valores son SIEMPRE fijos (01.01.2025 / 31.12.2030), independientes
        de las fechas solicitadas al usuario. Esas fechas van en las cols I/J de
        la Hoja 3 (Det. precios), pero solo para los materiales nuevos.

        Se aplica a TODOS los materiales: tanto los preexistentes del Purchasing
        como los nuevos insertados en este proceso.
        Solo se toca .value — el formato de destino no se modifica.
        """
        ultima_fila = ultima_fila_con_datos(ws, columna=5)

        if ultima_fila < 2:
            _log(self._parent,
                 "  Hoja1 sin datos en col E — fechas I/J no escritas.", "WARN")
            return

        for fila_num in range(2, ultima_fila + 1):
            ws.cell(row=fila_num, column=9).value  = self._FECHA_INICIO_H1  # I  Disponible desde
            ws.cell(row=fila_num, column=10).value = self._FECHA_FIN_H1     # J  Disponible hasta

        _log(self._parent,
             f"  Fechas fijas Hoja1 (col I={self._FECHA_INICIO_H1} / "
             f"J={self._FECHA_FIN_H1}) escritas en filas 2-{ultima_fila}.", "OK")

    # ── REPLICAR FORMATO DE ÚLTIMA FILA EXISTENTE A FILAS NUEVAS (HOJA 1) ──────────────────────────────────

    def _aplicar_formato_plantilla_hoja1(self, ws, primera_fila_nueva: int) -> None:
        """
        Replica el formato de la última fila EXISTENTE (anterior a las nuevas)
        a todas las filas nuevas insertadas en Hoja 1.

        Usa primera_fila_nueva - 1 como referencia (no la fila 2), que es la
        última fila con datos originales del Purchasing. Esto garantiza que el
        formato copiado coincide exactamente con las filas preexistentes
        (azul claro, bordes, fuentes, etc.).

        Parámetros
        ----------
        ws                 : hoja de trabajo (Worksheet) ya abierta.
        primera_fila_nueva : primera fila insertada por este proceso (>= 3).
        """
        nombre_hoja = self.HOJA_PRINCIPAL
        if nombre_hoja in ESTRUCTURA_HOJAS:
            n_cols = len(ESTRUCTURA_HOJAS[nombre_hoja]["cabeceras"])
        else:
            n_cols = ws.max_column or 1

        ultima_fila = ultima_fila_con_datos(ws, columna=5)

        if ultima_fila < primera_fila_nueva:
            _log(self._parent,
                 "  No hay filas nuevas en Hoja1 — formato plantilla no aplicado.", "INFO")
            return

        # Fila de referencia: la última fila ANTERIOR a las nuevas insertadas.
        # Tiene los estilos reales del Purchasing existente.
        fila_ref = max(2, primera_fila_nueva - 1)

        # Leer formato de referencia una sola vez
        formato_ref = []
        for col_idx in range(1, n_cols + 1):
            c = ws.cell(row=fila_ref, column=col_idx)
            formato_ref.append({
                "font":          copy(c.font),
                "fill":          copy(c.fill),
                "border":        copy(c.border),
                "alignment":     copy(c.alignment),
                "number_format": c.number_format,
            })

        # Aplicar a cada fila nueva
        filas_formateadas = 0
        for fila_num in range(primera_fila_nueva, ultima_fila + 1):
            for col_idx, fmt in enumerate(formato_ref, start=1):
                cd = ws.cell(row=fila_num, column=col_idx)
                cd.font          = copy(fmt["font"])
                cd.fill          = copy(fmt["fill"])
                cd.border        = copy(fmt["border"])
                cd.alignment     = copy(fmt["alignment"])
                cd.number_format = fmt["number_format"]
            filas_formateadas += 1

        _log(self._parent,
             f"  Formato replicado desde fila {fila_ref} a "
             f"{filas_formateadas} fila(s) nueva(s) "
             f"(filas {primera_fila_nueva}-{ultima_fila}, {n_cols} columnas).", "OK")
