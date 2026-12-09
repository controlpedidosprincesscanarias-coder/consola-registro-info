# -*- coding: utf-8 -*-
"""
generador_bajas.py
Bajas: marcas de borrado (H1 AJ, H2 AN, H3 Y), materiales «sin tarifa» por hotel y reactivaciones bloqueadas.

Mixin de GeneradorDesdeExistente (app/rinfo/generador_existente.py), separado en la v10.4.72 sin cambiar el
código de ningún método (comprobado con la huella de cada método).

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.
"""

import datetime as _dt_mod
from app.comun.sap_helpers import (
    normalizar_codigo_sap,
    parsear_fecha_celda,
    debe_cerrar_fin_validez,
)
from app.rinfo.comun_rinfo import (
    _LogAgrupado,
    _eliminar_filas_agrupadas,
    _log,
    _safe_after,
)
from app.rinfo.ventanas_rinfo import _ventana_sin_tarifa


class GeneradorBajas:
    """Parte de GeneradorDesdeExistente (v10.4.72): Bajas: marcas de borrado (H1 AJ, H2 AN, H3 Y), materiales «sin
    tarifa» por hotel y reactivaciones bloqueadas. Métodos copiados tal cual de generador_existente.py; se usan
    siempre como self.metodo()."""

    # ── RELLENO HOJA 2 (nuevas filas + borrado lógico centros descartados) ──────

    def _marcar_borrado_logico_y_escanear_h2(self, ws_h2, centros_activos_set):
        """
        PASO 1 (extraído de _rellenar_h2_nuevas_filas): recorre las filas
        heredadas de Hoja2, elimina físicamente las de centro descartado/
        vacío (evita el error SAP «Introduzca Plaz.entr.prev.» en filas
        inválidas), sanea la col M (Cant. pedido estándar) si llega vacía
        o a 0, y construye los sets de deduplicación que necesitan los
        pasos siguientes.

        Devuelve (combinaciones_existentes, _escritas_h2, _claves_borrado_h2,
        ultima_fila_h2).
        """
        # ── PASO 1: Escanear filas heredadas del Purchasing ───────────────────
        #   a) Marcar borrado lógico en filas con centro descartado.
        #   b) Construir el set de combinaciones PIR ya presentes para no
        #      duplicarlas al añadir las nuevas.
        #
        #  Deduplicación funcional H2 — clave completa PIR:
        #    proveedor|org|material|centro
        #  Esto evita duplicados aunque provengan de distintas hojas, iteraciones
        #  o materiales repetidos en el input (Punto B del spec de calidad).
        _prov_str = str(self._codigo_sap).strip() if self._codigo_sap else ""
        _ORG_H2   = "IC00"
        combinaciones_existentes = set()   # {(clave_mat_str, cod_centro_str), ...}  ← compat. heredadas
        _escritas_h2: set = set()          # clave funcional "prov|org|mat|centro" — guard universal
        ultima_fila_h2 = 1
        # Filas heredadas marcadas para borrado en Hoja2, para propagar la
        # misma marca a Hoja3 (mismo material + mismo centro, incluido vacío).
        _claves_borrado_h2: set = set()    # {(clave_mat_str, cod_centro_str), ...}

        # ── Primera pasada: identificar filas a eliminar y filas válidas ─────
        #   Las filas con centro descartado/vacío se eliminan FÍSICAMENTE en
        #   lugar de marcarse para borrado. Esto evita que SAP exija campos
        #   obligatorios (Plaz.entr.prev.) en filas inválidas que no aportan
        #   nada al RINFO y generan errores en la carga.
        _filas_eliminar_h2: list = []   # números de fila a eliminar físicamente
        _agr_centro_descartado_h2 = _LogAgrupado(self._parent)

        for fila_row in ws_h2.iter_rows(min_row=2):
            val_a = fila_row[0].value if len(fila_row) > 0 else None
            val_f = fila_row[5].value if len(fila_row) > 5 else None   # col F – Centro
            val_j = fila_row[9].value if len(fila_row) > 9 else None   # col J – Material
            if val_a is None and val_j is None:
                continue

            fila_num = fila_row[0].row
            ultima_fila_h2 = fila_num

            # c) Saneado col M (13) — «Cant. pedido estándar» heredada del
            #    Purchasing SAP nunca puede ser 0 o estar vacía: si llega así
            #    se fuerza a 1 (regla de negocio obligatoria).
            val_m_heredado = fila_row[12].value if len(fila_row) > 12 else None
            try:
                _m_num = float(val_m_heredado) if val_m_heredado not in (None, "") else 0.0
            except (TypeError, ValueError):
                _m_num = 0.0
            if _m_num <= 0:
                ws_h2.cell(row=fila_num, column=13).value = 1.0
                _log(self._parent,
                     f"  H2 fila {fila_num}: col M heredada vacía/0 "
                     f"({val_m_heredado!r}) → forzada a 1.", "WARN")

            # Normalizar centro
            cod_centro_heredado = str(val_f).strip() if val_f is not None else ""

            # Normalizar material
            if val_j is not None:
                raw_m = val_j
                raw_m = normalizar_codigo_sap(raw_m)
                clave_mat_heredada = str(raw_m).strip()
            else:
                clave_mat_heredada = ""

            # a) Centro descartado/vacío → programar eliminación física.
            #    No se marca para borrado (col AN) porque SAP igualmente
            #    exigiría campos obligatorios y generaría error «Introduzca
            #    Plaz.entr.prev.». Al eliminar la fila desaparece el problema
            #    de raíz en todas las actualizaciones futuras.
            if clave_mat_heredada and cod_centro_heredado not in centros_activos_set:
                _filas_eliminar_h2.append(fila_num)
                _claves_borrado_h2.add((clave_mat_heredada, cod_centro_heredado))
                _agr_centro_descartado_h2.registrar(
                    clave=(clave_mat_heredada,), fila=fila_num,
                    centro=cod_centro_heredado if cod_centro_heredado else "(vacío)",
                    nivel="INFO",
                    plantilla=("  H2 material {mat}: centro(s) descartado(s) → "
                               "programada eliminación física — {resumen}."),
                    mat=clave_mat_heredada)
                continue   # no registrar en combinaciones_existentes

            # b) Registrar combinación existente (centros válidos)
            if clave_mat_heredada and cod_centro_heredado:
                combinaciones_existentes.add((clave_mat_heredada, cod_centro_heredado))
                _clave_h2_her = f"{_prov_str}|{_ORG_H2}|{clave_mat_heredada}|{cod_centro_heredado}"
                _escritas_h2.add(_clave_h2_her)

        # SIEMPRE al terminar el bucle exterior, para no perder el último grupo.
        _agr_centro_descartado_h2.flush()

        # ── Eliminar físicamente las filas descartadas de Hoja 2 ──────────────
        #   Se eliminan en orden inverso para no desplazar los índices de fila.
        if _filas_eliminar_h2:
            _eliminar_filas_agrupadas(ws_h2, _filas_eliminar_h2)
            _log(self._parent,
                 f"Hoja2 — {len(_filas_eliminar_h2)} fila(s) con centro "
                 f"descartado/vacío eliminada(s) físicamente (evita error SAP "
                 f"'Introduzca Plaz.entr.prev.').", "OK")
            ultima_fila_h2 = ws_h2.max_row

        return combinaciones_existentes, _escritas_h2, _claves_borrado_h2, ultima_fila_h2


    def _propagar_borrado_h2_a_h3(self, wb, _claves_borrado_h2):
        """
        PASO 1b (extraído de _rellenar_h2_nuevas_filas): elimina
        físicamente en Hoja3 las filas cuyo material+centro coincide con
        las eliminadas en Hoja2 (paso 1), manteniendo coherencia entre
        ambas hojas. No devuelve nada -- efecto directo sobre `wb`.
        """
        # ── PASO 1b: Eliminar físicamente filas correspondientes en Hoja 3 ────
        #   Las filas de Hoja3 cuyo material+centro coinciden con los eliminados
        #   en Hoja2 también se eliminan, manteniendo coherencia entre hojas.
        if _claves_borrado_h2 and self.HOJA_3 in wb.sheetnames:
            ws_h3_propagacion = wb[self.HOJA_3]
            _filas_eliminar_h3: list = []
            _agr_propagacion_h3 = _LogAgrupado(self._parent)
            for fila_row_h3 in ws_h3_propagacion.iter_rows(min_row=2):
                val_centro_h3 = fila_row_h3[4].value if len(fila_row_h3) > 4 else None
                val_mat_h3    = fila_row_h3[5].value if len(fila_row_h3) > 5 else None
                if val_mat_h3 is None:
                    continue
                raw_m_h3 = val_mat_h3
                raw_m_h3 = normalizar_codigo_sap(raw_m_h3)
                clave_mat_h3  = str(raw_m_h3).strip()
                cod_centro_h3 = str(val_centro_h3).strip() if val_centro_h3 is not None else ""
                if (clave_mat_h3, cod_centro_h3) in _claves_borrado_h2:
                    _filas_eliminar_h3.append(fila_row_h3[0].row)
                    # Agrupado (una línea por material, no una por fila/centro):
                    # con miles de filas dispersas, llamar a _log() una vez por
                    # fila fuerza una repintada de la consola por cada línea y
                    # eso —no el delete_rows, ya corregido— es lo que dominaba
                    # el tiempo total en archivos grandes.
                    _agr_propagacion_h3.registrar(
                        clave=(clave_mat_h3,), fila=fila_row_h3[0].row,
                        centro=cod_centro_h3 if cod_centro_h3 else "(vacío)",
                        nivel="INFO",
                        plantilla=("  H3 material {mat}: → programada eliminación "
                                   "física (coherencia con Hoja2) — {resumen}."),
                        mat=clave_mat_h3)
            _agr_propagacion_h3.flush()
            if _filas_eliminar_h3:
                _eliminar_filas_agrupadas(ws_h3_propagacion, _filas_eliminar_h3)
                _log(self._parent,
                     f"Hoja3 — {len(_filas_eliminar_h3)} fila(s) eliminada(s) "
                     f"físicamente (coherencia con Hoja2).", "OK")



    def _limpiar_marca_aj_heredados(self, wb, ws, codigos_existentes,
                                    codigos_tarifa_set) -> list:
        """Paso 4c (extraido de _ejecutar): limpia AJ (Hoja1) / AN (Hoja2)
        en materiales heredados que SI continuan en la tarifa nueva, y
        gestiona los que se quedan sin tarifa (baja automatica por fecha
        vencida via Hoja3 col J, o ventana de decision del usuario para
        los vigentes). Devuelve la lista sin_tarifa (codigos heredados sin
        match en la tarifa), que _ejecutar necesita mas adelante solo para
        self._audit['n_sin_tarifa'] = len(sin_tarifa).
        """
        # ── 4c. Limpiar marca AJ=X heredada en materiales que SÍ continúan ────
        #
        #  El Purchasing descargado de SAP puede traer filas con AJ = "X"
        #  («Registro info marcado para borrado») en materiales que el usuario
        #  quiere reactivar incluyéndolos en la nueva tarifa.  Si no se limpia
        #  esta marca, el código la hereda tal cual y el paso 6b-bis la propaga
        #  a Hoja 2 (col AN) y Hoja 3 (col Y), produciendo un RINFO que da de
        #  baja materiales perfectamente válidos.
        #
        #  Regla: si un material heredado (en codigos_existentes) aparece también
        #  en codigos_tarifa_set → limpiar AJ en Hoja 1 y AN en Hoja 2.
        #  Los materiales que NO están en la tarifa conservan su AJ intacto;
        #  el paso 6b decidirá si marca baja o pregunta al usuario.
        #
        #  Solo se modifica .value = None; el formato de celda no se toca.

        self._barra("set", "Limpiando marcas de borrado en materiales con tarifa...", 48, 100)

        # Fix (2026-09-30, caso real melocotón/FRAN Y CHEMI, segunda vuelta):
        # el primer intento marcaba "Nueva" tanto en H1 (AK) como en H2 (AO)
        # al limpiar sus respectivas marcas de borrado -- SAP respondió con
        # "Ya existe el registro Info de compras" para las 3 cabeceras
        # marcadas. El motivo: lo que SAP tenía marcado para borrado era el
        # segmento organizativo por centro (H2 -- "Organización de compras
        # marcada para borrado"), NO la cabecera del registro info (H1 --
        # "Registro info marcado para borrado" venía en el Purchasing como
        # arrastre/resto, pero el registro en sí sigue existiendo en SAP).
        # Marcar H1 como Nueva le pide a SAP crear un registro con un número
        # que ya existe -> error. Solo H2 (el segmento realmente eliminado)
        # necesita el indicador Nueva para que SAP lo recree; H1 solo se
        # limpia (a None), nunca se marca Nueva.
        COL_AJ_H1 = 36   # AJ — «Registro info marcado para borrado» (1-based)
        n_aj_limpiados_h1 = 0
        self._materiales_registro_a_renumerar = {}   # {material: registro_viejo}
        self._materiales_registro_a_renumerar_desc = {}   # {material: texto_breve}
        self._materiales_centros_borrado = {}   # {material: [centro1, centro2, ...]}
        for fila_row in ws.iter_rows(min_row=2):
            val_e = fila_row[4].value if len(fila_row) > 4 else None
            if val_e is None:
                continue
            raw = val_e
            raw = normalizar_codigo_sap(raw)
            clave = str(raw).strip()
            if clave not in codigos_tarifa_set:
                continue   # no está en tarifa → dejar AJ intacto
            celda_aj = fila_row[COL_AJ_H1 - 1]   # índice 0-based = 35
            if celda_aj is not None and str(celda_aj.value).strip().upper() == "X":
                celda_aj.value = None
                self._materiales_registro_a_renumerar[clave] = fila_row[0].value
                _val_f = fila_row[5].value if len(fila_row) > 5 else None
                self._materiales_registro_a_renumerar_desc[clave] = \
                    str(_val_f).strip() if _val_f else ""
                n_aj_limpiados_h1 += 1

        COL_AN_H2 = 40   # AN — «Organización de compras marcada para borrado» (1-based)
        COL_AO_H2 = 41   # AO — «Nueva» de Hoja 2 (1-based) -- este SÍ es el
                         # segmento que SAP tenía realmente eliminado.
        n_an_limpiados_h2 = 0
        if self.HOJA_2 in wb.sheetnames:
            ws_h2_limpiar = wb[self.HOJA_2]
            for fila_row in ws_h2_limpiar.iter_rows(min_row=2):
                val_j = fila_row[9].value if len(fila_row) > 9 else None   # col J = Material
                if val_j is None:
                    continue
                raw = val_j
                raw = normalizar_codigo_sap(raw)
                clave = str(raw).strip()
                if clave not in codigos_tarifa_set:
                    continue
                celda_an = fila_row[COL_AN_H2 - 1]   # índice 0-based = 39
                if celda_an is not None and str(celda_an.value).strip().upper() == "X":
                    celda_an.value = None
                    # NO se marca AO="X" (2026-09-30): probado en real que no
                    # tiene ningún efecto -- SAP sigue sin reconocer el
                    # registro como existente ("modificado", nunca "creado").
                    # Ver _avisar_materiales_reactivados_bloqueados: el aviso
                    # al usuario es la única acción útil que queda por hacer
                    # aquí, la reactivación real es manual en SAP.
                    _val_centro = fila_row[5].value if len(fila_row) > 5 else None   # F Centro
                    if _val_centro:
                        self._materiales_centros_borrado.setdefault(
                            clave, []).append(str(_val_centro).strip())
                    # (20 nov 2026, caso real OASISFISH: H1 AJ = 0 | H2 AN = 50)
                    # Lo que SAP tiene borrado es precisamente este segmento por
                    # centro (ver arriba): aunque la cabecera (H1 AJ) no venga
                    # marcada, el material necesita la misma reactivación a mano.
                    # Antes solo se avisaba por H1 AJ, y el log prometía un aviso
                    # que no salía (ni el aviso en la consola ni la ventana).
                    if clave not in self._materiales_registro_a_renumerar:
                        _fila_h1 = (getattr(self, "_fila_h1_por_codigo", None) or {}).get(clave)
                        self._materiales_registro_a_renumerar[clave] = (
                            ws.cell(row=_fila_h1, column=1).value if _fila_h1 else None)
                        _val_f = ws.cell(row=_fila_h1, column=6).value if _fila_h1 else None
                        self._materiales_registro_a_renumerar_desc[clave] = \
                            str(_val_f).strip() if _val_f else ""
                    n_an_limpiados_h2 += 1

        if n_aj_limpiados_h1 or n_an_limpiados_h2:
            _log(self._parent,
                 f"  Marca de borrado limpiada en materiales con tarifa: "
                 f"H1 col AJ = {n_aj_limpiados_h1} fila(s) | "
                 f"H2 col AN = {n_an_limpiados_h2} fila(s). "
                 f"(El Purchasing los traía marcados para borrado pero continúan "
                 f"en la tarifa; limpiar la marca no basta para que SAP los "
                 f"reactive -- ver aviso siguiente sobre gestión manual).",
                 "OK")

        # Materiales del Purchasing que NO tienen fila en la tarifa
        sin_tarifa = [c for c in codigos_existentes if c not in codigos_tarifa_set]

        if sin_tarifa:
            _log(self._parent,
                 f"  Materiales heredados sin tarifa: {len(sin_tarifa)} "
                 f"— verificando Fin validez en Hoja 3 (col J).", "INFO")

            # ── Diccionario código → (fila_h1, fin_validez_h3) ─────────────────
            #    Necesitamos:
            #      • fila de Hoja 1 donde está el código (para escribir col AJ)
            #      • fecha de Fin validez de Hoja 3 col J (para decidir automático/manual)
            #    También recuperamos la descripción (Hoja 1 col F = texto breve,
            #    índice 1-based=6) para mostrarlo en la ventana.

            # Mapa código → fila en Hoja 1 (reutiliza el mapa general construido
            # en el paso 4, ya disponible como self._fila_h1_por_codigo).
            fila_h1_por_codigo = self._fila_h1_por_codigo

            # Mapa código → (fin_validez datetime.date | None) desde Hoja 3 col J
            fin_validez_por_codigo = {}
            if self.HOJA_3 in wb.sheetnames:
                ws_h3_ref = wb[self.HOJA_3]
                for fila_row in ws_h3_ref.iter_rows(min_row=2, values_only=True):
                    # col F = índice 5 (material), col J = índice 9 (fin validez)
                    if not fila_row or len(fila_row) < 10:
                        continue
                    val_mat = fila_row[5]   # F Material
                    val_fin = fila_row[9]   # J Fin validez
                    if val_mat is None:
                        continue
                    raw_m = val_mat
                    raw_m = normalizar_codigo_sap(raw_m)
                    clave_m = str(raw_m).strip()
                    # Solo la primera aparición (una fecha por material)
                    if clave_m and clave_m not in fin_validez_por_codigo:
                        fin_validez_por_codigo[clave_m] = val_fin
            else:
                _log(self._parent,
                     f"  Hoja «{self.HOJA_3}» no disponible — "
                     "fechas de fin validez no consultadas.", "WARN")

            # ── Mapa código → descripción (Hoja 1 col F = texto breve) ─────────
            desc_por_codigo = {}
            for fila_row in ws.iter_rows(min_row=2, values_only=True):
                val_e = fila_row[4] if len(fila_row) > 4 else None
                val_f = fila_row[5] if len(fila_row) > 5 else None
                if val_e is None:
                    continue
                raw = val_e
                raw = normalizar_codigo_sap(raw)
                clave = str(raw).strip()
                if clave and clave not in desc_por_codigo:
                    desc_por_codigo[clave] = str(val_f).strip() if val_f else ""

            # ── (23 nov 2026, caso real AHUMADOS CANARIOS SA LP) Tarifa de solo unos hoteles ───────
            #  Antes, un material sin tarifa se daba de baja con H1 AJ = X, que en SAP marca el Registro Info
            #  ENTERO (todos los centros). Con una tarifa de un solo hotel (AHUMADOS LP: 34 materiales que son
            #  de las tarifas de GC-TF o FV) eso borraba en SAP precios válidos de los otros hoteles. Ahora:
            #    · si el material solo está en hoteles que NO son de esta tarifa → no se toca;
            #    · si está también en hoteles de fuera → baja solo en los hoteles de esta tarifa
            #      (H2 AN / H3 Y de esos centros; H1 AJ sin marcar), _bajas_por_centro;
            #    · si todos sus hoteles son de esta tarifa → como siempre (H1 AJ).
            self._bajas_por_centro = {}
            _activos = {c for c, _n in (getattr(self, "_centros_activos", None) or [])}
            _centros_por_mat = {}
            if _activos and self.HOJA_2 in wb.sheetnames:
                for _f in wb[self.HOJA_2].iter_rows(min_row=2, values_only=True):
                    if not _f or len(_f) < 10 or _f[9] is None or not _f[5]:
                        continue
                    _centros_por_mat.setdefault(str(normalizar_codigo_sap(_f[9])).strip(), set()).add(
                        str(_f[5]).strip())
            _fin_activos = {}
            if _activos and self.HOJA_3 in wb.sheetnames:
                for _f in wb[self.HOJA_3].iter_rows(min_row=2, values_only=True):
                    if not _f or len(_f) < 10 or _f[5] is None or str(_f[4] or "").strip() not in _activos:
                        continue
                    _fin_activos.setdefault(str(normalizar_codigo_sap(_f[5])).strip(), _f[9])
            _parciales = {}        # código → centros de esta tarifa donde se daría de baja
            _fuera_alcance = []    # códigos que solo están en hoteles de fuera de esta tarifa

            def _marcar_baja(codigo, fila_h1):
                if codigo in _parciales:
                    self._bajas_por_centro[codigo] = set(_parciales[codigo])
                else:
                    ws.cell(row=fila_h1, column=36).value = "X"   # AJ (1-based)

            # ── Clasificar: automáticos vs pendientes de decisión usuario ───────
            hoy = _dt_mod.date.today()
            pendientes_ventana = []   # materiales vigentes → ventana tkinter
            _st_automaticos    = []   # acumular bajas automáticas para resumen
            _st_omitidos       = []   # acumular omisiones (sin fila H1) para resumen

            for codigo in sin_tarifa:
                fila_h1 = fila_h1_por_codigo.get(codigo)
                if fila_h1 is None:
                    _st_omitidos.append(codigo)
                    continue

                _cm = _centros_por_mat.get(codigo, set())
                if _activos and _cm and not (_cm & _activos):
                    _fuera_alcance.append(codigo)
                    continue
                if _activos and _cm - _activos:
                    _parciales[codigo] = _cm & _activos

                val_fin = (_fin_activos.get(codigo, fin_validez_por_codigo.get(codigo))
                           if codigo in _parciales else fin_validez_por_codigo.get(codigo))

                # Normalizar la fecha de fin de validez a datetime.date
                # (antes ~15 líneas inline; consolidado en sap_helpers.py)
                fecha_fin_date = parsear_fecha_celda(val_fin)

                if fecha_fin_date is not None and fecha_fin_date < hoy:
                    # Vencido: marcar baja automáticamente
                    _marcar_baja(codigo, fila_h1)
                    _st_automaticos.append(
                        f"{codigo} (fin {fecha_fin_date.strftime('%d/%m/%Y')})")
                else:
                    # Sin fecha o vigente: acumular para decisión del usuario
                    fecha_str = (fecha_fin_date.strftime("%d/%m/%Y")
                                 if fecha_fin_date else "Sin fecha")
                    desc = desc_por_codigo.get(codigo, "")
                    pendientes_ventana.append({
                        "codigo":    codigo,
                        "desc":      desc,
                        "fecha":     fecha_str,
                        "fila_h1":   fila_h1,
                    })

            # Emitir WARN agrupado si hay omisiones (sin fila H1)
            if _st_omitidos:
                _log(self._parent,
                     f"  Sin tarifa — {len(_st_omitidos)} código(s) no encontrado(s) en Hoja1 "
                     f"(omitidos): {', '.join(_st_omitidos)}", "WARN")

            # ── Mostrar ventana para los materiales vigentes ─────────────────
            _decididas = getattr(self, "_bajas_decididas", None)
            if pendientes_ventana and _decididas is not None:
                # (v10.4.46, «Sustituir materiales») ya decidido en el RINFO exprés: sin ventana
                _st_baja_usuario = []
                for p in pendientes_ventana:
                    if p["codigo"] in _decididas:
                        _marcar_baja(p["codigo"], p["fila_h1"])
                        _st_baja_usuario.append(p["codigo"])
                _log(self._parent,
                     f"  Baja decidida en el RINFO exprés (sustituir): {', '.join(_st_baja_usuario) or 'ninguno'}.",
                     "INFO")
            elif pendientes_ventana:
                _log(self._parent,
                     f"  {len(pendientes_ventana)} material(es) vigente(s) sin tarifa "
                     "→ abriendo ventana de confirmación.", "INFO")

                # La ventana tkinter debe ejecutarse en el hilo principal.
                # Usamos after() + un Event para sincronizar el hilo secundario.
                import threading
                resultado_ventana = {}
                evento_listo      = threading.Event()

                # Resolver el widget raíz ahora (en el hilo secundario) para
                # usarlo como parent del Toplevel. _app_root es la ventana App
                # que vive toda la sesión; self._parent puede haberse destruido.
                _tk_root_local = self._app_root
                if _tk_root_local is None or not hasattr(_tk_root_local, "after"):
                    # Traversal de seguridad: subir hasta encontrar algo con .after()
                    _obj = self._parent
                    for _ in range(8):
                        if _obj is None:
                            break
                        if hasattr(_obj, "after"):
                            _tk_root_local = _obj
                            break
                        _obj = (getattr(_obj, "_app_root", None) or
                                getattr(_obj, "master",    None) or
                                getattr(_obj, "_parent",   None))

                def _abrir_ventana():
                    # ── Guard: verificar que el widget padre sigue existiendo ──
                    # Si el parent fue destruido, usamos _tk_root_local como
                    # alternativa. Si tampoco existe, ejecutamos sin ventana modal.
                    _parent_dlg = _tk_root_local
                    try:
                        if (_parent_dlg is None or
                                not hasattr(_parent_dlg, "winfo_exists") or
                                not _parent_dlg.winfo_exists()):
                            # No hay ventana válida — decisión conservadora
                            resultado_ventana["decisiones"] = [
                                {"codigo": p["codigo"], "fila_h1": p["fila_h1"], "baja": False}
                                for p in pendientes_ventana
                            ]
                            _log(self._parent,
                                 "  ⚠ Ventana sin tarifa omitida: widget padre destruido. "
                                 "Todos los materiales sin tarifa conservados (baja=False).",
                                 "WARN")
                            return
                        decisiones = _ventana_sin_tarifa(_parent_dlg, pendientes_ventana)
                        resultado_ventana["decisiones"] = decisiones
                    except Exception as exc_v:
                        _log(self._parent,
                             f"Error en ventana sin tarifa: {exc_v}", "ERROR")
                        resultado_ventana["decisiones"] = [
                            {"codigo": p["codigo"], "fila_h1": p["fila_h1"], "baja": False}
                            for p in pendientes_ventana
                        ]
                    finally:
                        evento_listo.set()

                _safe_after(_tk_root_local, _abrir_ventana)
                evento_listo.wait()   # bloquear hilo secundario hasta que el usuario decida

                _st_baja_usuario  = []
                _st_sin_fila_usr  = []
                decisiones = resultado_ventana.get("decisiones", [])
                for d in decisiones:
                    if d.get("baja"):
                        fila_h1 = d.get("fila_h1")
                        codigo  = d.get("codigo", "?")
                        if fila_h1:
                            _marcar_baja(codigo, fila_h1)
                            _st_baja_usuario.append(codigo)
                        else:
                            _st_sin_fila_usr.append(codigo)

                if _st_sin_fila_usr:
                    _log(self._parent,
                         f"  Sin tarifa — DAR BAJA solicitado pero fila_h1 desconocida "
                         f"para: {', '.join(_st_sin_fila_usr)}", "WARN")

            n_automaticos   = len(_st_automaticos)
            n_baja_usuario  = len(_st_baja_usuario) if pendientes_ventana else 0
            n_sin_decision  = len(pendientes_ventana) - n_baja_usuario
            partes_resumen  = [
                f"Sin tarifa: {len(sin_tarifa)} total",
                f"{n_automaticos} baja(s) automática(s) (vencidas)",
            ]
            if n_baja_usuario:
                partes_resumen.append(f"{n_baja_usuario} baja(s) por decisión usuario")
            if n_sin_decision > 0:
                partes_resumen.append(f"{n_sin_decision} sin decisión (conservadas)")
            if _st_automaticos:
                partes_resumen.append(f"Bajas auto: {', '.join(_st_automaticos)}")
            if _fuera_alcance:
                partes_resumen.append(
                    f"{len(_fuera_alcance)} solo en hoteles fuera de esta tarifa (no se tocan): "
                    f"{', '.join(_fuera_alcance)}")
            if self._bajas_por_centro:
                _cents = sorted({c for v in self._bajas_por_centro.values() for c in v})
                partes_resumen.append(
                    f"{len(self._bajas_por_centro)} de baja SOLO en los hoteles de esta tarifa "
                    f"({', '.join(_cents)}), no en los demás")
            _log(self._parent,
                 " | ".join(partes_resumen) + ".",
                 "OK" if sin_tarifa else "INFO")

        else:
            _log(self._parent,
                 "  Todos los materiales del Purchasing tienen correspondencia "
                 "en la tarifa — sin bajas pendientes.", "INFO")

        return sin_tarifa

    def _avisar_materiales_reactivados_bloqueados(self, wb) -> int:
        """
        Sustituye a _renumerar_materiales_reactivados() (2026-09-30, mismo
        día, dos intentos fallidos en real con el caso MELOCOTON/FRAN Y
        CHEMI):
          1) Limpiar AJ/AN y marcar Nueva (AK) conservando el número real
             de SAP en col A → "Ya existe el registro Info de compras
             NNNNNNNNNN".
          2) Renumerar el registro entero como si fuera genuinamente nuevo
             (correlativo provisional + AK/AO/Z marcados Nueva, igual que
             un material insertado por primera vez) → MISMO error, con el
             número REAL antiguo, aunque el Excel ya no lo contuviera en
             ningún sitio.

        La segunda prueba es la que descarta cualquier vía por Excel: SAP
        compara por PROVEEDOR + MATERIAL + ORGANIZACIÓN DE COMPRAS, no por
        el número que lleve la fila -- es una regla de unicidad de sus
        datos maestros, no algo que una carga masiva pueda evitar con
        ningún truco de numeración. El usuario confirmó en SAP la
        transacción correcta para este caso ("Marcar reg.info de compra
        para borrar", desmarcando sus dos casillas "Regtro-Info completo"
        e "Ind.borr.dat.org.co.") -- pero es una acción manual sobre SAP,
        fuera del alcance de esta app.

        Por eso este método YA NO toca el Excel (ni renumera ni marca
        Nueva) -- limpiar AJ/AN en el paso 4c es la única modificación que
        se hace, y solo para que la carga no arrastre una marca de borrado
        obsoleta si algún día SAP sí deja reactivarlo por esta vía. Aquí
        solo se avisa con claridad de qué materiales/registros necesitan
        esa gestión manual, para que el usuario no suba a ciegas una carga
        que SAP va a rechazar con toda seguridad.
        """
        materiales = getattr(self, "_materiales_registro_a_renumerar", None)
        if not materiales:
            return 0

        centros_por_mat = getattr(self, "_materiales_centros_borrado", {})
        detalle = "; ".join(
            f"{mat} (antes {reg}, centro(s) "
            f"{', '.join(centros_por_mat.get(mat, [])) or '?'})"
            for mat, reg in materiales.items())
        _log(self._parent,
             f"  ⚠ {len(materiales)} material(es) con tarifa activa que el "
             f"Purchasing traía marcado(s) para borrado (Registro info "
             f"completo): {detalle}. Confirmado en real que SAP rechaza "
             f"tanto reactivar el número existente como crear uno nuevo "
             f"para el mismo proveedor+material+organización -- hay que "
             f"reactivarlos a mano en SAP antes o después de esta carga, "
             f"con la transacción \"Marcar reg.info de compra para borrar\" "
             f"(desmarcando sus dos casillas de borrado, para cada centro "
             f"afectado). Hasta entonces, sus precios NO estarán disponibles "
             f"para pedidos nuevos aunque este RINFO se cargue sin errores "
             f"en el resto de materiales.",
             "WARN")
        return len(materiales)

    def _propagar_borrado_h1_a_h2_h3(self, wb, ws) -> None:
        """Paso 6b-bis (extraido de _ejecutar): cualquier material con
        AJ='X' en Hoja1 (baja automatica o por decision del usuario)
        propaga la marca de borrado a Hoja2 (col AN) y Hoja3 (col Y) en
        todas sus filas, y cierra col J (Fin validez) solo en la fila mas
        reciente de cada grupo (material, centro).

        No devuelve nada: escribe directamente sobre wb/ws (mismos objetos
        que el resto de _ejecutar) y sobre self._audit['materiales_baja'].
        Ninguna variable local de este bloque se usaba fuera de el.
        """
        # ── 6b-bis: Propagar borrado H1 → H2 y H3 ────────────────────────────
        #
        #  Cualquier material que tenga AJ = 'X' en Hoja 1 (ya sea por baja
        #  automática por fecha vencida o por decisión del usuario) debe tener
        #  la marca de borrado también en:
        #    · Hoja 2 col AN (40) — «Organización de compras marcada para borrado»
        #    · Hoja 3 col Y  (25) — «Indicador borrado»
        #  en TODAS sus filas (una por cada centro).
        #  Si el material no tiene filas en H2/H3 (caso marginal) se omite sin
        #  error, ya que SAP no puede dar de baja lo que no existe en esas hojas.

        self._barra("set", "Propagando borrado H1 → H2/H3...", 55, 100)

        # 1. Construir set de claves con AJ=X en H1
        materiales_baja_h1 = set()
        for fila_row in ws.iter_rows(min_row=2):
            val_e  = fila_row[4].value  if len(fila_row) > 4  else None
            val_aj = fila_row[35].value if len(fila_row) > 35 else None
            if val_aj == "X" and val_e is not None:
                raw = val_e
                raw = normalizar_codigo_sap(raw)
                materiales_baja_h1.add(str(raw).strip())

        # (23 nov 2026) Bajas solo en los hoteles de esta tarifa (ver _limpiar_marca_aj_heredados)
        bajas_por_centro = getattr(self, "_bajas_por_centro", None) or {}

        def _de_baja(mat, centro):
            return mat in materiales_baja_h1 or centro in bajas_por_centro.get(mat, ())

        self._audit["materiales_baja"] = set(materiales_baja_h1) | set(bajas_por_centro)

        n_marcados_h2 = 0
        n_marcados_h3 = 0

        # 2. Marcar en H2 col AN (índice 1-based = 40)
        if (materiales_baja_h1 or bajas_por_centro) and self.HOJA_2 in wb.sheetnames:
            ws_h2_baja = wb[self.HOJA_2]
            COL_AN_H2 = 40   # AN — «Organización de compras marcada para borrado»
            for fila_row in ws_h2_baja.iter_rows(min_row=2):
                val_j = fila_row[9].value if len(fila_row) > 9 else None
                if val_j is None:
                    continue
                raw = val_j
                raw = normalizar_codigo_sap(raw)
                _centro_h2 = str(fila_row[5].value or "").strip() if len(fila_row) > 5 else ""
                if _de_baja(str(raw).strip(), _centro_h2):
                    ws_h2_baja.cell(
                        row=fila_row[0].row, column=COL_AN_H2).value = "X"
                    n_marcados_h2 += 1

        # 3. Marcar en H3 col Y (índice 1-based = 25) y cerrar col J
        #
        #  Estrategia para materiales con UNA o VARIAS filas por centro:
        #
        #    a) col Y = "X" se escribe en TODAS las filas del material (cualquier centro).
        #
        #    b) col J (Fin validez) solo se cierra en la fila MÁS RECIENTE de cada
        #       grupo (material + centro), es decir la de mayor col I (Inicio validez).
        #       El cierre se aplica únicamente si esa J está vacía o es >= hoy.
        #       Valor de cierre: fecha_inicio_nueva - 1 día.
        #
        #    c) Las filas anteriores del mismo grupo (históricas) se dejan intactas
        #       en col J. El paso 10a (_ajustar_fechas_fin_h3) las encadenará
        #       correctamente después: a cada una le pondrá J = Inicio_siguiente - 1 día,
        #       garantizando que no haya solapamientos ni huecos entre períodos.
        #
        #    Separar ambas responsabilidades evita que este paso sobrescriba fechas
        #    históricas con el mismo valor de cierre, lo que confundiría a
        #    _ajustar_fechas_fin_h3 y generaría períodos con J <= I en SAP.
        #
        #  La col I (Inicio validez) nunca se modifica en ningún caso.

        if (materiales_baja_h1 or bajas_por_centro) and self.HOJA_3 in wb.sheetnames:
            ws_h3_baja = wb[self.HOJA_3]
            COL_Y_H3 = 25    # Y  — «Indicador borrado»
            COL_J_H3 = 10    # J  — «Fin validez»

            # ── Calcular fecha de cierre: día anterior al inicio de la nueva tarifa.
            # Si _fecha_inicio no se puede parsear, se usa ayer como fallback seguro.
            # (parseo consolidado en sap_helpers.py; antes ~15 líneas propias aquí)
            _hoy_bis = _dt_mod.date.today()
            _fecha_inicio_parsed = (
                parsear_fecha_celda(self._fecha_inicio) if self._fecha_inicio else None)
            _fecha_cierre_h3: _dt_mod.date = (
                (_fecha_inicio_parsed - _dt_mod.timedelta(days=1))
                if _fecha_inicio_parsed is not None
                else (_hoy_bis - _dt_mod.timedelta(days=1))
            )

            _str_cierre_h3 = _fecha_cierre_h3.strftime("%d.%m.%Y")

            # Antes definida aquí mismo; consolidada en sap_helpers.py junto
            # con las otras 4 copias idénticas del proyecto (ver ese módulo).
            _parse_date_bis = parsear_fecha_celda

            # ── 1ª pasada: recopilar todas las filas de materiales en baja,
            #    agrupadas por (material, centro) para identificar la más reciente.
            #    Estructura: { (mat, centro): [ {row, cell_y, cell_j, fecha_i, fecha_j}, ... ] }
            from collections import defaultdict as _defdict
            _grupos_baja: dict = _defdict(list)

            for fila_row in ws_h3_baja.iter_rows(min_row=2):
                val_f = fila_row[5].value if len(fila_row) > 5 else None
                if val_f is None:
                    continue
                raw_f = val_f
                raw_f = normalizar_codigo_sap(raw_f)
                clave_mat = str(raw_f).strip()
                val_e = fila_row[4].value if len(fila_row) > 4 else None
                clave_centro = str(val_e).strip() if val_e is not None else ""
                if not _de_baja(clave_mat, clave_centro):
                    continue

                _grupos_baja[(clave_mat, clave_centro)].append({
                    "row":    fila_row[0].row,
                    "cell_y": fila_row[24] if len(fila_row) > 24 else None,
                    "cell_j": fila_row[9]  if len(fila_row) > 9  else None,
                    "fecha_i": _parse_date_bis(fila_row[8].value  if len(fila_row) > 8  else None),
                    "fecha_j": _parse_date_bis(fila_row[9].value  if len(fila_row) > 9  else None),
                })

            # ── 2ª pasada: marcar col Y en todas las filas; cerrar col J solo en
            #    la fila más reciente (mayor fecha_i) de cada grupo.
            n_j_cerradas_h3 = 0

            for (mat, centro), filas in _grupos_baja.items():
                # Ordenar por fecha_i desc: None al final (período sin inicio conocido)
                filas_ord = sorted(
                    filas,
                    key=lambda r: (r["fecha_i"] is None, r["fecha_i"]),
                    reverse=True,
                )
                fila_reciente = filas_ord[0]   # la de mayor col I

                for fi in filas:
                    # a) Marcar indicador borrado en TODAS
                    if fi["cell_y"] is not None:
                        ws_h3_baja.cell(row=fi["row"], column=COL_Y_H3).value = "X"
                        n_marcados_h3 += 1

                # b) Cerrar col J solo en la fila más reciente, si está vigente o
                #    vacía Y empieza antes (o el mismo día) que la fecha de cierre:
                #    si empieza DESPUÉS, el cierre dejaría fin < inicio (período
                #    invertido, caso MELOCOTON 2026-10-06) -> no se toca.
                fj = fila_reciente["fecha_j"]
                if debe_cerrar_fin_validez(fila_reciente["fecha_i"], fj,
                                           _hoy_bis, _fecha_cierre_h3):
                    if fila_reciente["cell_j"] is not None:
                        ws_h3_baja.cell(
                            row=fila_reciente["row"],
                            column=COL_J_H3).value = _str_cierre_h3
                        n_j_cerradas_h3 += 1

        if materiales_baja_h1 or bajas_por_centro:
            _log(self._parent,
                 f"  Borrado propagado: {len(materiales_baja_h1)} material(es) en todos sus hoteles"
                 + (f" + {len(bajas_por_centro)} solo en los hoteles de esta tarifa" if bajas_por_centro else "")
                 + " "
                 f"→ {n_marcados_h2} fila(s) H2 col AN | "
                 f"{n_marcados_h3} fila(s) H3 col Y "
                 f"({n_j_cerradas_h3} col J cerrada(s) en fila más reciente"
                 f" → {_str_cierre_h3}; resto encadenado por paso 10a).", "OK")
