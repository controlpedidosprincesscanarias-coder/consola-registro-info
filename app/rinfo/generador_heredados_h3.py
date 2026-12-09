# -*- coding: utf-8 -*-
"""
generador_heredados_h3.py
Periodos de precio heredados del Purchasing en la hoja 3 (pasos 6a-6c): índices, solapamientos y actualización.

Mixin de GeneradorDesdeExistente (app/rinfo/generador_existente.py), separado en la v10.4.72 sin cambiar el
código de ningún método (comprobado con la huella de cada método).

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.
"""

import datetime as _dt_mod
from dataclasses import dataclass, field
from app.comun.sap_helpers import (
    parsear_fecha_celda,
    formatear_fecha_dmy,
    clave_pir_h3,
    material_de_clave_pir,
    formatear_clave_pir,
)
from app.rinfo.comun_rinfo import (
    _LogAgrupado,
    _LogPorMaterial,
    _eliminar_filas_agrupadas,
    _log,
)


@dataclass
class _EstadoIndicesH3:
    """
    Estado compartido entre _construir_indices_h3_heredados() (PRIORIDAD 2)
    y _aplicar_actualizaciones_h3_heredados() (PRIORIDAD 1) del paso 6c.

    Agrupar aquí las ~10 estructuras que antes eran variables sueltas
    (5 índices por clave PIR, 5 contadores, 1 lista, 1 dict de retorno y
    4 dicts de warnings) es lo que permite trocear el bucle de 619 líneas
    de forma segura: un solo objeto va y viene entre las dos fases, en vez
    de ~15 parámetros sueltos -- que es justo el tipo de contrato donde ya
    se coló una fuga real antes (ver HISTORIAL, filas_prod en el punto 2
    del roadmap). Con un solo objeto, olvidarse de un campo es un
    AttributeError inmediato en pruebas, no un silencio en producción.
    """
    periodos_h3: dict = field(default_factory=dict)
    precio_heredado_h3: dict = field(default_factory=dict)
    i_heredada_h3: dict = field(default_factory=dict)
    j_heredada_h3: dict = field(default_factory=dict)
    fila_mas_reciente_h3: dict = field(default_factory=dict)
    absorbidas_con_tarifa: dict = field(default_factory=dict)
    filas_a_eliminar_6c: list = field(default_factory=list)
    n_solo_fecha: int = 0
    n_precio_y_fecha: int = 0
    n_solapamiento: int = 0
    n_reduccion: int = 0
    n_sin_fecha_heredada: int = 0
    warn_solap: dict = field(default_factory=dict)
    warn_gap: dict = field(default_factory=dict)
    warn_reduccion: dict = field(default_factory=dict)
    warn_sin_parsear: dict = field(default_factory=dict)

class GeneradorHeredadosH3:
    """Parte de GeneradorDesdeExistente (v10.4.72): Periodos de precio heredados del Purchasing en la hoja 3 (pasos
    6a-6c): índices, solapamientos y actualización. Métodos copiados tal cual de generador_existente.py; se usan
    siempre como self.metodo()."""

    def _construir_indices_h3_heredados(self, ws_h3_act,
                                         heredados_con_match) -> "_EstadoIndicesH3":
        """
        PRIORIDAD 2 (extraída de _actualizar_h3_heredados): recorre Hoja 3
        UNA vez y construye, por clave SAP PIR completa (Registro_info,
        Org_compras, Material, Centro), todos los períodos heredados y el
        más reciente de cada clave. También detecta materiales con tarifa
        activa que nunca tuvieron ninguna fila en Hoja 3 (hueco ya presente
        en el Purchasing original) y los deja preparados en
        estado.absorbidas_con_tarifa, listos para que el paso 9b les genere
        su fila.

        Devuelve el _EstadoIndicesH3 que después mutará
        _aplicar_actualizaciones_h3_heredados() (PRIORIDAD 1).
        """
        _clave_pir_h3 = clave_pir_h3
        _a_date_h3 = parsear_fecha_celda

        estado = _EstadoIndicesH3()

        # ── PRIORIDAD 2: leer Hoja 3 agrupando por clave SAP completa ────────
        #
        #  Clave SAP PIR correcta: (Registro_info, Org_compras, Material, Centro)
        #  que corresponde a las columnas (A=1, D=4, E=5, F=6) de Hoja 3,
        #  es decir índices 0-based (0, 3, 4, 5).
        #
        #  Usar solo (material, centro) era insuficiente: el mismo material puede
        #  tener condiciones para distintos proveedores u organizaciones de compra,
        #  y mezclarlas produce solapamientos fantasma o actualizaciones cruzadas.
        #
        #  estado.precio_heredado_h3, i/estado.j_heredada_h3, estado.fila_mas_reciente_h3 ahora se
        #  indexan por esta clave de 4 campos (tupla de str).

        # Antes definidas aquí mismo; consolidadas en sap_helpers.py
        # (lógica pura, sin dependencias de self/wb/ws).
        _clave_pir_h3 = clave_pir_h3

        # ── Punto D: guardar TODOS los períodos heredados por clave PIR ──────
        #
        #  La lógica anterior guardaba solo el período con la I (inicio) más
        #  reciente por clave PIR. Esto dejaba sin detectar solapamientos entre
        #  la nueva tarifa y períodos intermedios o antiguos:
        #
        #    Período 1:  01.01.2023 – 31.12.2023   (antiguo)
        #    Período 2:  01.01.2024 – 31.12.2024   (intermedio)   ← no se comprobaba
        #    Período 3:  01.01.2025 – 31.12.2025   (más reciente) ← único guardado
        #    Nueva tarifa: 15.06.2024 – 31.12.2026
        #      → solapamiento con P2 y P3; P2 quedaba sin cerrar
        #
        #  Ahora se guardan TODOS los períodos en una lista ordenada por I.
        #  La detección de solapamiento itera sobre todos y cierra cada uno
        #  que solape con el nuevo rango [I_nueva, J_nueva].
        #
        #  Estructura:
        #    estado.periodos_h3[clave_pir] = [
        #        {"i": date|None, "j": date|None, "precio": val, "row": int, "cell_j": cell},
        #        ...  (ordenados por i ascendente)
        #    ]
        #    estado.precio_heredado_h3[clave_pir]   = precio del período más reciente
        #    estado.fila_mas_reciente_h3[clave_pir] = fila del período más reciente
        #    estado.i_heredada_h3[clave_pir]        = I del más reciente (compatibilidad)
        #    estado.j_heredada_h3[clave_pir]        = J del más reciente (compatibilidad)

        estado.periodos_h3          = {}   # clave_pir → lista de dicts de período
        estado.precio_heredado_h3   = {}   # clave_pir → precio período más reciente
        estado.i_heredada_h3        = {}   # clave_pir → date | None (más reciente)
        estado.j_heredada_h3        = {}   # clave_pir → date | None (más reciente)
        estado.fila_mas_reciente_h3 = {}   # clave_pir → fila (1-based) del más reciente

        for fila_row in ws_h3_act.iter_rows(min_row=2):
            if len(fila_row) < 15:
                continue
            clave_pir = _clave_pir_h3(fila_row)
            if clave_pir is None or not clave_pir[2]:
                continue
            d_i   = _a_date_h3(fila_row[8].value)   # col I
            d_j   = _a_date_h3(fila_row[9].value)   # col J
            precio = fila_row[14].value              # col O
            fila_n = fila_row[8].row                 # número de fila real
            periodo = {"i": d_i, "j": d_j, "precio": precio,
                       "row": fila_n, "cell_j": fila_row[9]}
            if clave_pir not in estado.periodos_h3:
                estado.periodos_h3[clave_pir] = []
            estado.periodos_h3[clave_pir].append(periodo)
            # Mantener el más reciente para compatibilidad con el resto del código
            if clave_pir not in estado.i_heredada_h3 or (
                    d_i is not None and (
                        estado.i_heredada_h3[clave_pir] is None or
                        d_i > estado.i_heredada_h3[clave_pir])):
                estado.precio_heredado_h3[clave_pir]   = precio
                estado.i_heredada_h3[clave_pir]         = d_i
                estado.j_heredada_h3[clave_pir]         = d_j
                estado.fila_mas_reciente_h3[clave_pir]  = fila_n

        # Ordenar cada clave por I ascendente (None al final)
        for clave_pir in estado.periodos_h3:
            estado.periodos_h3[clave_pir].sort(
                key=lambda p: (p["i"] is None, p["i"]))

        estado.n_solo_fecha         = 0
        estado.n_precio_y_fecha     = 0
        estado.n_solapamiento       = 0   # overlap universal — período cerrado
        estado.n_reduccion          = 0   # precio igual, J_nueva < J_heredada
        estado.n_sin_fecha_heredada = 0   # sin fechas heredadas → actualización directa

        # Filas con absorción TOTAL en paso 6c (Punto D):
        # se acumulan y se eliminan al final en orden inverso.
        estado.filas_a_eliminar_6c: list[int] = []

        # Claves PIR absorbidas totalmente que tienen match en la tarifa.
        # Estructura: {(reg_info, org, material, centro): True}
        # Se usa después del borrado para generar las filas H2/H3 faltantes
        # (un material absorbido que sigue en tarifa necesita su fila nueva).
        estado.absorbidas_con_tarifa: dict = {}

        # ── Materiales con match en tarifa que NUNCA tuvieron ninguna
        #    fila en Hoja 3 (hueco de datos ya presente en el Purchasing
        #    original, no causado por este proceso: el material existe en
        #    Hoja1/Hoja2 pero no tenía ninguna condición de precio previa).
        #    Sin este bloque, esos materiales se quedaban con precio en
        #    Hoja1/Hoja2 pero SIN NINGUNA fila en Hoja3 — es decir, sin la
        #    condición de precio que SAP necesita para aplicarlo.
        #    Se reutiliza el mismo mecanismo de estado.absorbidas_con_tarifa /
        #    _generar_filas_absorbidas_con_tarifa: para esa función da
        #    igual si la fila nueva hace falta porque se absorbió una
        #    existente o porque nunca hubo ninguna — el resultado que
        #    necesita generar es el mismo.
        _materiales_en_periodos_h3 = {clave[2] for clave in estado.periodos_h3}
        _materiales_sin_ninguna_fila_h3 = (
            heredados_con_match - _materiales_en_periodos_h3)
        if _materiales_sin_ninguna_fila_h3:
            _log(self._parent,
                 f"  ⚠ {len(_materiales_sin_ninguna_fila_h3)} material(es) "
                 f"con tarifa activa nunca tuvieron ninguna fila en Hoja 3 "
                 f"(hueco ya presente en el Purchasing original) — "
                 f"generando fila nueva: "
                 f"{', '.join(sorted(_materiales_sin_ninguna_fila_h3))}",
                 "WARN")
            for _mat_sin_h3 in _materiales_sin_ninguna_fila_h3:
                for _cod_centro, _ in self._centros_activos:
                    estado.absorbidas_con_tarifa[("", "IC00", _mat_sin_h3, _cod_centro)] = True

        # ── Materiales con tarifa que SÍ tienen filas en Hoja 3, pero no en
        #    TODOS los centros activos (hueco por CENTRO, no por material).
        #
        #    BUG REAL corregido (2026-09-28, caso real FRAN Y CHEMI SL,
        #    material 10101531 y otros 5): el bloque de arriba razona solo
        #    a nivel de material -- un material con condiciones de precio en
        #    0810 pero ninguna en 0910 no se detectaba (su material sí
        #    aparece en periodos_h3), así que el RINFO salía con la fila de
        #    Hoja 2 de 0910 pero sin su condición de precio en Hoja 3. El
        #    hueco venía ya en el Purchasing original (6 de 268
        #    combinaciones material×centro), pero como Hoja 2 sí añade
        #    filas para todo material de tarifa × centro activo, Hoja 3
        #    debe tener también su precio en cada uno de ellos.
        #    Mismo mecanismo (absorbidas_con_tarifa → paso 9b → paso 10):
        #    no duplica Hoja 2 si ya existe y el paso 10 deduplica por
        #    clave completa, así que es seguro solaparlo con otros orígenes.
        _pares_en_periodos_h3 = {(clave[2], clave[3]) for clave in estado.periodos_h3}
        _huecos_por_centro: dict = {}
        for _mat_c in sorted(heredados_con_match - _materiales_sin_ninguna_fila_h3):
            for _cod_centro, _ in self._centros_activos:
                if (_mat_c, _cod_centro) not in _pares_en_periodos_h3:
                    _huecos_por_centro.setdefault(_mat_c, []).append(_cod_centro)
                    estado.absorbidas_con_tarifa[("", "IC00", _mat_c, _cod_centro)] = True
        if _huecos_por_centro:
            _n_huecos = sum(len(v) for v in _huecos_por_centro.values())
            _detalle_huecos = "; ".join(
                f"{m} ({','.join(cs)})" for m, cs in _huecos_por_centro.items())
            _log(self._parent,
                 f"  ⚠ {_n_huecos} combinación(es) material×centro con tarifa "
                 f"activa sin ninguna fila en Hoja 3 (hueco ya presente en el "
                 f"Purchasing original: el material tiene precio en otros "
                 f"centros pero no en éstos) — generando fila nueva: "
                 f"{_detalle_huecos}", "WARN")

        return estado


    def _aplicar_actualizaciones_h3_heredados(
            self, wb, ws, ws_h3_act, estado, heredados_con_match,
            dic_tarifa, d_inicio_nueva, d_fin_nueva) -> dict:
        """
        PRIORIDAD 1 (extraída de _actualizar_h3_heredados): recorre Hoja 3
        una SEGUNDA vez y aplica la actualización de fechas/precio a cada
        fila heredada con match en la tarifa nueva, usando los índices ya
        construidos en `estado` por _construir_indices_h3_heredados()
        (PRIORIDAD 2). Muta `estado` en el proceso (contadores, filas a
        eliminar, dicts de warnings, y estado.absorbidas_con_tarifa) y,
        al terminar, elimina físicamente las filas absorbidas totalmente y
        vuelca los WARNs agrupados en el log -- idéntico comportamiento al
        bloque inline original, solo que ahora opera sobre `estado` en vez
        de variables sueltas.

        Devuelve estado.absorbidas_con_tarifa (dict) para el paso 9b --
        mismo contrato de salida que ya exponía _actualizar_h3_heredados().
        """
        # Antes definidas aquí mismo; consolidadas en sap_helpers.py.
        # (necesarias también aquí: esta fase vuelve a recorrer Hoja 3 y
        #  reconstruye la misma clave PIR por fila, y usa _mat_de_clave al
        #  consolidar self._audit al final del proceso).
        _clave_pir_h3 = clave_pir_h3
        _mat_de_clave = material_de_clave_pir
        _date_a_str_h3 = formatear_fecha_dmy
        _fmt_clave = formatear_clave_pir

        # ── Helper: marcar NUEVO=X solo ante cambio REAL respecto al ──────
        #  Purchasing original (regla: NUEVO se reserva a SAP procesando
        #  algo distinto). Se marca ÚNICAMENTE en:
        #    · Hoja 3 col Z  (26) — fila concreta que se actualiza in-place.
        #
        #  IMPORTANTE — Hoja 1 col AK (37) NUNCA se marca aquí. AK=X en
        #  Hoja 1 está reservado EXCLUSIVAMENTE para materiales que NO
        #  existían en el Purchasing original (ver _rellenar_h1_nuevas_filas).
        #  Un material heredado puede tener cambios reales de precio/fecha
        #  en Hoja 3 sin que eso implique marcar su fila de Hoja 1 como
        #  "Nueva" — la fila de Hoja 1 ya existía y sigue existiendo.
        #
        #  EXCEPCIÓN: si el material está marcado para baja (AJ=X en Hoja1,
        #  detectado en el paso 6b ANTERIOR a este bloque), NUEVO se deja
        #  vacío — regla 4: BORRAR y NUEVO son mutuamente excluyentes.
        #  El propio material queda registrado en materiales_modificados
        #  para el resumen final, independientemente de si hay baja.
        COL_AJ_H1_0BASED = 35   # AJ Hoja1 (1-based 36) — marca de baja
        COL_Z_H3         = 26  # Z  Hoja3 (1-based)     — marca NUEVO

        def _material_en_baja(clave_m: str) -> bool:
            fila_h1 = self._fila_h1_por_codigo.get(clave_m)
            if fila_h1 is None:
                return False
            val_aj = ws.cell(row=fila_h1, column=COL_AJ_H1_0BASED + 1).value
            return str(val_aj).strip().upper() == "X" if val_aj is not None else False

        def _marcar_modificado(clave_m: str, fila_h3_num: int) -> None:
            self._audit["materiales_modificados"].add(clave_m)
            if _material_en_baja(clave_m):
                return   # regla 4 — BORRAR excluye NUEVO
            ws_h3_act.cell(row=fila_h3_num, column=COL_Z_H3).value = "X"
        # ── PRIORIDAD 1: overlap universal ────────────────────────────────
        #
        #  Lógica anterior (3 casos A/B/C):
        #    CASO A  I_nueva <= I_her                 → NO tocar (dejaba registro sin resolver)
        #    CASO B  I_her < I_nueva <= J_her         → cerrar J_her = I_nueva - 1
        #    CASO C  I_nueva > J_her                  → actualización directa
        #
        #  Lógica nueva — overlap universal:
        #    Hay solapamiento si los dos intervalos se superponen en cualquier punto:
        #      [I_her, J_her] ∩ [I_nueva, J_nueva] ≠ ∅
        #    Condición equivalente (negada = sin solapamiento):
        #      J_her < I_nueva  OR  J_nueva < I_her
        #    Si hay solapamiento → cerrar J_her = I_nueva - 1 (sea cual sea la relación).
        #    Esto cubre tanto el antiguo CASO A como el B, sin dejar registros "sin tocar".
        #
        #  Precio igual vs. distinto solo determina si se actualiza col O (precio):
        #    · Precio igual   → solo J (extensión/reducción de vigencia)
        #    · Precio distinto → I + J + O (nuevo período)

        # Guard de deduplicación para la rama PRECIO DISTINTO (Punto D):
        # garantiza que cada clave PIR se procese una sola vez aunque tenga
        # varias filas físicas heredadas en Hoja 3 (varios períodos históricos).
        # Sin este guard, el bloque "Punto D" se ejecutaría una vez por cada
        # fila física que comparta la clave, duplicando entradas en
        # estado.filas_a_eliminar_6c y corrompiendo el borrado posterior (delete_rows
        # con el mismo número de fila más de una vez borra filas distintas
        # tras el primer desplazamiento de índices).
        _claves_precio_distinto_procesadas: set = set()

        # Agrupadores de log: condensan las líneas repetitivas (una por
        # centro, hasta 10 por material) en una única línea resumen.
        # (19 nov 2026, petición de Víctor: «mucho log amarillo») Estos dos no piden hacer nada: una línea
        # informativa al final con los materiales, no una línea amarilla por material.
        _agr_j_omitida    = _LogPorMaterial(
            self._parent, "sin cambios: su periodo ya lo cubre una tarifa posterior con el mismo precio")
        _agr_absorcion_6c = _LogPorMaterial(
            self._parent, "con el periodo heredado igual o dentro del nuevo: se sustituye por el nuevo")
        # (18 nov 2026) Periodo posterior solapado (CASO C): agrupado por material. Su
        # aviso anterior («cierre inválido evitado») salió 9.540 veces en CASA DELFIN
        # (16-11), una línea por fila, y el paso 6c tardó ~64 min.
        _agr_inicio_retrasado_6c = _LogAgrupado(self._parent)

        # ── Estado heredado incoherente: periodos solapados con otro precio ──
        #
        # BUG REAL corregido (2026-10-06, caso real FRAN Y CHEMI SL /
        # ESCAROLA 10101544): la decisión "MISMO PRECIO" comparaba la
        # tarifa SOLO con el precio del período más reciente (el de mayor
        # inicio). El Purchasing de ese día traía la escarola con dos filas
        # de octubre incoherentes -- 31.10→31.10 @1,80 y 01.10→30.10 @1,50
        # (restos de varias cargas repetidas del mismo RINFO que SAP había
        # ido recortando por su cuenta) -- y la tarifa decía 1,80 para todo
        # octubre. El "más reciente" por inicio era la de 1 día @1,80, igual
        # que la tarifa, así que se daba por buen precio y no se miraba nada
        # más: el 1,50 siguió cubriendo 30 de los 31 días sin ningún aviso.
        # Ahora "mismo precio" exige además que NINGÚN período heredado que
        # solape con [I_nueva, J_nueva] tenga un precio distinto; si lo hay,
        # se trata como cambio de precio (los períodos solapados quedan
        # absorbidos y se genera la fila correcta). En datos coherentes
        # (sin solapes con otro precio) el resultado es idéntico al de antes.
        _claves_incoherentes: set = set()

        def _precios_iguales(a, b) -> bool:
            try:
                return abs(float(a) - float(b)) < 0.005
            except (TypeError, ValueError):
                return a == b

        def _solapa_con_precio_distinto(clave_pir, precio_nuevo) -> bool:
            if precio_nuevo is None or d_inicio_nueva is None:
                return False
            for per in estado.periodos_h3.get(clave_pir, []):
                d_i_per, d_j_per = per["i"], per["j"]
                if d_i_per is None:
                    continue
                sin_solap = (
                    (d_j_per is not None and d_j_per < d_inicio_nueva) or
                    (d_fin_nueva is not None and d_fin_nueva < d_i_per))
                if sin_solap:
                    continue
                if not _precios_iguales(per["precio"], precio_nuevo):
                    _claves_incoherentes.add(clave_pir)
                    return True
            return False

        # Recorrer Hoja 3 fila a fila y aplicar la actualización
        for fila_row in ws_h3_act.iter_rows(min_row=2):
            if len(fila_row) < 15:
                continue
            clave_pir = _clave_pir_h3(fila_row)
            if clave_pir is None or not clave_pir[2]:
                continue
            clave_m = clave_pir[2]   # solo el campo Material para cruce con tarifa

            if clave_m not in heredados_con_match:
                continue

            precio_nuevo    = dic_tarifa.get(clave_m)
            precio_heredado = estado.precio_heredado_h3.get(clave_pir)
            fila_num        = fila_row[5].row

            if (precio_nuevo == precio_heredado
                    and not _solapa_con_precio_distinto(clave_pir, precio_nuevo)):
                # ── MISMO PRECIO: solo actualizar Fin validez (col J) ─────
                # Actualizar únicamente la fila más reciente (mayor I) de esta clave.
                fila_mas_rec = estado.fila_mas_reciente_h3.get(clave_pir)
                if fila_mas_rec is not None and fila_num != fila_mas_rec:
                    continue   # fila histórica — no tocar
                # GUARD: evitar periodo inválido (Inicio > nuevo Fin).
                # Ocurre cuando self._fecha_fin cae antes del Inicio de la fila
                # más reciente (ej. tarifa anterior con fecha_fin < I_heredado).
                d_i_mas_rec = estado.i_heredada_h3.get(clave_pir)
                if d_fin_nueva is not None and d_i_mas_rec is not None                             and d_fin_nueva < d_i_mas_rec:
                    _agr_j_omitida.registrar(
                        clave=("j_omitida_6c", clave_m, d_i_mas_rec),
                        fila=fila_num, centro=clave_pir[3], nivel="WARN",
                        plantilla=("  H3 material {mat}: actualización J omitida "
                                   "en paso 6c (mismo precio) — fecha_fin={fecha_fin} "
                                   "< I_heredado={i_heredado}. Periodo ya cubierto "
                                   "por tarifa posterior — {resumen}."),
                        mat=clave_m, fecha_fin=self._fecha_fin, i_heredado=d_i_mas_rec)
                    self._audit["materiales_sin_cambios"].add(clave_m)
                    continue
                ws_h3_act.cell(row=fila_num, column=10, value=self._fecha_fin)
                estado.n_solo_fecha += 1
                # Cambio real solo si la fecha fin difiere de la heredada.
                d_j_actual_mat = estado.j_heredada_h3.get(clave_pir)
                if d_j_actual_mat != d_fin_nueva:
                    _marcar_modificado(clave_m, fila_num)
                else:
                    self._audit["materiales_sin_cambios"].add(clave_m)
                d_j_her_mat = estado.j_heredada_h3.get(clave_pir)
                if d_fin_nueva is not None and d_j_her_mat is not None                             and d_fin_nueva < d_j_her_mat:
                    estado.n_reduccion += 1
                    if clave_pir not in estado.warn_reduccion:
                        estado.warn_reduccion[clave_pir] = (self._fecha_fin, d_j_her_mat)

            else:
                # ── GUARD: procesar cada clave PIR una sola vez ───────────
                #  El bucle externo recorre FILAS físicas de Hoja 3, pero una
                #  misma clave PIR (proveedor|org|material|centro) puede tener
                #  varias filas heredadas (varios períodos históricos). Sin
                #  este guard, el bloque de abajo (que ya opera sobre TODOS
                #  los períodos de la clave vía estado.periodos_h3[clave_pir]) se
                #  repetiría una vez por cada fila física que comparta la
                #  clave, duplicando entradas en estado.filas_a_eliminar_6c y
                #  corrompiendo el borrado posterior (delete_rows con el
                #  mismo número de fila más de una vez borra filas distintas
                #  tras el primer desplazamiento de índices).
                if clave_pir in _claves_precio_distinto_procesadas:
                    continue
                _claves_precio_distinto_procesadas.add(clave_pir)

                # ── PRECIO DISTINTO: overlap universal ────────────────────
                #
                #  Independientemente de si I_nueva cae antes, dentro o después
                #  del período heredado, la acción correcta es siempre la misma:
                #
                #  · Si hay solapamiento ([I_her,J_her] ∩ [I_nueva,J_nueva] ≠ ∅):
                #      J_her = I_nueva - 1  (cerrar el período anterior)
                #      La fila nueva con el nuevo precio se añadirá al final (paso 10).
                #
                #  · Si no hay solapamiento (J_her < I_nueva):
                #      Actualización directa de I, J y precio en la fila heredada.
                #      Se comprueba gap (días sin cobertura de precio).
                #
                #  · Si no hay fechas heredadas: actualización directa sin aviso.
                #
                #  Esta lógica unificada elimina el antiguo CASO A (solapamiento total
                #  "sin tocar") que dejaba registros con precio vigente solapado en SAP,
                #  causando errores en la carga masiva o condiciones duplicadas.

                d_i_her = estado.i_heredada_h3.get(clave_pir)
                d_j_her = estado.j_heredada_h3.get(clave_pir)

                if d_inicio_nueva is None:
                    # Sin fecha nueva válida: actualización directa (caso raro).
                    # Se aplica a TODAS las filas físicas de la clave (no solo
                    # fila_num), ya que el guard de arriba garantiza una sola
                    # pasada por clave_pir.
                    for per in estado.periodos_h3.get(clave_pir, [{"row": fila_num}]):
                        _fila_per = per["row"]
                        ws_h3_act.cell(row=_fila_per, column=9,  value=self._fecha_inicio)
                        ws_h3_act.cell(row=_fila_per, column=10, value=self._fecha_fin)
                        if precio_nuevo is not None:
                            ws_h3_act.cell(row=_fila_per, column=15, value=precio_nuevo)
                        _marcar_modificado(clave_m, _fila_per)
                    estado.n_precio_y_fecha += 1
                    if clave_pir not in estado.warn_sin_parsear:
                        estado.warn_sin_parsear[clave_pir] = (precio_heredado, precio_nuevo)

                elif d_i_her is None and d_j_her is None:
                    # Sin fechas heredadas — actualización directa.
                    # Igual que arriba: se aplica a todas las filas físicas
                    # de la clave, no solo a la que disparó la primera visita.
                    for per in estado.periodos_h3.get(clave_pir, [{"row": fila_num}]):
                        _fila_per = per["row"]
                        ws_h3_act.cell(row=_fila_per, column=9,  value=self._fecha_inicio)
                        ws_h3_act.cell(row=_fila_per, column=10, value=self._fecha_fin)
                        if precio_nuevo is not None:
                            ws_h3_act.cell(row=_fila_per, column=15, value=precio_nuevo)
                        _marcar_modificado(clave_m, _fila_per)
                    estado.n_sin_fecha_heredada += 1
                    estado.n_precio_y_fecha += 1

                else:
                    # ── Punto D: solapamiento contra TODOS los períodos ───
                    #
                    #  La lógica anterior solo comparaba contra el período MÁS
                    #  RECIENTE de la clave PIR, dejando solapamientos con
                    #  períodos intermedios sin detectar. Tipos cubiertos ahora:
                    #    · Parcial:   I_nueva cae dentro del período heredado
                    #    · Total:     nuevo rango engloba al heredado
                    #    · Inverso:   heredado engloba al nuevo rango
                    #    · Múltiple:  varios períodos de la misma clave PIR solapan
                    #    · Mismo mat+centro: garantizado por clave PIR completa
                    #
                    #  Para cada período de estado.periodos_h3[clave_pir] (ordenados I asc):
                    #    Solapa ⟺ NOT (J_per < I_nueva  OR  J_nueva < I_per)
                    #    Si solapa y I_nueva > I_per  → J_per = I_nueva - 1
                    #    Si solapa, I_nueva ≤ I_per y J_per ≤ J_nueva → fila eliminada (absorbido)
                    #    Si solapa, I_nueva ≤ I_per y J_per > J_nueva → I_per = J_nueva + 1
                    #      (posterior retrasado; el nuevo queda íntegro — Víctor, 18 nov 2026)
                    #  Si ningún período solapa → actualización directa (caso sin solap).

                    periodos_clave   = estado.periodos_h3.get(clave_pir, [])
                    n_solap_este_pir = 0
                    _alguno_sin_solap = False

                    for per in periodos_clave:
                        d_i_per = per["i"]
                        d_j_per = per["j"]
                        fila_per = per["row"]

                        if d_i_per is None:
                            # Sin inicio → actualizar directamente este período
                            ws_h3_act.cell(row=fila_per, column=9,  value=self._fecha_inicio)
                            ws_h3_act.cell(row=fila_per, column=10, value=self._fecha_fin)
                            if precio_nuevo is not None:
                                ws_h3_act.cell(row=fila_per, column=15, value=precio_nuevo)
                            estado.n_sin_fecha_heredada += 1
                            estado.n_precio_y_fecha += 1
                            _marcar_modificado(clave_m, fila_per)
                            continue

                        # Overlap universal
                        j_per_inf = d_j_per     is None
                        j_nva_inf = d_fin_nueva is None
                        sin_solap_per = (
                            (not j_per_inf and d_j_per  < d_inicio_nueva) or
                            (not j_nva_inf and d_fin_nueva < d_i_per)
                        )

                        if not sin_solap_per:
                            # ── Solapamiento detectado ───────────────────
                            #
                            # Distinción fundamental entre dos situaciones:
                            #
                            # CASO A — Absorción TOTAL:
                            #   d_inicio_nueva <= d_i_per  AND
                            #   (d_fin_nueva is None OR d_fin_nueva >= d_j_per_real)
                            #   El nuevo período ENGLOBA completamente al heredado.
                            #   → MARCAR fila para eliminar directamente.
                            #   Ventajas: no genera períodos inválidos (Fin < Inicio),
                            #   SAP queda limpio en ME13/MEK3/BW/ETL, sin ruido histórico.
                            #
                            # CASO B — Solapamiento PARCIAL:
                            #   El heredado tiene días fuera del nuevo rango.
                            #   Subcasos:
                            #     · I_nueva > I_per: cerrar J_per = I_nueva - 1
                            #     · I_nueva == I_per pero J_per > J_nueva: ya cubierto
                            #       por la condición de absorción total (no entra aquí)
                            #   → AJUSTAR FIN (comportamiento anterior conservado).

                            # Evaluar absorción total
                            j_per_real = d_j_per  # puede ser None (vigencia abierta)
                            absorbido_total = (
                                d_inicio_nueva <= d_i_per
                                and (
                                    d_fin_nueva is None
                                    or j_per_real is None
                                    or d_fin_nueva >= j_per_real
                                )
                            )

                            if absorbido_total:
                                # CASO A — eliminar fila (acumular para borrado en reversa)
                                estado.filas_a_eliminar_6c.append(fila_per)
                                estado.n_solapamiento   += 1
                                n_solap_este_pir += 1
                                # Registrar si el material sigue en la tarifa activa:
                                # necesitará una fila nueva en H2/H3 tras el borrado.
                                if clave_pir[2] in heredados_con_match:
                                    estado.absorbidas_con_tarifa[clave_pir] = True
                                _agr_absorcion_6c.registrar(
                                    clave=("absorcion_6c", clave_pir[2],
                                           d_i_per, j_per_real,
                                           d_inicio_nueva, d_fin_nueva),
                                    fila=fila_per, centro=clave_pir[3], nivel="WARN",
                                    plantilla=(
                                        "  H3 material {mat}: absorción TOTAL — nuevo "
                                        "[{ini_nueva}→{fin_nueva}] engloba "
                                        "[{ini_per}→{fin_per}]. Filas marcadas para "
                                        "eliminar — {resumen}."),
                                    mat=clave_pir[2],
                                    ini_nueva=_date_a_str_h3(d_inicio_nueva),
                                    fin_nueva=_date_a_str_h3(d_fin_nueva) if d_fin_nueva else "∞",
                                    ini_per=_date_a_str_h3(d_i_per),
                                    fin_per=_date_a_str_h3(j_per_real) if j_per_real else "∞")
                                if clave_pir not in estado.warn_solap:
                                    estado.warn_solap[clave_pir] = (
                                        f"absorbida total — fila {fila_per} eliminada"
                                    )
                            elif d_inicio_nueva <= d_i_per:
                                # CASO C — heredado POSTERIOR que empieza dentro del
                                # nuevo y acaba después (I_nueva ≤ I_per ≤ J_nueva <
                                # J_per). (18 nov 2026, caso real CASA DELFIN 16-11:
                                # nuevo 01.03.2026–28.02.2027, heredado
                                # 01.02.2027–31.05.2027.) Antes se calculaba
                                # J_per = I_per - 1, siempre inválido: la fila se
                                # omitía («cierre inválido evitado», 9.540 veces), el
                                # RINFO quedaba con dos precios para los mismos días
                                # y, si no había otro solape, la rama «sin solape»
                                # sobrescribía la fila más reciente (la posterior).
                                # Decisión de Víctor: el nuevo queda ÍNTEGRO y el
                                # heredado se RETRASA: I_per = J_nueva + 1.
                                d_inicio_retrasado = d_fin_nueva + _dt_mod.timedelta(days=1)
                                ws_h3_act.cell(row=fila_per, column=9,
                                               value=_date_a_str_h3(d_inicio_retrasado))
                                per["i"] = d_inicio_retrasado
                                _agr_inicio_retrasado_6c.registrar(
                                    clave=("inicio_retrasado_6c", clave_pir[2], d_i_per, d_inicio_retrasado),
                                    fila=fila_per, centro=clave_pir[3], nivel="WARN",
                                    plantilla=("  H3 material {mat}: periodo posterior solapado — "
                                               "inicio retrasado {ini_per} → {ini_nuevo} (el nuevo "
                                               "[{ini_nueva}→{fin_nueva}] queda íntegro) — {resumen}."),
                                    mat=clave_pir[2], ini_per=_date_a_str_h3(d_i_per),
                                    ini_nuevo=_date_a_str_h3(d_inicio_retrasado),
                                    ini_nueva=_date_a_str_h3(d_inicio_nueva),
                                    fin_nueva=_date_a_str_h3(d_fin_nueva))
                                estado.n_solapamiento += 1
                                n_solap_este_pir += 1
                                _marcar_modificado(clave_m, fila_per)
                                # El periodo nuevo se crea aparte (pasos 9b/10), como en CASO B.
                                if clave_pir[2] in heredados_con_match:
                                    estado.absorbidas_con_tarifa[clave_pir] = True
                                if clave_pir not in estado.warn_solap:
                                    estado.warn_solap[clave_pir] = (
                                        f"inicio del posterior retrasado a "
                                        f"{_date_a_str_h3(d_inicio_retrasado)}")
                            else:
                                # CASO B — solapamiento parcial (I_nueva > I_per):
                                # cerrar el heredado el día antes del nuevo.
                                d_cierre = d_inicio_nueva - _dt_mod.timedelta(days=1)
                                per["cell_j"].value = _date_a_str_h3(d_cierre)
                                estado.n_solapamiento    += 1
                                n_solap_este_pir  += 1
                                _marcar_modificado(clave_m, fila_per)
                                # BUG REAL corregido (2026-09-28, caso real MAHOU
                                # / DALI 29612, SAP 10200147): al acortar el
                                # período heredado (J = I_nueva - 1) éste SIGUE
                                # existiendo con su precio viejo -- el período
                                # nuevo (I_nueva → J_nueva, precio nuevo) tiene
                                # que crearse aparte. Antes solo se registraba la
                                # clave en absorbidas_con_tarifa para la
                                # absorción TOTAL (CASO A), así que en el
                                # solapamiento PARCIAL nadie generaba la fila
                                # nueva: el material se quedaba con el precio
                                # viejo y sin cobertura desde I_nueva, sin ningún
                                # error visible (130 registros en ese caso real,
                                # log "0 precio+fechas | 130 solapam."). El aviso
                                # "SAP recibirá la fila nueva en la siguiente
                                # importación" prometía una fila que nadie
                                # creaba. _generar_filas_absorbidas_con_tarifa
                                # (paso 9b) ya sirve tal cual: no duplica la fila
                                # de H2 si existe y devuelve la tupla para que el
                                # paso 10 escriba la de H3.
                                if clave_pir[2] in heredados_con_match:
                                    estado.absorbidas_con_tarifa[clave_pir] = True
                                if clave_pir not in estado.warn_solap:
                                    estado.warn_solap[clave_pir] = _date_a_str_h3(d_cierre)
                        else:
                            _alguno_sin_solap = True

                    # Si ningún período heredado solapó → actualizar I, J, precio
                    # en la fila más reciente de la clave (la que SAP extendería).
                    #
                    # BUG REAL corregido (2026-09-23, caso real FRAN Y CHEMI SL /
                    # CALABACIN 10101584): antes se exigía además `fila_num ==
                    # fila_mas_rec`, pero fila_num es la PRIMERA fila física de
                    # la clave que el bucle exterior encontró (por el guard de
                    # "procesar cada clave una sola vez"), no necesariamente la
                    # más reciente -- si el material tiene 2+ períodos
                    # históricos en H3 (habitual: uno antiguo cerrado + otro
                    # vigente), la fila más reciente casi nunca es la primera
                    # físicamente, así que esta condición era prácticamente
                    # siempre falsa y la actualización JAMÁS se aplicaba: el
                    # material se quedaba sin precio/período para la tarifa
                    # nueva, sin ningún error visible. Se escribe directamente
                    # en fila_mas_rec, sin depender de en qué fila física
                    # estuviera el bucle exterior en ese momento.
                    if n_solap_este_pir == 0:
                        fila_mas_rec = estado.fila_mas_reciente_h3.get(clave_pir)
                        if fila_mas_rec is not None:
                            ws_h3_act.cell(row=fila_mas_rec, column=9,  value=self._fecha_inicio)
                            ws_h3_act.cell(row=fila_mas_rec, column=10, value=self._fecha_fin)
                            if precio_nuevo is not None:
                                ws_h3_act.cell(row=fila_mas_rec, column=15, value=precio_nuevo)
                            estado.n_precio_y_fecha += 1
                            _marcar_modificado(clave_m, fila_mas_rec)

                        # Comprobar gap (días sin cobertura de precio) -- SOLO
                        # contra el período más reciente (d_j_her), no contra
                        # cada período histórico: comparar contra uno antiguo
                        # ya cerrado hace tiempo genera un "gap" enorme que no
                        # refleja ningún problema real (mismo caso real de
                        # arriba: el período de nov-2025 disparaba un falso
                        # aviso de 274 días, cuando el período vigente de
                        # ago-2026 conectaba sin ningún hueco).
                        if d_j_her is not None:
                            gap_dias = (d_inicio_nueva - d_j_her).days - 1
                            if gap_dias > 0:
                                estado.warn_gap[clave_pir] = gap_dias

        # Volcar el último grupo pendiente de cada agrupador (el bucle
        # anterior solo vuelca al cambiar de material/período; el último
        # grupo se queda en buffer hasta que se fuerza aquí).
        _agr_j_omitida.flush()
        _agr_absorcion_6c.flush()
        _agr_inicio_retrasado_6c.flush()

        if _claves_incoherentes:
            _mats_inc = sorted({c[2] for c in _claves_incoherentes})
            _lista_inc = ", ".join(_mats_inc[:15]) + (
                f" … y {len(_mats_inc) - 15} más" if len(_mats_inc) > 15 else "")
            _log(self._parent,
                 f"  ⚠ {len(_mats_inc)} material(es) con períodos heredados "
                 f"SOLAPADOS en Hoja 3 con un precio distinto al de la tarifa "
                 f"(estado incoherente en el Purchasing, p. ej. por cargas "
                 f"repetidas del mismo RINFO): {_lista_inc}. Se han tratado "
                 f"como cambio de precio -- los períodos solapados se "
                 f"sustituyen por uno nuevo con el precio de la tarifa. "
                 f"Conviene revisar esos registros en SAP.", "WARN")

        # ── Eliminar filas absorbidas totalmente (Punto D, orden inverso) ──
        # CRÍTICO: borrar en orden descendente para que los índices de fila
        # superiores no se desplacen al borrar las inferiores.
        if estado.filas_a_eliminar_6c:
            _eliminar_filas_agrupadas(ws_h3_act, estado.filas_a_eliminar_6c)
            _log(self._parent,
                 f"  H3: {len(estado.filas_a_eliminar_6c)} fila(s) absorbidas totalmente "
                 f"ELIMINADAS en paso 6c.", "INFO")

        # Las claves PIR absorbidas totalmente representan un cambio real
        # (el período heredado deja de existir; SAP recibirá un período
        # nuevo en su lugar — ver estado.absorbidas_con_tarifa / paso 10).
        for _clave_abs in estado.absorbidas_con_tarifa:
            self._audit["materiales_modificados"].add(_mat_de_clave(_clave_abs))

        # ── Consolidar materiales_sin_cambios vs materiales_modificados ───
        # Un material puede tener varias filas (centros/períodos distintos);
        # si CUALQUIERA de ellas tuvo un cambio real, el material es
        # "modificado" aunque otra fila suya quedara sin tocar.
        self._audit["materiales_sin_cambios"] -= self._audit["materiales_modificados"]

        # ── Emitir WARNs agrupados por clave PIR ─────────────────────────

        if estado.warn_reduccion:
            detalle = "; ".join(
                f"{_fmt_clave(k)} (J_nueva={jn} < J_ant={jh})"
                for k, (jn, jh) in estado.warn_reduccion.items()
            )
            _log(self._parent,
                 f"  ⚠ REDUCCIÓN VIGENCIA — {len(estado.warn_reduccion)} registro(s): {detalle}",
                 "WARN")
        if estado.warn_solap:
            detalle = "; ".join(
                f"{_fmt_clave(k)} ({cierre})"
                for k, cierre in estado.warn_solap.items()
            )
            n_total_elim   = len(estado.filas_a_eliminar_6c)
            n_parcial_ajus = len(estado.warn_solap) - sum(
                1 for v in estado.warn_solap.values()
                if isinstance(v, str) and v.startswith("absorbida total")
            )
            _log(self._parent,
                 f"  ⚠ SOLAPAMIENTO — {len(estado.warn_solap)} registro(s): "
                 f"{n_total_elim} absorbidos totalmente (fila eliminada), "
                 f"{n_parcial_ajus} parciales (J ajustada). "
                 f"Detalle: {detalle}",
                 "WARN")
        if estado.warn_gap:
            detalle = "; ".join(
                f"{_fmt_clave(k)} ({dias}d)"
                for k, dias in sorted(estado.warn_gap.items(), key=lambda x: -x[1])
            )
            _log(self._parent,
                 f"  ⚠ GAP SIN COBERTURA — {len(estado.warn_gap)} registro(s): {detalle}",
                 "WARN")
        if estado.warn_sin_parsear:
            detalle = ", ".join(
                f"{_fmt_clave(k)} ({ph}→{pn})"
                for k, (ph, pn) in estado.warn_sin_parsear.items()
            )
            _log(self._parent,
                 f"  ⚠ FECHA INICIO NO PARSEABLE — {len(estado.warn_sin_parsear)} registro(s), "
                 f"actualización directa: {detalle}",
                 "WARN")

        n_avisos_total = (estado.n_solapamiento + estado.n_reduccion
                          + len(estado.warn_gap) + len(estado.warn_sin_parsear))
        _n_solap_elim   = len(estado.filas_a_eliminar_6c)
        _n_solap_ajuste = estado.n_solapamiento - _n_solap_elim
        resumen_log = (
            f"Hoja3 heredados OK — "
            f"{estado.n_solo_fecha} solo fin-validez | "
            f"{estado.n_precio_y_fecha} precio+fechas"
            + (f" ({estado.n_sin_fecha_heredada} sin fechas heredadas)"
               if estado.n_sin_fecha_heredada else "")
            + (f" | ⚠ {estado.n_solapamiento} solapam."
               f" ({_n_solap_elim} fila(s) eliminadas absorción total"
               f", {_n_solap_ajuste} J ajustada)"
               if estado.n_solapamiento else "")
            + (f" | ⚠ {estado.n_reduccion} reducción(es) vigencia"
               if estado.n_reduccion else "")
            + (f" | ⚠ {len(estado.warn_gap)} gap(s) sin cobertura"
               if estado.warn_gap else "")
            + (f" | ⚠ {len(estado.warn_sin_parsear)} fecha inicio no parseable"
               if estado.warn_sin_parsear else "")
            + "."
        )
        _log(self._parent, resumen_log, "WARN" if n_avisos_total else "OK")
        self._audit["n_solapamientos"] += estado.n_solapamiento
        self._audit["n_absorbidos"]    = (
            self._audit.get("n_absorbidos", 0) + _n_solap_elim
        )  # filas eliminadas por absorción total en paso 6c
        self._audit["n_gaps"]          += len(estado.warn_gap)
        self._audit["n_reducciones"]   += estado.n_reduccion
        self._audit["gaps_detalle"].update(estado.warn_gap)
        self._audit["solap_detalle"].update(estado.warn_solap)

        return estado.absorbidas_con_tarifa


    def _actualizar_h3_heredados(self, wb, ws, codigos_existentes,
                                  codigos_tarifa, dic_tarifa) -> dict:
        """Paso 6c (extraido de _ejecutar): actualiza fechas y precio en
        Hoja 3 para materiales heredados con match en la tarifa nueva.
        Recibe wb/ws y los diccionarios ya construidos en los pasos 4-6
        de _ejecutar. Devuelve _absorbidas_con_tarifa (dict) para el
        paso 9b -- idéntico contrato al que ya exponía el bloque inline.

        Orquestador puro (rediseño 2026-08, ver HISTORIAL 'Roadmap punto
        3'): delega en _construir_indices_h3_heredados() (PRIORIDAD 2) y
        _aplicar_actualizaciones_h3_heredados() (PRIORIDAD 1), que se
        pasan un único objeto _EstadoIndicesH3 en vez de ~15 variables
        sueltas -- el mismo bucle de 619 líneas que antes no se podía
        trocear con seguridad.
        """
        # ── 6c. Actualizar fechas (y precio si cambia) en Hoja 3 ──────────────
        #
        #  Para cada material que EXISTE en el Purchasing Y aparece en la nueva
        #  tarifa (heredado con continuidad) se actualizan sus filas en Hoja 3:
        #
        #    · Precio igual al heredado  → solo col J (Fin validez) = fecha_fin
        #                                  La col I (Inicio validez) se conserva.
        #    · Precio distinto           → col I = fecha_inicio, col J = fecha_fin
        #                                  col O (precio) = nuevo precio
        #
        #  Se procesan TODAS las filas del código en Hoja 3 (una por centro).
        #  La comparación de precios es exacta, sin redondeo.
        self._barra("set", "Actualizando fechas/precios en Hoja 3 (heredados)...", 56, 100)

        if self.HOJA_3 not in wb.sheetnames:
            _log(self._parent,
                 f"Hoja «{self.HOJA_3}» no disponible — actualización heredados omitida.", "WARN")
            return {}

        ws_h3_act = wb[self.HOJA_3]

        # Conjunto de materiales heredados que continúan en la nueva tarifa
        codigos_tarifa_set_6c = {c for c, _ in codigos_tarifa}
        heredados_con_match   = codigos_existentes & codigos_tarifa_set_6c

        _a_date_h3 = parsear_fecha_celda
        d_inicio_nueva = _a_date_h3(self._fecha_inicio)
        d_fin_nueva    = _a_date_h3(self._fecha_fin)

        estado = self._construir_indices_h3_heredados(ws_h3_act, heredados_con_match)
        return self._aplicar_actualizaciones_h3_heredados(
            wb, ws, ws_h3_act, estado, heredados_con_match, dic_tarifa,
            d_inicio_nueva, d_fin_nueva)
