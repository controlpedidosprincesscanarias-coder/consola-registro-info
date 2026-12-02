# -*- coding: utf-8 -*-
"""
generador_expres.py — escribe el «RINFO exprés» (Acción 7): una copia del Purchasing con SOLO los materiales
elegidos y sus periodos de precio recalculados (petición de Víctor, 1 dic 2026; la lógica de los tramos está en
app/comun/rinfo_expres.py).

Pasos (todo sobre una copia; el Purchasing no se toca):
  1. copia el Purchasing a TARIFAS con el nombre «RINFO EXPRES <PROVEEDOR> [dd-mm-aaaa].xlsx» y lo abre como el RINFO
     de siempre (parche de ColumnDimension de los archivos de SAP);
  2. quita de las hojas 1, 2 y 3 las filas de los demás materiales y TODAS las de la hoja 4 (escalas: van unidas a la
     numeración de la hoja 3, así que los materiales con escalado no entran en el exprés, ver la ventana);
  3. limpia las marcas «Nueva» heredadas (H1 AK, H2 AO, H3 Z);
  4. en cada material y hotel aplica `calcular_tramos`: cierra o retrasa los periodos que se pisan (Z = X), añade
     el periodo nuevo y, si una oferta cae en medio de un periodo, el tramo que lo reanuda con su precio (Z = X;
     copiando una fila del mismo material como modelo) y quita los periodos que quedan dentro del nuevo;
  5. renumera la columna K de la hoja 3 (1..N, norma SAP), guarda y deja la estructura que SAP acepta
     (`_postprocesar_para_sap`, como el RINFO completo).

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import os
import shutil

import openpyxl

from app.comun import rinfo_expres as RX
from app.comun.sap_helpers import formatear_fecha_dmy, normalizar_codigo_sap, parsear_fecha_celda
from app.rinfo.comun_rinfo import (
    _eliminar_filas_agrupadas,
    _parchear_column_dimension,
    _postprocesar_para_sap,
    _restaurar_column_dimension,
    aplicar_formato_fila,
)

COL_MAT = {RX.HOJA_1: 5, RX.HOJA_2: 10, RX.HOJA_3: 6, RX.HOJA_4: 6}
COL_NUEVA = {RX.HOJA_1: 37, RX.HOJA_2: 41, RX.HOJA_3: 26}
H3_COLS = 27
H3_CENTRO, H3_INICIO, H3_FIN, H3_K, H3_IMPORTE, H3_POR, H3_BORRADO, H3_NUEVA = 5, 9, 10, 11, 15, 17, 25, 26
H1_BORRADO, H2_CENTRO, H2_BORRADO = 36, 6, 40       # AJ, F y AN (como el RINFO completo)


def _txt(v):
    return "" if v is None else str(normalizar_codigo_sap(v)).strip()


def _ultima_fila(ws, col):
    ultima = 1
    for (fila, c), celda in ws._cells.items():
        if c in (1, col) and celda.value not in (None, "") and fila > ultima:
            ultima = fila
    return ultima


def _filtrar(ws, col_mat, materiales, todas=False):
    """Quita las filas (desde la 2) que no son de `materiales` (o todas). Devuelve cuántas quitó."""
    quitar = []
    for fila in range(2, _ultima_fila(ws, col_mat) + 1):
        valores = [ws.cell(row=fila, column=c).value for c in (1, col_mat)]
        if all(v in (None, "") for v in valores):
            continue
        if todas or _txt(ws.cell(row=fila, column=col_mat).value) not in materiales:
            quitar.append(fila)
    _eliminar_filas_agrupadas(ws, quitar)
    return len(quitar)


def _periodos_h3(ws, material, centro):
    """[{"id", "inicio", "fin", "precio", "por"}] del material en el hotel (sin los marcados para borrar)."""
    salida = []
    for fila in range(2, _ultima_fila(ws, COL_MAT[RX.HOJA_3]) + 1):
        if _txt(ws.cell(row=fila, column=COL_MAT[RX.HOJA_3]).value) != material:
            continue
        if _txt(ws.cell(row=fila, column=H3_CENTRO).value) != centro:
            continue
        if _txt(ws.cell(row=fila, column=H3_BORRADO).value).upper() == "X":
            continue
        importe = RX._num(ws.cell(row=fila, column=H3_IMPORTE).value)
        if importe is None:
            continue
        por = RX._num(ws.cell(row=fila, column=H3_POR).value) or 1.0
        salida.append({"id": fila, "inicio": parsear_fecha_celda(ws.cell(row=fila, column=H3_INICIO).value),
                       "fin": parsear_fecha_celda(ws.cell(row=fila, column=H3_FIN).value),
                       "precio": importe / por if por > 0 else importe, "por": por})
    salida.sort(key=lambda p: (p["inicio"] or RX.SIN_INICIO, p["fin"] or RX.SIN_FIN))
    return salida


def _modelo_del_material(ws, material):
    for fila in range(2, _ultima_fila(ws, COL_MAT[RX.HOJA_3]) + 1):
        if _txt(ws.cell(row=fila, column=COL_MAT[RX.HOJA_3]).value) == material:
            return fila
    return None


def _fecha_sap(d):
    return "31.12.9999" if d is None or d >= RX.SIN_FIN else formatear_fecha_dmy(d)


def _marcar_bajas(wb, mat, centros, inicio):
    """(2 dic 2026, precio 0 con «Marcar para borrado») Como el RINFO completo (_propagar_borrado_h1_a_h2_h3): H2 AN
    y H3 Y = X en las filas del material en esos hoteles, y la J de su periodo más reciente cerrada la víspera del
    inicio si seguía después. Si son todos los hoteles activos del material, también H1 AJ. Devuelve True si marcó
    la hoja 1."""
    ws2, ws3 = wb[RX.HOJA_2], wb[RX.HOJA_3]
    activos = set()
    for fila in range(2, _ultima_fila(ws2, COL_MAT[RX.HOJA_2]) + 1):
        if _txt(ws2.cell(row=fila, column=COL_MAT[RX.HOJA_2]).value) != mat:
            continue
        centro = _txt(ws2.cell(row=fila, column=H2_CENTRO).value)
        if centro in centros:
            ws2.cell(row=fila, column=H2_BORRADO).value = "X"
        elif _txt(ws2.cell(row=fila, column=H2_BORRADO).value).upper() != "X":
            activos.add(centro)
    ultima = {}
    for fila in range(2, _ultima_fila(ws3, COL_MAT[RX.HOJA_3]) + 1):
        if _txt(ws3.cell(row=fila, column=COL_MAT[RX.HOJA_3]).value) != mat:
            continue
        centro = _txt(ws3.cell(row=fila, column=H3_CENTRO).value)
        if centro not in centros:
            continue
        ws3.cell(row=fila, column=H3_BORRADO).value = "X"
        ini = parsear_fecha_celda(ws3.cell(row=fila, column=H3_INICIO).value) or RX.SIN_INICIO
        if centro not in ultima or ini >= ultima[centro][1]:
            ultima[centro] = (fila, ini)
    cierre = inicio - RX.DIA
    for fila, ini in ultima.values():
        fin = parsear_fecha_celda(ws3.cell(row=fila, column=H3_FIN).value)
        if (fin is None or fin >= inicio) and cierre >= ini:
            ws3.cell(row=fila, column=H3_FIN).value = _fecha_sap(cierre)
    if activos:
        return False
    ws1 = wb[RX.HOJA_1]
    for fila in range(2, _ultima_fila(ws1, COL_MAT[RX.HOJA_1]) + 1):
        if _txt(ws1.cell(row=fila, column=COL_MAT[RX.HOJA_1]).value) == mat:
            ws1.cell(row=fila, column=H1_BORRADO).value = "X"
    return True


def generar(ruta_purchasing, ruta_destino, cambios, log=None):
    """Escribe el RINFO exprés. `cambios`: {material: {"inicio": date, "fin": date, "precios": {centro: precio},
    "cero": RX.CERO_BORRAR | RX.CERO_PRECIO | None}}. Con «cero» = borrar, los hoteles con precio 0 se marcan
    para borrado en vez de llevar un periodo nuevo.

    Devuelve {"plan": {(mat, centro): tramos}, "resumen": resumen_cambios, "avisos": [texto], "filas_h3": n,
    "bajas_h1": [materiales marcados también en la hoja 1]}.
    Si falla, borra el archivo a medio hacer y lanza la excepción."""
    log = log or (lambda m, n="INFO": None)
    materiales = set(cambios)
    shutil.copy2(ruta_purchasing, ruta_destino)
    init = _parchear_column_dimension()
    try:
        wb = openpyxl.load_workbook(ruta_destino)
    finally:
        _restaurar_column_dimension(init)
    try:
        for hoja in (RX.HOJA_1, RX.HOJA_2, RX.HOJA_3, RX.HOJA_4):
            if hoja in wb.sheetnames:
                n = _filtrar(wb[hoja], COL_MAT[hoja], materiales, todas=(hoja == RX.HOJA_4))
                log(f"  {hoja}: {n} fila(s) de otros materiales quitadas.", "INFO")
        for hoja, col in COL_NUEVA.items():
            if hoja in wb.sheetnames:
                ws = wb[hoja]
                for fila in range(2, _ultima_fila(ws, COL_MAT[hoja]) + 1):
                    if ws.cell(row=fila, column=col).value not in (None, ""):
                        ws.cell(row=fila, column=col).value = None

        ws3 = wb[RX.HOJA_3]
        plan, avisos, quitar, bajas_h1 = {}, [], [], []
        siguiente = _ultima_fila(ws3, COL_MAT[RX.HOJA_3]) + 1
        for mat, cfg in cambios.items():
            modelo_mat = _modelo_del_material(ws3, mat)
            if modelo_mat is None:
                avisos.append(f"{mat}: el Purchasing no tiene ningún precio de este material; no se ha cambiado.")
                continue
            bajas = {c for c, p in cfg["precios"].items() if p == 0} if cfg.get("cero") == RX.CERO_BORRAR \
                else set()
            for centro in bajas:
                plan[(mat, centro)] = RX.calcular_baja(_periodos_h3(ws3, mat, centro), cfg["inicio"])
            if bajas and _marcar_bajas(wb, mat, bajas, cfg["inicio"]):
                bajas_h1.append(mat)
            for centro, precio in cfg["precios"].items():
                if centro in bajas:
                    continue
                periodos = _periodos_h3(ws3, mat, centro)
                tramos = RX.calcular_tramos(periodos, cfg["inicio"], cfg["fin"], precio)
                plan[(mat, centro)] = tramos
                por_id = {p["id"]: p for p in periodos}
                for fila, nuevo_inicio, nuevo_fin in tramos["cambiar"]:
                    if nuevo_inicio is not None:
                        ws3.cell(row=fila, column=H3_INICIO).value = _fecha_sap(nuevo_inicio)
                    if nuevo_fin is not None:
                        ws3.cell(row=fila, column=H3_FIN).value = _fecha_sap(nuevo_fin)
                    ws3.cell(row=fila, column=H3_NUEVA).value = "X"
                for t in tramos["nuevas"]:
                    modelo = t["modelo"] or modelo_mat
                    for col in range(1, H3_COLS + 1):
                        ws3.cell(row=siguiente, column=col).value = ws3.cell(row=modelo, column=col).value
                    aplicar_formato_fila(ws3, siguiente, RX.HOJA_3, fila_ref=modelo)
                    por = (por_id.get(modelo) or {}).get("por") or RX._num(ws3.cell(row=modelo, column=H3_POR).value) \
                        or 1.0
                    ws3.cell(row=siguiente, column=H3_CENTRO).value = centro
                    ws3.cell(row=siguiente, column=H3_INICIO).value = _fecha_sap(t["inicio"])
                    ws3.cell(row=siguiente, column=H3_FIN).value = _fecha_sap(t["fin"])
                    ws3.cell(row=siguiente, column=H3_IMPORTE).value = round(t["precio"] * por, 4)
                    ws3.cell(row=siguiente, column=H3_BORRADO).value = None
                    ws3.cell(row=siguiente, column=H3_NUEVA).value = "X"
                    siguiente += 1
                quitar.extend(tramos["quitar"])
        _eliminar_filas_agrupadas(ws3, quitar)
        n = 0
        for fila in range(2, _ultima_fila(ws3, COL_MAT[RX.HOJA_3]) + 1):
            if ws3.cell(row=fila, column=1).value in (None, "") and \
                    ws3.cell(row=fila, column=COL_MAT[RX.HOJA_3]).value in (None, ""):
                continue
            n += 1
            celda = ws3.cell(row=fila, column=H3_K)
            celda.value, celda.data_type, celda.number_format = str(n), "s", "@"
        wb.save(ruta_destino)
    except Exception:
        wb.close()
        try:
            os.remove(ruta_destino)
        except OSError:
            pass
        raise
    wb.close()
    _postprocesar_para_sap(ruta_destino, ruta_purchasing)
    return {"plan": plan, "resumen": RX.resumen_cambios(plan), "avisos": avisos, "filas_h3": n,
            "bajas_h1": bajas_h1}
