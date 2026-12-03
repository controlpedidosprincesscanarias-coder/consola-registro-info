# -*- coding: utf-8 -*-
"""
sap_faltantes.py — lo que se hace al guardar «Códigos SAP faltantes» con códigos DALI repetidos en la tarifa
(v10.4.36, petición de Víctor, 3 dic 2026).

Víctor: «se duplican los códigos, aunque lleguen duplicados en la tarifa original… en caso de dejar los duplicados y
poder poner a cada uno su formato correspondiente, yo pondría el código SAP en la línea que me interese y el código
repetido que no ponga código SAP se eliminaría de la tarifa final, solo los duplicados; y si no pongo código en
ninguno de los dos no se borra ninguno».

Hasta ahora las filas del mismo DALI compartían una casilla (lo escrito en una salía en todas) y el formato era el de
la última fila leída. Ahora cada fila tiene su casilla y su formato, y al guardar:

- Se escribe el código SAP en las filas donde se ha puesto.
- De un DALI repetido, las filas que se quedan sin código se **quitan** de la tarifa, siempre que otra fila del mismo
  DALI sí lo tenga.
- Si no se pone en ninguna, no se quita ninguna.
- Un mismo DALI con dos códigos SAP distintos no se acepta (en el catálogo cada DALI tiene uno).

Sin tkinter. Pruebas en tests/test_sap_faltantes_duplicados.py.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
from collections import Counter, OrderedDict


def resolver(filas):
    """`filas` = [(fila_tarifa, código DALI, texto escrito en la casilla)].

    Devuelve {"nuevos": {dali: sap}, "escribir": {fila: sap}, "quitar": [filas], "errores": [textos]}.
    Con errores no se debe guardar nada."""
    grupos = OrderedDict()
    for fila, dali, texto in filas:
        grupos.setdefault(dali, []).append((fila, str(texto or "").strip()))
    nuevos, escribir, quitar, errores = {}, {}, [], []
    for dali, lineas in grupos.items():
        codigos = {}
        for fila, texto in lineas:
            if not texto:
                continue
            try:
                codigos[fila] = int(texto)
            except ValueError:
                errores.append(f"El código SAP para DALI {str(dali).zfill(6)} debe ser un número entero "
                               f"(valor introducido: «{texto}»).")
        distintos = sorted(set(codigos.values()))
        if len(distintos) > 1:
            errores.append(f"DALI {str(dali).zfill(6)} tiene códigos SAP distintos en sus filas "
                           f"({', '.join(str(c) for c in distintos)}): un DALI solo puede tener uno.")
            continue
        if not distintos:
            continue
        nuevos[dali] = distintos[0]
        escribir.update(codigos)
        if len(lineas) > 1:
            quitar.extend(fila for fila, texto in lineas if not texto)
    return {"nuevos": nuevos, "escribir": escribir, "quitar": sorted(quitar), "errores": errores}


def quitar_filas(ws, filas):
    """Quita esas filas de la hoja, de abajo arriba (para que no se muevan las que quedan por quitar)."""
    for fila in sorted(set(filas), reverse=True):
        ws.delete_rows(fila)


def _clave(valor):
    try:
        return int(float(str(valor).strip()))
    except (ValueError, TypeError):
        return str(valor).strip()


def duplicados(ws, desde=8):
    """(SAP repetidos, DALI repetidos) de la tabla de la tarifa (A = SAP, B = DALI), como al crearla."""
    sap, dali = Counter(), Counter()
    for a, b in ws.iter_rows(min_row=desde, max_col=2, values_only=True):
        if a not in (None, ""):
            sap[_clave(a)] += 1
        if b not in (None, ""):
            dali[_clave(b)] += 1
    return (sorted((k for k, n in sap.items() if n > 1), key=str),
            sorted((k for k, n in dali.items() if n > 1), key=str))
