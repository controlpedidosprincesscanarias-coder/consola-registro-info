# -*- coding: utf-8 -*-
"""
catalogo_cambios.py — al regenerar RECURSOS/catalogo-dali-completo.xlsx, escribir solo lo que cambia (v10.4.68).
Sin tkinter: se prueba en tests/test_catalogo_cambios.py.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).

Hasta ahora `_regenerar_catalogo_dali_completo` (final de la Acción 1 y Acción 2) volvía a escribir el archivo
entero cada vez, aunque no cambiara nada. Ahora, igual que con la web (catalogo_web.py), se compara lo que va a
quedar con lo que ya tiene el archivo:
- si no cambia nada, el archivo no se toca (ni se guarda);
- si cambia algo, se abre el archivo y solo se escriben las celdas distintas (las demás conservan su valor y su
  formato); las filas nuevas toman el formato de la primera fila de datos y las que sobran al final se quitan;
- en la consola se dice cuántas filas cambiaron, cuántas son nuevas y cuántas se quitaron.

Si el archivo no tiene exactamente las columnas de `CATALOGO_COLUMNAS` en la fila de cabecera, o tiene filas sin
código DALI entre los datos, `escribir_solo_cambios` devuelve None y quien llama lo escribe entero, como antes (así
se pasa al formato actual un catálogo antiguo).

Las filas se comparan por código DALI para el resumen y por posición para escribir: el catálogo va siempre ordenado
por código DALI, así que un artículo nuevo en medio desplaza los de debajo y se reescriben solo las celdas cuyo valor
cambia al desplazarse.
"""

from copy import copy
from datetime import datetime as _dt

from app.comun.sap_helpers import (
    CATALOGO_COLUMNAS,
    CATALOGO_FILA_CABECERA,
    CATALOGO_PRIMERA_FILA_DATOS,
    normalizar_cabecera_catalogo,
)

CLAVES = tuple(k for k, _h, _a in CATALOGO_COLUMNAS)
_I_CLAVE = CLAVES.index("clave")
_I_COD_PROV = CLAVES.index("cod_prov")


def igual(a, b):
    """Dos valores de celda son el mismo dato. Vacío = None = "" = solo espacios; los números se comparan como
    números (12 = 12.0); un texto no es igual a un número aunque tenga las mismas cifras, porque en el archivo no es
    lo mismo (el código del proveedor tiene que ir como texto)."""
    def _vacio(v):
        return v is None or (isinstance(v, str) and not v.strip())

    if _vacio(a) or _vacio(b):
        return _vacio(a) and _vacio(b)
    num_a = isinstance(a, (int, float)) and not isinstance(a, bool)
    num_b = isinstance(b, (int, float)) and not isinstance(b, bool)
    if num_a and num_b:
        return abs(float(a) - float(b)) <= 1e-9 * max(1.0, abs(float(a)), abs(float(b)))
    if num_a or num_b:
        return False
    if isinstance(a, str) and isinstance(b, str):
        return a.strip() == b.strip()
    return a == b


def clave_de(valor):
    """Código DALI de una fila como texto (como lo usa el resto de la Consola)."""
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    return str(valor).strip()


def cabecera_actual(fila):
    """True si la fila de cabecera tiene exactamente las columnas de CATALOGO_COLUMNAS, en su orden (las de más
    a la derecha, vacías, no cuentan)."""
    fila = list(fila or ())
    while fila and (fila[-1] is None or str(fila[-1]).strip() == ""):
        fila.pop()
    if len(fila) != len(CATALOGO_COLUMNAS):
        return False
    return all(normalizar_cabecera_catalogo(h) == normalizar_cabecera_catalogo(t)
               for h, (_k, t, _a) in zip(fila, CATALOGO_COLUMNAS))


def leer_filas(ruta):
    """Filas de datos del catálogo, en el orden del archivo: lista de listas con un valor por columna de
    CATALOGO_COLUMNAS. Devuelve None si la cabecera no es la actual o si hay una fila sin código DALI entre los
    datos (entonces no se puede escribir por posición y se escribe entero)."""
    from app.comun import lector_excel
    filas = lector_excel.filas(ruta, min_row=CATALOGO_FILA_CABECERA)
    if not filas or not cabecera_actual(filas[0]):
        return None
    datos = []
    for fila in filas[1:]:
        fila = list(fila or ())
        fila = (fila + [None] * len(CLAVES))[:len(CLAVES)]
        datos.append(fila)
    while datos and all(igual(v, None) for v in datos[-1]):   # filas vacías al final
        datos.pop()
    if any(clave_de(f[_I_CLAVE]) == "" for f in datos):
        return None
    return datos


def comparar(previas, nuevas):
    """Resumen por código DALI: {'nuevas', 'quitadas', 'cambiadas', 'iguales'} (números de filas) y
    'sin_cambios' (True si el archivo ya tiene exactamente esas filas, en ese orden)."""
    por_clave = {clave_de(f[_I_CLAVE]): f for f in previas}
    claves_nuevas = set()
    nuevas_n = cambiadas = iguales = 0
    for fila in nuevas:
        clave = clave_de(fila[_I_CLAVE])
        claves_nuevas.add(clave)
        antes = por_clave.get(clave)
        if antes is None:
            nuevas_n += 1
        elif all(igual(a, b) for a, b in zip(antes, fila)):
            iguales += 1
        else:
            cambiadas += 1
    quitadas = sum(1 for c in por_clave if c not in claves_nuevas)
    sin_cambios = (len(previas) == len(nuevas)
                   and all(igual(a, b) for fp, fn in zip(previas, nuevas) for a, b in zip(fp, fn)))
    return {"nuevas": nuevas_n, "quitadas": quitadas, "cambiadas": cambiadas, "iguales": iguales,
            "sin_cambios": sin_cambios}


def aplicar(ws, previas, nuevas):
    """Escribe en la hoja `ws` (openpyxl) solo las celdas cuyo valor cambia, fila a fila por posición. Las filas
    nuevas al final copian el formato de la primera fila de datos; las que sobran al final se quitan. Devuelve el
    número de celdas escritas."""
    primera = CATALOGO_PRIMERA_FILA_DATOS
    estilos = [copy(ws.cell(row=primera, column=j + 1)._style) for j in range(len(CLAVES))] if previas else None
    escritas = 0
    for i, fila in enumerate(nuevas):
        r = primera + i
        antes = previas[i] if i < len(previas) else None
        for j, valor in enumerate(fila):
            if antes is not None and igual(antes[j], valor):
                continue
            c = ws.cell(row=r, column=j + 1)
            c.value = valor
            if antes is None and estilos is not None:
                c._style = copy(estilos[j])
            if j == _I_COD_PROV and valor not in (None, ""):
                c.number_format = "@"                      # (2 dic 2026) sin «8,71052E+12»
            escritas += 1
    if len(previas) > len(nuevas):
        ws.delete_rows(primera + len(nuevas), len(previas) - len(nuevas))
    return escritas


def subtitulo(n_articulos, verbo="Generado"):
    return f"{verbo} el {_dt.now().strftime('%d/%m/%Y, %H:%M:%S')} · {n_articulos} artículo(s)"


def escribir_solo_cambios(ruta, nuevas):
    """Deja `ruta` con las filas `nuevas` (lista de listas, una por artículo, en el orden de CATALOGO_COLUMNAS)
    escribiendo solo lo que cambia. Devuelve el resumen de `comparar` más 'celdas' (celdas escritas; 0 si no se
    tocó el archivo), o None si el archivo no se puede escribir así (cabecera antigua, filas sin código): entonces
    quien llama lo escribe entero. Un error al guardar (por ejemplo, el archivo abierto en Excel) se lanza."""
    previas = leer_filas(ruta)
    if previas is None:
        return None
    resumen = comparar(previas, nuevas)
    resumen["celdas"] = 0
    if resumen["sin_cambios"]:
        return resumen
    import openpyxl
    wb = openpyxl.load_workbook(ruta)
    try:
        ws = wb.active                                    # la que lee lector_excel
        resumen["celdas"] = aplicar(ws, previas, nuevas)
        ws.cell(row=2, column=1).value = subtitulo(len(nuevas), "Actualizado")
        wb.save(ruta)
    finally:
        wb.close()
    return resumen


def texto_resumen(resumen):
    """Línea para la consola."""
    if resumen["sin_cambios"]:
        return "catalogo-dali-completo.xlsx ya estaba al día: no se ha vuelto a escribir."
    partes = [f"{resumen['cambiadas']} fila(s) cambiada(s)"]
    if resumen["nuevas"]:
        partes.append(f"{resumen['nuevas']} nueva(s)")
    if resumen["quitadas"]:
        partes.append(f"{resumen['quitadas']} quitada(s)")
    return (f"catalogo-dali-completo.xlsx: {', '.join(partes)}; solo se han escrito las {resumen['celdas']} "
            f"celda(s) que cambian.")
