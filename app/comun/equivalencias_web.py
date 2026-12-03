"""
Equivalencias «Conversión DALI - SAP» entre catalogo-dali-completo.xlsx y Catálogo Asignaciones (v10.4.32).

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade, para el
Departamento de Central de Compras de Princess Hotels en Canarias.

Petición de Víctor (3 dic 2026): «Como regenera el Excel catálogo completo en cualquier PC cuando se instala la
Consola, esta última columna también la debería actualizar, complementando la info existente en la web con la del
Excel y al contrario». Decisión de Víctor: si los dos tienen un valor y es distinto, **manda la web**.

- Lo que tiene la web baja al Excel (también si el Excel tenía otro valor).
- Lo que solo tiene el Excel (la web está vacía) sube a la web. La web (v1.20.89,
  POST /admin/catalogo/equivalencias/completar) solo rellena las vacías: aunque la Consola se equivocara, nunca pisa
  un valor de la web.
- Un vacío no borra nada en ningún lado.

Sin tkinter ni red: la Consola lo usa en `PublicarCatalogoWeb._sincronizar_equivalencias`.
"""
import re

_NUMERO = re.compile(r"^-?\d+(,\d+)?$")


def normalizar(valor):
    """Como `normalizarConversion` de la web: texto sin espacios, número con punto decimal, «NO», vacío → None."""
    if valor is None:
        return None
    if isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        if isinstance(valor, float):
            if valor != valor:          # NaN
                return None
            if valor.is_integer():
                return str(int(valor))
            return repr(valor)
        return str(valor)
    t = str(valor).strip()
    if not t:
        return None
    if _NUMERO.match(t):
        return t.replace(",", ".")
    return "NO" if t.upper() == "NO" else t


def para_excel(valor):
    """Valor tal como se escribe en la celda: número si lo es (1000, 0.7), si no el texto («NO»). Como la web al
    exportar (`conversionParaExcel`)."""
    v = normalizar(valor)
    if v is None:
        return None
    try:
        n = float(v)
    except ValueError:
        return v
    return int(n) if n.is_integer() else n


def leer_locales(ruta):
    """{codigo_dali_int: valor normalizado} de la columna «Conversión DALI - SAP» del catálogo (solo las que tienen
    valor). Devuelve None si el catálogo no tiene esa columna (catálogos anteriores al 20 nov 2026)."""
    import openpyxl
    from app.comun.sap_helpers import mapa_columnas_catalogo, CATALOGO_FILA_CABECERA
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        ws = wb.active
        filas = ws.iter_rows(min_row=CATALOGO_FILA_CABECERA, values_only=True)
        mapa = mapa_columnas_catalogo(next(filas, None) or ())
        if "conversion" not in mapa or "clave" not in mapa:
            return None
        i_clave, i_conv = mapa["clave"] - 1, mapa["conversion"] - 1
        locales = {}
        for fila in filas:
            if not fila or i_clave >= len(fila):
                continue
            dali = codigo_dali(fila[i_clave])
            valor = normalizar(fila[i_conv]) if i_conv < len(fila) else None
            if dali is not None and valor is not None:
                locales[dali] = valor
        return locales
    finally:
        wb.close()


def codigo_dali(valor):
    try:
        n = float(str(valor).strip())
    except (TypeError, ValueError):
        return None
    return int(n) if n.is_integer() else None


def de_la_web(respuesta):
    """{codigo_dali_int: valor normalizado} de GET /admin/catalogo/equivalencias."""
    web = {}
    for f in (respuesta or {}).get("data") or []:
        dali = codigo_dali(f.get("codigo_dali"))
        valor = normalizar(f.get("conversion"))
        if dali is not None and valor is not None:
            web[dali] = valor
    return web


def fusionar(locales, web, codigos_en_excel=None):
    """Manda la web. Devuelve (bajar, subir):
    - bajar: {dali: valor} que hay que escribir en el Excel (la web tiene valor y el Excel no o es distinto). Si se
      da `codigos_en_excel`, solo los artículos que están en el Excel.
    - subir: [{codigo_dali, valor}] que solo tiene el Excel (la web está vacía)."""
    bajar = {}
    for dali, valor in web.items():
        if codigos_en_excel is not None and dali not in codigos_en_excel:
            continue
        if locales.get(dali) != valor:
            bajar[dali] = valor
    subir = [{"codigo_dali": d, "valor": v} for d, v in sorted(locales.items()) if d not in web]
    return bajar, subir
