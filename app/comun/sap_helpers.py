"""
sap_helpers.py — Helpers de negocio puros para RINFO / SAP.

Sin dependencias de tkinter ni de ningún otro módulo con UI: se puede
importar tanto desde crear_registro_info.py (la app real) como desde
test_crear_registro_info.py (los tests), sin arrastrar tkinter al
proceso de test.

Central Compras Princess Canarias — (c) VAMA 2026
"""

import datetime as _dt
import os
import re


def normalizar_codigo_sap(valor):
    """
    Normaliza un código de material/SAP a string, tal como lo espera SAP:
    sin decimales cuando el valor es un float entero (10800044.0 ->
    "10800044"), preservando decimales reales si los hubiera (1080.5 ->
    "1080.5"). Devuelve None si valor es None.

    Antes de consolidarse aquí, este mismo patrón de 3 líneas
    (isinstance/float/int/str.strip) estaba copiado y pegado 31 veces
    en distintos puntos de crear_registro_info.py, con nombres de
    variable distintos cada vez pero comportamiento idéntico.
    """
    if valor is None:
        return None
    if isinstance(valor, float) and valor == int(valor):
        valor = int(valor)
    return str(valor).strip()


def codigo_como_texto(valor):
    """(2 dic 2026, caso real UNILEVER) El código del proveedor como texto, con todas sus cifras: los EAN de 13
    cifras que llegan como número del .xls (8710522737132.0) se escribían como número y Excel los enseñaba como
    «8,71052E+12». None y "" se quedan como están; un texto, sin espacios a los lados."""
    if valor is None or valor == "":
        return valor
    if isinstance(valor, bool):
        return str(valor)
    if isinstance(valor, float) and valor == int(valor):
        return str(int(valor))
    if isinstance(valor, int):
        return str(valor)
    return str(valor).strip()


def ultima_fila_con_datos(ws, columna=5, fila_inicio=2):
    """
    Devuelve el número de la última fila con un valor no vacío en
    `columna` (1=A, 2=B... por defecto 5=E), a partir de `fila_inicio`.
    Devuelve 1 si no hay ninguna fila con datos.

    Antes de consolidarse aquí, este mismo bucle de 3 líneas estaba
    copiado y pegado 5 veces en crear_registro_info.py, siempre para
    la columna E (Hoja2/Hoja3), con distinto nombre de hoja cada vez.
    """
    ultima_fila = 1
    for fila in ws.iter_rows(min_row=fila_inicio, min_col=columna, max_col=columna):
        if fila[0].value is not None:
            ultima_fila = fila[0].row
    return ultima_fila


def parsear_fecha_celda(val):
    """
    Normaliza el valor de una celda Excel (None, datetime, date, o str
    en formato "dd.mm.yyyy" / "dd/mm/yyyy" / "yyyy-mm-dd") a un objeto
    datetime.date, o None si no se puede interpretar.

    Antes de consolidarse aquí, este mismo patrón de ~12 líneas
    (isinstance datetime/date/str + bucle de 3 formatos con
    strptime/ValueError) estaba copiado y pegado 5 veces en
    crear_registro_info.py, con nombres distintos cada vez
    (_parse_fecha, _a_date_h3, _parse_date_bis, y dos variantes
    inline) pero comportamiento idéntico.
    """
    if val is None:
        return None
    if isinstance(val, _dt.datetime):
        return val.date()
    if isinstance(val, _dt.date):
        return val
    if isinstance(val, str):
        for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d"):
            try:
                return _dt.datetime.strptime(val.strip(), fmt).date()
            except ValueError:
                continue
    return None


def formatear_fecha_dmy(d):
    """
    Formatea un datetime.date (o datetime.datetime) como "dd.mm.yyyy",
    el formato de fecha que usa SAP en Hoja 3.

    Antes de consolidarse aquí, este mismo one-liner (d.strftime("%d.%m.%Y"))
    estaba definido como función anidada 2 veces en crear_registro_info.py
    (_date_str en _ajustar_fechas_fin_h3, _date_a_str_h3 en
    _actualizar_h3_heredados), con nombre distinto cada vez.
    """
    return d.strftime("%d.%m.%Y")


def clave_pir_h3(fila_row):
    """
    Extrae la clave SAP PIR (Purchasing Info Record) completa de una fila
    de Hoja 3, a partir de la tupla de celdas que devuelve
    ws.iter_rows(...) (celdas, no valores).

    Clave PIR = (Registro_info, Org_compras, Material, Centro), que
    corresponde a las columnas (A=1, D=4, E=5, F=6) de Hoja 3, es decir
    índices 0-based (0, 3, 4, 5). Usar solo (material, centro) es
    insuficiente: el mismo material puede tener condiciones para
    distintos proveedores u organizaciones de compra, y mezclarlas
    produce solapamientos fantasma o actualizaciones cruzadas.

    Devuelve (reg_info_str, org_str, material_str, centro_str), o None
    si la fila no tiene suficientes columnas o no tiene Material (col F).

    Extraída de _actualizar_h3_heredados() (antes _clave_pir_h3, función
    anidada) — lógica pura, sin dependencias de self/wb/ws.
    """
    if len(fila_row) < 6:
        return None
    val_a = fila_row[0].value   # col A  Registro info
    val_d = fila_row[3].value   # col D  Org. compras
    val_e = fila_row[4].value   # col E  Centro
    val_f = fila_row[5].value   # col F  Material
    if val_f is None:
        return None
    raw_f = normalizar_codigo_sap(val_f)
    return (
        str(val_a).strip() if val_a is not None else "",
        str(val_d).strip() if val_d is not None else "",
        str(raw_f).strip(),
        str(val_e).strip() if val_e is not None else "",
    )


def material_de_clave_pir(clave_pir):
    """
    Extrae solo el campo Material (3er elemento) de una clave PIR de 4
    campos (reg_info, org, material, centro), tal como la devuelve
    clave_pir_h3(). Devuelve "" si clave_pir es None/vacía.

    Extraída de _actualizar_h3_heredados() (antes _mat_de_clave).
    """
    return clave_pir[2] if clave_pir else ""


def formatear_clave_pir(clave_pir):
    """
    Formatea una clave PIR de 4 campos (reg_info, org, material, centro)
    como "reg|org|mat|centro" para mostrarla en logs, omitiendo los
    campos vacíos. Si no queda ningún campo no vacío, devuelve str(clave_pir).

    Extraída de _actualizar_h3_heredados() (antes _fmt_clave).
    """
    partes = [p for p in (clave_pir[0], clave_pir[1], clave_pir[2], clave_pir[3]) if p]
    return "|".join(partes) if partes else str(clave_pir)

def eliminar_filas_agrupadas(ws: "openpyxl.worksheet.worksheet.Worksheet",
                               filas) -> None:
    """
    Elimina físicamente de `ws` todas las filas de `filas`, agrupando los
    índices consecutivos en rangos y llamando a ws.delete_rows(inicio,
    cantidad) UNA sola vez por rango contiguo (en orden descendente).

    Motivo: openpyxl.delete_rows() desplaza hacia arriba todas las filas
    que quedan por debajo del punto de borrado en cada llamada. Invocarlo
    fila a fila (como se hacía antes) sobre miles de filas dispersas repite
    ese desplazamiento una vez por fila, lo que da un coste ~O(n²) y es lo
    que provocaba que la generación de un RINFO desde un Purchasing grande
    tardase varios minutos en el paso "eliminación física (coherencia con
    Hoja2)". Agrupando en rangos contiguos el número de desplazamientos se
    reduce al mínimo imprescindible, sin cambiar el resultado final.

    (19 nov 2026) Agrupar no bastaba cuando las filas están salteadas (caso real: 690 filas de la Hoja 3, una
    de cada tres, en un Purchasing de PRO A PRO): seguían siendo 690 llamadas a delete_rows(), y cada una
    recorre y mueve todas las celdas de la hoja (94 s). Ahora se recolocan todas las celdas en UNA pasada:
    cada fila que se queda sube tantas posiciones como filas borradas tenga por encima. El resultado es el
    mismo que con delete_rows() (que tampoco toca alturas de fila, celdas combinadas ni fórmulas); lo
    comprueba tests/test_eliminar_filas.py.

    (v10.4.70) Una sola versión: hasta entonces había aquí una copia antigua (la de delete_rows() por
    rangos) y la aplicación usaba la de app/rinfo/comun_rinfo.py, así que estas pruebas no comprobaban la
    real. comun_rinfo la importa de aquí como _eliminar_filas_agrupadas. Usa partes internas de openpyxl
    (ws._cells, ws._current_row): al subir openpyxl, pasar tests/test_eliminar_filas.py antes de compilar.
    """
    if not filas:
        return
    from bisect import bisect_left
    borrar = sorted(set(filas))
    a_borrar = set(borrar)
    nuevas = {}
    for (fila, col), celda in sorted(ws._cells.items()):
        if fila in a_borrar:
            continue
        nueva_fila = fila - bisect_left(borrar, fila)
        celda.row = nueva_fila
        nuevas[(nueva_fila, col)] = celda
    ws._cells = nuevas
    ws._current_row = ws.max_row if nuevas else 0


# ─────────────────────────────────────────────────────────────────────────────
#  CATÁLOGO DALI COMPLETO (catalogo-dali-completo.xlsx) — columnas
#
#  Única fuente de verdad del layout del catálogo. Se lee y se escribe SIEMPRE
#  por nombre de cabecera (fila 4), nunca por posición fija: así un valor no
#  cambia de columna cuando se insertan columnas nuevas (2026-09-28: se
#  insertaron "Texto UM (expl.)" y "Precio €" entre "Unidad SAP" y "Grupo
#  productos SAP", desplazando 8 columnas) y el fichero sigue siendo válido
#  con el formato antiguo de 20 columnas.
# ─────────────────────────────────────────────────────────────────────────────

CATALOGO_FILA_CABECERA = 4
CATALOGO_PRIMERA_FILA_DATOS = 5

# (clave interna, cabecera en el Excel, ancho de columna)
CATALOGO_COLUMNAS = (
    ("clave",            "Código DALI",                     17.14),
    ("cod_prov",         "Código Proveedor",                17.0),
    ("descripcion",      "Descripción - DALI",              81.0),
    ("unidad",           "Unidad - DALI",                   17.57),
    ("igic",             "IGIC - DALI",                     15.86),
    ("naturaleza",       "Naturaleza - DALI",               29.14),
    ("familia",          "Familia - DALI",                  44.0),
    ("subfamilia",       "Subfamilia - DALI",               58.86),
    ("proveedor",        "Proveedor Asignado - DALI",       63.43),
    ("cod_sap",          "Código SAP",                      15.57),
    ("desc_sap",         "Descripción SAP",                 48.43),
    ("unidad_sap",       "Unidad SAP",                      15.86),
    ("texto_um",         "Texto UM (expl.)",                20.0),
    ("precio",           "Precio €",                        12.57),
    ("grp_prod",         "Grupo productos SAP",             19.86),
    ("desc_grp_prod",    "Descripción grupo productos SAP", 35.0),
    ("ind_imp",          "Indicador impuestos SAP",         27.71),
    ("categoria",        "Categoría valoración",            19.14),
    ("tipo_prod",        "Tipo producto",                   13.29),
    ("grp_compras",      "Grupo compras SAP",               18.43),
    ("desc_grp_compras", "Nombre grupo compras SAP",        25.86),
    ("activo",           "Activo",                          11.14),
    # (20 nov 2026, petición de Víctor) Equivalencias. No van en el lote (no está en catalogo_web.CLAVE_WEB): al
    # regenerar el catálogo se conservan del archivo anterior por código DALI. Se juntan con la web en cada envío
    # (equivalencias_web, v10.4.32) y se cambian en la ventana «Equivalencias DALI → SAP» al terminar cada tarifa
    # (equivalencias_tarifa, v10.4.56). Mismo título que la exportación de la web.
    ("conversion",       "Conversión DALI - SAP",           22.0),
)

# Columnas cuyo valor procede del LISTADO CODIGOS DALI - SAP.xlsx.
CATALOGO_CLAVES_SAP = (
    "cod_sap", "desc_sap", "unidad_sap", "texto_um", "grp_prod",
    "desc_grp_prod", "ind_imp", "categoria", "tipo_prod", "grp_compras",
    "desc_grp_compras",
)


def normalizar_cabecera_catalogo(texto):
    """Compara cabeceras sin depender de mayúsculas ni de espacios repetidos."""
    if texto is None:
        return ""
    return " ".join(str(texto).split()).casefold()


def es_cabecera_conversion(texto):
    """(20 nov 2026) «Conversión DALI - SAP», también como venía en el Excel de Víctor («COVERSION DALI - SAP»),
    sin tildes o como «Equivalencias» (las mismas variantes que acepta la web al importar)."""
    import unicodedata
    t = unicodedata.normalize("NFD", str(texto or ""))
    t = "".join(ch for ch in t if unicodedata.category(ch) != "Mn")
    t = " ".join(t.upper().split())
    return re.fullmatch(r"(CON?VERSION|EQUIVALENCIAS?)( DALI ?- ?SAP)?", t) is not None


def mapa_columnas_catalogo(cabeceras):
    """
    Devuelve {clave_interna: nº de columna (base 1)} para las cabeceras
    reconocidas de una fila de cabecera del catálogo. Las cabeceras que no se
    reconocen se ignoran, y las columnas conocidas que falten simplemente no
    aparecen en el resultado (quien escribe debe saltárselas).
    """
    por_cabecera = {normalizar_cabecera_catalogo(h): k
                    for k, h, _ancho in CATALOGO_COLUMNAS}
    mapa = {}
    for idx, h in enumerate(cabeceras, start=1):
        clave = por_cabecera.get(normalizar_cabecera_catalogo(h))
        if clave is None and es_cabecera_conversion(h):
            clave = "conversion"
        if clave is not None and clave not in mapa:
            mapa[clave] = idx
    return mapa


def _limpiar_texto(v):
    """Quita espacios sobrantes de inicio/fin si v es texto."""
    return v.strip() if isinstance(v, str) else v


def datos_sap_desde_fila_listado(row):
    """
    Convierte una fila de LISTADO CODIGOS DALI - SAP.xlsx (valores desde la
    col A, base 0) en el diccionario con las claves SAP del catálogo.

    Columnas del LISTADO: D=Código SAP · E=Descripción SAP · F=Texto UM (expl.)
    · G=Unidad SAP · H=Grupo productos · I=Descripción grupo · J=Indicador
    impuestos · K=Categoría valoración · L=Tipo producto · M=Grupo compras ·
    N=Nombre grupo compras.
    """
    def _v(i):
        return _limpiar_texto(row[i]) if len(row) > i else None

    cod_sap = row[3] if len(row) > 3 else None
    return {
        "cod_sap":          str(cod_sap).strip() if cod_sap not in (None, "") else None,
        "desc_sap":         _v(4),
        "texto_um":         _v(5),
        "unidad_sap":       _v(6),
        "grp_prod":         _v(7),
        "desc_grp_prod":    _v(8),
        "ind_imp":          _v(9),
        "categoria":        _v(10),
        "tipo_prod":        _v(11),
        "grp_compras":      _v(12),
        "desc_grp_compras": _v(13),
    }


def es_precio_valido(v):
    """
    True si `v` sirve como "Precio €" del catálogo: un número (int/float, no
    bool) mayor que 0 y finito. Una celda vacía, un 0, un texto o un negativo
    NO deben sustituir un precio bueno del catálogo.
    """
    return (isinstance(v, (int, float)) and not isinstance(v, bool)
            and 0 < v < float("inf"))


def debe_cerrar_fin_validez(fecha_i, fecha_j, hoy, fecha_cierre):
    """
    Decide si, al dar de baja un material, hay que cerrar la fecha fin
    (col J de Hoja 3) del período más reciente a `fecha_cierre` (día anterior
    al inicio de la nueva tarifa).

    Procede solo si el período está vigente (fin vacío o >= hoy) Y empieza el
    mismo día del cierre o antes. Si empieza DESPUÉS (p. ej. un período
    01.10→30.10 con cierre 30.09), poner su fin en la fecha de cierre lo
    dejaría invertido (fin anterior al inicio): en ese caso no se toca.

    Bug real corregido (2026-10-06, MELOCOTON/FRAN Y CHEMI): el RINFO llevaba
    el período `01.10.2026 → 30.09.2026`.
    """
    vigente = fecha_j is None or fecha_j >= hoy
    empieza_a_tiempo = fecha_i is None or fecha_i <= fecha_cierre
    return bool(vigente and empieza_a_tiempo)



def leer_productos_xlsx(ruta_productos):
    """
    Lee Productos.xlsx (maestro de materiales de SAP) y devuelve (tabla_productos, filas_prod):
    {codigo_sap_str: (desc_prod, texto_um, unidad_base, grp_prod, desc_grp, tipo_producto)}.
    Clave = col B; C descripción, D tipo de producto, F grupo, G descripción del grupo, I unidad base y
    J texto UM (expl.). Datos desde la fila 2. Movido sin cambios desde AccionListadoSap._leer_productos_sap
    (v10.2.50) para usarlo también en «Asignar SAP pendientes».
    """
    from app.comun import lector_excel          # (v10.4.66) python-calamine: unas 9 veces más rápido que openpyxl
    tabla_productos = {}
    filas_prod = 0
    for fila in lector_excel.filas(ruta_productos, min_row=2):
        if all(v is None for v in fila):
            continue
        clave = fila[1] if len(fila) > 1 else None
        if clave is None or str(clave).strip() == "":
            continue
        clave = str(clave).strip()
        tipo_producto = fila[3] if len(fila) > 3 else None   # D
        desc_prod     = fila[2] if len(fila) > 2 else None   # C
        grp_prod      = fila[5] if len(fila) > 5 else None   # F
        desc_grp      = fila[6] if len(fila) > 6 else None   # G
        unidad_base   = fila[8] if len(fila) > 8 else None   # I
        texto_um      = fila[9] if len(fila) > 9 else None   # J
        tabla_productos[clave] = (desc_prod, texto_um, unidad_base,
                                   grp_prod, desc_grp, tipo_producto)
        filas_prod += 1
    return tabla_productos, filas_prod


# ── Listas de productos.xlsx (Categoría valoración) ─────────────────────────────────────────────────────────
# (13 nov 2026) Hasta ahora se leía por posición (A = código SAP, F = Categoría valoración). Con una exportación de
# SAP con otras columnas, la A traía «QUESO BRIE (10100050)» y la F el centro: ningún código casó, la Acción 3 dejó
# sin categoría a 7.159 materiales y lo envió a la web. Ahora se buscan las columnas por su cabecera, se saca el
# código de entre paréntesis y, si el listado no casa con Productos.xlsx, se para antes de escribir nada.

def _sin_acentos(texto):
    import unicodedata
    t = unicodedata.normalize("NFKD", str(texto or ""))
    return "".join(c for c in t if not unicodedata.combining(c)).lower().strip()


def clave_entre_parentesis(valor):
    """«QUESO BRIE (10100050)» → «10100050»; «3101» → «3101». SAP exporta así los campos con «descripción (clave)»."""
    import re
    t = str(valor).strip()
    m = re.search(r"\(([^()]+)\)\s*$", t)
    return m.group(1).strip() if m else t


def columnas_listas_productos(cabecera):
    """(índice del código SAP, índice de la Categoría valoración) según la fila de cabecera; si no se encuentran,
    las posiciones de siempre (A y F). Devuelve también si se han encontrado por cabecera."""
    nombres = [_sin_acentos(c) for c in (cabecera or ())]
    i_cod = next((i for i, n in enumerate(nombres)
                  if n in ("producto", "material", "numero de producto", "codigo sap", "codigo de producto")), None)
    i_cat = next((i for i, n in enumerate(nombres) if "categor" in n and "valor" in n), None)
    if i_cod is None or i_cat is None:
        return 0, 5, False
    return i_cod, i_cat, True


def leer_listas_productos(ruta_listas):
    """Lee Listas de productos.xlsx: ({código SAP: Categoría valoración más frecuente}, conflictos, filas leídas,
    por_cabecera). conflictos = [(código, {valor: n})] para los códigos con valores distintos según el centro."""
    from collections import Counter
    from app.comun import lector_excel          # (v10.4.66) python-calamine: unas 9 veces más rápido que openpyxl
    filas = iter(lector_excel.filas(ruta_listas))
    cabecera = next(filas, ())
    i_cod, i_cat, por_cabecera = columnas_listas_productos(cabecera)
    contadores, n = {}, 0
    for fila in filas:
        if not fila or all(v is None for v in fila):
            continue
        clave = fila[i_cod] if len(fila) > i_cod else None
        valor = fila[i_cat] if len(fila) > i_cat else None
        if clave is None or str(clave).strip() == "" or valor is None or str(valor).strip() == "":
            continue
        if por_cabecera:      # «DESCRIPCIÓN (código)» → código; sin cabeceras, como siempre (sin adivinar)
            clave, valor = clave_entre_parentesis(clave), clave_entre_parentesis(valor)
        else:
            clave, valor = str(clave).strip(), str(valor).strip()
        if isinstance(fila[i_cod], float) and fila[i_cod].is_integer():
            clave = str(int(fila[i_cod]))
        contadores.setdefault(clave, Counter())[valor] += 1
        n += 1
    tabla, conflictos = {}, []
    for clave, contador in contadores.items():
        if len(contador) > 1:
            conflictos.append((clave, dict(contador)))
        tabla[clave] = contador.most_common(1)[0][0]
    return tabla, conflictos, n, por_cabecera


def conflictos_en_uso(conflictos, codigos_en_uso):
    """(23 nov 2026, petición de Víctor) De los códigos con Categoría valoración distinta según el centro, solo
    cuentan los que están en uso (con algún DALI del catálogo, que es lo que hay en la web). Devuelve
    (en_uso, n_ignorados)."""
    en_uso = {str(normalizar_codigo_sap(c)).strip() for c in codigos_en_uso if c is not None and str(c).strip()}
    salida = [(c, v) for c, v in conflictos if str(normalizar_codigo_sap(c)).strip() in en_uso]
    return salida, len(conflictos) - len(salida)


def comprobar_listas_productos(tabla_categoria, tabla_productos, minimo=0.5):
    """None si Listas de productos.xlsx casa con Productos.xlsx; si no, el motivo (para parar antes de escribir).
    Casa si al menos `minimo` de sus códigos están en Productos.xlsx (en una descarga buena, casi todos)."""
    if not tabla_categoria:
        return ("No se ha leído ninguna Categoría valoración de Listas de productos.xlsx. Comprueba que se ha "
                "exportado con las columnas «Producto» y «Categoría valoración».")
    if not tabla_productos:
        return None
    casan = sum(1 for c in tabla_categoria if c in tabla_productos)
    if casan < minimo * len(tabla_categoria):
        ejemplo = next(iter(tabla_categoria))
        return (f"Listas de productos.xlsx no casa con Productos.xlsx: solo {casan} de {len(tabla_categoria)} "
                f"códigos están en Productos.xlsx (ejemplo de código leído: «{ejemplo}»). Puede que se haya "
                "exportado con otras columnas. No se ha cambiado nada: descárgalo de nuevo desde «Lista de "
                "productos» con las columnas «Producto» y «Categoría valoración» y repite la Acción 2.")
    return None


# ── ¿Abierto en Excel? (13 nov 2026) ────────────────────────────────────────────────────────────────────────────
# Registro de Víctor: la Acción 4 renombraba la tarifa completa (quitando [INCOMPLETO]) con el archivo todavía
# abierto en Excel desde la Acción 6; al volver a guardar en Excel, reaparecía el «[INCOMPLETO]». Excel deja junto
# al archivo abierto un «~$<nombre>» (con nombres largos, sin los dos primeros caracteres).
ABIERTO_EN_EXCEL = ("está abierto en Excel: guárdalo y ciérralo, y vuelve a pasar la Acción 3 "
                    "(se queda como [INCOMPLETO] hasta entonces)")


def abierto_en_excel(ruta):
    carpeta, nombre = os.path.split(ruta)
    return any(os.path.exists(os.path.join(carpeta, "~$" + n)) for n in (nombre, nombre[2:]) if n)


class ArchivoAbiertoEnExcel(RuntimeError):
    pass


def comprobar_cerrado_en_excel(ruta):
    """Lanza ArchivoAbiertoEnExcel si `ruta` está abierto en Excel (antes de renombrarlo)."""
    if abierto_en_excel(ruta):
        raise ArchivoAbiertoEnExcel(f"«{os.path.basename(ruta)}» {ABIERTO_EN_EXCEL}")
