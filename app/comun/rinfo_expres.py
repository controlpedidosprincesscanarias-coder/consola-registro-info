# -*- coding: utf-8 -*-
"""
rinfo_expres.py — «RINFO exprés» (Acción 7): un RINFO con solo uno o varios materiales de un proveedor, para cargar
una oferta puntual o corregir un precio mal cargado sin rehacer el RINFO entero (sin tkinter).

Petición de Víctor (1 dic 2026): «crear RINFO pero de solo uno o varios materiales de un mismo proveedor: se solicita
un código SAP, la app busca la información necesaria en los Purchasing existentes y luego pregunta las fechas y el
precio a aplicar en el periodo. Serviría para cargar ofertas puntuales y/o corregir precios mal cargados en un RINFO
previo sin tener que cargar todo el RINFO con todos los materiales innecesariamente». Decisiones (1 dic 2026):
  1. es el botón 7;
  2. al terminar una oferta vuelve el precio anterior hasta su fin (el periodo que quedaba se reanuda);
  3. un precio para todos los hoteles, con la opción de poner otro en alguno;
  4. solo por código SAP;
  5. si no hay Purchasing, se avisa como al crear un RINFO y se ofrece descargarlo o crearlo desde cero.

Las fechas se escriben siempre explícitas (lección de LA GAVIOTA, 23 nov 2026): para cada material y hotel, con el
periodo nuevo [inicio, fin] y su precio, `calcular_tramos` dice qué pasa con cada periodo que ya hay en SAP:
  - no toca el periodo nuevo                          → se queda igual;
  - cabe entero dentro                                → se quita (lo sustituye el nuevo);
  - empieza antes y acaba dentro                      → se cierra la víspera del inicio;
  - empieza antes y acaba después (oferta en medio)   → se cierra la víspera y se REANUDA tras el fin, con su precio,
                                                        hasta su fin original;
  - empieza dentro y acaba después                    → empieza el día siguiente al fin.
Así, «Oferta», «Corregir un precio» y «Precio nuevo desde una fecha» son el mismo cálculo con distintas fechas.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as _dt
import os
import re
from collections import OrderedDict

from app.comun.datos_tarifa import CENTROS_TARIFA
from app.comun.sap_helpers import normalizar_codigo_sap, parsear_fecha_celda

HOJA_1 = "Info general p.reg.info"
HOJA_2 = "Datos org.compr.p.reg.info"
HOJA_3 = "Det.precios p.registros info"
HOJA_4 = "Escalas p.cond.precio PIR"

DIA = _dt.timedelta(days=1)
SIN_INICIO = _dt.date(1900, 1, 1)
SIN_FIN = _dt.date(9999, 12, 31)
CAMBIO_GRANDE = 0.30                     # más de un 30 % de diferencia con el precio actual: en rojo
ORDEN_CENTRO = {c: i for i, (_s, c, _n) in enumerate(CENTROS_TARIFA)}
SIGLA = {c: s for s, c, _n in CENTROS_TARIFA}


# ── Lectura ───────────────────────────────────────────────────────────────────────────────────────────────────────

def _txt(v):
    if v is None:
        return ""
    return str(normalizar_codigo_sap(v)).strip()


def _num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip().replace("€", "").replace(" ", "")
    if not t:
        return None
    if "," in t and "." in t:
        t = t.replace(".", "").replace(",", ".")
    else:
        t = t.replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return None


def _marcado(v):
    return _txt(v).upper() == "X"


def _celda(fila, col_1):
    return fila[col_1 - 1] if fila is not None and len(fila) >= col_1 else None


def parsear_codigos(texto):
    """Los códigos SAP escritos o pegados (separados por comas, espacios, punto y coma o líneas), sin repetir y en
    el orden en que se escribieron. Lo que no son cifras se ignora."""
    vistos, salida = set(), []
    for trozo in re.split(r"[\s,;]+", texto or ""):
        cod = re.sub(r"\D", "", trozo)
        if cod and cod not in vistos:
            vistos.add(cod)
            salida.append(cod)
    return salida


def es_purchasing(nombre):
    n = nombre.lower()
    return n.startswith("purchasing info records") and n.endswith(".xlsx") and not nombre.startswith("~$")


def purchasings_de(carpeta):
    """[(ruta, nombre, fecha de modificación)] de los Purchasing de la carpeta, del más reciente al más antiguo."""
    salida = []
    try:
        for e in os.scandir(carpeta):
            if e.is_file() and es_purchasing(e.name):
                try:
                    salida.append((e.path, e.name, _dt.datetime.fromtimestamp(e.stat().st_mtime)))
                except OSError:
                    continue
    except OSError:
        return []
    return sorted(salida, key=lambda x: x[2], reverse=True)


def materiales_de_purchasing(ruta):
    """{material: {"proveedor", "nombre", "registro", "texto", "borrado"}} de la hoja 1. (v10.4.48) También los que
    tienen el Registro Info marcado para borrar (H1 AJ, `borrado` = True; si hay otra fila sin marcar, manda esa):
    antes se saltaban y el exprés decía «sin Registro Info en ningún Purchasing» y ofrecía crearlo desde cero, que
    SAP rechaza porque el Registro Info existe. Ahora salen como dados de baja, con su número (leer_bajas)."""
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        if HOJA_1 not in wb.sheetnames:
            return {}
        salida = {}
        for f in wb[HOJA_1].iter_rows(min_row=2, values_only=True):
            mat = _txt(_celda(f, 5))
            borrado = _marcado(_celda(f, 36))
            if not mat or (mat in salida and (borrado or not salida[mat]["borrado"])):
                continue
            salida[mat] = {"proveedor": _txt(_celda(f, 3)), "nombre": _txt(_celda(f, 4)),
                           "registro": _txt(_celda(f, 1)), "texto": _txt(_celda(f, 6)), "borrado": borrado}
        return salida
    finally:
        wb.close()


def localizar(carpeta_tarifas, codigos, leer=materiales_de_purchasing):
    """Busca los códigos en los Purchasing de TARIFAS. Todos tienen que ser del mismo proveedor y estar en el mismo
    Purchasing (el más reciente que los tenga todos). Devuelve
    {"purchasing": (ruta, nombre, fecha) | None, "proveedor": cod, "nombre": nombre, "encontrados": {cod: info},
     "otro_proveedor": {cod: nombre del otro}, "sin_registro": [cod], "fuera": [cod]}."""
    archivos = purchasings_de(carpeta_tarifas)
    contenido = []
    for ruta, nombre, fecha in archivos:
        try:
            contenido.append(((ruta, nombre, fecha), leer(ruta)))
        except Exception:  # noqa: BLE001 — un archivo que no se puede leer no cuenta
            continue
    res = {"purchasing": None, "proveedor": "", "nombre": "", "encontrados": OrderedDict(),
           "otro_proveedor": OrderedDict(), "sin_registro": [], "fuera": []}
    # Dónde está cada código (el Purchasing más reciente que lo tenga)
    donde = {}
    for cod in codigos:
        for arch, mats in contenido:
            if cod in mats:
                donde[cod] = (arch, mats[cod])
                break
        else:
            res["sin_registro"].append(cod)
    if not donde:
        return res
    # El proveedor lo marca el primer código que se encuentra
    primero = next(c for c in codigos if c in donde)
    prov = donde[primero][1]["proveedor"] or donde[primero][1]["nombre"]
    res["proveedor"], res["nombre"] = donde[primero][1]["proveedor"], donde[primero][1]["nombre"]
    mios = []
    for cod in codigos:
        if cod not in donde:
            continue
        info = donde[cod][1]
        if (info["proveedor"] or info["nombre"]) != prov:
            res["otro_proveedor"][cod] = info["nombre"] or info["proveedor"]
        else:
            mios.append(cod)
    # El Purchasing más reciente con todos los del proveedor; si ninguno los tiene todos, el del primero
    elegido = None
    for arch, mats in contenido:
        if all(c in mats for c in mios):
            elegido = (arch, mats)
            break
    if elegido is None:
        elegido = next((arch, mats) for arch, mats in contenido if arch == donde[primero][0])
    res["purchasing"] = elegido[0]
    for cod in mios:
        if cod in elegido[1]:
            res["encontrados"][cod] = elegido[1][cod]
        else:
            res["fuera"].append(cod)
    return res


def leer_detalle(ruta, materiales):
    """Lo que hace falta para la ventana, de los materiales pedidos:
    {material: {"texto", "um", "registro", "proveedor", "nombre", "telefono", "centros": [centros en orden SAP],
                "periodos": {centro: [{"id", "inicio", "fin", "precio", "por", "um"}]}, "escalas": bool}}.
    `id` es la fila de la hoja 3. Lo marcado para borrar (registro, centro o línea de precio) no sale."""
    import openpyxl
    quiero = set(materiales)
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        h1 = list(wb[HOJA_1].iter_rows(min_row=2, values_only=True)) if HOJA_1 in wb.sheetnames else []
        h2 = list(wb[HOJA_2].iter_rows(min_row=2, values_only=True)) if HOJA_2 in wb.sheetnames else []
        h3 = list(wb[HOJA_3].iter_rows(min_row=2, values_only=True)) if HOJA_3 in wb.sheetnames else []
        h4 = list(wb[HOJA_4].iter_rows(min_row=2, values_only=True)) if HOJA_4 in wb.sheetnames else []
    finally:
        wb.close()
    det = OrderedDict()
    for f in h1:
        mat = _txt(_celda(f, 5))
        if mat not in quiero or mat in det or _marcado(_celda(f, 36)):
            continue
        det[mat] = {"texto": _txt(_celda(f, 6)), "um": _txt(_celda(f, 14)), "registro": _txt(_celda(f, 1)),
                    "proveedor": _txt(_celda(f, 3)), "nombre": _txt(_celda(f, 4)), "telefono": _txt(_celda(f, 30)),
                    "centros": [], "periodos": {}, "escalas": False}
    for f in h2:
        mat, centro = _txt(_celda(f, 10)), _txt(_celda(f, 6))
        if mat in det and centro and not _marcado(_celda(f, 40)) and centro not in det[mat]["centros"]:
            det[mat]["centros"].append(centro)
    for i, f in enumerate(h3, start=2):
        mat, centro = _txt(_celda(f, 6)), _txt(_celda(f, 5))
        if mat not in det or not centro or _marcado(_celda(f, 25)):
            continue
        importe = _num(_celda(f, 15))
        if importe is None:
            continue
        por = _num(_celda(f, 17)) or 1.0
        det[mat]["periodos"].setdefault(centro, []).append({
            "id": i, "inicio": parsear_fecha_celda(_celda(f, 9)), "fin": parsear_fecha_celda(_celda(f, 10)),
            "precio": importe / por if por > 0 else importe, "por": por, "um": _txt(_celda(f, 18))})
    for f in h4:
        mat = _txt(_celda(f, 6))
        if mat in det and not _marcado(_celda(f, 28)):
            det[mat]["escalas"] = True
    for d in det.values():
        d["centros"].sort(key=lambda c: ORDEN_CENTRO.get(c, 99))
        for lista in d["periodos"].values():
            lista.sort(key=lambda p: (p["inicio"] or SIN_INICIO, p["fin"] or SIN_FIN))
    return det


def leer_bajas(ruta, materiales):
    """(v10.4.48, petición de Víctor, 4 dic 2026: «¿podría indicar también el reg. info para poder trabajar sobre él en
    SAP y quitar el bloqueo?») De los materiales pedidos que están dados de baja en SAP en todos sus hoteles (H1 AJ =
    X, o todos sus centros con H2 AN = X): {material: {"registro", "texto", "centros": [centros bloqueados en orden],
    "entero": bool (el Registro Info entero marcado)}}. Los que tienen algún hotel activo no salen."""
    import openpyxl
    quiero = set(materiales)
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        h1 = list(wb[HOJA_1].iter_rows(min_row=2, values_only=True)) if HOJA_1 in wb.sheetnames else []
        h2 = list(wb[HOJA_2].iter_rows(min_row=2, values_only=True)) if HOJA_2 in wb.sheetnames else []
    finally:
        wb.close()
    info = OrderedDict()
    for f in h1:
        mat = _txt(_celda(f, 5))
        if mat not in quiero:
            continue
        d = info.setdefault(mat, {"registro": _txt(_celda(f, 1)), "texto": _txt(_celda(f, 6)), "entero": False,
                                  "activos": set(), "marcados": []})
        d["entero"] = d["entero"] or _marcado(_celda(f, 36))
    for f in h2:
        mat, centro = _txt(_celda(f, 10)), _txt(_celda(f, 6))
        if mat not in info or not centro:
            continue
        if _marcado(_celda(f, 40)):
            if centro not in info[mat]["marcados"]:
                info[mat]["marcados"].append(centro)
        else:
            info[mat]["activos"].add(centro)
    salida = OrderedDict()
    for mat in materiales:
        d = info.get(mat)
        if not d or (d["activos"] and not d["entero"]):
            continue
        centros = sorted(set(d["marcados"]) | (d["activos"] if d["entero"] else set()),
                         key=lambda c: ORDEN_CENTRO.get(c, 99))
        salida[mat] = {"registro": d["registro"], "texto": d["texto"], "centros": centros, "entero": d["entero"]}
    return salida


# ── Fechas y precios ──────────────────────────────────────────────────────────────────────────────────────────────

_RE_FECHA = re.compile(r"^\s*(\d{1,2})[-./, ]?(\d{1,2})[-./, ]?(\d{4})\s*$")


def leer_fecha(texto):
    """«01/12/2026», «1.12.2026», «01-12-2026» o «01122026» → date; None si no es una fecha."""
    m = _RE_FECHA.match(str(texto or ""))
    if not m:
        return None
    try:
        return _dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


def leer_precio(texto):
    """«1,95», «1.95», «1,95 €» → 1.95; None si no es un número o es negativo. (2 dic 2026, petición de Víctor) El 0
    vale: se pregunta si es para marcar el material para borrado o un precio 0 (ver CERO_*)."""
    n = _num(texto)
    return n if n is not None and n >= 0 else None


# Qué hacer con un precio 0 (2 dic 2026, decisión de Víctor: preguntar cada vez)
CERO_BORRAR = "borrar"      # marcar el material para borrado en SAP en esos hoteles
CERO_PRECIO = "precio"      # un periodo con precio 0,00 €


def fmt_fecha(d):
    return d.strftime("%d/%m/%Y") if d else ""


def fmt_precio(p):
    """1.95 → «1,95»; 0.12345 → «0,1235» (dos decimales como mínimo, cuatro como máximo)."""
    if p is None:
        return ""
    t = f"{p:.4f}".rstrip("0")
    if len(t.split(".")[1]) < 2:
        t = f"{p:.2f}"
    return t.replace(".", ",")


def fin_de_mes(d):
    siguiente = (d.replace(day=28) + _dt.timedelta(days=4)).replace(day=1)
    return siguiente - DIA


def precio_vigente(periodos, dia):
    """El periodo vigente ese día (el que empezó más tarde) o None."""
    vigentes = [p for p in periodos or ()
                if (p["inicio"] or SIN_INICIO) <= dia <= (p["fin"] or SIN_FIN)]
    return max(vigentes, key=lambda p: p["inicio"] or SIN_INICIO) if vigentes else None


def cambio(actual, nuevo):
    """Diferencia del precio nuevo sobre el actual (0,10 = +10 %), o None."""
    if not actual or nuevo is None:
        return None
    return (nuevo - actual) / actual


def es_cambio_grande(actual, nuevo):
    if not nuevo:                      # el 0 es a propósito (borrado o precio 0): no es un error al escribir
        return False
    c = cambio(actual, nuevo)
    return c is not None and abs(c) > CAMBIO_GRANDE


def fechas_por_modo(modo, hoy, periodos=None, periodo_elegido=None):
    """Las fechas que se proponen al elegir el modo:
      «oferta»  → de hoy a fin de mes;
      «corregir» → las del periodo pulsado en la línea de tiempo (o el vigente hoy);
      «nuevo»   → desde hoy hasta el fin del periodo vigente hoy (o el 31/12 de este año)."""
    if modo == "oferta":
        return hoy, fin_de_mes(hoy)
    vigente = precio_vigente(periodos or [], hoy)
    if modo == "corregir":
        p = periodo_elegido or vigente
        if p:
            return p["inicio"] or hoy, p["fin"] or _dt.date(hoy.year, 12, 31)
        return hoy, _dt.date(hoy.year, 12, 31)
    fin = vigente["fin"] if vigente and vigente["fin"] and vigente["fin"] >= hoy else _dt.date(hoy.year, 12, 31)
    return hoy, fin


def validar(inicio, fin, precios, hoy):
    """(errores, avisos) antes de generar. `precios`: {(material, centro): precio}."""
    errores, avisos = [], []
    if inicio is None or fin is None:
        errores.append("Faltan las fechas (o no son fechas válidas: dd/mm/aaaa).")
    elif fin < inicio:
        errores.append("La fecha de fin es anterior a la de inicio.")
    if not precios:
        errores.append("No hay ningún hotel marcado con precio.")
    elif any(p is None for p in precios.values()):
        errores.append("Falta el precio (o no es un número) en algún material u hotel.")
    if inicio and inicio < hoy - _dt.timedelta(days=30):
        avisos.append(f"El periodo empieza el {fmt_fecha(inicio)}, hace más de un mes: se cambian precios ya "
                      "pasados en SAP.")
    return errores, avisos


# ── El cálculo de los tramos ──────────────────────────────────────────────────────────────────────────────────────

def calcular_tramos(periodos, inicio, fin, precio):
    """Qué pasa con los periodos de un material en un hotel al poner `precio` del `inicio` al `fin`.

    `periodos`: [{"id", "inicio", "fin", "precio"}] (sin los marcados para borrar). Devuelve
    {"quitar": [id], "cambiar": [(id, nuevo_inicio | None, nuevo_fin | None)],
     "nuevas": [{"inicio", "fin", "precio", "modelo": id | None, "tipo": "nuevo" | "reanuda"}],
     "resultado": [(inicio, fin, precio, tipo)]}  ← cómo quedará en SAP, en orden; tipo «igual», «recortado»,
                                                     «nuevo» o «reanuda»."""
    quitar, cambiar, nuevas, resultado = [], [], [], []
    modelo = None
    for p in periodos or ():
        a, b = p["inicio"] or SIN_INICIO, p["fin"] or SIN_FIN
        modelo = modelo or p["id"]
        if b < inicio or a > fin:                       # no se tocan
            resultado.append((a, b, p["precio"], "igual"))
            continue
        modelo = p["id"]
        if a >= inicio and b <= fin:                    # dentro: lo sustituye el nuevo
            quitar.append(p["id"])
            continue
        if a < inicio:                                  # empieza antes: se cierra la víspera
            cambiar.append((p["id"], None, inicio - DIA))
            resultado.append((a, inicio - DIA, p["precio"], "recortado"))
            if b > fin:                                 # …y acababa después: se reanuda tras el fin
                nuevas.append({"inicio": fin + DIA, "fin": b, "precio": p["precio"], "modelo": p["id"],
                               "tipo": "reanuda"})
                resultado.append((fin + DIA, b, p["precio"], "reanuda"))
            continue
        cambiar.append((p["id"], fin + DIA, None))      # empieza dentro y acaba después
        resultado.append((fin + DIA, b, p["precio"], "recortado"))
    nuevas.insert(0, {"inicio": inicio, "fin": fin, "precio": precio, "modelo": modelo, "tipo": "nuevo"})
    resultado.append((inicio, fin, precio, "nuevo"))
    resultado.sort(key=lambda t: t[0])
    return {"quitar": quitar, "cambiar": cambiar, "nuevas": nuevas, "resultado": resultado}


def huecos(resultado, desde, hasta):
    """[(inicio, fin)] sin precio entre `desde` y `hasta` en el resultado (para avisar)."""
    salida, cursor = [], desde
    for a, b, _p, _t in sorted(resultado, key=lambda t: t[0]):
        if b < cursor:
            continue
        if a > cursor:
            salida.append((cursor, min(a - DIA, hasta)))
        cursor = max(cursor, b + DIA)
        if cursor > hasta:
            break
    if cursor <= hasta:
        salida.append((cursor, hasta))
    return [h for h in salida if h[0] <= h[1]]


def resumen_cambios(plan):
    """Cuenta filas: {"materiales", "hoteles", "nuevas", "cambiadas", "quitadas", "bajas"}. `plan`: {(mat, centro):
    tramos}; «bajas»: material y hotel marcados para borrado."""
    return {"materiales": len({m for m, _c in plan}), "hoteles": len({c for _m, c in plan}),
            "nuevas": sum(len(t["nuevas"]) for t in plan.values()),
            "cambiadas": sum(len(t["cambiar"]) for t in plan.values()),
            "quitadas": sum(len(t["quitar"]) for t in plan.values()),
            "bajas": sum(1 for t in plan.values() if t.get("baja"))}


def calcular_baja(periodos, inicio):
    """Marcar un material para borrado en un hotel desde `inicio`: lo mismo que calcular_tramos, pero sin periodo
    nuevo. Lo que acaba antes sigue igual; el periodo que está en marcha se cierra la víspera; los posteriores quedan
    marcados como los demás. En SAP todas las filas llevan el indicador de borrado (como el RINFO completo)."""
    resultado = []
    for p in periodos:
        a, b = p["inicio"] or SIN_INICIO, p["fin"] or SIN_FIN
        if b < inicio:
            resultado.append((a, b, p["precio"], "igual"))
        elif a < inicio:
            resultado.append((a, inicio - DIA, p["precio"], "recortado"))
    return {"quitar": [], "cambiar": [], "nuevas": [], "resultado": resultado, "baja": True}


def nombre_archivo(carpeta, nombre_proveedor, hoy, existe=os.path.exists):
    """«RINFO EXPRES <PROVEEDOR> [dd-mm-aaaa].xlsx» en la carpeta; «(2)», «(3)»… si ya existe."""
    limpio = re.sub(r'[\\/:*?"<>|]+', " ", str(nombre_proveedor or "PROVEEDOR")).strip()
    limpio = re.sub(r"\s+", " ", limpio)
    base = f"RINFO EXPRES {limpio} [{hoy.strftime('%d-%m-%Y')}]"
    nombre, n = f"{base}.xlsx", 2
    while existe(os.path.join(carpeta, nombre)):
        nombre, n = f"{base} ({n}).xlsx", n + 1
    return nombre


# ── La ventana: vista previa y línea de tiempo ────────────────────────────────────────────────────────────────────

def vista_previa(periodos_por_centro, precios, inicio, fin):
    """{centro: tramos} de un material: para cada hotel con precio, cómo quedará. `precios`: {centro: precio}."""
    salida = OrderedDict()
    if inicio is None or fin is None or fin < inicio:
        return salida
    for centro in sorted(precios, key=lambda c: ORDEN_CENTRO.get(c, 99)):
        precio = precios[centro]
        if precio is None:
            continue
        salida[centro] = calcular_tramos(periodos_por_centro.get(centro, []), inicio, fin, precio)
    return salida


def rango_linea_tiempo(inicio, fin, hoy):
    """(desde, hasta) que enseña la línea de tiempo: del primer día del mes, dos meses antes del inicio (o de hoy),
    a fin de mes, tres meses después del fin."""
    base_ini = min(d for d in (inicio, hoy) if d)
    base_fin = max(d for d in (fin, hoy) if d)
    m = base_ini.month - 2
    desde = _dt.date(base_ini.year + (m - 1) // 12, (m - 1) % 12 + 1, 1)
    m = base_fin.month + 3
    hasta = fin_de_mes(_dt.date(base_fin.year + (m - 1) // 12, (m - 1) % 12 + 1, 1))
    return desde, hasta


def meses_entre(desde, hasta):
    """[date del día 1 de cada mes] entre las dos fechas (para las marcas de la línea de tiempo)."""
    salida, d = [], _dt.date(desde.year, desde.month, 1)
    while d <= hasta:
        salida.append(d)
        d = (d.replace(day=28) + _dt.timedelta(days=4)).replace(day=1)
    return salida


# ── «Crear desde cero» (sin Purchasing): datos del catálogo y una tarifa mínima para el RINFO de siempre ──────────

def datos_desde_catalogo(filas_catalogo, codigos):
    """Lo que el catálogo sabe de cada código SAP: {cod: {"texto", "um", "precio_ref", "dali", "cod_prov",
    "proveedor"}} (el primer artículo DALI activo con ese SAP) y [códigos que no están]. `filas_catalogo`:
    catalogo_local.leer_catalogo."""
    por_sap = {}
    for _clave, d in filas_catalogo or ():
        sap = _txt(d.get("cod_sap"))
        if not sap:
            continue
        activo = str(d.get("activo") or "").strip().upper() not in ("NO", "N", "FALSE", "0", "INACTIVO")
        if sap in por_sap and (por_sap[sap]["_activo"] or not activo):
            continue
        por_sap[sap] = {"texto": _txt(d.get("desc_sap")) or _txt(d.get("descripcion")),
                        "um": _txt(d.get("unidad_sap")), "precio_ref": _num(d.get("precio")),
                        "dali": _txt(d.get("clave")), "cod_prov": _txt(d.get("cod_prov")),
                        "proveedor": _txt(d.get("proveedor")), "_activo": activo}
    encontrados = OrderedDict()
    faltan = []
    for cod in codigos:
        if cod in por_sap:
            info = dict(por_sap[cod])
            info.pop("_activo", None)
            encontrados[cod] = info
        else:
            faltan.append(cod)
    return encontrados, faltan


def escribir_mini_tarifa(ruta, nombre_proveedor, materiales, inicio, fin):
    """Una TARIFA mínima (hoja «TARIFA», tabla desde la fila 7) con los materiales del RINFO exprés desde cero, para
    pasársela al RINFO de siempre (CreadorRINFO). `materiales`: [(sap, dali, cod_prov, texto, um, precio)]."""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TARIFA"
    ws["B2"], ws["C2"] = "Proveedor:", nombre_proveedor
    ws["B3"], ws["C3"] = "Periodo:", f"{fmt_fecha(inicio)} - {fmt_fecha(fin)}"
    for col, titulo in enumerate(("CODIGO SAP", "CODIGO DALI", "CODIGO PROVEEDOR", "DESCRIPCION", "FORMATO",
                                  "PRECIO", "DESCUENTO", "REGISTRO INFO"), start=1):
        ws.cell(row=7, column=col, value=titulo)
    for i, (sap, dali, cod_prov, texto, um, precio) in enumerate(materiales, start=8):
        for col, v in enumerate((int(sap) if str(sap).isdigit() else sap, dali, cod_prov, texto, um, precio),
                                start=1):
            ws.cell(row=i, column=col, value=v)
    wb.save(ruta)
    return ruta


def agrupar_hoteles(periodos_por_centro, precios, centros):
    """[[centros]] en el orden de los hoteles: juntos los que tienen los mismos periodos y el mismo precio nuevo
    (para que la línea de tiempo no repita diez filas iguales)."""
    grupos = OrderedDict()
    for centro in sorted(centros, key=lambda c: ORDEN_CENTRO.get(c, 99)):
        firma = (tuple((p["inicio"], p["fin"], round(p["precio"], 4)) for p in periodos_por_centro.get(centro, [])),
                 None if precios.get(centro) is None else round(precios[centro], 4))
        grupos.setdefault(firma, []).append(centro)
    return list(grupos.values())


def etiqueta_hoteles(centros):
    """«GY», «GY IT LP» o «GY…FV (10)»."""
    siglas = [SIGLA.get(c, c) for c in centros]
    if len(siglas) <= 3:
        return " ".join(siglas)
    return f"{siglas[0]}…{siglas[-1]} ({len(siglas)})"


def candidatos_proveedor(filas_proveedores, nombre, similitud, umbral=90, maximo=8):
    """Los proveedores de Proveedores.xlsx que más se parecen a `nombre` (el del catálogo), para elegir en la ventana:
    {"lista": [(parecido, nombre_sap, codigo_sap)] de más a menos parecido, "elegido": 0 | None}. Se propone el
    primero solo si es el ÚNICO que llega al umbral (como el RINFO de siempre); si hay varios o ninguno, se elige a
    mano. `filas_proveedores`: [(nombre_sap, codigo_sap)]; `similitud(a, b)` → 0..100."""
    vistos, lista = set(), []
    for nombre_sap, codigo in filas_proveedores or ():
        nombre_sap = str(nombre_sap or "").strip()
        if not nombre_sap or nombre_sap in vistos:
            continue
        vistos.add(nombre_sap)
        lista.append((similitud(nombre or "", nombre_sap), nombre_sap, str(codigo or "").strip()))
    lista.sort(key=lambda t: -t[0])
    lista = lista[:maximo]
    buenos = [t for t in lista if t[0] >= umbral]
    return {"lista": lista, "elegido": 0 if len(buenos) == 1 else None}


def proveedor_por_codigo(filas_proveedores, codigo):
    """(2 dic 2026, petición de Víctor) El proveedor de Proveedores.xlsx con ese código SAP: (nombre, código) o None.
    `filas_proveedores`: [(nombre_sap, codigo_sap)]; «1001411», 1001411 y 1001411.0 son el mismo código."""
    buscado = _txt(codigo)
    if not buscado:
        return None
    for nombre, cod in filas_proveedores or ():
        if _txt(cod) == buscado and str(nombre or "").strip():
            return str(nombre).strip(), buscado
    return None


def telefono_en_purchasing(ruta, codigo_proveedor):
    """(2 dic 2026) El teléfono (hoja 1, AD) del proveedor con ese código SAP (hoja 1, C) en un Purchasing, o ""."""
    import openpyxl
    buscado = _txt(codigo_proveedor)
    if not buscado:
        return ""
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        if HOJA_1 not in wb.sheetnames:
            return ""
        for f in wb[HOJA_1].iter_rows(min_row=2, values_only=True):
            if _txt(_celda(f, 3)) == buscado:
                tel = _txt(_celda(f, 30))
                if tel:
                    return tel
        return ""
    finally:
        wb.close()


def ultima_tarifa_de(carpeta_tarifas, nombre_proveedor):
    """La TARIFA final más reciente del proveedor en TARIFAS (por su «Proveedor:», C2), o None. Sin RINFO ni
    temporales de Excel."""
    import openpyxl
    nombre = " ".join(str(nombre_proveedor or "").upper().split())
    if not nombre:
        return None
    candidatos = []
    try:
        entradas = list(os.scandir(carpeta_tarifas))
    except OSError:
        return None
    for e in entradas:
        n = e.name
        if (not e.is_file() or n.startswith("~$") or n.upper().startswith("RINFO ")
                or not re.search(r"\[\d{2}-\d{2}-\d{4}\]\.xlsx$", n, re.IGNORECASE)):
            continue
        try:
            wb = openpyxl.load_workbook(e.path, read_only=True, data_only=True)
            try:
                ws = wb["TARIFA"] if "TARIFA" in wb.sheetnames else wb.active
                c2 = next(ws.iter_rows(min_row=2, max_row=2, min_col=3, max_col=3, values_only=True), (None,))[0]
            finally:
                wb.close()
        except Exception:  # noqa: BLE001
            continue
        if " ".join(str(c2 or "").upper().split()) == nombre:
            candidatos.append((e.stat().st_mtime, e.path))
    return max(candidatos)[1] if candidatos else None


# ── Precio al catálogo (2 dic 2026, petición y decisión de Víctor) ─────────────────────────────────────────
# «Corregir un precio» y «Precio nuevo desde» cambian también el precio del catálogo y de Catálogo Asignaciones;
# la «Oferta puntual» no, porque es temporal y al acabar vuelve el precio anterior.
TIPOS_PRECIO_CATALOGO = ("corregir", "nuevo")


def precio_general(cfg):
    """El precio «para todos los hoteles» del material: el escrito en la ventana o, si no viene, el más repetido.
    El 0 vale (2 dic 2026, decisión de Víctor: con un precio 0, el catálogo y la web quedan a 0)."""
    p = _num(cfg.get("precio"))
    if p is not None and p >= 0:
        return p
    valores = [v for v in (cfg.get("precios") or {}).values() if v is not None and v >= 0]
    if not valores:
        return None
    return max(set(valores), key=lambda v: (valores.count(v), -valores.index(v)))


def precios_para_catalogo(filas_catalogo, materiales, tipo, mismo_proveedor):
    """Qué precios del catálogo cambia un RINFO exprés: ({dali: {"precio", "antes", "sap"}}, [(sap, dali, motivo)]).

    Solo con `tipo` en TIPOS_PRECIO_CATALOGO, salvo un borrado (precio 0 y «Marcar para borrado»), que pone el 0
    siempre. Cada artículo DALI con ese código SAP cuyo Proveedor Asignado sea el
    del exprés (`mismo_proveedor(nombre_dali)`): el catálogo guarda el precio del proveedor asignado, como hace la
    tarifa (Acción 3). Si ya tiene ese precio, no se toca. `filas_catalogo`: catalogo_local.leer_catalogo."""
    por_sap = {}
    for _clave, d in filas_catalogo or ():
        sap = _txt(d.get("cod_sap"))
        if sap:
            por_sap.setdefault(sap, []).append(d)
    cambios, omitidos = OrderedDict(), []
    for mat, cfg in materiales.items():
        # Un borrado es para siempre: pone el 0 también con «Oferta»; lo demás, solo «Corregir» y «Precio nuevo»
        if tipo not in TIPOS_PRECIO_CATALOGO and cfg.get("cero") != CERO_BORRAR:
            continue
        precio = 0.0 if cfg.get("cero") == CERO_BORRAR else precio_general(cfg)
        if precio is None:
            continue
        articulos = por_sap.get(_txt(mat), [])
        if not articulos:
            omitidos.append((mat, None, "no está en el catálogo"))
            continue
        for d in articulos:
            dali, prov = _txt(d.get("clave")), _txt(d.get("proveedor"))
            if not mismo_proveedor(prov):
                omitidos.append((mat, dali, f"tiene asignado otro proveedor ({prov or 'ninguno'})"))
                continue
            antes = _num(d.get("precio"))
            if antes is not None and abs(antes - precio) < 0.00005:
                continue
            cambios[dali] = {"precio": round(precio, 4), "antes": antes, "sap": _txt(mat)}
    return cambios, omitidos


# ── Sustituir materiales (v10.4.46, petición de Víctor, 4 dic 2026) ───────────────────────────────────────────────
# «La idea son 4 materiales, 2 nuevos y 2 a retirar, se sustituyen entre sí»: en UN SOLO RINFO, los que tienen
# Registro Info salen (baja desde la fecha del cambio en los hoteles marcados) y los que no lo tienen entran (alta
# con su precio desde esa fecha). El archivo lo escribe el RINFO completo (GeneradorDesdeExistente) con una copia del
# Purchasing que solo tiene los que salen y una TARIFA mínima con los que entran.

def centros_de_los_que_salen(detalle):
    """Los hoteles donde están activos los materiales que salen, en el orden de la tarifa."""
    centros = {c for info in detalle.values() for c in info.get("centros") or []}
    return sorted(centros, key=lambda c: ORDEN_CENTRO.get(c, 99))


def fin_propuesto_sustitucion(detalle, inicio):
    """Hasta cuándo valen los precios de los que entran: el fin del periodo vigente el día del cambio en los que salen
    (el más lejano) o, si no hay, el 31/12 de ese año."""
    fines = []
    for info in detalle.values():
        for periodos in (info.get("periodos") or {}).values():
            p = precio_vigente(periodos, inicio)
            if p and p.get("fin") and p["fin"] < SIN_FIN:
                fines.append(p["fin"])
    return max(fines) if fines else _dt.date(inicio.year, 12, 31)


def validar_sustitucion(inicio, fin, precios_nuevos, centros, hoy):
    """(errores, avisos) antes de generar. `precios_nuevos`: {material: precio o None}."""
    errores, avisos = [], []
    if inicio is None or fin is None:
        errores.append("Faltan las fechas (o no son fechas válidas: dd/mm/aaaa).")
    elif fin < inicio:
        errores.append("La fecha de fin es anterior a la del cambio.")
    if not centros:
        errores.append("Marca al menos un hotel.")
    if any(p is None for p in precios_nuevos.values()):
        errores.append("Falta el precio (o no es un número) de algún material que entra.")
    elif any(p <= 0 for p in precios_nuevos.values()):
        errores.append("El precio de los materiales que entran tiene que ser mayor que 0.")
    if inicio and inicio < hoy - _dt.timedelta(days=30):
        avisos.append(f"El cambio es el {fmt_fecha(inicio)}, hace más de un mes: se cambian precios ya pasados en SAP.")
    return errores, avisos


def nombre_mini_sustitucion(carpeta_tarifas, nombre_proveedor, hoy, existe=os.path.exists):
    """Nombre de la TARIFA mínima, de modo que el RINFO que sale («RINFO SUSTITUCION <PROVEEDOR> [hoy].xlsx», como lo
    nombra el RINFO completo) no pise uno que ya está en TARIFAS: si existe, «(2)», «(3)»…"""
    limpio = nombre_archivo("", nombre_proveedor, hoy, existe=lambda _r: False)[len("RINFO EXPRES "):]
    base, fecha = limpio.rsplit(" [", 1)
    n = 1
    while True:
        nombre = f"SUSTITUCION {base}{'' if n == 1 else f' ({n})'} [{fecha}"
        if not existe(os.path.join(carpeta_tarifas, "RINFO " + nombre)):
            return nombre
        n += 1
