# -*- coding: utf-8 -*-
"""
asignaciones_locales.py — tarifas con solo algunos hoteles marcados → asignaciones locales en Catálogo Asignaciones
(30 dic 2026). Sin tkinter.
Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).

Decisiones de Víctor (30 dic 2026):
  - Al generar el RINFO de una TARIFA que marca solo algunos hoteles (no los 10), sus artículos pasan a Catálogo
    Asignaciones como asignaciones locales de esos hoteles: sin cargarla a mano en «Importar asignación local» y sin
    tocar el catálogo general (el resto de hoteles no ve ese proveedor ni ese precio). Con los 10 marcados, es una
    tarifa general, como siempre.
  - Valen del primer al último día del periodo del RINFO. Si aún no ha empezado, la web las guarda y las aplica ese
    día; hasta entonces, esos hoteles ven el precio en gris con «desde …» en los artículos que hoy no tienen precio.
  - Se envían solas (se apunta en la consola). Esperan en RECURSOS/consola_asignaciones_pendientes.json hasta que la
    web las tiene, como los precios con fechas.
La tarifa se lee igual que la lee «Importar asignación local» de la web («Proveedor:» y la tabla por los títulos de
sus columnas). Contrato con POST /admin/catalogo/asignaciones-locales (web v1.22.37). Pruebas en
tests/test_asignaciones_locales.py.
"""
import json
import os
import threading
import unicodedata

NOMBRE_PENDIENTES = "consola_asignaciones_pendientes.json"
TOTAL_HOTELES = 10
_CERROJO = threading.Lock()


def es_local(siglas):
    """True si la tarifa marca algunos hoteles, pero no todos."""
    return 0 < len(set(siglas or ())) < TOTAL_HOTELES


def aviso_otro_proveedor(n, proveedor, siglas):
    """(30 dic 2026) Nivel y texto del aviso de la Acción 3 para los `n` artículos de la tarifa cuyo proveedor asignado
    no es el de la tarifa (no cambian en el catálogo). Con algunos hoteles marcados no es un caso irregular: al crear
    el Registro Info irán como asignación local de esos hoteles (`_asignacion_local_de_tarifa`). Sin hoteles marcados,
    se recuerda que, si la tarifa es solo para algunos, hay que marcarlos. Devuelve (nivel, texto)."""
    siglas = sorted(set(siglas or ()))
    if es_local(siglas):
        return "INFO", (f"  └ {n} código(s) DALI de la tarifa tienen otro Proveedor Asignado, no «{proveedor}»: no "
                        "cambian en el catálogo general. Al crear el Registro Info se mandarán a Catálogo "
                        f"Asignaciones como asignación local de {', '.join(siglas)}; el resto de hoteles no cambia:")
    texto = (f"  ⚠  CASO IRREGULAR: {n} código(s) DALI de la tarifa NO tienen «{proveedor}» como Proveedor Asignado "
             "en ARTICULOS_DALI.xlsx — fila(s) NO modificada(s)")
    if not siglas:
        texto += (". Si la tarifa es solo para algunos hoteles, márcalos en la tarifa: al crear el Registro Info se "
                  "mandarán como asignación local de esos hoteles")
    return "WARN", texto + ":"


def clave_dali(v):
    """El código DALI como texto sin ceros delante («001956», 1956.0 y 1956 → «1956»), para compararlo."""
    n = _numero(v)
    return str(int(n)) if n is not None and n == int(n) else str(v or "").strip()


def _norm(v):
    t = unicodedata.normalize("NFD", "" if v is None else str(v))
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return " ".join(t.upper().split())


def _texto(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = str(v).strip()
    return t or None


def _numero(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).replace("€", "").replace(" ", "").strip()
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return None


def leer_filas(filas_hoja):
    """De las filas de la hoja TARIFA (listas de valores): (proveedor, [filas]). Cada fila: codigo_dali, codigo_sap,
    codigo_proveedor, descripcion y precio (PRECIO NUEVO si lo trae y es mayor que 0; si no, PRECIO). Sin código DALI
    o sin precio mayor que 0, la fila no va. (None, []) si no se encuentra «Proveedor:» o la cabecera. Una tabla sin
    columna CODIGO DALI (plantilla «solo SAP» de la Acción 6, 30 dic 2026) da las filas con codigo_dali None: se
    completan con con_dali_del_catalogo."""
    proveedor, cab = None, None
    filas_hoja = [list(f or ()) for f in filas_hoja]
    for i, fila in enumerate(filas_hoja[:20]):
        if proveedor is None:
            for j, c in enumerate(fila):
                if _norm(c) == "PROVEEDOR:":
                    proveedor = _texto(fila[j + 1]) if j + 1 < len(fila) else None
                    break
        if cab is None and any(_norm(c) in ("CODIGO DALI", "CODIGO SAP") for c in fila):
            cab = (i, {_norm(c): j for j, c in enumerate(fila) if _norm(c)})
    if not proveedor or cab is None or "PRECIO" not in cab[1]:
        return None, []
    fila_cab, col = cab
    solo_sap = "CODIGO DALI" not in col     # (30 dic 2026) plantilla «solo SAP» de la Acción 6: DALI del catálogo
    salida = []
    for fila in filas_hoja[fila_cab + 1:]:
        if not any(c not in (None, "") for c in fila):
            break                                    # fila en blanco: fin de la tabla
        valor = lambda nombre: fila[col[nombre]] if nombre in col and col[nombre] < len(fila) else None  # noqa: E731
        dali = None if solo_sap else _numero(valor("CODIGO DALI"))
        if solo_sap and not _texto(valor("CODIGO SAP")):
            continue
        if not solo_sap and (dali is None or dali <= 0):
            continue
        precio = _numero(valor("PRECIO NUEVO"))
        if precio is None or precio <= 0:
            precio = _numero(valor("PRECIO"))
        if precio is None or precio <= 0:
            continue
        salida.append({"codigo_dali": int(dali) if dali is not None else None,
                       "codigo_sap": _texto(valor("CODIGO SAP")),
                       "codigo_proveedor": _texto(valor("CODIGO PROVEEDOR")),
                       "descripcion": _texto(valor("DESCRIPCION") or valor("DESCRIPCION SAP")),
                       "precio": round(precio, 4)})
    return proveedor, salida


def con_dali_del_catalogo(filas, catalogo):
    """(30 dic 2026) Las filas de una plantilla «solo SAP» (sin código DALI) pasan a los artículos del catálogo con
    ese código SAP: una fila por artículo DALI, con sus datos. Las que ya traen DALI quedan igual; las de un SAP que
    no está en el catálogo, fuera. `catalogo`: catalogo_local.leer_catalogo. Devuelve (filas, SAP sin artículo)."""
    por_sap = {}
    for clave, d in catalogo or ():
        sap = _texto(d.get("cod_sap"))
        if sap:
            por_sap.setdefault(sap, []).append(clave)
    salida, sin_articulo = [], []
    for f in filas:
        if f.get("codigo_dali") is not None:
            salida.append(f)
            continue
        claves = por_sap.get(_texto(f.get("codigo_sap")) or "", [])
        if not claves:
            sin_articulo.append(f.get("codigo_sap"))
        for clave in claves:
            n = _numero(clave)
            if n is not None and n > 0:
                salida.append(dict(f, codigo_dali=int(n)))
    return salida, sin_articulo


def leer_tarifa(ruta_tarifa):
    """leer_filas sobre la hoja «TARIFA» (o la activa) del archivo. (None, []) si no se puede leer."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(ruta_tarifa, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001 — sin tarifa legible no hay nada que enviar (quien llama lo dice)
        return None, []
    try:
        ws = wb["TARIFA"] if "TARIFA" in wb.sheetnames else wb.active
        return leer_filas(ws.iter_rows(values_only=True))
    finally:
        wb.close()


def envio(proveedor, siglas, rango, filas, archivo):
    """El envío que entiende la web. `rango`: (inicio, fin) como date (precios_periodo.rango)."""
    return {"proveedor": proveedor, "hoteles": sorted(set(siglas)), "valida_desde": rango[0].isoformat(),
            "valida_hasta": rango[1].isoformat(), "archivo": archivo or "", "filas": filas}


def _clave(e):
    return e["archivo"], e["proveedor"], tuple(e["hoteles"]), e["valida_desde"]


def leer_pendientes(carpeta_recursos):
    try:
        with open(os.path.join(carpeta_recursos, NOMBRE_PENDIENTES), encoding="utf-8") as f:
            return list(json.load(f)["pendientes"])
    except (OSError, ValueError, KeyError, TypeError):
        return []


def anotar(carpeta_recursos, e):
    """Deja el envío esperando (el último de la misma tarifa, hoteles e inicio sustituye al anterior)."""
    with _CERROJO:
        todos = [x for x in leer_pendientes(carpeta_recursos) if _clave(x) != _clave(e)]
        todos.append(e)
        _escribir(carpeta_recursos, todos)


def quitar(carpeta_recursos, e):
    """Quita un envío que ya tiene la web (si no ha cambiado mientras tanto)."""
    with _CERROJO:
        _escribir(carpeta_recursos, [x for x in leer_pendientes(carpeta_recursos) if x != e])


def _escribir(carpeta_recursos, envios):
    ruta = os.path.join(carpeta_recursos, NOMBRE_PENDIENTES)
    if not envios:
        try:
            os.remove(ruta)
        except FileNotFoundError:
            pass
        return
    tmp = ruta + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"pendientes": envios}, f, ensure_ascii=False, indent=1)
    os.replace(tmp, ruta)
