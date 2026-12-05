# -*- coding: utf-8 -*-
"""
equivalencias_tarifa.py — (v10.4.56) Revisar las equivalencias («Conversión DALI - SAP») de los artículos de una
tarifa al terminarla, antes de crear el Registro Info. Sin tkinter: la ventana está en app/ui/ventana_equivalencias.py
y la orquesta App._revisar_equivalencias_tarifa (app/principal/accion_tarifa.py).

Petición de Víctor (4 dic 2026): «una vez limpiada por completo la nueva tarifa y eliminado [INCOMPLETO] del nombre,
antes de darla por buena para crear RINFO, aparezca una ventana muy curiosa, funcional y profesional en la cual nos
indique código DALI - nombre DALI - código SAP - nombre SAP y por último la equivalencia… siempre la posibilidad de
cambiarla», y «también la unidad de medida de ambos, para saber exactamente la equivalencia correcta». Decisión de
Víctor: la ventana sale siempre. Lo guardado va a catalogo-dali-completo.xlsx y a Catálogo Asignaciones
(POST /admin/catalogo/equivalencias/fijar, web v1.20.94), que ya no tiene agente ni «Pegar equivalencias».

Si la web no se alcanza (o es anterior a la v1.20.94), lo guardado queda apuntado en
RECURSOS/consola_equivalencias_pendientes.json y se vuelve a enviar antes de la sincronización de cada envío: si no,
esa sincronización (en la que manda la web) devolvería al Excel el valor antiguo.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import json
import os
import re

from app.comun import equivalencias_web as EW

FILA_PRIMERA_TARIFA = 8          # la tabla de la TARIFA final empieza en la fila 8 (cabecera en la 7)
NOMBRE_PENDIENTES = "consola_equivalencias_pendientes.json"
_NUMERO = re.compile(r"^\d+([.,]\d+)?$")


def _texto(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return " ".join(str(v).split())


def codigos_de_tarifa(ruta):
    """[(dali, sap, descripción, formato)] de la TARIFA final (A = SAP, B = DALI, D = descripción, E = formato) desde
    la fila 8, sin repetir el DALI y en el orden de la tarifa."""
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        ws = wb["TARIFA"] if "TARIFA" in wb.sheetnames else wb.active
        vistos, salida = set(), []
        for fila in ws.iter_rows(min_row=FILA_PRIMERA_TARIFA, values_only=True):
            if not fila or len(fila) < 2:
                continue
            dali = EW.codigo_dali(fila[1])
            if dali is None or dali in vistos:
                continue
            vistos.add(dali)
            sap = _texto(fila[0])
            salida.append((dali, sap, _texto(fila[3]) if len(fila) > 3 else "",
                           _texto(fila[4]) if len(fila) > 4 else ""))
        return salida
    finally:
        wb.close()


def filas_ventana(codigos, catalogo):
    """Una fila por artículo de la tarifa con los datos del catálogo ({dali: datos} de catalogo_local.leer_catalogo):
    {dali, nombre_dali, ud_dali, sap, nombre_sap, ud_sap, conversion, en_catalogo}. Lo que no esté en el catálogo
    sale con lo de la tarifa (descripción y formato) y no se puede guardar."""
    filas = []
    for dali, sap, desc, formato in codigos:
        d = catalogo.get(dali)
        if d:
            sap_cat = _texto(d.get("cod_sap"))
            filas.append({"dali": dali, "nombre_dali": _texto(d.get("descripcion")) or desc,
                          "ud_dali": _texto(d.get("unidad")) or formato, "sap": sap_cat or sap,
                          "nombre_sap": _texto(d.get("desc_sap")), "ud_sap": _texto(d.get("unidad_sap")),
                          "conversion": EW.normalizar(d.get("conversion")), "en_catalogo": True})
        else:
            filas.append({"dali": dali, "nombre_dali": desc, "ud_dali": formato, "sap": sap, "nombre_sap": "",
                          "ud_sap": "", "conversion": None, "en_catalogo": False})
    return filas


def mostrar(valor):
    """Cómo se ve una equivalencia en la ventana: con coma decimal (0,7) y «NO»; vacía → ""."""
    v = EW.normalizar(valor)
    return "" if v is None else v.replace(".", ",")


DECIMALES_FORMULA = 6


def es_formula(texto):
    return (texto or "").strip().startswith("=")


def calcular_formula(texto):
    """(v10.4.62, petición de Víctor, 5 dic 2026: «que la celda acepte fórmula como si fuera una celda de Excel… una
    fórmula simple =a/b y que arroje el resultado») «=1000/12», «=0,5*2», «=(1+1)/4»: solo números (coma o punto
    decimal), + - * / y paréntesis; nada más se evalúa (se analiza con `ast`, nunca con eval). Devuelve el resultado
    redondeado a 6 decimales y sin ceros sobrantes, como texto («83.333333»); ValueError si no vale."""
    import ast
    import operator
    t = (texto or "").strip()
    if not t.startswith("="):
        raise ValueError("una fórmula empieza por =")
    expr = t[1:].strip().replace(",", ".")
    if not expr:
        raise ValueError("escribe la fórmula después del = (por ejemplo =1000/12)")
    operaciones = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}

    def valor(nodo):
        if isinstance(nodo, ast.Expression):
            return valor(nodo.body)
        if isinstance(nodo, ast.Constant) and isinstance(nodo.value, (int, float)) and not isinstance(nodo.value, bool):
            return float(nodo.value)
        if isinstance(nodo, ast.BinOp) and type(nodo.op) in operaciones:
            a, b = valor(nodo.left), valor(nodo.right)
            if isinstance(nodo.op, ast.Div) and b == 0:
                raise ValueError("la fórmula divide entre 0")
            return operaciones[type(nodo.op)](a, b)
        if isinstance(nodo, ast.UnaryOp) and isinstance(nodo.op, (ast.UAdd, ast.USub)):
            v = valor(nodo.operand)
            return -v if isinstance(nodo.op, ast.USub) else v
        raise ValueError("en la fórmula solo valen números, + - * / y paréntesis")

    if len(expr) > 100:
        raise ValueError("la fórmula es demasiado larga")
    try:
        arbol = ast.parse(expr, mode="eval")
    except SyntaxError:
        raise ValueError("la fórmula no se entiende (por ejemplo =1000/12)") from None
    resultado = round(valor(arbol), DECIMALES_FORMULA)
    if resultado <= 0:
        raise ValueError("el resultado de la fórmula tiene que ser mayor que 0")
    texto_res = f"{resultado:.{DECIMALES_FORMULA}f}".rstrip("0").rstrip(".")
    return texto_res


def validar(texto):
    """Lo que se escribe en la casilla: vacío (sin equivalencia), un número mayor que 0 (1, 1000, 0,7), «NO» o, desde
    la v10.4.62, una fórmula como en Excel («=1000/12», ver calcular_formula). Devuelve el valor normalizado (como
    la web) o None si está vacío; ValueError si no vale."""
    t = (texto or "").strip()
    if not t:
        return None
    if t.upper() == "NO":
        return "NO"
    if t.startswith("="):
        return EW.normalizar(calcular_formula(t))
    if not _NUMERO.match(t) or float(t.replace(",", ".")) <= 0:
        raise ValueError("escribe un número mayor que 0 (1, 1000, 0,7…) o NO")
    return EW.normalizar(t)


def misma_unidad(fila):
    """True si la unidad DALI y la SAP son la misma (KG y KG, UN y UN…): la equivalencia suele ser 1."""
    a, b = _texto(fila.get("ud_dali")).upper(), _texto(fila.get("ud_sap")).upper()
    return bool(a) and a == b


def cambios(filas, escritos):
    """{dali: valor normalizado o None (borrarla)} de lo escrito ({dali: texto}) que es distinto de lo que había.
    Solo artículos del catálogo; lo que no vale (ValueError) no entra (la ventana no deja guardar con errores)."""
    salida = {}
    por_dali = {f["dali"]: f for f in filas}
    for dali, texto in escritos.items():
        fila = por_dali.get(dali)
        if not fila or not fila["en_catalogo"]:
            continue
        try:
            valor = validar(texto)
        except ValueError:
            continue
        if valor != fila["conversion"]:
            salida[dali] = valor
    return salida


def errores(escritos):
    """{dali: mensaje} de lo escrito que no vale."""
    malos = {}
    for dali, texto in escritos.items():
        try:
            validar(texto)
        except ValueError as e:
            malos[dali] = str(e)
    return malos


def resumen(filas):
    """(total, con equivalencia, sin equivalencia, misma unidad sin equivalencia)."""
    con = sum(1 for f in filas if f["conversion"] is not None)
    sin_misma = sum(1 for f in filas if f["conversion"] is None and misma_unidad(f))
    return len(filas), con, len(filas) - con, sin_misma


def para_web(cambios_):
    """[{codigo_dali, valor}] para POST /admin/catalogo/equivalencias/fijar (None borra)."""
    return [{"codigo_dali": d, "valor": v} for d, v in sorted(cambios_.items())]


# ── Pendientes de enviar a la web ─────────────────────────────────────────────────────────────────────────────
def ruta_pendientes(carpeta_recursos):
    return os.path.join(carpeta_recursos, NOMBRE_PENDIENTES)


def leer_pendientes(carpeta_recursos):
    """{dali: valor o None} guardados en el Excel que aún no han llegado a la web."""
    try:
        with open(ruta_pendientes(carpeta_recursos), encoding="utf-8") as f:
            datos = json.load(f)
    except (OSError, ValueError):
        return {}
    salida = {}
    for k, v in (datos.get("pendientes") or {}).items():
        dali = EW.codigo_dali(k)
        if dali is not None:
            salida[dali] = EW.normalizar(v)
    return salida


def anotar_pendientes(carpeta_recursos, cambios_):
    """Junta `cambios_` con los que ya estaban pendientes (el último manda)."""
    todos = leer_pendientes(carpeta_recursos)
    todos.update(cambios_)
    _escribir_pendientes(carpeta_recursos, todos)
    return todos


def quitar_pendientes(carpeta_recursos, enviados):
    """Quita los que ya han llegado a la web (si no han cambiado mientras tanto)."""
    todos = leer_pendientes(carpeta_recursos)
    for dali, valor in enviados.items():
        if dali in todos and todos[dali] == valor:
            del todos[dali]
    _escribir_pendientes(carpeta_recursos, todos)
    return todos


def _escribir_pendientes(carpeta_recursos, todos):
    ruta = ruta_pendientes(carpeta_recursos)
    if not todos:
        try:
            os.remove(ruta)
        except OSError:
            pass
        return
    tmp = ruta + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"pendientes": {str(d): v for d, v in sorted(todos.items())}}, f, ensure_ascii=False, indent=1)
    os.replace(tmp, ruta)


# ── (v10.4.64) Lectura rápida del catálogo para la ventana ───────────────────────────────────────────────────────
CLAVES_VENTANA = ("clave", "descripcion", "unidad", "cod_sap", "desc_sap", "unidad_sap", "conversion")
_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _columna_de(ref):
    """«AB12» → 28 (base 1)."""
    n = 0
    for ch in ref:
        if "A" <= ch <= "Z":
            n = n * 26 + (ord(ch) - 64)
        else:
            break
    return n


def _numero_xlsx(texto):
    try:
        if any(c in texto for c in ".eE"):
            v = float(texto)
            return int(v) if v.is_integer() else v
        return int(texto)
    except ValueError:
        return texto


def _hoja_principal(zf):
    """Ruta dentro del .xlsx de la primera hoja del libro (la que abre openpyxl como activa en el catálogo)."""
    from xml.etree.ElementTree import fromstring
    libro = fromstring(zf.read("xl/workbook.xml"))
    primera = libro.find(f"{_NS}sheets/{_NS}sheet")
    rid = primera.get(f"{_NS_REL}id")
    rels = fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    for rel in rels:
        if rel.get("Id") == rid:
            destino = rel.get("Target").lstrip("/")
            return destino if destino.startswith("xl/") else "xl/" + destino
    raise ValueError("no se encuentra la hoja del catálogo")


def leer_catalogo_rapido(ruta, dalis=None):
    """(v10.4.64, petición de Víctor, 5 dic 2026: «para que la carga de la ventana de las equivalencias sea más
    rápida») {dali: {clave: valor}} con solo las columnas de la ventana (CLAVES_VENTANA) y, si se da `dalis`, solo
    esos artículos. Lee directamente el XML de la hoja, sin openpyxl: con el catálogo real de 30.259 artículos, unas
    cinco veces más rápido (7,1 s → 1,5 s). Las columnas se buscan por su cabecera en la fila 4, como siempre."""
    import zipfile
    from xml.etree.ElementTree import iterparse
    from app.comun.sap_helpers import CATALOGO_FILA_CABECERA, mapa_columnas_catalogo
    buscados = set(dalis) if dalis is not None else None
    with zipfile.ZipFile(ruta) as zf:
        compartidos = []
        if "xl/sharedStrings.xml" in zf.namelist():
            with zf.open("xl/sharedStrings.xml") as f:
                for _ev, el in iterparse(f):
                    if el.tag == f"{_NS}si":
                        compartidos.append("".join(t.text or "" for t in el.iter(f"{_NS}t")))
                        el.clear()
        hoja = _hoja_principal(zf)
        mapa, por_col, salida = None, {}, {}
        with zf.open(hoja) as f:
            for _ev, el in iterparse(f):
                if el.tag != f"{_NS}row":
                    continue
                num = int(el.get("r") or 0)
                if num < CATALOGO_FILA_CABECERA:
                    el.clear()
                    continue
                valores = {}
                for c in el.findall(f"{_NS}c"):
                    col = _columna_de(c.get("r") or "")
                    if mapa is not None and col not in por_col:
                        continue
                    tipo = c.get("t")
                    if tipo == "inlineStr":
                        valor = "".join(t.text or "" for t in c.iter(f"{_NS}t"))
                    else:
                        v = c.find(f"{_NS}v")
                        if v is None or v.text is None:
                            continue
                        if tipo == "s":
                            valor = compartidos[int(v.text)]
                        elif tipo in ("str", "e"):
                            valor = v.text
                        elif tipo == "b":
                            valor = v.text == "1"
                        else:
                            valor = _numero_xlsx(v.text)
                    valores[col] = valor
                el.clear()
                if mapa is None:                       # fila 4: cabeceras
                    cab = [valores.get(i) for i in range(1, max(valores or {0: 0}) + 1)]
                    mapa = mapa_columnas_catalogo(cab)
                    if "clave" not in mapa:
                        raise ValueError("el catálogo no tiene la columna «Código DALI» en la fila 4")
                    por_col = {mapa[k]: k for k in CLAVES_VENTANA if k in mapa}
                    continue
                dali = EW.codigo_dali(valores.get(mapa["clave"]))
                if dali is None or (buscados is not None and dali not in buscados):
                    continue
                datos = {k: valores.get(col) for col, k in por_col.items()}
                datos["clave"] = dali
                salida[dali] = datos
        if mapa is None:
            raise ValueError("el catálogo está vacío")
        return salida


def leer_catalogo_para_ventana(ruta, dalis):
    """La lectura rápida y, si algo falla en ella (un catálogo raro), la de siempre con openpyxl."""
    try:
        return leer_catalogo_rapido(ruta, dalis)
    except Exception:  # noqa: BLE001 — nunca peor que antes
        from app.comun import catalogo_local
        quiero = set(dalis)
        return {d: datos for d, datos in catalogo_local.leer_catalogo(ruta) if d in quiero}
