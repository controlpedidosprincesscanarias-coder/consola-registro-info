# -*- coding: utf-8 -*-
"""
catalogo_web.py — la Consola escribe en el catálogo de «Catálogo Asignaciones» (etapa 6, fase 1, v10.2.50).

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).

Ver docs/propuestas/etapa6-consola-escribe-catalogo.md en el repositorio de Catálogo Asignaciones
(dali-sap-articulos-app) y su v1.20.63 (POST /admin/catalogo/lote, GET /admin/catalogo/cambios).

Cómo funciona (sin tkinter: se prueba en tests/test_catalogo_web.py):
1. La Consola guarda en el PC una COPIA del catálogo de la web (`Cache`, en %LOCALAPPDATA%) con la hora de la
   última sincronización, y solo pide lo que ha cambiado desde entonces (petición de Víctor: «que la comunicación
   con Supabase sea solo la necesaria»).
2. Después de las Acciones 2, 3 y 4 (y de resolver un SAP duplicado), el catálogo LOCAL
   (RECURSOS/catalogo-dali-completo.xlsx, que la Consola sigue escribiendo como siempre: fase 1, doble escritura)
   se compara con esa copia. `calcular_diferencias` devuelve SOLO lo distinto, en tres grupos:
     - «accion2»: datos DALI (incluidas las altas de artículos nuevos);
     - «accion3»: datos SAP;
     - «accion4»: precio y código de proveedor, agrupados por proveedor asignado (la web solo los aplica si el
       proveedor coincide, y si el código de proveedor guardado es otro, avisa y no lo toca: decisión de Víctor).
   Lo que no se haya podido enviar (sin conexión, «Ahora no»…) vuelve a salir la próxima vez, porque la diferencia
   sigue ahí: no hace falta guardar pendientes aparte.
3. Se envía primero con «simular» (la web dice qué cambiaría) y, si se confirma, se aplica, por lotes.

Nunca se borra nada en la web: un artículo que está en la web y no en el Excel local se deja como está.

4. (13 nov 2026, petición de Víctor) Lo cambiado en la web (datos SAP, código de proveedor y precio; los datos DALI
   no se editan en la web) baja solo al Excel, y la Consola no lo pisa: en cada campo **gana la última
   modificación**. Para saber quién cambió qué, la `Cache` guarda la «base»: el último valor en que coincidían el
   Excel y la web, campo a campo (`acordar`). `fusionar` compara Excel, web y base: si solo cambió la web, se baja
   al Excel; si solo cambió el Excel, se sube; si cambiaron los dos, gana el cambio más reciente (hora de la web
   frente a la hora en que la Consola vio el cambio en el Excel). Se hace antes de las acciones que escriben esos
   datos (3, 4 y 8) y antes de cada envío.
"""
import http.cookiejar
import json
import math
import os
import urllib.error
import urllib.request
from datetime import datetime

from app.comun.sap_helpers import CATALOGO_FILA_CABECERA, mapa_columnas_catalogo

DALI_APP_API_BASE = "https://dali-proxy-api.centralcompras1-canarias.workers.dev"
USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36")
FILAS_POR_LOTE = 400          # la web acepta hasta 1.000; 400 cabe de sobra en su límite de 1 MB

# Clave de cada columna del catálogo local (sap_helpers.CATALOGO_COLUMNAS) → nombre en la web.
CLAVE_WEB = {
    "clave": "codigo_dali", "cod_prov": "codigo_proveedor", "descripcion": "nombre_articulo",
    "unidad": "unidad_dali", "igic": "igic", "naturaleza": "naturaleza", "familia": "familia",
    "subfamilia": "subfamilia", "proveedor": "proveedor", "cod_sap": "codigo_sap",
    "desc_sap": "descripcion_sap", "unidad_sap": "unidad_sap", "texto_um": "texto_um_sap",
    "precio": "precio", "grp_prod": "grupo_productos_sap", "desc_grp_prod": "descripcion_grupo_sap",
    "ind_imp": "indicador_impuestos_sap", "categoria": "categoria_valoracion", "tipo_prod": "tipo_producto",
    "grp_compras": "grupo_compras_sap", "desc_grp_compras": "nombre_grupo_compras_sap", "activo": "activo",
}
GRUPOS = {
    "accion2": ("nombre_articulo", "unidad_dali", "igic", "naturaleza", "familia", "subfamilia", "proveedor", "activo"),
    "accion3": ("codigo_sap", "descripcion_sap", "unidad_sap", "texto_um_sap", "grupo_productos_sap",
                "descripcion_grupo_sap", "indicador_impuestos_sap", "categoria_valoracion", "tipo_producto",
                "grupo_compras_sap", "nombre_grupo_compras_sap"),
    "accion4": ("precio", "codigo_proveedor"),
}
# Solo se cargan desde la Consola (no se editan en la web): siempre manda lo de la Consola.
SOLO_DESDE_CONSOLA = ("nombre_articulo",)
# Se editan en la web y en la Consola: en cada uno gana la última modificación (ver fusionar).
CAMPOS_COMPARTIDOS = GRUPOS["accion3"] + GRUPOS["accion4"]
# Campo de la web → columna del Excel (inversa de CLAVE_WEB)
CLAVE_LOCAL = {web: local for local, web in CLAVE_WEB.items()}
NOMBRE_GRUPO = {"accion2": "Datos DALI", "accion3": "Datos SAP", "accion4": "Precio y código de proveedor"}



def codigos_sap_raros(bajar):
    """(v10.4.86) De lo que baja de Catálogo Asignaciones ({dali: {campo_web: valor}}), los artículos cuyo código SAP
    no es un número: [(dali, código, descripción)]. Caso real del 29 dic 2026: en la ficha de la web se guardaron
    cambiados de sitio el código SAP y la descripción («GIN BROCKMANS 0,70 L» / 10200598) y bajó así al catálogo."""
    raros = []
    for dali, campos in (bajar or {}).items():
        if "codigo_sap" not in campos:
            continue
        cod = str(campos.get("codigo_sap") or "").strip()
        if cod.endswith(".0"):
            cod = cod[:-2]
        if cod and not cod.isdigit():
            raros.append((dali, cod, str(campos.get("descripcion_sap") or "").strip()))
    return raros


def texto_codigo_sap_raro(dali, cod, desc):
    """La línea de la consola para un código SAP que no es un número."""
    base = f"DALI {dali}: en Catálogo Asignaciones el código SAP es «{cod}», que no es un número"
    d = desc[:-2] if desc.endswith(".0") else desc
    if d.isdigit():
        return (base + f", y la descripción es «{desc}»: parecen cambiados de sitio. Corrígelo en la ficha del "
                "artículo en Catálogo Asignaciones (código SAP y descripción SAP).")
    return base + ". Corrígelo en la ficha del artículo en Catálogo Asignaciones."

# ── Valores: misma normalización que la web (controllers/catalogo/lote.js) ─────────────────────────────
def texto(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)                       # 10100416.0 (Excel) → "10100416"
    t = str(v).strip()
    return t or None


def precio(v):
    if v is None or str(v).strip() == "":
        return None
    try:
        n = float(str(v).strip().replace(",", "."))
        x = n * 100
        r = math.floor(x)
        return (r + 1 if x - r >= 0.5 else r) / 100     # igual que Math.round de la web (no redondeo bancario)
    except ValueError:
        return None


def activo(v):
    if isinstance(v, bool):
        return v
    return str(v or "").strip().upper() in ("SI", "SÍ", "S", "TRUE", "1")


def normalizar(campo, v):
    if campo == "precio":
        return precio(v)
    if campo == "activo":
        return activo(v)
    return texto(v)


def codigo_dali(v):
    try:
        n = int(float(str(v).strip()))
        return n if n > 0 else None
    except (ValueError, TypeError):
        return None


# ── Catálogo local (el Excel que regenera la Consola) ───────────────────────────────────────────────────
def leer_catalogo_local(ruta):
    """{codigo_dali: {campo_web: valor normalizado}} de RECURSOS/catalogo-dali-completo.xlsx.
    Las columnas se buscan por cabecera (fila 4), como hace el resto de la Consola."""
    from app.comun import lector_excel          # (v10.4.66) python-calamine: unas 9 veces más rápido que openpyxl
    filas = iter(lector_excel.filas(ruta, min_row=CATALOGO_FILA_CABECERA))
    cabecera = next(filas, None) or ()
    mapa = mapa_columnas_catalogo(cabecera)          # clave local → nº de columna (base 1)
    indices = {CLAVE_WEB[k]: i - 1 for k, i in mapa.items() if k in CLAVE_WEB}
    if "codigo_dali" not in indices:
        raise ValueError("el catálogo local no tiene la columna «Código DALI» en la fila 4")
    catalogo = {}
    for fila in filas:
        if not fila:
            continue
        cod = codigo_dali(fila[indices["codigo_dali"]] if indices["codigo_dali"] < len(fila) else None)
        if cod is None:
            continue
        catalogo[cod] = {campo: normalizar(campo, fila[i] if i < len(fila) else None)
                         for campo, i in indices.items() if campo != "codigo_dali"}
    return catalogo


# ── Copia local de la web (se guarda en el PC) ─────────────────────────────────────────────────────────
def ruta_cache_por_defecto():
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(base, "ConsolaRegistroInfo", "catalogo_web.json")


class Cache:
    """Copia del catálogo de la web, guardada en el PC.

    - hasta: hora (del servidor) de la última sincronización; la próxima vez solo se pide lo posterior.
    - publicado_hasta: hora de la sincronización que siguió al último envío aplicado desde este PC. Lo que
      cambió en la web después se considera «editado en la web» (o enviado por otro compañero).
    - protegidos: artículos editados en la web que se dejaron fuera de un envío: siguen protegidos en los
      siguientes hasta que se incluyan a propósito o el catálogo local coincida con la web.
    """

    def __init__(self, ruta=None):
        self.ruta = ruta or ruta_cache_por_defecto()
        self.hasta = None
        self.publicado_hasta = None
        self.protegidos = set()
        self.articulos = {}
        self.base = {}                 # {cod: {campo: valor}}: último valor en que coincidían Excel y web
        self.web_cambiado_en = {}      # {cod: {campo: hora}}: cuándo se vio cambiar en la web
        self.local_cambiado_en = {}    # {cod: {campo: [valor, hora]}}: cuándo vio la Consola el cambio en el Excel

    def cargar(self):
        try:
            with open(self.ruta, encoding="utf-8") as f:
                datos = json.load(f)
            self.hasta = datos.get("hasta")
            self.publicado_hasta = datos.get("publicado_hasta")
            self.protegidos = {int(c) for c in datos.get("protegidos") or []}
            self.articulos = {int(k): v for k, v in (datos.get("articulos") or {}).items()}
            self.base = {int(k): v for k, v in (datos.get("base") or {}).items()}
            self.web_cambiado_en = {int(k): v for k, v in (datos.get("web_cambiado_en") or {}).items()}
            self.local_cambiado_en = {int(k): v for k, v in (datos.get("local_cambiado_en") or {}).items()}
        except (OSError, ValueError, TypeError, AttributeError):
            self.hasta, self.publicado_hasta, self.protegidos, self.articulos = None, None, set(), {}
            self.base, self.web_cambiado_en, self.local_cambiado_en = {}, {}, {}
        return self

    def guardar(self):
        os.makedirs(os.path.dirname(self.ruta), exist_ok=True)
        tmp = self.ruta + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"hasta": self.hasta, "publicado_hasta": self.publicado_hasta,
                       "protegidos": sorted(self.protegidos), "articulos": {str(k): v for k, v in self.articulos.items()},
                       "base": {str(k): v for k, v in self.base.items()},
                       "web_cambiado_en": {str(k): v for k, v in self.web_cambiado_en.items()},
                       "local_cambiado_en": {str(k): v for k, v in self.local_cambiado_en.items()}}, f,
                      ensure_ascii=False)
        os.replace(tmp, self.ruta)

    def aplicar_pagina(self, articulos, hasta=None):
        """Guarda los artículos recibidos. Si un campo compartido ha cambiado respecto a la copia anterior, apunta
        cuándo (`web_cambiado_en`): la hora de modificación del artículo; para el código de proveedor, que la web
        guarda en otra tabla, la hora de esta consulta (`hasta`), que es posterior o igual al cambio."""
        for a in articulos:
            cod = codigo_dali(a.get("codigo_dali"))
            if cod is None:
                continue
            anterior = self.articulos.get(cod)
            nuevo = {campo: normalizar(campo, a.get(campo))
                     for campo in set().union(*GRUPOS.values())} | {"modificado_en": a.get("modificado_en")}
            if anterior is not None:
                for campo in CAMPOS_COMPARTIDOS:
                    if anterior.get(campo) != nuevo.get(campo):
                        hora = (hasta if campo == "codigo_proveedor" else nuevo["modificado_en"]) or hasta or ""
                        self.web_cambiado_en.setdefault(cod, {})[campo] = hora
            self.articulos[cod] = nuevo

    def sincronizar(self, cliente, progreso=None):
        """Trae de la web lo cambiado desde la última vez (o todo, la primera). Devuelve cuántos artículos."""
        desde, pagina, total, hasta = self.hasta, 1, 0, None
        while True:
            datos = cliente.cambios(desde, pagina)
            hasta = hasta or datos.get("hasta")
            articulos = datos.get("articulos") or []
            self.aplicar_pagina(articulos, datos.get("hasta"))
            total += len(articulos)
            if progreso:
                progreso(total)
            if not datos.get("hay_mas"):
                break
            pagina += 1
        self.hasta = hasta
        self.guardar()
        return total


# ── Diferencias ───────────────────────────────────────────────────────────────────────────────────────
def calcular_diferencias(local, web, desde_sincronizacion=None, protegidos=()):
    """Lo que difiere entre el catálogo local y la copia de la web, por grupo.

    Devuelve {grupo: [ {codigo_dali, campos: {campo: (web, local)}, nuevo, editado_en_web, proveedor} ]}.
    - Solo los campos distintos. Un artículo que no está en la web es «nuevo»: va entero en accion2 (alta) y,
      en accion3 y accion4, con los campos que tenga rellenos (se aplican después del alta, en ese orden).
    - accion3 y accion4 de un artículo nuevo y todo accion4: un valor VACÍO en local no borra el de la web
      (puede que esa tarifa o ese listado no se haya pasado nunca por esta Consola).
    - editado_en_web: el artículo cambió en la web (o lo envió otro compañero) después de
      `desde_sincronizacion` (Cache.publicado_hasta), o está en `protegidos` (Cache.protegidos).
    - El código DALI y su descripción solo se cargan desde la Consola (decisión de Víctor, 12 nov 2026):
      la descripción local siempre manda, aunque el artículo se haya tocado en la web.
    """
    resultado = {g: [] for g in GRUPOS}
    for cod in sorted(local):
        loc = local[cod]
        w = web.get(cod)
        editado = bool(w and ((desde_sincronizacion and (w.get("modificado_en") or "") > desde_sincronizacion)
                              or cod in protegidos))
        for grupo, campos in GRUPOS.items():
            distintos = {}
            for campo in campos:
                vl = loc.get(campo)
                vw = None if w is None else w.get(campo)
                if vl is None and (grupo == "accion4" or (w is None and grupo == "accion3")):
                    continue
                if w is None and grupo == "accion2":
                    distintos[campo] = (None, vl)
                elif vl != vw:
                    distintos[campo] = (vw, vl)
            if distintos:
                resultado[grupo].append({"codigo_dali": cod, "campos": distintos, "nuevo": w is None,
                                         "editado_en_web": editado, "proveedor": loc.get("proveedor")})
    return resultado


def filas_para_enviar(diferencias, grupo, incluir_editados=False):
    """Filas para POST /admin/catalogo/lote (solo los campos distintos). Para accion4, agrupadas por proveedor:
    {proveedor: [filas]}; para el resto, {None: [filas]}."""
    por_proveedor = {}
    for d in diferencias[grupo]:
        campos = d["campos"]
        if d["editado_en_web"] and not incluir_editados and not d["nuevo"]:
            campos = {c: v for c, v in campos.items() if c in SOLO_DESDE_CONSOLA}
            if not campos:
                continue
        fila = {"codigo_dali": d["codigo_dali"]}
        for campo, (_web, local) in campos.items():
            fila[campo] = ("SI" if local else "NO") if campo == "activo" else local
        clave = d["proveedor"] if grupo == "accion4" else None
        if grupo == "accion4" and not clave:
            continue                              # sin proveedor asignado no hay tarifa con la que cuadrar
        por_proveedor.setdefault(clave, []).append(fila)
    return por_proveedor


def _valor_legible(v):
    if v is None or v == "":
        return "(vacío)"
    if isinstance(v, bool):
        return "SÍ" if v else "NO"
    return f"«{v}»"


def lineas_distintos(diferencias, maximo=20):
    """(v10.4.42, petición de Víctor, 4 dic 2026: «Siguen distintos de la web… ¿CUÁLES?») Una línea por artículo
    que sigue distinto tras el envío: «DALI 1234 (Datos DALI): proveedor web «X» · Excel «Y»». Como mucho
    `maximo`; si hay más, una última línea con cuántos faltan."""
    filas = []
    for grupo in GRUPOS:
        for d in diferencias.get(grupo) or []:
            campos = "; ".join(f"{campo} web {_valor_legible(web)} · Excel {_valor_legible(local)}"
                               for campo, (web, local) in d["campos"].items())
            extra = " (no está en la web)" if d.get("nuevo") else ""
            filas.append(f"DALI {d['codigo_dali']} ({NOMBRE_GRUPO[grupo]}){extra}: {campos}")
    if len(filas) > maximo:
        return filas[:maximo] + [f"… y {len(filas) - maximo} más."]
    return filas


def actualizar_protegidos(cache, diferencias, incluir_editados):
    """Tras un envío aplicado: los editados en la web que se dejaron fuera quedan protegidos; si se
    incluyeron, dejan de estarlo. Los protegidos que ya no tienen diferencias se quitan."""
    con_diferencias = {d["codigo_dali"] for difs in diferencias.values() for d in difs}
    editados = {d["codigo_dali"] for difs in diferencias.values() for d in difs if d["editado_en_web"]}
    if incluir_editados:
        cache.protegidos -= editados
    else:
        cache.protegidos |= editados
    cache.protegidos &= con_diferencias


# ── Lo cambiado en la web baja al Excel; gana la última modificación (13 nov 2026) ─────────────────────────
def hora_iso(t=None):
    """Hora en el mismo formato que la web (UTC, «2026-11-13T10:00:00.000Z»), para poder compararlas como texto.
    t: segundos (time.time() / os.path.getmtime) o None para ahora."""
    from datetime import timezone
    dt = datetime.now(timezone.utc) if t is None else datetime.fromtimestamp(t, timezone.utc)
    return dt.strftime("%Y-%m-%dT%H:%M:%S.") + f"{dt.microsecond // 1000:03d}Z"


def fusionar(local, cache, hora_excel, ahora=None):
    """Decide, en cada artículo que está en el Excel y en la web y en cada campo compartido (datos SAP, precio y
    código de proveedor), si el valor baja de la web al Excel o sube del Excel a la web. Gana la última modificación.

    - base conocida (`cache.base`, el último valor en que coincidían): si solo cambió la web, baja; si solo cambió
      el Excel, sube; si cambiaron los dos, gana el más reciente: la hora de la web (`cache.web_cambiado_en`, o la
      de modificación del artículo) frente a la hora en que la Consola vio el cambio del Excel
      (`cache.local_cambiado_en`, que se apunta aquí la primera vez que se ve).
    - sin base (primera vez en este PC o artículo nuevo): si el Excel está vacío y la web no, baja; si no, gana la
      hora de modificación del artículo en la web frente a `hora_excel` (la del archivo).
    - Un valor vacío en el Excel no borra el precio ni el código de proveedor de la web (regla de siempre): baja.

    Devuelve {"bajar": {cod: {campo: valor_web}}, "conflictos": [(cod, campo, valor_excel, valor_web, gana)]}.
    `cache.local_cambiado_en` queda actualizado (guardarlo con cache.guardar())."""
    ahora = ahora or hora_iso()
    bajar, conflictos = {}, []
    for cod, loc in local.items():
        web = cache.articulos.get(cod)
        if web is None:
            continue
        base = cache.base.get(cod) or {}
        vistos = cache.local_cambiado_en.get(cod) or {}
        # (18 nov 2026, petición de Víctor) Proveedor Asignado cambiado en el Excel y aún no en la web: el precio y el
        # código de proveedor de la web son del proveedor anterior y ya no corresponden. No bajan (la regeneración
        # del catálogo los acaba de vaciar); al recibir el proveedor nuevo, la web vacía su precio.
        cambia_proveedor = "proveedor" in loc and loc.get("proveedor") != web.get("proveedor")
        for campo in CAMPOS_COMPARTIDOS:
            vl, vw = loc.get(campo), web.get(campo)
            if vl == vw:
                continue
            if cambia_proveedor and campo in GRUPOS["accion4"]:
                continue
            if campo in base:
                vb = base[campo]
                cambio_excel, cambio_web = vl != vb, vw != vb
            else:
                vb, cambio_excel, cambio_web = None, None, None
            if cambio_excel:
                visto = vistos.get(campo)
                if not visto or visto[0] != vl:
                    vistos[campo] = [vl, ahora]
                    cache.local_cambiado_en[cod] = vistos
            if vl is None and (campo in GRUPOS["accion4"] or cambio_excel is None):
                gana = "web"                      # vacío en el Excel: no borra lo de la web
            elif cambio_excel is None:            # sin base
                gana = "web" if (web.get("modificado_en") or "") > hora_excel else "excel"
            elif cambio_web and not cambio_excel:
                gana = "web"
            elif cambio_excel and not cambio_web:
                gana = "excel"
            else:                                 # cambiaron los dos: el más reciente
                h_web = (cache.web_cambiado_en.get(cod) or {}).get(campo) or web.get("modificado_en") or ""
                h_excel = vistos.get(campo, [None, hora_excel])[1]
                gana = "web" if h_web > h_excel else "excel"
                conflictos.append((cod, campo, vl, vw, gana))
            if gana == "web":
                bajar.setdefault(cod, {})[campo] = vw
    return {"bajar": bajar, "conflictos": conflictos}


def acordar(cache, local):
    """Apunta como base los campos compartidos en que el Excel y la web coinciden, y olvida sus horas de cambio.
    Se llama después de bajar lo de la web y después de cada envío."""
    for cod, loc in local.items():
        web = cache.articulos.get(cod)
        if web is None:
            continue
        for campo in CAMPOS_COMPARTIDOS:
            if loc.get(campo) == web.get(campo):
                cache.base.setdefault(cod, {})[campo] = web.get(campo)
                for horas in (cache.web_cambiado_en, cache.local_cambiado_en):
                    if campo in (horas.get(cod) or {}):
                        del horas[cod][campo]
                        if not horas[cod]:
                            del horas[cod]


def quitar_campos(diferencias, campos_por_articulo):
    """Quita de las diferencias los campos {cod: {campo: …}} (los que ganaba la web pero no se pudieron bajar al
    Excel, porque estaba abierto): así tampoco se suben y no se pisa la web. Quita las entradas que se queden vacías."""
    if not campos_por_articulo:
        return diferencias
    for grupo, lista in diferencias.items():
        quedan = []
        for d in lista:
            fuera = campos_por_articulo.get(d["codigo_dali"]) or {}
            d["campos"] = {c: v for c, v in d["campos"].items() if c not in fuera}
            if d["campos"]:
                quedan.append(d)
        diferencias[grupo] = quedan
    return diferencias


def bajar_para_excel(bajar):
    """{cod: {campo_web: valor}} → {cod: {columna_local: valor}} para catalogo_local.escribir_campos."""
    return {cod: {CLAVE_LOCAL[c]: v for c, v in campos.items()} for cod, campos in bajar.items()}


def contar(diferencias, incluir_editados=True):
    """{grupo: nº de artículos con diferencias} (sin los editados en la web si incluir_editados=False)."""
    return {g: sum(len(v) for v in filas_para_enviar(diferencias, g, incluir_editados).values()) for g in GRUPOS}


def en_lotes(filas, tamano=FILAS_POR_LOTE):
    for i in range(0, len(filas), tamano):
        yield filas[i:i + tamano]


# ── Conexión con la web ───────────────────────────────────────────────────────────────────────────────
class ErrorWeb(Exception):
    """Error con un mensaje para el usuario. `codigo` es el HTTP (o None si no hubo respuesta)."""

    def __init__(self, mensaje, codigo=None):
        super().__init__(mensaje)
        self.codigo = codigo


class ClienteCatalogo:
    """Sesión con Catálogo Asignaciones (cookie), igual que la descarga del catálogo de siempre."""

    def __init__(self, base=DALI_APP_API_BASE, abrir=None):
        self.base = base.rstrip("/")
        jar = http.cookiejar.CookieJar()
        opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar))
        opener.addheaders = [("User-Agent", USER_AGENT)]
        self._abrir = abrir or opener.open

    def _peticion(self, metodo, ruta, cuerpo=None, timeout=90):
        datos = json.dumps(cuerpo).encode("utf-8") if cuerpo is not None else None
        req = urllib.request.Request(self.base + ruta, data=datos, method=metodo,
                                     headers={"Content-Type": "application/json"} if datos else {})
        try:
            with self._abrir(req, timeout=timeout) as r:
                return json.loads(r.read().decode("utf-8") or "{}")
        except urllib.error.HTTPError as e:
            try:
                detalle = json.loads(e.read().decode("utf-8")).get("error", "")
            except Exception:  # noqa: BLE001
                detalle = ""
            if e.code == 403 and ruta.startswith("/admin/catalogo"):
                detalle = ("tu cuenta no tiene el permiso «Escribir desde la Consola Registro Info» en Catálogo "
                           "Asignaciones (pídeselo al administrador principal)")
            raise ErrorWeb(f"HTTP {e.code}: {detalle or e.reason}", e.code)
        except Exception as e:  # noqa: BLE001
            raise ErrorWeb(f"sin conexión con Catálogo Asignaciones ({e})")

    def login(self, email, password):
        datos = self._peticion("POST", "/auth/login", {"email": email, "password": password}, timeout=60)
        if datos.get("requiereVerificacion"):
            raise ErrorWeb("Catálogo Asignaciones pide un código de verificación: inicia sesión una vez desde el "
                           "navegador y vuelve a intentarlo.", 428)
        if not datos.get("ok"):
            raise ErrorWeb(datos.get("error") or "inicio de sesión rechazado", 401)
        return datos

    def cambios(self, desde=None, pagina=1):
        from urllib.parse import urlencode
        q = {"pagina": pagina}
        if desde:
            q["desde"] = desde
        return self._peticion("GET", "/admin/catalogo/cambios?" + urlencode(q))

    def equivalencias(self):
        """(v10.4.32, web v1.20.89) Equivalencias «Conversión DALI - SAP» de la web (solo las que tienen valor)."""
        return self._peticion("GET", "/admin/catalogo/equivalencias", timeout=120)

    def completar_equivalencias(self, filas):
        """(v10.4.32, web v1.20.89) Rellena en la web solo las equivalencias que allí están vacías."""
        return self._peticion("POST", "/admin/catalogo/equivalencias/completar", {"filas": filas}, timeout=120)

    def fijar_equivalencias(self, filas):
        """(v10.4.56, web v1.20.94) Guarda las equivalencias revisadas al terminar una tarifa: sobrescribe la de la web
        y un valor vacío (None) la borra."""
        return self._peticion("POST", "/admin/catalogo/equivalencias/fijar", {"filas": filas}, timeout=120)

    def precios_periodo(self, filas, archivo=None):
        """(web v1.22.26) Precios con sus fechas de validez: la web pone cada uno el día que empieza."""
        campos = ("codigo_dali", "proveedor", "precio", "desde", "hasta", "tipo")
        return self._peticion("POST", "/admin/catalogo/precios-periodo",
                              {"archivo": archivo, "filas": [{c: f[c] for c in campos} for f in filas]}, timeout=120)

    def asignaciones_locales(self, envio):
        """(30 dic 2026, web v1.22.37) Asignaciones locales de una tarifa con solo algunos hoteles marcados (ver
        app/comun/asignaciones_locales.py): la web las aplica en esos hoteles, ya o el día que empieza el periodo."""
        return self._peticion("POST", "/admin/catalogo/asignaciones-locales", envio, timeout=180)

    def lote(self, origen, filas, simular, proveedor_tarifa=None, archivo=None, sincronizado_desde=None,
             renombres_proveedor=None):
        cuerpo = {"origen": origen, "simular": bool(simular), "filas": filas}
        if renombres_proveedor:                   # (19 nov 2026) solo accion2; web v1.20.72 o posterior
            cuerpo["renombres_proveedor"] = [{"antes": r["antes"], "despues": r["despues"]} for r in renombres_proveedor]
        if proveedor_tarifa:
            cuerpo["proveedor_tarifa"] = proveedor_tarifa
        if archivo:
            cuerpo["archivo"] = archivo
        if sincronizado_desde:
            cuerpo["sincronizado_desde"] = sincronizado_desde
        return self._peticion("POST", "/admin/catalogo/lote", cuerpo)


# ── Acceso a la Consola (v10.2.50) ───────────────────────────────────────────────────────────────────
# Decisión de Víctor (13 nov 2026): solo entra en la Consola quien inicia sesión en Catálogo Asignaciones con una
# cuenta activa (la web ya no deja entrar a las inactivas), de administrador y con el permiso «Escribir desde la
# Consola Registro Info» (el administrador principal los tiene todos, como en la web). No se anota nada.
PERMISO_CONSOLA = "admin-catalogo-escribir"
NO_AUTORIZADO = "Usuario no autorizado."


def usuario_autorizado(usuario):
    if not isinstance(usuario, dict) or usuario.get("rol") != "admin":
        return False
    return bool(usuario.get("esAdminPrincipal")) or PERMISO_CONSOLA in (usuario.get("permisos") or [])


def comprobar_acceso(cliente, email, password):
    """Inicia sesión y comprueba si la cuenta puede usar la Consola.

    Devuelve (estado, mensaje, usuario). Estados: «ok», «no_autorizado», «credenciales» (email o contraseña
    incorrectos: hay que borrar las guardadas), «verificacion» (la web pide un código por email), «sin_conexion»
    y «error» (otro fallo de la web: se puede reintentar)."""
    if not (email or "").strip() or not password:
        return "credenciales", "Indica email y contraseña.", None
    try:
        datos = cliente.login(email.strip(), password)
    except ErrorWeb as e:
        if e.codigo == 428:
            return "verificacion", str(e), None
        if e.codigo in (400, 401):
            return "credenciales", "Email o contraseña incorrectos.", None
        if e.codigo == 403:
            return "no_autorizado", NO_AUTORIZADO, None
        if e.codigo is None:
            return "sin_conexion", ("No hay conexión con Catálogo Asignaciones. Comprueba la red y pulsa "
                                    "«Entrar» otra vez."), None
        return "error", f"Catálogo Asignaciones no responde bien ({e}). Inténtalo otra vez en unos minutos.", None
    usuario = datos.get("usuario") or {}
    if not usuario_autorizado(usuario):
        return "no_autorizado", NO_AUTORIZADO, None
    return "ok", f"Sesión iniciada: {usuario.get('nombre') or usuario.get('email') or email}.", usuario


# ── Enviar un grupo entero (simular o aplicar), por lotes ─────────────────────────────────────────────
def enviar_grupo(cliente, grupo, por_proveedor, simular, archivo=None, sincronizado_desde=None, renombres=None):
    """Envía las filas de un grupo. Devuelve el resumen sumado y las listas de cambios, irregulares y avisos.
    `renombres`: cambios de nombre de proveedor (renombres_proveedor.detectar), solo para accion2."""
    total = {"recibidas": 0, "nuevos": 0, "cambiados": 0, "sin_cambios": 0, "irregulares": 0, "editados_en_web": 0}
    cambios, irregulares, avisos = [], [], []
    for proveedor, filas in por_proveedor.items():
        for lote in en_lotes(filas):
            r = cliente.lote(grupo, lote, simular, proveedor_tarifa=proveedor if grupo == "accion4" else None,
                             archivo=archivo, sincronizado_desde=sincronizado_desde,
                             renombres_proveedor=renombres if grupo == "accion2" else None)
            for k in total:
                total[k] += int((r.get("resumen") or {}).get(k) or 0)
            cambios.extend(r.get("cambios") or [])
            irregulares.extend(r.get("irregulares") or [])
            avisos.extend(r.get("avisos") or [])
    return {"resumen": total, "cambios": cambios, "irregulares": irregulares, "avisos": avisos}


def anotar_sin_cambios(cache, grupo, por_proveedor, resultado):
    """(v10.4.44, caso real del 4 dic 2026: DALI 12588 y 13362, «proveedor web «INNOVACION DE PROD. Y SERVICIOS SL
    ( IPS )» · Excel «INNOVACION DE PRODUCTOS Y SERVICIOS SL»» en cada envío.) Tras un envío aplicado, una fila que
    la web recibió y no cambió ni marcó como irregular es porque la web ya tiene esos valores; pero esos artículos
    no vuelven en «cambios» (no se han modificado), así que la copia local de la web se quedaba con lo antiguo y
    el aviso «Siguen distintos de la web» salía siempre. Se apuntan en la copia los valores enviados.
    Devuelve los códigos DALI corregidos en la copia."""
    tocados = {cambio.get("codigo_dali") for cambio in resultado.get("cambios") or []}
    tocados |= {irr.get("codigo_dali") for irr in resultado.get("irregulares") or []}
    corregidos = []
    for filas in por_proveedor.values():
        for fila in filas:
            cod = codigo_dali(fila.get("codigo_dali"))
            art = cache.articulos.get(cod)
            if cod is None or art is None or fila.get("codigo_dali") in tocados or cod in tocados:
                continue
            distinto = False
            for campo, valor in fila.items():
                if campo == "codigo_dali" or campo not in GRUPOS[grupo]:
                    continue
                v = normalizar(campo, valor)
                if art.get(campo) != v:
                    art[campo] = v
                    distinto = True
            if distinto:
                corregidos.append(cod)
    return corregidos
