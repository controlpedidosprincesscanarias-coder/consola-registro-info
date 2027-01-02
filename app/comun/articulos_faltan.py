# -*- coding: utf-8 -*-
"""
articulos_faltan.py — (v10.4.96) Textos de la ventana de la Acción 1 cuando en RECURSOS no hay un listado nuevo de
artículos de DALI (ARTICULOS1.xls y ARTICULOS2.xls, o ARTICULOS.htm). Sin tkinter: la ventana está en
app/ui/ventana_articulos_faltan.py. Sustituye a los messagebox antiguos (que además decían «opción 331» en un caso y
«opción 131» en el otro; la buena es la 131, la que dicen también los avisos de columnas de la Acción 1).

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).
"""
import os

OPCION_DALI = "131"
# (2 ene 2027) Lo habitual es un solo archivo: el informe ARTICULOS.htm con estas 9 columnas, en este orden (las 6 de
# ARTICULOS1 y, a continuación, las 3 propias de ARTICULOS2). Es el orden que lee app/acciones/articulos_htm.py.
COLUMNAS_HTM = ("Código", "Descripción", "Unidad", "Familia", "Subfamilia", "Naturaleza", "Impuesto Compra",
                "Proveedor por Defecto", "No permitir compra")


def faltantes(ruta1, ruta2, nombre_htm):
    """Lo que falta en RECURSOS, para enseñarlo: [(nombre, descripción)]. Primero el informe .htm (lo habitual) y,
    como alternativa, los dos .xls de antes, si falta alguno."""
    salida = [(nombre_htm, "el informe de DALI con las 9 columnas, en un solo archivo")]
    if not (os.path.exists(ruta1) and os.path.exists(ruta2)):
        salida.append(("ARTICULOS1.xls + ARTICULOS2.xls", "o, como antes, los dos listados por separado"))
    return salida


def textos(info_fecha=None):
    """Título, subtítulo y pregunta de la ventana. Con `info_fecha` (hay un ARTICULOS_DALI.xlsx anterior), se ofrece
    usarlo; sin él, solo se explica cómo descargar el listado."""
    if info_fecha:
        return {
            "titulo": "No hay un listado nuevo de DALI",
            "subtitulo": "Puedes seguir con el ARTICULOS_DALI.xlsx que ya está en RECURSOS o descargar uno nuevo.",
            "existente": f"ARTICULOS_DALI.xlsx generado el {info_fecha}",
            "pregunta": "¿Actualizar el catálogo y Catálogo Asignaciones con este archivo?",
        }
    return {
        "titulo": "Falta el listado de artículos de DALI",
        "subtitulo": "En RECURSOS no hay un listado nuevo ni un ARTICULOS_DALI.xlsx anterior: descárgalo de DALI y "
                     "vuelve a pulsar la Acción 1.",
        "existente": None,
        "pregunta": None,
    }
