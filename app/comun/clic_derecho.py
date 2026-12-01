# -*- coding: utf-8 -*-
"""
clic_derecho.py — qué hace el botón derecho del ratón en la Consola (sin tkinter).

Petición de Víctor (1 dic 2026): «en la Consola se deberán copiar los códigos y el texto de los materiales
simplemente pulsando el botón derecho del ratón, como ya ocurre en Catálogo Asignaciones; si es una celda vacía,
entonces a la inversa». Es decir:
  - en una celda o un campo con contenido: se COPIA (lo seleccionado o, si no hay nada seleccionado, todo);
  - en un campo vacío donde se puede escribir: se PEGA lo que haya en el portapapeles;
  - en la consola de mensajes: si se pulsa sobre un código (4 cifras o más) se copia el código; si no, la línea sin
    la hora ni el nivel.
La parte de tkinter (los enlaces de clase y el aviso junto al ratón) está en app/ui/clic_derecho.py.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import re

_PREFIJO_LOG = re.compile(r"^\s*\d{1,2}:\d{2}:\d{2}\s+\[[^\]]*\]\s*")
_SIMBOLOS = " \t└├│·•»>-—✔✘⚠✓✗⏸🗑"
_CODIGO = re.compile(r"^\d{4,}$")


def accion_campo(texto, seleccion="", editable=True, portapapeles=""):
    """("copiar", texto) | ("pegar", texto) | None para un campo de una línea."""
    texto = texto or ""
    if texto.strip():
        return ("copiar", (seleccion or texto).strip())
    pegar = linea_para_pegar(portapapeles)
    if editable and pegar:
        return ("pegar", pegar)
    return None


def linea_para_pegar(portapapeles):
    """Lo que se pega en un campo de una línea: la primera línea con algo, sin espacios ni tabuladores de más."""
    for linea in str(portapapeles or "").splitlines():
        limpia = linea.replace("\t", " ").strip()
        if limpia:
            return limpia
    return ""


def texto_de_log(linea, palabra=""):
    """Lo que se copia al pulsar en la consola de mensajes: el código si se pulsa sobre uno; si no, la línea sin la
    hora, el nivel ni los símbolos del principio."""
    palabra = (palabra or "").strip()
    if _CODIGO.match(palabra):
        return palabra
    texto = _PREFIJO_LOG.sub("", linea or "")
    return texto.strip().lstrip(_SIMBOLOS).strip()


def resumen(texto, maximo=60):
    texto = " ".join(str(texto or "").split())
    return texto if len(texto) <= maximo else texto[:maximo - 1] + "…"
