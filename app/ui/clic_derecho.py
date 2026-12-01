# -*- coding: utf-8 -*-
"""
clic_derecho.py — el botón derecho copia y pega en toda la Consola (petición de Víctor, 1 dic 2026; la regla, sin
tkinter, en app/comun/clic_derecho.py).

`activar(root)` enlaza <Button-3> por CLASE (Entry, Text y Treeview), así que vale para todas las ventanas de la
Consola, también las que se abran después. Una ventana que necesite otra cosa con el botón derecho lo enlaza en su
propio widget y devuelve "break". Junto al ratón sale un aviso breve («✔ Copiado: …» / «✔ Pegado»).

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import tkinter as tk

from app.comun import clic_derecho as CD


def _portapapeles(w):
    try:
        return w.clipboard_get()
    except tk.TclError:
        return ""


def copiar(w, texto):
    w.clipboard_clear()
    w.clipboard_append(texto)


def aviso(w, texto, x=None, y=None):
    """Una etiqueta pequeña junto al ratón que se quita sola."""
    try:
        top = tk.Toplevel(w)
        top.overrideredirect(True)
        top.attributes("-topmost", True)
        tk.Label(top, text=texto, bg="#1E5631", fg="white", font=("Segoe UI", 8, "bold"), padx=6, pady=2).pack()
        x = w.winfo_pointerx() + 12 if x is None else x
        y = w.winfo_pointery() + 12 if y is None else y
        top.geometry(f"+{x}+{y}")
        top.after(1100, top.destroy)
        return top
    except tk.TclError:
        return None


def en_campo(evento):
    """<Button-3> en un Entry: copia su contenido (o lo seleccionado) o, si está vacío, pega."""
    w = evento.widget
    try:
        estado = str(w.cget("state"))
        seleccion = w.selection_get() if w.selection_present() else ""
    except tk.TclError:
        estado, seleccion = "normal", ""
    if str(w.cget("show") or ""):        # un campo de contraseña nunca se copia (sí se puede pegar)
        accion = CD.accion_campo("", "", estado == "normal", _portapapeles(w)) if not w.get() else None
    else:
        accion = CD.accion_campo(w.get(), seleccion, estado == "normal", _portapapeles(w))
    if accion is None:
        return "break"
    que, texto = accion
    if que == "copiar":
        copiar(w, texto)
        aviso(w, f"✔ Copiado: {CD.resumen(texto)}")
    else:
        w.insert("insert", texto)
        aviso(w, "✔ Pegado")
    return "break"


def en_texto(evento):
    """<Button-3> en un Text (la consola de mensajes): lo seleccionado, el código pulsado o la línea."""
    w = evento.widget
    try:
        if w.tag_ranges("sel"):
            texto = w.get("sel.first", "sel.last").strip()
        else:
            indice = w.index(f"@{evento.x},{evento.y}")
            palabra = w.get(f"{indice} wordstart", f"{indice} wordend")
            linea = w.get(f"{indice} linestart", f"{indice} lineend")
            texto = CD.texto_de_log(linea, palabra)
    except tk.TclError:
        return "break"
    if texto:
        copiar(w, texto)
        aviso(w, f"✔ Copiado: {CD.resumen(texto)}")
    return "break"


def en_lista(evento):
    """<Button-3> en un Treeview: el valor de la celda pulsada."""
    w = evento.widget
    try:
        fila, col = w.identify_row(evento.y), w.identify_column(evento.x)
        if not fila:
            return "break"
        texto = w.item(fila, "text") if col == "#0" else w.set(fila, col)
    except tk.TclError:
        return "break"
    texto = str(texto or "").strip()
    if texto:
        copiar(w, texto)
        aviso(w, f"✔ Copiado: {CD.resumen(texto)}")
    return "break"


def activar(root):
    root.bind_class("Entry", "<Button-3>", en_campo)
    root.bind_class("TEntry", "<Button-3>", en_campo)
    root.bind_class("Text", "<Button-3>", en_texto)
    root.bind_class("Treeview", "<Button-3>", en_lista)
