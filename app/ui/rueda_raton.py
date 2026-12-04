# -*- coding: utf-8 -*-
"""
rueda_raton.py — (v10.4.60) La rueda del ratón mueve la tabla de una ventana esté donde esté el puntero dentro de ella.

Caso real (Víctor, 4 dic 2026, ventana «Equivalencias DALI → SAP»: «tampoco funciona el scroll en la ventana»). Antes
se enlazaba la rueda al entrar en el Canvas y se quitaba al salir; pero pasar el ratón por encima de una fila (un widget
hijo del Canvas) también cuenta para Tk como «salir» del Canvas, así que la rueda se quitaba justo al ponerse sobre la
tabla. Ahora se enlaza en la propia ventana (Toplevel): su etiqueta está en todos sus widgets, así que vale en
cualquier sitio de la ventana y no toca las demás.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""


def pasos(delta):
    """Unidades a mover por un evento de la rueda (Windows da múltiplos de 120; el signo es la dirección)."""
    if not delta:
        return 0
    n = int(-delta / 120)
    return n or (-1 if delta > 0 else 1)


def activar(ventana, canvas):
    """La rueda (y en Linux los botones 4 y 5) mueve `canvas` en cualquier punto de `ventana`."""
    def rueda(evento):
        if canvas.winfo_exists():
            canvas.yview_scroll(pasos(getattr(evento, "delta", 0)), "units")
        return "break"

    ventana.bind("<MouseWheel>", rueda, add="+")
    ventana.bind("<Button-4>", lambda _e: (canvas.yview_scroll(-1, "units"), "break")[1], add="+")
    ventana.bind("<Button-5>", lambda _e: (canvas.yview_scroll(1, "units"), "break")[1], add="+")
    return rueda


def mantener_visible(canvas, contenido, widget, margen=4):
    """Desplaza `canvas` lo justo para que `widget` (dentro de `contenido`, la ventana del Canvas) se vea entero: así,
    al bajar con Intro o las flechas por las filas, la tabla acompaña al cursor."""
    canvas.update_idletasks()
    alto_total = contenido.winfo_height()
    alto_visible = canvas.winfo_height()
    if alto_total <= alto_visible or alto_total <= 0:
        return
    y0 = widget.winfo_rooty() - contenido.winfo_rooty()
    y1 = y0 + widget.winfo_height()
    arriba = canvas.canvasy(0)
    abajo = arriba + alto_visible
    if y0 - margen < arriba:
        canvas.yview_moveto(max(0.0, (y0 - margen) / alto_total))
    elif y1 + margen > abajo:
        canvas.yview_moveto(min(1.0, (y1 + margen - alto_visible) / alto_total))
