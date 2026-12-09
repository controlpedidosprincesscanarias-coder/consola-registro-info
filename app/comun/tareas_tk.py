# -*- coding: utf-8 -*-
"""Tareas programadas de Tk (after / after_idle) que se cancelan solas al cerrar su ventana (v10.4.76).

La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de Víctor Alejandro Martín Andrade,
para el Departamento de Central de Compras de Princess Hotels en Canarias.

Motivo: la Consola programa muchas tareas con `after` (refrescos de la ventana del RINFO exprés, sondeos de las
ventanas que esperan a un hilo, el calendario, el inicio de sesión…). Si la ventana se cerraba antes de que
llegaran, Tk ya había borrado la función y escribía «invalid command name "…_refrescar"» (se veía en las
pruebas); y si la función seguía existiendo, se ejecutaba sobre una ventana ya cerrada.

`instalar()` hace que cada widget apunte las tareas que programa y, al destruirse (él o la ventana que lo
contiene), las cancele antes de que Tk borre sus funciones. Una tarea que ya se ejecutó o que se canceló a mano
se olvida, así que la lista no crece. Se instala una sola vez, al importar `tarifa_core` (lo importan todas las
ventanas), y no cambia nada más: `after` devuelve el mismo identificador y `after_cancel` sigue valiendo.
"""
import threading
import tkinter as tk

_ATRIBUTO = "_tareas_tk_pendientes"
# La Consola también programa tareas desde los hilos (after(0, …)): la lista de cada widget se toca bajo este cerrojo.
_CERROJO = threading.Lock()


def _apuntar(widget, identificador):
    with _CERROJO:
        widget.__dict__.setdefault(_ATRIBUTO, set()).add(identificador)


def _olvidar(widget, identificador):
    with _CERROJO:
        pendientes = widget.__dict__.get(_ATRIBUTO)
        if pendientes is not None:
            pendientes.discard(identificador)


def _sacar_todas(widget):
    with _CERROJO:
        return list(widget.__dict__.pop(_ATRIBUTO, ()))


def instalar():
    """Envuelve after / after_idle / after_cancel / destroy de tkinter.Misc (idempotente)."""
    if getattr(tk.Misc, "_tareas_tk_instalado", False):
        return
    after_original = tk.Misc.after
    idle_original = tk.Misc.after_idle
    cancel_original = tk.Misc.after_cancel
    destroy_original = tk.Misc.destroy

    def _programar(widget, programar, func, args):
        caja = []

        def tarea(*a):
            if caja:
                _olvidar(widget, caja[0])
            return func(*a)

        tarea.__name__ = getattr(func, "__name__", "tarea")   # el nombre que Tk da a la función, como antes
        identificador = programar(tarea, *args)
        caja.append(identificador)
        _apuntar(widget, identificador)
        return identificador

    def after(self, ms, func=None, *args):
        if func is None:                                    # after(ms) sin función: solo espera
            return after_original(self, ms)
        return _programar(self, lambda f, *a: after_original(self, ms, f, *a), func, args)

    def after_idle(self, func, *args):
        return _programar(self, lambda f, *a: idle_original(self, f, *a), func, args)

    def after_cancel(self, id):
        _olvidar(self, id)
        return cancel_original(self, id)

    def destroy(self):
        for identificador in _sacar_todas(self):
            try:
                cancel_original(self, identificador)
            except (tk.TclError, ValueError):               # noqa: PERF203 — Tk ya sin intérprete: nada que cancelar
                pass
        destroy_original(self)

    tk.Misc.after = after
    tk.Misc.after_idle = after_idle
    tk.Misc.after_cancel = after_cancel
    tk.Misc.destroy = destroy
    tk.Misc._tareas_tk_instalado = True
