# -*- coding: utf-8 -*-
"""
lector_excel.py — (v10.4.66) Lectura rápida de Excel grandes en solo lectura, con python-calamine.

Petición de Víctor (5 dic 2026): «¿utilizar Rust podría mejorar alguna de mis aplicaciones?» y, tras la propuesta,
«ok, probamos si realmente vale la pena». python-calamine es una librería de Python hecha en Rust que lee los .xlsx
sin crear un objeto por celda. Medido con datos inventados del tamaño real (catálogo de 30.000 artículos, Productos
de 45.000 materiales y Listas de productos de 120.000 filas): unas 9 veces más rápido que openpyxl en modo solo
lectura (4,1 s → 0,5 s; 2,8 s → 0,3 s; 4,1 s → 0,45 s).

Solo sirve para LEER. Para escribir (con formatos, colores y fórmulas) se sigue usando openpyxl.

Devuelve lo mismo que `ws.iter_rows(values_only=True)` de openpyxl con `read_only=True, data_only=True`, porque el
resto de la Consola está escrito para eso:
  - las celdas vacías como None (calamine da «»);
  - los números enteros como int (calamine da 5.0 y openpyxl 5; con 5.0, str() daría «5.0» en los códigos SAP);
  - las fechas siempre como datetime (calamine da date si no tienen hora);
  - filas como tuplas, todas del mismo largo.
Diferencias conocidas, que no afectan a cómo se usan estos datos:
  - una celda con error (#N/A, #¡REF!…) sale como None; openpyxl daba el texto del error (en los archivos que se leen
    así, catálogo, Productos, Listas de productos, ARTICULOS_DALI y Purchasing, no los hay);
  - una celda con SOLO espacios puede salir como None si el archivo no lleva xml:space="preserve"; la Consola recorta
    esos valores antes de usarlos. Un texto con espacios delante o detrás («  x ») sale igual que con openpyxl.

Si python-calamine no está o falla con un archivo, se lee con openpyxl, como siempre: nunca peor que antes.

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas, son de
Víctor Alejandro Martín Andrade (VAMA).
"""
import datetime as _dt

_ENTERO_EXACTO = 2 ** 53     # por encima, un float ya no representa enteros exactos: se deja como float


def _valor(v):
    """Un valor de calamine como lo daría openpyxl."""
    if v == "":
        return None
    t = type(v)
    if t is float:
        return int(v) if v.is_integer() and -_ENTERO_EXACTO < v < _ENTERO_EXACTO else v
    if t is _dt.date:
        return _dt.datetime(v.year, v.month, v.day)
    return v


def _fila(fila):
    return tuple(_valor(v) for v in fila)


def _hoja_activa(ruta, nombres):
    """Nombre de la hoja que openpyxl da como `wb.active` (la de `activeTab` en xl/workbook.xml; si no, la primera)."""
    import re
    import zipfile
    try:
        with zipfile.ZipFile(ruta) as zf:
            libro = zf.read("xl/workbook.xml").decode("utf-8", "replace")
        m = re.search(r"<(?:\w+:)?workbookView\b[^>]*\bactiveTab=\"(\d+)\"", libro)
        i = int(m.group(1)) if m else 0
    except (OSError, KeyError, ValueError, zipfile.BadZipFile):
        i = 0
    return nombres[i] if 0 <= i < len(nombres) else nombres[0]


class _LibroCalamine:
    def __init__(self, ruta):
        from python_calamine import CalamineWorkbook
        self._ruta = ruta
        self._wb = CalamineWorkbook.from_path(ruta)
        self.sheetnames = list(self._wb.sheet_names)

    def filas(self, hoja=None, min_row=1, max_row=None):
        if hoja is None:
            hoja = _hoja_activa(self._ruta, self.sheetnames)
        if hoja not in self.sheetnames:
            raise KeyError(f"No existe la hoja «{hoja}»")
        datos = self._wb.get_sheet_by_name(hoja).to_python(skip_empty_area=False)
        fin = len(datos) if max_row is None else min(max_row, len(datos))
        return [_fila(datos[i]) for i in range(max(min_row, 1) - 1, fin)]

    def close(self):
        try:
            self._wb.close()
        except Exception:  # noqa: BLE001
            pass


class _LibroOpenpyxl:
    def __init__(self, ruta):
        import openpyxl
        self._wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
        self.sheetnames = list(self._wb.sheetnames)

    def filas(self, hoja=None, min_row=1, max_row=None):
        ws = self._wb.active if hoja is None else self._wb[hoja]
        filas = list(ws.iter_rows(min_row=min_row, max_row=max_row, values_only=True))
        ancho = max((len(f) for f in filas), default=0)
        return [tuple(f) + (None,) * (ancho - len(f)) for f in filas]

    def close(self):
        self._wb.close()


class Libro:
    """Libro en solo lectura: `sheetnames`, `filas(hoja=None, min_row=1, max_row=None)` (lista de tuplas; hoja None =
    la activa) y `close()`. Se usa con `with Libro(ruta) as wb:`. Con calamine si se puede; si no, con openpyxl."""

    def __init__(self, ruta):
        self._ruta = ruta
        self._libro = None
        self.motor = None
        try:
            self._libro = _LibroCalamine(ruta)
            self.motor = "calamine"
        except Exception:  # noqa: BLE001 — sin calamine o archivo que no entiende: openpyxl, como siempre
            self._usar_openpyxl()

    def _usar_openpyxl(self):
        if self._libro is not None:
            self._libro.close()
        self._libro = _LibroOpenpyxl(self._ruta)
        self.motor = "openpyxl"

    @property
    def sheetnames(self):
        return self._libro.sheetnames

    def filas(self, hoja=None, min_row=1, max_row=None):
        if self.motor == "calamine":
            try:
                return self._libro.filas(hoja, min_row, max_row)
            except KeyError:
                raise
            except Exception:  # noqa: BLE001 — una hoja que calamine no lee: openpyxl
                self._usar_openpyxl()
        return self._libro.filas(hoja, min_row, max_row)

    def close(self):
        if self._libro is not None:
            self._libro.close()
            self._libro = None

    def __enter__(self):
        return self

    def __exit__(self, *_exc):
        self.close()
        return False


def filas(ruta, hoja=None, min_row=1, max_row=None):
    """Atajo: las filas de una hoja (la activa si no se dice) como lista de tuplas."""
    with Libro(ruta) as wb:
        return wb.filas(hoja, min_row, max_row)
