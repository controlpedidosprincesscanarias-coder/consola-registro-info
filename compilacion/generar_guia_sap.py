# -*- coding: utf-8 -*-
"""
generar_guia_sap.py — dibuja las imágenes de la guía «Descargar Productos.xlsx y Listas de productos.xlsx de SAP».

Central Compras Princess Canarias · La idea y el desarrollo de la aplicación, incluidas sus pruebas,
son de Víctor Alejandro Martín Andrade (VAMA).

Esquemas fieles a las pantallas que mandó Víctor (13 nov 2026): los dos iconos de las aplicaciones de SAP, la barra
de la tabla con el botón ⌄ de exportar (el último de la derecha) y la ventana «Exportar como». Se dibujan aquí, sin
capturas reales, y van en assets/ (dentro del .exe). Si se prefieren capturas reales, basta con dejar en assets/ unos
PNG con el mismo nombre.

(2 dic 2026, petición de Víctor) También las dos de «Materiales a reactivar manualmente en SAP»: el icono de la
aplicación «Borrar registro info de compras» y su primera pantalla (proveedor y material, e Intro), con datos
inventados, y la segunda pantalla con las «Peticiones de borrado» y el botón Grabar.

Uso: python compilacion/generar_guia_sap.py
"""
import os
import sys

from PIL import Image, ImageDraw, ImageFont

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ASSETS = os.path.join(RAIZ, "assets")
E = 2                                   # escala (nítido en pantallas con zoom)
AZUL, AZUL_OSC, GRIS, GRIS_CL, TEXTO = (10, 110, 209), (0, 70, 160), (137, 145, 154), (234, 237, 240), (29, 45, 62)
NARANJA = (232, 89, 12)


def _fuente(tam, negrita=False):
    candidatas = (["segoeuib.ttf", "DejaVuSans-Bold.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"]
                  if negrita else
                  ["segoeui.ttf", "DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"])
    for c in candidatas:
        try:
            return ImageFont.truetype(c, tam * E)
        except OSError:
            continue
    return ImageFont.load_default()


def _marca(d, x, y, n):
    r = 13 * E
    d.ellipse((x - r - 2 * E, y - r - 2 * E, x + r + 2 * E, y + r + 2 * E), fill="white")
    d.ellipse((x - r, y - r, x + r, y + r), fill=NARANJA)
    d.text((x, y), str(n), font=_fuente(13, True), fill="white", anchor="mm")


def _recuadro(d, caja, grosor=3):
    x0, y0, x1, y1 = caja
    d.rounded_rectangle((x0 - 5 * E, y0 - 5 * E, x1 + 5 * E, y1 + 5 * E), radius=7 * E, outline=NARANJA,
                        width=grosor * E)


def _icono(d, x, y):
    """Icono de aplicación (cuadrado gris con un cubo), como los de la página de inicio de SAP."""
    s = 34 * E
    d.rounded_rectangle((x, y, x + s, y + s), radius=7 * E, fill=(98, 114, 132))
    cx, cy, r = x + s / 2, y + s / 2, 9 * E
    pts = [(cx, cy - r), (cx + r, cy - r / 2), (cx + r, cy + r / 2), (cx, cy + r), (cx - r, cy + r / 2),
           (cx - r, cy - r / 2)]
    d.polygon(pts, outline="white", width=2 * E)
    d.line((cx, cy, cx, cy + r), fill="white", width=2 * E)
    d.line((cx - r, cy - r / 2, cx, cy), fill="white", width=2 * E)
    d.line((cx + r, cy - r / 2, cx, cy), fill="white", width=2 * E)


def apps():
    img = Image.new("RGB", (620 * E, 110 * E), "white")
    d = ImageDraw.Draw(img)
    f = _fuente(13, True)
    _icono(d, 30 * E, 38 * E)
    d.text((80 * E, 55 * E), "Lista de productos", font=f, fill=TEXTO, anchor="lm")
    _icono(d, 320 * E, 38 * E)
    d.text((370 * E, 46 * E), "Gestionar datos maestros de", font=f, fill=TEXTO, anchor="lm")
    d.text((370 * E, 66 * E), "producto", font=f, fill=TEXTO, anchor="lm")
    fp = _fuente(10)
    d.text((80 * E, 80 * E), "→ Listas de productos.xlsx", font=fp, fill=AZUL_OSC, anchor="lm")
    d.text((370 * E, 88 * E), "→ Productos.xlsx", font=fp, fill=AZUL_OSC, anchor="lm")
    img.save(os.path.join(ASSETS, "guia_sap_apps.png"))


def barra():
    W, H = 760 * E, 124 * E
    img = Image.new("RGB", (W, H), (245, 246, 247))
    d = ImageDraw.Draw(img)
    d.rectangle((0, 0, W, 40 * E), fill="white")
    d.text((20 * E, 20 * E), "COMPRAS CANARIAS  ⌄", font=_fuente(13), fill=AZUL, anchor="lm")
    d.line((0, 40 * E, W, 40 * E), fill=(214, 219, 224), width=E)
    d.text((24 * E, 68 * E), "Productos (8.850)", font=_fuente(13), fill=TEXTO, anchor="lm")
    y0, y1 = 56 * E, 80 * E
    x = W - 30 * E
    # botones de la derecha: copiar (gris), ⚙, exportar y ⌄ (el último)
    botones = []
    for ancho in (28, 28, 28, 28):
        botones.append((x - ancho * E, y0, x, y1))
        x -= (ancho + 8) * E
    botones = botones[::-1]
    estilos = [(GRIS_CL, GRIS), ("white", AZUL), ("white", AZUL), ("white", AZUL)]
    for (bx0, by0, bx1, by1), (fondo, borde) in zip(botones, estilos):
        d.rounded_rectangle((bx0, by0, bx1, by1), radius=4 * E, fill=fondo, outline=borde, width=E)
    # iconos
    b = botones
    d.rectangle((b[0][0] + 9 * E, b[0][1] + 7 * E, b[0][2] - 9 * E, b[0][3] - 7 * E), outline=GRIS, width=E)
    d.ellipse((b[1][0] + 8 * E, b[1][1] + 6 * E, b[1][2] - 8 * E, b[1][3] - 6 * E), outline=AZUL, width=2 * E)
    d.rectangle((b[2][0] + 8 * E, b[2][1] + 7 * E, b[2][2] - 8 * E, b[2][3] - 7 * E), outline=AZUL, width=E)
    d.line((b[2][0] + 8 * E, (b[2][1] + b[2][3]) / 2, b[2][2] - 8 * E, (b[2][1] + b[2][3]) / 2), fill=AZUL, width=E)
    cx, cy = (b[3][0] + b[3][2]) / 2, (b[3][1] + b[3][3]) / 2
    d.line((cx - 6 * E, cy - 3 * E, cx, cy + 3 * E, cx + 6 * E, cy - 3 * E), fill=AZUL, width=2 * E)
    _recuadro(d, b[3])
    _marca(d, cx, y1 + 24 * E, 1)
    img.save(os.path.join(ASSETS, "guia_sap_barra.png"))


def exportar(nombre, archivo):
    W, H = 400 * E, 300 * E
    img = Image.new("RGB", (W, H), (120, 124, 128))
    d = ImageDraw.Draw(img)
    x0, y0, x1, y1 = 16 * E, 14 * E, W - 16 * E, H - 14 * E
    d.rounded_rectangle((x0, y0, x1, y1), radius=8 * E, fill="white")
    f, fb = _fuente(12), _fuente(14)
    d.text((x0 + 18 * E, y0 + 24 * E), "Exportar como", font=fb, fill=TEXTO, anchor="lm")
    d.line((x0, y0 + 46 * E, x1, y0 + 46 * E), fill=(214, 219, 224), width=E)
    d.text((x0 + 18 * E, y0 + 64 * E), "Nombre de fichero", font=f, fill=TEXTO, anchor="lm")
    caja_nombre = (x0 + 18 * E, y0 + 76 * E, x1 - 18 * E, y0 + 100 * E)
    d.rounded_rectangle(caja_nombre, radius=3 * E, outline=(137, 145, 154), width=E)
    d.text((caja_nombre[0] + 8 * E, (caja_nombre[1] + caja_nombre[3]) / 2), nombre, font=f, fill=TEXTO, anchor="lm")
    d.text((x0 + 18 * E, y0 + 116 * E), "Formato", font=f, fill=TEXTO, anchor="lm")
    caja_fmt = (x0 + 18 * E, y0 + 128 * E, x1 - 18 * E, y0 + 152 * E)
    d.rounded_rectangle(caja_fmt, radius=3 * E, outline=(137, 145, 154), width=E)
    d.text((caja_fmt[0] + 8 * E, (caja_fmt[1] + caja_fmt[3]) / 2), "Microsoft Excel (*.xlsx)", font=f, fill=TEXTO,
           anchor="lm")
    for i, (txt, marcado) in enumerate((("Incluir opciones de filtro", False), ("Dividir celdas con varios valores", True))):
        cy = y0 + 172 * E + i * 26 * E
        cb = (x0 + 22 * E, cy - 7 * E, x0 + 36 * E, cy + 7 * E)
        d.rounded_rectangle(cb, radius=2 * E, outline=(137, 145, 154), width=E)
        if marcado:
            d.line((cb[0] + 3 * E, cy, cb[0] + 6 * E, cy + 4 * E, cb[2] - 2 * E, cy - 5 * E), fill=AZUL_OSC, width=2 * E)
        d.text((x0 + 46 * E, cy), txt, font=f, fill=TEXTO, anchor="lm")
    d.line((x0, y1 - 44 * E, x1, y1 - 44 * E), fill=(214, 219, 224), width=E)
    btn = (x1 - 190 * E, y1 - 34 * E, x1 - 100 * E, y1 - 10 * E)
    d.rounded_rectangle(btn, radius=4 * E, fill=AZUL)
    d.text(((btn[0] + btn[2]) / 2, (btn[1] + btn[3]) / 2), "Exportar", font=_fuente(12, True), fill="white",
           anchor="mm")
    d.text((x1 - 50 * E, (btn[1] + btn[3]) / 2), "Cancelar", font=f, fill=AZUL, anchor="mm")
    _recuadro(d, caja_nombre, 2)
    _marca(d, caja_nombre[2] - 4 * E, caja_nombre[1] - 2 * E, 2)
    _recuadro(d, btn, 2)
    _marca(d, btn[0] - 20 * E, (btn[1] + btn[3]) / 2, 3)
    img.save(os.path.join(ASSETS, archivo))


def borrar_app():
    """El icono de «Borrar registro info de compras» tal como sale al buscarlo en la página de inicio de SAP."""
    W, H = 420 * E, 150 * E
    img = Image.new("RGB", (W, H), (245, 246, 247))
    d = ImageDraw.Draw(img)
    caja = (24 * E, 16 * E, 204 * E, 134 * E)
    d.rounded_rectangle(caja, radius=10 * E, fill="white", outline=(214, 219, 224), width=E)
    fb = _fuente(14)
    x, y = caja[0] + 14 * E, caja[1] + 24 * E
    d.text((x, y), "Borrar", font=fb, fill=TEXTO, anchor="lm")
    w = d.textlength("Borrar ", font=fb)
    resaltado = "registro info"
    wr = d.textlength(resaltado, font=_fuente(14, True))
    d.rectangle((x + w - 2 * E, y - 11 * E, x + w + wr + 2 * E, y + 11 * E), fill=(209, 239, 222))
    d.text((x + w, y), resaltado, font=_fuente(14, True), fill=TEXTO, anchor="lm")
    d.text((x, y + 22 * E), "de compras", font=fb, fill=TEXTO, anchor="lm")
    # icono de documento con lupa
    ix, iy = x + 4 * E, caja[3] - 40 * E
    d.rectangle((ix, iy, ix + 20 * E, iy + 26 * E), outline=(53, 74, 95), width=2 * E)
    for k in range(3):
        d.line((ix + 4 * E, iy + (8 + 6 * k) * E, ix + 12 * E, iy + (8 + 6 * k) * E), fill=(53, 74, 95), width=E)
    d.text((ix + 16 * E, iy + 18 * E), "$", font=_fuente(11, True), fill=(53, 74, 95), anchor="mm")
    d.ellipse((ix + 14 * E, iy - 8 * E, ix + 24 * E, iy + 2 * E), outline=AZUL, width=2 * E)
    _recuadro(d, caja, 2)
    _marca(d, caja[2] + 22 * E, caja[1] + 14 * E, 1)
    f = _fuente(11)
    d.text((caja[2] + 44 * E, 60 * E), "Búscala en la lupa de la", font=f, fill=TEXTO, anchor="lm")
    d.text((caja[2] + 44 * E, 78 * E), "página de inicio de SAP", font=f, fill=TEXTO, anchor="lm")
    img.save(os.path.join(ASSETS, "guia_borrar_registro_app.png"))


def borrar_acceso():
    """La primera pantalla, «Marcar reg.info de compra para borrar: Acceso» (2 dic 2026, corrección de Víctor):
    Proveedor o Registro info (uno de los dos), Material, Org.compras y el Centro; después Intro."""
    W, H = 760 * E, 400 * E
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    _cabecera_sap(d, W)
    d.text((24 * E, 82 * E), "Registro info ⌄    Pasar a ⌄    Sistema ⌄    Ayuda ⌄", font=_fuente(11), fill=AZUL_OSC,
           anchor="lm")
    f = _fuente(12)
    campos = (("Proveedor:", "1009999", 120), ("Material:", "10509003", 300), ("Org.compras:", "IC00", 60),
              ("Centro:", "0110", 60), ("Registro info:", "", 120))
    y = 130 * E
    cajas = []
    for etiqueta, valor, ancho in campos:
        d.text((200 * E, y), etiqueta, font=f, fill=TEXTO, anchor="rm")
        c = (208 * E, y - 12 * E, (208 + ancho) * E, y + 12 * E)
        d.rectangle(c, outline=GRIS, width=E)
        if valor:
            d.text((c[0] + 6 * E, y), valor, font=_fuente(12), fill=TEXTO, anchor="lm")
        cajas.append(c)
        y += 32 * E
    caja = (cajas[0][0], cajas[0][1], cajas[1][2], cajas[3][3])
    _recuadro(d, caja, 2)
    _marca(d, caja[2] + 24 * E, cajas[0][1] + 12 * E, 2)
    fp = _fuente(10)
    d.text((cajas[4][2] + 10 * E, (cajas[4][1] + cajas[4][3]) / 2), "(o aquí, en vez del proveedor)", font=fp,
           fill=GRIS, anchor="lm")
    d.text((cajas[3][2] + 10 * E, (cajas[3][1] + cajas[3][3]) / 2), "← un centro cada vez", font=fp, fill=NARANJA,
           anchor="lm")
    d.text((24 * E, y + 6 * E), "Infotipo", font=_fuente(12, True), fill=TEXTO, anchor="lm")
    d.text((30 * E, y + 34 * E), "◉  Normal", font=f, fill=TEXTO, anchor="lm")
    tecla = (560 * E, 300 * E, 700 * E, 340 * E)
    d.rounded_rectangle(tecla, radius=6 * E, fill=(240, 242, 245), outline=(120, 124, 128), width=2 * E)
    d.text(((tecla[0] + tecla[2]) / 2, (tecla[1] + tecla[3]) / 2), "Intro ↵", font=_fuente(14, True), fill=TEXTO,
           anchor="mm")
    _marca(d, tecla[0] - 22 * E, (tecla[1] + tecla[3]) / 2, 3)
    d.text(((tecla[0] + tecla[2]) / 2, tecla[1] - 14 * E), "y pulsa", font=_fuente(11), fill=TEXTO, anchor="mm")
    img.save(os.path.join(ASSETS, "guia_borrar_registro_acceso.png"))


def _cabecera_sap(d, W):
    d.rectangle((0, 0, W, 14 * E), fill=(170, 35, 95))
    d.rectangle((0, 14 * E, W, 58 * E), fill=(53, 74, 95))
    d.text((24 * E, 36 * E), "≡   <", font=_fuente(15, True), fill="white", anchor="lm")
    d.rounded_rectangle((84 * E, 24 * E, 130 * E, 48 * E), radius=3 * E, fill=AZUL)
    d.text((107 * E, 36 * E), "SAP", font=_fuente(12, True), fill="white", anchor="mm")
    d.text((146 * E, 36 * E), "Marcar reg.info de compra para borrar: Acceso  ⌄", font=_fuente(13, True),
           fill="white", anchor="lm")


def borrar_peticiones():
    """La segunda pantalla: «Peticiones de borrado» del material en ese centro; se desmarcan y se pulsa Grabar
    (abajo a la derecha). Datos inventados."""
    W, H = 760 * E, 400 * E
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    _cabecera_sap(d, W)
    f = _fuente(12)
    filas = (("Registro info:", "5300009991", ""), ("Proveedor:", "1009999", "SUMINISTROS DEMO SL"),
             ("Material:", "10509003", "GRAPAS DEMO 26/6 CAJA 1000"), ("Org.compras:", "IC00", ""))
    y = 92 * E
    for etiqueta, valor, extra in filas:
        d.text((150 * E, y), etiqueta, font=f, fill=TEXTO, anchor="rm")
        c = (158 * E, y - 11 * E, 258 * E, y + 11 * E)
        d.rectangle(c, fill=(245, 246, 247), outline=GRIS, width=E)
        d.text((c[0] + 6 * E, y), valor, font=f, fill=TEXTO, anchor="lm")
        if extra:
            d.text((c[2] + 10 * E, y), extra, font=_fuente(11), fill=TEXTO, anchor="lm")
        y += 28 * E
    d.text((430 * E, y - 28 * E), "Centro:", font=f, fill=TEXTO, anchor="rm")
    c = (438 * E, y - 39 * E, 490 * E, y - 17 * E)
    d.rectangle(c, fill=(245, 246, 247), outline=GRIS, width=E)
    d.text((c[0] + 6 * E, y - 28 * E), "0110", font=f, fill=TEXTO, anchor="lm")
    y += 12 * E
    d.text((24 * E, y), "Peticiones de borrado", font=_fuente(13), fill=TEXTO, anchor="lm")
    d.line((24 * E, y + 14 * E, 300 * E, y + 14 * E), fill=(214, 219, 224), width=E)
    cajas = []
    for k, txt in enumerate(("Regtro-Info completo", "Ind.borr.dat.org.co.")):
        cy = y + (38 + 30 * k) * E
        cb = (30 * E, cy - 8 * E, 46 * E, cy + 8 * E)
        d.rounded_rectangle(cb, radius=2 * E, outline=(120, 124, 128), width=E, fill="white")
        d.text((56 * E, cy), txt, font=f, fill=TEXTO, anchor="lm")
        cajas.append(cb)
    caja = (cajas[0][0], cajas[0][1], 210 * E, cajas[1][3])
    _recuadro(d, caja, 2)
    _marca(d, caja[2] + 24 * E, (caja[1] + caja[3]) / 2, 4)
    d.text((caja[2] + 44 * E, (caja[1] + caja[3]) / 2), "desmarca las que estén marcadas", font=_fuente(11),
           fill=NARANJA, anchor="lm")
    d.line((0, H - 40 * E, W, H - 40 * E), fill=(214, 219, 224), width=E)
    btn = (W - 110 * E, H - 32 * E, W - 24 * E, H - 8 * E)
    d.rounded_rectangle(btn, radius=4 * E, fill=AZUL)
    d.text(((btn[0] + btn[2]) / 2, (btn[1] + btn[3]) / 2), "Grabar", font=_fuente(12, True), fill="white",
           anchor="mm")
    _recuadro(d, btn, 2)
    _marca(d, btn[0] - 24 * E, (btn[1] + btn[3]) / 2, 5)
    img.save(os.path.join(ASSETS, "guia_borrar_registro_peticiones.png"))

if __name__ == "__main__":
    os.makedirs(ASSETS, exist_ok=True)
    apps()
    barra()
    exportar("Productos", "guia_sap_exportar_productos.png")
    exportar("Listas de productos", "guia_sap_exportar_listas.png")
    borrar_app()
    borrar_acceso()
    borrar_peticiones()
    print("Imágenes de la guía en", ASSETS, file=sys.stderr)
