#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Reconstruye el reporte MRM (Escucha social · May–Jun 2026) como PowerPoint
editable en el design system Artool (monocromo + acento naranja #FF5A1F).
Los graficos de datos se incrustan como imagenes (build/charts/*.png).
Salida: MRM_Escucha_Social_Mayo-Junio_2026.pptx
"""
import os
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
CHARTS = os.path.join(HERE, "build", "charts")

# ── px -> EMU (1920px = 12192000 EMU). Fuente pt = px/2 ──────────
def E(px):
    return Emu(int(round(px * 6350)))

def C(hexv):
    return RGBColor.from_string(hexv)

# ── Paleta ───────────────────────────────────────────────────────
INK   = C("0A0A0A"); PAPER = C("FFFFFF"); ACC = C("FF5A1F")
N600  = C("3A3A38"); N500 = C("5C5C59"); N400 = C("8B8B87")
N300  = C("B8B8B4"); N200 = C("D4D4D1"); N100 = C("EAEAE8"); N50 = C("F5F5F4")
NEG   = C("B5251D"); POS = C("0F6B33"); POSF = C("1B9E4B")
W55   = C("8C8C8C")  # blanco translucido aprox sobre fondo oscuro
W70   = C("B3B3B3"); W45 = C("757575"); WLINE = C("262625")
SOFT_POS = C("ECF6EF"); SOFT_NEG = C("FBEEEC")

DISP = "Arial"          # display (peso 900 -> bold)
BODY = "Arial"          # cuerpo
MONO = "Consolas"

prs = Presentation()
prs.slide_width = E(1920)
prs.slide_height = E(1080)
BLANK = prs.slide_layouts[6]


# ── helpers ──────────────────────────────────────────────────────
def slide(dark=False):
    s = prs.slides.add_slide(BLANK)
    if dark:
        r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
        r.fill.solid(); r.fill.fore_color.rgb = INK
        r.line.fill.background()
        r.shadow.inherit = False
    return s


def rect(s, x, y, w, h, fill=None, line=None, line_w=1):
    shp = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, E(x), E(y), E(w), E(max(h, 1)))
    shp.shadow.inherit = False
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line; shp.line.width = Pt(line_w)
    return shp


def hline(s, x, y, w, color, thick=1):
    return rect(s, x, y, w, thick, fill=color)


def bar(s, x, y, w, h, frac, color, track=N100):
    """barra horizontal: pista + relleno"""
    rect(s, x, y, w, h, fill=track)
    fw = max(0, min(1, frac)) * w
    if fw > 0:
        rect(s, x, y, fw, h, fill=color)


def box(s, x, y, w, h, anchor=MSO_ANCHOR.TOP, wrap=True):
    tb = s.shapes.add_textbox(E(x), E(y), E(w), E(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    return tf


def run(p, t, s=28, b=False, i=False, c=INK, f=BODY, tr=None, upper=False):
    r = p.add_run()
    r.text = t.upper() if upper else t
    ft = r.font
    ft.size = Pt(s / 2.0)
    ft.bold = b; ft.italic = i; ft.name = f
    ft.color.rgb = c
    if tr is not None:
        spc = int(tr * (s / 2.0) * 100)
        r._r.get_or_add_rPr().set("spc", str(spc))
    return r


def para(tf, first=False, align=None, sb=None, sa=None, line=None):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    if align is not None: p.alignment = align
    if sb is not None: p.space_before = Pt(sb)
    if sa is not None: p.space_after = Pt(sa)
    if line is not None: p.line_spacing = line
    return p


def simple(s, x, y, w, h, text, size=28, b=False, c=INK, f=BODY, align=PP_ALIGN.LEFT,
           anchor=MSO_ANCHOR.TOP, tr=None, upper=False, line=None, i=False):
    tf = box(s, x, y, w, h, anchor=anchor)
    p = para(tf, first=True, align=align, line=line)
    run(p, text, s=size, b=b, c=c, f=f, tr=tr, upper=upper, i=i)
    return tf


def pill(s, x, y, w, h, text, kind="neu", fsize=32):
    cfg = {"pos": (SOFT_POS, C("B7DFC4"), POS),
           "neg": (SOFT_NEG, C("E8B6B2"), NEG),
           "neu": (N50, N200, N600)}[kind]
    shp = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, E(x), E(y), E(w), E(h))
    shp.shadow.inherit = False
    try:
        shp.adjustments[0] = 0.5
    except Exception:
        pass
    shp.fill.solid(); shp.fill.fore_color.rgb = cfg[0]
    shp.line.color.rgb = cfg[1]; shp.line.width = Pt(1)
    tf = shp.text_frame; tf.word_wrap = False
    tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    run(p, text, s=fsize, b=True, c=cfg[2])
    return shp


# ── chrome: header / footer ──────────────────────────────────────
def header(s, eyebrow, crumb_parts, dark=False):
    ec = W55 if dark else N500
    simple(s, 96, 40, 1000, 40, eyebrow, size=16, b=True, c=ec,
           tr=0.16, upper=True, anchor=MSO_ANCHOR.MIDDLE)
    tf = box(s, 824, 40, 1000, 40, anchor=MSO_ANCHOR.MIDDLE)
    p = para(tf, first=True, align=PP_ALIGN.RIGHT)
    last = len(crumb_parts) - 1
    for idx, part in enumerate(crumb_parts):
        if idx: run(p, "  ·  ", s=22, c=(N300 if not dark else W45))
        run(p, part, s=22, b=(idx == last),
            c=(PAPER if dark and idx == last else (INK if idx == last else (N500 if not dark else W70))))
    hline(s, 96, 100, 1728, (WLINE if dark else N100))


def footer(s, left, dark=False, right="ARTOOL"):
    lc = W45 if dark else N400
    hline(s, 96, 986, 1728, (WLINE if dark else N100))
    simple(s, 96, 1000, 1200, 36, left, size=14, b=True, c=lc, tr=0.14,
           upper=True, anchor=MSO_ANCHOR.MIDDLE)
    tf = box(s, 1424, 1000, 400, 36, anchor=MSO_ANCHOR.MIDDLE)
    p = para(tf, first=True, align=PP_ALIGN.RIGHT)
    if right == "artool.":
        run(p, "artool.", s=22, b=True, c=N400, f=DISP, tr=-0.02)
    else:
        run(p, right, s=13, b=True, c=lc, tr=0.1)


def divider(num, title_lines, desc, eyebrow):
    s = slide(dark=True)
    simple(s, 96, 96, 1500, 40, eyebrow, size=18, b=True, c=W55, tr=0.18, upper=True)
    # numero gigante
    simple(s, 88, 290, 1000, 360, num, size=380, b=True, c=PAPER, f=DISP, line=0.85)
    # titulo
    n = len(title_lines)
    title_y = 700 if n <= 2 else 620
    tf = box(s, 96, title_y, 1500, 320)
    for i, ln in enumerate(title_lines):
        p = para(tf, first=(i == 0), line=0.96)
        run(p, ln, s=92, b=True, c=PAPER, f=DISP, tr=-0.03)
    # descripcion (posicion dinamica segun numero de lineas del titulo)
    desc_y = title_y + n * 94 + 22
    simple(s, 96, desc_y, 1400, 140, desc, size=24, c=W70, line=1.4)
    return s


# ══════════════════════════════════════════════════════════════════
# 01 · DIVIDER
divider("01", ["Resumen", "ejecutivo."],
        "Cinco lecturas que sintetizan un mes de conversación digital alrededor de "
        "MRM y su ecosistema de marcas.",
        "MRM · Escucha social · May–Jun 2026")

# 01.1 · Tesis central (dark)
s = slide(dark=True)
header(s, "01 · Resumen ejecutivo", ["1.1", "Tesis"], dark=True)
simple(s, 96, 250, 1600, 40, "Lectura central del período", size=22, b=True,
       c=W55, tr=0.14, upper=True)
tf = box(s, 96, 320, 1700, 360)
for i, (txt, col) in enumerate([("Conversación concentrada,", PAPER),
                                ("propia y sana,", ACC),
                                ("con baja participación de terceros.", PAPER)]):
    p = para(tf, first=(i == 0), line=1.05)
    run(p, txt, s=78, b=True, c=col, f=DISP, tr=-0.025)
simple(s, 96, 700, 1200, 220,
       "El ecosistema digital de MRM y sus submarcas opera de forma ordenada: el "
       "volumen lo generan las cuentas propias y sus distribuidores aliados, el "
       "sentimiento es mayoritariamente positivo o neutro, y no se detecta amenaza "
       "reputacional activa en terceros orgánicos.",
       size=26, c=W70, line=1.4)
footer(s, "01 · Resumen ejecutivo", dark=True)

# 01.2 · Cinco lecturas clave (light)
s = slide()
header(s, "01 · Resumen ejecutivo", ["1.2", "Cinco lecturas"])
simple(s, 96, 150, 1600, 40, "Las lecturas del período · 13 mayo – 11 junio 2026",
       size=22, b=True, c=N500, tr=0.14, upper=True)
items = [
    ("A", ACC, "El volumen y el engagement son propios",
     "Cerca del 95 % del engagement de la conversación de marca proviene de cuentas "
     "propias (MRM, RODA, BKR, GHIRA, Motocore) y distribuidores aliados. La "
     "participación de terceros es baja y ordenada."),
    ("B", INK, "El Seminario MRM 2026 fue el hito activador",
     "El pico del 22 de mayo coincide con la apertura del Seminario GDL. Concentró 32 "
     "menciones en un solo día y empujó la narrativa B2B de distribuidores al frente "
     "del corpus."),
    ("C", INK, "El pico del 9 de junio es contenido propio del Seminario",
     "El mayor pico de interacción del período se alinea con contenido propio: RODA "
     "Totalmoto, mrmrepuestos y La Posta promocionando accesorios y activaciones "
     "mundialistas del Seminario. No hay señal de ruido reputacional detrás del repunte."),
    ("D", INK, "El sentimiento es sano: positivo o neutro",
     "La conversación de marca se reparte casi en partes iguales entre positivo "
     "(≈50 %) y neutro (≈49 %), con un negativo marginal (<1 %) que no apunta a MRM "
     "ni a sus submarcas."),
    ("E", ACC, "El motociclista mexicano conversa en otro lado",
     "La conversación orgánica sobre motos en México existe y es activa —seguridad, "
     "rutas, comunidad— pero no gravita en torno a MRM ni sus submarcas. Es el espacio "
     "de posicionamiento más relevante disponible."),
]
col_x = [96, 1000]
col_items = [items[:3], items[3:]]
for ci, group in enumerate(col_items):
    x0 = col_x[ci]
    y = 240
    for (letter, col, h4, body) in group:
        hline(s, x0, y, 760, col, thick=3)
        simple(s, x0, y + 14, 80, 70, letter, size=48, b=True, c=col, f=DISP)
        simple(s, x0 + 100, y + 14, 660, 70, h4, size=28, b=True, c=INK, f=DISP,
               line=1.05, tr=-0.015)
        simple(s, x0 + 100, y + 90, 660, 150, body, size=21, c=N600, line=1.4)
        y += 250
footer(s, "01 · Resumen ejecutivo")

# 01.3 · Cifra tesis (light)
s = slide()
header(s, "01 · Resumen ejecutivo", ["1.3", "Cifra del período"])
# izquierda
simple(s, 96, 200, 600, 70,
       "Engagement de la conversación de marca · May–Jun 2026", size=22, b=True,
       c=N500, tr=0.14, upper=True, line=1.1)
simple(s, 90, 280, 640, 170, "13 785", size=160, b=True, c=INK, f=DISP, tr=-0.04)
simple(s, 96, 470, 600, 80,
       "interacciones en la conversación de marca\n95 % de cuentas propias · 30 días",
       size=22, c=N500, line=1.4)
hline(s, 96, 575, 620, N100)
for i, (lab, val, sub) in enumerate([
        ("Pico del período", "96", "menciones el 9 de junio"),
        ("Cuenta de mayor engagement", "5 834",
         "interacciones · RODA Totalmoto · 19 publicaciones")]):
    yy = 600 + i * 160
    hline(s, 96, yy, 620, N200)
    simple(s, 96, yy + 12, 620, 30, lab, size=15, b=True, c=N500, tr=0.1, upper=True)
    simple(s, 96, yy + 44, 620, 64, val, size=48, b=True, c=INK, f=DISP)
    simple(s, 96, yy + 110, 620, 40, sub, size=18, c=N500)
hline(s, 776, 200, 1, N100)  # separador (vertical simulado abajo)
rect(s, 776, 180, 1, 760, fill=N100)
# derecha
simple(s, 850, 190, 900, 40, "¿Qué nos dice este número?", size=22, b=True, c=ACC,
       tr=0.14, upper=True)
tf = box(s, 850, 240, 900, 200)
for i, ln in enumerate(["La conversación existe,", "pero está concentrada",
                        "en la propia marca."]):
    p = para(tf, first=(i == 0), line=1.05)
    run(p, ln, s=56, b=True, c=INK, f=DISP, tr=-0.025)
simple(s, 850, 450, 870, 120,
       "Cerca del 95 % del engagement se origina en las cinco cuentas propias de MRM "
       "(mrmrepuestos, rodatotalmoto, BKR Helmets, GHIRA, Motocore) y sus "
       "distribuidores aliados. La participación de terceros es baja y de bajo impacto "
       "individual.", size=24, c=N600, line=1.4)
simple(s, 850, 595, 870, 100,
       "El corpus de 433 menciones en 30 días es modesto para un mayorista con la "
       "escala de MRM en México. Señala que la presencia digital de la marca está aún "
       "en construcción hacia audiencias externas.", size=24, c=N600, line=1.4)
s.shapes.add_picture(os.path.join(CHARTS, "c13_propias.png"), E(850), E(700),
                     height=E(170))
simple(s, 850, 882, 870, 30,
       "Engagement de la conversación de marca · base: menciones del ecosistema MRM",
       size=16, c=N400)
footer(s, "01 · Resumen ejecutivo")

# ══════════════════════════════════════════════════════════════════
# 02 · DIVIDER
divider("02", ["Volumen y", "dinámica", "temporal."],
        "433 menciones monitoreadas en 30 días con dos picos diferenciados, ambos "
        "impulsados por contenido propio del Seminario MRM GDL: las activaciones "
        "previas del 22 de mayo y el pico de interacción del 9 de junio.",
        "MRM · Escucha social · May–Jun 2026")

# 02.1 · Métricas globales
s = slide()
header(s, "02 · Volumen y dinámica temporal", ["2.1", "Métricas globales"])
simple(s, 96, 150, 1600, 36, "13 mayo – 11 junio 2026 · 30 días de monitoreo",
       size=22, b=True, c=N500, tr=0.14, upper=True)
simple(s, 96, 196, 1600, 90, "Cifras del período", size=60, b=True, c=INK, f=DISP,
       tr=-0.02)
stats = [
    ("Menciones monitoreadas", "433", "posts y publicaciones capturados", INK),
    ("Engagement de marca", "13 785", "interacciones de la conversación de marca", INK),
    ("Promedio diario", "14,4", "menciones por día (excl. pico 9 jun)", INK),
    ("Pico de menciones", "96", "menciones el 9 de junio · 22 % del total", ACC),
    ("Segundo pico", "32", "menciones el 22 de mayo · Seminario GDL", INK),
    ("Cuenta de mayor engagement", "5 834", "interacciones · RODA Totalmoto · 19 posts", INK),
]
cw = 540; ch = 280; x0 = 96; y0 = 340
for i, (lab, val, sub, col) in enumerate(stats):
    cx = x0 + (i % 3) * (cw + 24)
    cy = y0 + (i // 3) * ch
    hline(s, cx, cy, cw, N200)
    simple(s, cx, cy + 16, cw, 30, lab, size=18, b=True, c=N500, tr=0.1, upper=True)
    simple(s, cx, cy + 52, cw, 80, val, size=64, b=True, c=col, f=DISP, tr=-0.02)
    simple(s, cx, cy + 140, cw, 60, sub, size=18, c=N500, line=1.4)
footer(s, "02 · Volumen y dinámica temporal")

# 02.2 · Curva diaria
s = slide()
header(s, "02 · Volumen y dinámica temporal", ["2.2", "Curva diaria"])
simple(s, 96, 145, 1100, 34, "Menciones diarias · 12 mayo – 10 junio 2026", size=22,
       b=True, c=N500, tr=0.14, upper=True)
simple(s, 96, 182, 1200, 100,
       "Dinámica del período: dos picos, un patrón de baja densidad base", size=48,
       b=True, c=INK, f=DISP, tr=-0.02, line=1.0)
# leyenda
rect(s, 1360, 200, 32, 4, fill=INK)
simple(s, 1402, 188, 160, 30, "Menciones", size=18, b=True, c=N500)
rect(s, 1560, 200, 32, 4, fill=ACC)
simple(s, 1602, 188, 230, 30, "Interacciones relativas", size=18, b=True, c=N500)
# grafico
rect(s, 96, 300, 1728, 470, fill=PAPER, line=N200)
s.shapes.add_picture(os.path.join(CHARTS, "c22_curva.png"), E(120), E(318),
                     width=E(1680))
# lecturas
hline(s, 96, 800, 840, INK, thick=3)
simple(s, 96, 812, 840, 30, "22 may · Pre-Seminario GDL · 32 menciones", size=16,
       b=True, c=INK, tr=0.08, upper=True)
simple(s, 96, 846, 840, 110,
       "Accesorios y seguridad: publicaciones centradas en modificaciones y accesorios "
       "para motocicletas —soportes para teléfono, fundas protectoras y llantas (RODA, "
       "GHIRA)—, con énfasis en seguridad y rendimiento. 32 activaciones previas al "
       "Seminario GDL y contenido de submarcas.", size=18, c=N600, line=1.4)
hline(s, 984, 800, 840, ACC, thick=3)
simple(s, 984, 812, 840, 30, "9 jun · Contenido propio del Seminario · 96 menciones",
       size=16, b=True, c=ACC, tr=0.08, upper=True)
simple(s, 984, 846, 840, 110,
       "El único pico de interacción está alineado con el contenido propio del "
       "Seminario, principalmente por accesorios y promociones: RODA Totalmoto, "
       "mrmrepuestos y La Posta promocionan accesorios (espejos, neumáticos) y "
       "participan en campañas vinculadas a la Copa Mundial de la FIFA.", size=18,
       c=N600, line=1.4)
footer(s, "02 · Volumen y dinámica temporal")

# 02.3 · Pico del 9 de junio
s = slide()
header(s, "02 · Volumen y dinámica temporal", ["2.3", "Pico del período"])
simple(s, 96, 230, 540, 40, "Martes 9 de junio · pico máximo", size=22, b=True, c=ACC,
       tr=0.14, upper=True)
simple(s, 90, 290, 540, 230, "96", size=200, b=True, c=ACC, f=DISP, tr=-0.04)
simple(s, 96, 530, 540, 70,
       "menciones en un solo día\n22,2 % del total del período", size=22, c=N500, line=1.4)
hline(s, 96, 620, 560, N100)
for i, (lab, val, sub, col) in enumerate([
        ("Promedio días previos", "13,7", "menciones / día (días 1–27)", INK),
        ("Multiplicador vs base", "7×", "por encima de la línea base", ACC)]):
    yy = 650 + i * 150
    hline(s, 96, yy, 560, N200)
    simple(s, 96, yy + 12, 560, 26, lab, size=14, b=True, c=N500, tr=0.1, upper=True)
    simple(s, 96, yy + 40, 560, 60, val, size=44, b=True, c=col, f=DISP)
    simple(s, 96, yy + 100, 560, 36, sub, size=18, c=N500)
rect(s, 720, 200, 1, 740, fill=N100)
# derecha
simple(s, 800, 200, 900, 40, "¿Qué explica este pico?", size=22, b=True, c=N500,
       tr=0.14, upper=True)
simple(s, 800, 250, 880, 170,
       "Un salto 7× sobre la base, explicado por el contenido propio del Seminario.",
       size=56, b=True, c=INK, f=DISP, tr=-0.025, line=1.02)
simple(s, 800, 430, 860, 70,
       "El único pico de interacción del período está alineado con el contenido propio "
       "del Seminario. Dos temas concentran el repunte:", size=24, c=N600, line=1.4)
nl = [("1", "Accesorios y promociones para motocicletas",
       "RODA Totalmoto, mrmrepuestos y La Posta promocionan accesorios (espejos, "
       "neumáticos) con foco en producto y disponibilidad."),
      ("2", "Activación mundialista (Copa Mundial FIFA)",
       "Las submarcas participan en campañas promocionales vinculadas a la Copa Mundial "
       "de la FIFA, reforzando la participación del consumidor y el reconocimiento de marca.")]
yy = 520
for (n, h4, body) in nl:
    hline(s, 800, yy, 56, ACC, thick=2)
    simple(s, 800, yy + 8, 56, 50, n, size=36, b=True, c=ACC, f=DISP)
    simple(s, 876, yy, 780, 34, h4, size=22, b=True, c=INK, f=DISP)
    simple(s, 876, yy + 36, 780, 70, body, size=19, c=N600, line=1.4)
    yy += 130
simple(s, 800, yy + 6, 860, 50,
       "El repunte es contenido propio y de aliados: no hay señal de ruido reputacional "
       "ni de eventos externos detrás del pico.", size=18, c=N400, i=True, line=1.4)
footer(s, "02 · Volumen y dinámica temporal")

# ══════════════════════════════════════════════════════════════════
# 03 · DIVIDER
divider("03", ["Plataformas", "y formatos."],
        "En qué canales vive la conversación de MRM y sus submarcas, y dónde se "
        "concentra el engagement real — que no siempre coincide con el volumen.",
        "03 · Plataformas y formatos")

# 03.1 · Distribución por plataforma (tabla)
s = slide()
header(s, "03 · Plataformas y formatos", ["3.1", "Distribución por canal"])
simple(s, 96, 150, 1700, 34,
       "433 menciones monitoreadas · engagement de la conversación de marca", size=22,
       b=True, c=N500, tr=0.14, upper=True)
tf = box(s, 96, 196, 1700, 130)
for i, ln in enumerate(["El engagement de la marca vive en redes propias:",
                        "Facebook concentra 9 de cada 10 interacciones."]):
    p = para(tf, first=(i == 0), line=1.02)
    run(p, ln, s=44, b=True, c=INK, f=DISP, tr=-0.02)
# tabla manual
tx = 96; ty = 346
cols = [320, 150, 110, 300, 170, 110, 268]  # plataforma, mencs, %, bar, eng, %, bar
cx = [tx]
for w in cols: cx.append(cx[-1] + w)
heads = ["Plataforma", "Menciones", "%", "Peso en volumen", "Eng. total", "%",
         "Peso en engagement"]
halign = [PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.LEFT,
          PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.LEFT]
for i, h in enumerate(heads):
    simple(s, cx[i], ty, cols[i] - 12, 30, h, size=15, b=True, c=N500, tr=0.12,
           upper=True, align=halign[i])
hline(s, tx, ty + 40, sum(cols), INK, thick=2)
rows = [
    ("X / Twitter", "125", "28,9%", 0.89, "~0", "0%", 0.0, True, INK, INK),
    ("Noticias online", "98", "22,6%", 0.70, "~0", "0%", 0.0, True, INK, INK),
    ("Instagram", "58", "13,4%", 0.41, "~890", "6,5%", 0.07, True, INK, INK),
    ("Facebook", "45", "10,4%", 0.32, "~12 470", "90,5%", 1.0, True, ACC, ACC),
    ("Blogs", "34", "7,9%", 0.24, "~0", "0%", 0.0, True, INK, INK),
    ("TikTok", "30", "6,9%", 0.21, "~390", "2,8%", 0.03, True, INK, INK),
    ("YouTube", "14", "3,2%", 0.10, "~30", "0,2%", 0.01, False, INK, INK),
    ("Otros (foros, newsletters, radio/TV digital)", "29", "6,7%", None, "~0", "0%",
     None, False, N400, N400),
]
ry = ty + 52; rh = 60
for (name, m, mp, vb, eng, ep, ebf, strong, engc, barc) in rows:
    nc = N400 if engc == N400 else INK
    simple(s, cx[0], ry, cols[0] - 12, rh, name, size=20, b=strong,
           c=(N400 if engc == N400 else INK), anchor=MSO_ANCHOR.MIDDLE)
    simple(s, cx[1], ry, cols[1] - 12, rh, m, size=20, c=nc, align=PP_ALIGN.RIGHT,
           anchor=MSO_ANCHOR.MIDDLE)
    simple(s, cx[2], ry, cols[2] - 12, rh, mp, size=20, c=nc, align=PP_ALIGN.RIGHT,
           anchor=MSO_ANCHOR.MIDDLE)
    if vb is not None:
        bar(s, cx[3], ry + rh / 2 - 8, cols[3] - 30, 16, vb, INK)
    simple(s, cx[4], ry, cols[4] - 12, rh, eng, size=20, b=(engc == ACC),
           c=(ACC if engc == ACC else nc), align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    simple(s, cx[5], ry, cols[5] - 12, rh, ep, size=20, b=(engc == ACC),
           c=(ACC if engc == ACC else nc), align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    if ebf is not None:
        bar(s, cx[6], ry + rh / 2 - 8, cols[6] - 30, 16, ebf, barc)
    hline(s, tx, ry + rh, sum(cols), N100)
    ry += rh
simple(s, 96, ry + 16, 1700, 60,
       "Menciones = volumen monitoreado por canal. Engagement = interacciones de la "
       "conversación de marca (≈ 13 785), concentrado en las publicaciones de cuentas "
       "propias y distribuidores aliados en redes sociales.", size=18, c=N400, line=1.4)
footer(s, "03 · Plataformas y formatos", right="artool.")

# 03.2 · La inversión volumen-engagement
s = slide()
header(s, "03 · Plataformas y formatos", ["3.2", "Inversión volumen / engagement"])
simple(s, 96, 150, 1600, 34, "Hallazgo central del capítulo", size=22, b=True, c=N500,
       tr=0.14, upper=True)
tf = box(s, 96, 196, 1500, 130)
for i, ln in enumerate(["El canal con más publicaciones no es el que",
                        "más interacciones genera."]):
    p = para(tf, first=(i == 0), line=1.02)
    run(p, ln, s=44, b=True, c=INK, f=DISP, tr=-0.02)
# dos cajas
bw = 832; bh = 380; by = 360
for ci, (titulo, img) in enumerate([
        ("Por volumen de menciones", "c32_volumen.png"),
        ("Por engagement de marca generado", "c32_engagement.png")]):
    bx = 96 + ci * (bw + 64)
    rect(s, bx, by, bw, bh, fill=PAPER, line=N100)
    simple(s, bx + 44, by + 30, bw - 88, 34, titulo, size=22, b=True, c=N500,
           tr=0.14, upper=True)
    s.shapes.add_picture(os.path.join(CHARTS, img), E(bx + 36), E(by + 80),
                         width=E(bw - 72))
notas = [
    [("X/Twitter lidera en volumen monitoreado", INK),
     (" con 125 menciones, pero la conversación de marca ahí es dispersa y de bajo impacto individual.", N600)],
    [("Facebook concentra el 90,5% del engagement de marca", ACC),
     (" con apenas el 10,4% de las publicaciones — son las cuentas propias y aliadas (RODA, BKR, GHIRA, Motocore) las que mueven la interacción.", N600)],
    [("Instagram y TikTok: potencial por explotar.", INK),
     (" Suman buena parte del volumen visual de marca, pero su engagement por publicación es aún bajo frente al potencial del segmento.", N600)],
]
nw = 540
for i, segs in enumerate(notas):
    nx = 96 + i * (nw + 24)
    tf = box(s, nx, 780, nw, 160)
    p = para(tf, first=True, line=1.4)
    for (t, c) in segs:
        run(p, t, s=22, b=(c != N600), c=c)
footer(s, "03 · Plataformas y formatos", right="artool.")

# 03.3 · Tres perfiles de canal
s = slide()
header(s, "03 · Plataformas y formatos", ["3.3", "Perfiles de canal"])
simple(s, 96, 150, 1600, 34, "Lectura estratégica por tipo de canal", size=22, b=True,
       c=N500, tr=0.14, upper=True)
simple(s, 96, 196, 1700, 90, "Tres perfiles de canal, tres roles en la conversación.",
       size=44, b=True, c=INK, f=DISP, tr=-0.02)
perf = [
    (INK, "Canal A · Volumen disperso", N500, "X / Twitter\n+ Blogs", INK,
     "Concentran el mayor volumen monitoreado, pero la conversación de marca ahí es "
     "fragmentada y de bajo impacto individual. Aportan presencia, no engagement: "
     "prácticamente toda la interacción de marca ocurre en otros canales.",
     "Alto volumen · bajo engagement", "neu"),
    (ACC, "Canal B · Motor del engagement", ACC, "Facebook", ACC,
     "Concentra el 90,5% del engagement de la conversación de marca con apenas el "
     "10,4% de las publicaciones. Es donde las cuentas propias y aliadas (RODA, BKR, "
     "GHIRA, Motocore) activan a su comunidad de distribuidores y clientes. El canal "
     "más eficiente del ecosistema.", "90,5% del engagement de marca", "pos"),
    (N300, "Canal C · Potencial sin explotar", N500, "Instagram\n+ TikTok + YouTube",
     INK, "Canales visuales donde la audiencia motociclista mexicana es más activa "
     "para consumo de contenido de estilo de vida, tutoriales y comparativas de "
     "producto. La presencia de cuentas propias MRM existe, pero el engagement por "
     "publicación es bajo frente al potencial del segmento.",
     "Oportunidad de posicionamiento", "neu"),
]
cw = 540
for i, (top, eyeb, eyc, title, tcol, body, ptext, pkind) in enumerate(perf):
    cx = 96 + i * (cw + 24)
    hline(s, cx, 340, cw, top, thick=4)
    simple(s, cx, 368, cw, 30, eyeb, size=18, b=True, c=eyc, tr=0.12, upper=True)
    simple(s, cx, 408, cw, 110, title, size=36, b=True, c=tcol, f=DISP, line=1.05)
    simple(s, cx, 540, cw, 300, body, size=23, c=N600, line=1.4)
    hline(s, cx, 860, cw, N100)
    pill(s, cx, 880, min(cw, 70 + len(ptext) * 13), 46, ptext, pkind, fsize=30)
footer(s, "03 · Plataformas y formatos", right="artool.")

# ══════════════════════════════════════════════════════════════════
# 04 · DIVIDER
divider("04", ["Autores", "y tipologías."],
        "Quiénes hablan de MRM y sus submarcas: cuentas propias, distribuidores "
        "aliados, motociclistas y medios. Peso relativo de cada segmento y lo que su "
        "presencia revela sobre el ecosistema de la marca.",
        "04 · Autores y tipologías")

# 04.2 · Top autores por engagement (dos tablas)
s = slide()
header(s, "04 · Autores y tipologías", ["4.2", "Top autores por engagement"])
simple(s, 96, 145, 1700, 34,
       "Base: cuentas propias + terceros aliados · ordenado por interacciones", size=22,
       b=True, c=N500, tr=0.14, upper=True)
tf = box(s, 96, 185, 1700, 120)
for i, ln in enumerate(["Las cuentas propias de MRM lideran",
                        "en menciones y en engagement."]):
    p = para(tf, first=(i == 0), line=1.02)
    run(p, ln, s=56, b=True, c=INK, f=DISP, tr=-0.02)

def autores_tabla(x0, y0, data, maxeng=5834):
    cols = [50, 230, 250, 110, 80, 170]
    cx = [x0]
    for w in cols: cx.append(cx[-1] + w)
    heads = ["#", "Autor", "Tipología", "Eng.", "Mencs.", "Peso eng."]
    al = [PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.RIGHT,
          PP_ALIGN.RIGHT, PP_ALIGN.LEFT]
    for i, h in enumerate(heads):
        simple(s, cx[i], y0, cols[i] - 8, 26, h, size=15, b=True, c=N500, tr=0.1,
               upper=True, align=al[i])
    hline(s, x0, y0 + 34, sum(cols), INK, thick=2)
    ry = y0 + 44; rh = 60
    for row in data:
        num, autor, ac, tip, eng, men, frac, barc = row
        simple(s, cx[0], ry, cols[0] - 8, rh, num, size=16, c=N400,
               anchor=MSO_ANCHOR.MIDDLE)
        simple(s, cx[1], ry, cols[1] - 8, rh, autor, size=20, b=True, c=ac,
               anchor=MSO_ANCHOR.MIDDLE)
        simple(s, cx[2], ry, cols[2] - 8, rh, tip, size=18, c=N500,
               anchor=MSO_ANCHOR.MIDDLE)
        simple(s, cx[3], ry, cols[3] - 8, rh, eng, size=20, b=True,
               c=(ACC if ac == ACC else INK), align=PP_ALIGN.RIGHT,
               anchor=MSO_ANCHOR.MIDDLE)
        simple(s, cx[4], ry, cols[4] - 8, rh, men, size=20, c=INK,
               align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        bar(s, cx[5], ry + rh / 2 - 7, cols[5] - 20, 14, frac, barc)
        hline(s, x0, ry + rh, sum(cols), N100)
        ry += rh
    return ry

left_rows = [
    ("01", "RODA Totalmoto", ACC, "Submarca MRM · propia", "5 834", "19", 1.0, ACC),
    ("02", "BKR Helmets", INK, "Submarca MRM · propia", "2 902", "6", 0.50, INK),
    ("03", "GHIRA", INK, "Submarca MRM · propia", "2 107", "10", 0.36, INK),
    ("04", "Motocore", INK, "Submarca MRM · propia", "1 382", "7", 0.24, INK),
    ("05", "mrmrepuestos", INK, "Marca principal · propia", "459", "40", 0.08, INK),
    ("06", "rodatotalmoto", INK, "Submarca MRM · propia", "374", "29", 0.06, INK),
    ("07", "CarryEnfurecido", INK, "Ciudadanía / X", "328", "1", 0.06, INK),
]
right_rows = [
    ("08", "vrcguatemala", INK, "Distribuidor regional (GT)", "318", "1", 0.05, INK),
    ("09", "Motoshop VRC", INK, "Distribuidor regional (GT)", "244", "1", 0.04, INK),
    ("10", "Barbie BKR750", INK, "Motociclista / ciudadanía", "202", "1", 0.03, INK),
    ("11", "NGUS", INK, "Ciudadanía / X", "79", "1", 0.013, INK),
    ("12", "ghiramotion", INK, "Submarca MRM · propia", "47", "10", 0.008, INK),
    ("13", "Sarayu Cascos", INK, "Distribuidor accesorios", "28", "6", 0.005, INK),
    ("14", "Hero Motos GT", INK, "Distribuidor regional (GT)", "14", "1", 0.002, INK),
]
autores_tabla(96, 350, left_rows)
ry = autores_tabla(960, 350, right_rows)
simple(s, 960, ry + 8, 860, 40,
       "Ningún motociclista mexicano individual aparece entre los top autores por "
       "engagement.", size=17, c=N400, i=True, line=1.3)
footer(s, "04 · Autores y tipologías", right="artool.")

# ══════════════════════════════════════════════════════════════════
# 05 · DIVIDER
divider("05", ["Desempeño de", "contenido propio."],
        "Qué publicaron las cuentas de MRM, cuáles generaron mayor engagement y qué "
        "marcas lideraron la conversación owned en el período.",
        "05 · Desempeño de contenido propio")

# 05.1 · Stats globales owned
s = slide()
header(s, "05 · Desempeño de contenido propio", ["5.1", "Métricas del período"])
simple(s, 96, 250, 1700, 60,
       "Cuentas propias · mrmrepuestos, rodatotalmoto, ghiramotion, motocore_oficial, "
       "bkr_helmets · May–Jun 2026", size=22, b=True, c=N500, tr=0.14, upper=True, line=1.2)
ostats = [
    ("Publicaciones registradas", "122", "Posts de las 5 cuentas en 30 días", INK),
    ("Engagement total owned", "13 105", "Interacciones en contenido propio", ACC),
    ("Engagement promedio / post", "107", "Media; mediana ≈ 16 (concentración en picos)", INK),
    ("Post de mayor impacto", "5 834", "RODA Totalmoto · 19 publicaciones · liderazgo neto", INK),
]
cw = 410
for i, (lab, val, sub, col) in enumerate(ostats):
    cx = 96 + i * (cw + 24)
    hline(s, cx, 430, cw, N200)
    simple(s, cx, 446, cw, 60, lab, size=18, b=True, c=N500, tr=0.1, upper=True, line=1.15)
    simple(s, cx, 520, cw, 80, val, size=64, b=True, c=col, f=DISP, tr=-0.02)
    simple(s, cx, 606, cw, 80, sub, size=18, c=N500, line=1.4)
simple(s, 96, 720, 1700, 40,
       "* Engagement = suma de likes, reacciones, comentarios, shares y retweets por "
       "publicación. No incluye alcance/reach.", size=18, c=N400)
footer(s, "05 · Desempeño de contenido propio", right="artool.")

# 05.2 · Ranking de cuentas owned (tabla)
s = slide()
header(s, "05 · Desempeño de contenido propio", ["5.2", "Ranking de cuentas owned por engagement"])
simple(s, 96, 200, 1700, 34,
       "Cinco cuentas propias · interacciones totales y publicaciones en el período",
       size=22, b=True, c=N500, tr=0.14, upper=True)
tx = 96; ty = 270
cols = [60, 280, 360, 120, 150, 360, 398]
cx = [tx]
for w in cols: cx.append(cx[-1] + w)
heads = ["#", "Cuenta", "Marca / Rol", "Posts", "Engagement", "Peso relativo", "Lectura"]
al = [PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT,
      PP_ALIGN.LEFT, PP_ALIGN.LEFT]
for i, h in enumerate(heads):
    simple(s, cx[i], ty, cols[i] - 10, 28, h, size=15, b=True, c=N500, tr=0.1,
           upper=True, align=al[i])
hline(s, tx, ty + 38, sum(cols), INK, thick=2)
rk = [
    ("1", "RODA Totalmoto", ACC, "Accesorios / equipamiento", "19", "5 834", 0.85, ACC,
     "Liderazgo claro; alto eng. promedio por post", False),
    ("2", "BKR Helmets", INK, "Cascos premium", "6", "2 902", 0.42, INK,
     "Mayor eficiencia por post (484 eng/pub)", False),
    ("3", "GHIRA", INK, "Motores / repuestos", "10", "2 107", 0.31, INK,
     "Consistencia sólida; 211 eng/pub", False),
    ("4", "Motocore", INK, "Componentes / taller", "7", "1 382", 0.20, INK,
     "Buena eficiencia; 197 eng/pub", False),
    ("5", "mrmrepuestos", INK, "Paraguas corporativo", "40", "459", 0.07, INK,
     "Mayor volumen, menor rendimiento (11 eng/pub)", False),
    ("", "rodatotalmoto", INK, "Perfil espejo / distribución", "29", "374", 0.05, INK,
     "Contenido duplicado con RODA Totalmoto; baja adicionalidad", False),
    ("", "ghiramotion (perfil espejo)", N500, "", "10", "47", None, INK,
     "Perfil duplicado de GHIRA; eng. marginal", True),
]
ry = ty + 50; rh = 78
for (num, cuenta, cc, rol, posts, eng, frac, barc, lectura, espejo) in rk:
    if espejo:
        rect(s, tx, ry, sum(cols), rh, fill=N50)
    simple(s, cx[0], ry, cols[0] - 10, rh, num, size=20, b=True, c=INK,
           anchor=MSO_ANCHOR.MIDDLE)
    simple(s, cx[1], ry, cols[1] - 10, rh, cuenta, size=20, b=(not espejo),
           i=espejo, c=cc, anchor=MSO_ANCHOR.MIDDLE)
    simple(s, cx[2], ry, cols[2] - 10, rh, rol, size=20, c=N500, i=espejo,
           anchor=MSO_ANCHOR.MIDDLE)
    simple(s, cx[3], ry, cols[3] - 10, rh, posts, size=20, c=(N500 if espejo else INK),
           i=espejo, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    simple(s, cx[4], ry, cols[4] - 10, rh, eng, size=20, b=(not espejo),
           i=espejo, c=(N500 if espejo else INK), align=PP_ALIGN.RIGHT,
           anchor=MSO_ANCHOR.MIDDLE)
    if frac is not None:
        bar(s, cx[5], ry + rh / 2 - 11, cols[5] - 30, 22, frac, barc)
    simple(s, cx[6], ry, cols[6] - 10, rh, lectura, size=20, c=N500, i=espejo,
           anchor=MSO_ANCHOR.MIDDLE, line=1.2)
    hline(s, tx, ry + rh, sum(cols), N100)
    ry += rh
simple(s, 96, ry + 14, 1700, 40,
       "Las barras representan el peso de cada cuenta sobre el total de engagement owned "
       "(6 881 en cuentas principales). Perfiles espejo en cursiva.", size=18, c=N400)
footer(s, "05 · Desempeño de contenido propio", right="artool.")

# 05.3 · BKR lidera en eficiencia
s = slide()
header(s, "05 · Desempeño de contenido propio", ["5.3", "Eficiencia por publicación"])
simple(s, 96, 250, 540, 70, "Engagement promedio\npor publicación · BKR Helmets",
       size=22, b=True, c=N500, tr=0.14, upper=True, line=1.2)
simple(s, 90, 340, 560, 160, "484", size=120, b=True, c=ACC, f=DISP, tr=-0.03)
simple(s, 96, 500, 500, 80,
       "vs 107 del promedio owned y 11 de la cuenta paraguas mrmrepuestos.", size=26,
       c=N500, line=1.3)
hline(s, 96, 610, 540, N100)
tf = box(s, 96, 640, 540, 140)
p = para(tf, first=True, line=1.45)
run(p, "Con solo 6 publicaciones, BKR genera ", s=22, c=N600)
run(p, "2 902", s=22, b=True, c=INK)
run(p, " interacciones: el casco premium activa una audiencia con interés en la "
       "categoría de protección.", s=22, c=N600)
rect(s, 720, 230, 1, 560, fill=N100)
simple(s, 800, 250, 900, 34, "Eng. promedio por publicación · cuentas propias",
       size=22, b=True, c=N500, tr=0.14, upper=True)
rect(s, 800, 320, 980, 420, fill=PAPER)
s.shapes.add_picture(os.path.join(CHARTS, "c53_eficiencia.png"), E(800), E(330),
                     width=E(980))
simple(s, 800, 770, 980, 30,
       "Eng. promedio = engagement total ÷ publicaciones del período. Base: perfiles "
       "principales (excluye perfiles espejo).", size=18, c=N400)
footer(s, "05 · Desempeño de contenido propio", right="artool.")

# 05.4 · Hallazgos y oportunidades
s = slide()
header(s, "05 · Desempeño de contenido propio", ["5.4", "Lectura estratégica del owned"])
simple(s, 96, 145, 1700, 34,
       "Cuatro lecturas del desempeño de las cuentas propias", size=22, b=True, c=N500,
       tr=0.14, upper=True)
hall = [
    (INK, "A · Submarcas superan a la cuenta paraguas",
     "RODA, BKR, GHIRA y Motocore concentran el 97% del engagement owned. mrmrepuestos "
     "publica el 33% de los posts pero capta solo el 3% de las interacciones: su rol "
     "actual es de difusión, no de conexión."),
    (INK, "B · BKR: menor volumen, mayor rendimiento",
     "Con 6 publicaciones logra 2 902 interacciones (484 eng/pub). El segmento de "
     "cascos premium tiene una audiencia activa y con alta disposición a interactuar: "
     "el contenido de certificación y seguridad genera conversación genuina."),
    (ACC, "C · Perfiles espejo duplican sin sumar",
     "rodatotalmoto y ghiramotion replican el contenido de sus cuentas principales "
     "generando engagement marginal (374 y 47). El esfuerzo de gestión no se traduce "
     "en alcance incremental; conviene consolidar o rediferenciar sus roles."),
    (ACC, "D · El Seminario MRM activó el pico owned",
     "La semana del evento B2B (22 may y 3 jun) coincide con los dos picos de volumen "
     "del período. El contenido de lanzamiento de producto y exhibición de marcas es "
     "el formato que mejor conecta con la comunidad distribuidora."),
]
for i, (col, h4, body) in enumerate(hall):
    cx = 96 + (i % 2) * 864
    cy = 210 + (i // 2) * 180
    hline(s, cx, cy, 800, col, thick=3)
    simple(s, cx, cy + 14, 800, 34, h4, size=25, b=True, c=(ACC if col == ACC else INK),
           f=DISP, tr=-0.01)
    simple(s, cx, cy + 52, 800, 110, body, size=19, c=N600, line=1.4)
hline(s, 96, 590, 1728, N200)
tf = box(s, 96, 608, 1728, 40)
p = para(tf, first=True)
run(p, "Temáticas de las cuentas propias que generan más engagement ", s=22, b=True,
    c=N500, tr=0.14, upper=True)
run(p, "· % sobre 13 105 interacciones owned", s=22, c=N400)
tema = [
    (ACC, "Cascos", "47%", "Diseño llamativo y certificación de seguridad. Ej.: RODA "
     "PILOT glow-in-the-dark (3 177) y BKR APOLO / doble certificación."),
    (INK, "Participación", "29%", "Dinámicas interactivas y gamificación —el mayor "
     "engagement por post—. Ej.: \"Escribe APOLO\", \"adivina la moto\", batalla de cascos."),
    (INK, "Accesorios", "13%", "Refacciones y rendimiento de producto. Ej.: llantas "
     "RODA PRIME, cámaras GHIRA, espejos y porta-celular. Alto volumen, menor eng/post."),
    (INK, "Mundialista", "10%", "Activación y giveaway vinculados a la Copa Mundial "
     "FIFA. Solo 2 posts, pero la mayor eficiencia por publicación (~658 eng)."),
]
cw = 410
for i, (col, lab, pct, body) in enumerate(tema):
    cx = 96 + i * (cw + 26)
    hline(s, cx, 670, cw, col, thick=3)
    simple(s, cx, 684, 230, 30, lab, size=14, b=True, c=N500, tr=0.08, upper=True)
    simple(s, cx + cw - 130, 678, 130, 50, pct, size=36, b=True, c=col, f=DISP,
           tr=-0.02, align=PP_ALIGN.RIGHT)
    simple(s, cx, 728, cw, 120, body, size=17, c=N600, line=1.4)
footer(s, "05 · Desempeño de contenido propio", right="artool.")

# ══════════════════════════════════════════════════════════════════
# 06 · DIVIDER
divider("06", ["Narrativas y", "sentimiento."],
        "Qué temas estructuran la conversación de marca, con qué tono se habla del "
        "ecosistema MRM y qué marcos discursivos definen su percepción.",
        "06 · Narrativas y sentimiento")

# 06.1 · Distribución de sentimiento
s = slide()
header(s, "06 · Narrativas y sentimiento", ["6.1", "Distribución de sentimiento"])
simple(s, 96, 250, 1700, 34,
       "Sentimiento · conversación de marca · MRM y submarcas + distribuidores aliados",
       size=22, b=True, c=N500, tr=0.14, upper=True)
rect(s, 96, 320, 1728, 96, line=N200)
s.shapes.add_picture(os.path.join(CHARTS, "c61_sentimiento.png"), E(96), E(320),
                     width=E(1728))
leg = [
    (NEG, "Negativo · 0,7%", N500,
     "Presencia marginal: el negativo es prácticamente inexistente en la conversación "
     "de marca y no apunta a MRM ni a sus submarcas. No se detecta amenaza reputacional activa."),
    (N300, "Neutro · 49,7%", N500,
     "Contenido informativo de catálogo, referencias técnicas y publicaciones de "
     "producto de cuentas propias y distribuidores, sin carga valorativa explícita."),
    (POSF, "Positivo · 49,6%", POS,
     "Catálogo de producto, seguridad y certificación, cobertura del Seminario MRM y "
     "activaciones de giveaway. El tono positivo proviene de cuentas propias y "
     "distribuidores aliados."),
]
cw = 540
for i, (top, lab, lc, body) in enumerate(leg):
    cx = 96 + i * (cw + 24)
    hline(s, cx, 480, cw, top, thick=3)
    simple(s, cx, 496, cw, 30, lab, size=20, b=True, c=lc, tr=0.08, upper=True)
    simple(s, cx, 536, cw, 200, body, size=22, c=N600, line=1.45)
footer(s, "06 · Narrativas y sentimiento", right="artool.")

# 06.2 · Tabla de narrativas dominantes
s = slide()
header(s, "06 · Narrativas y sentimiento", ["6.2", "Seis narrativas dominantes"])
simple(s, 96, 200, 1700, 34,
       "Conversación de marca · identificación analítica · mayo–junio 2026", size=22,
       b=True, c=N500, tr=0.14, upper=True)
tx = 96; ty = 264
cols = [50, 360, 100, 150, 700, 368]
cx = [tx]
for w in cols: cx.append(cx[-1] + w)
heads = ["#", "Narrativa", "Share", "Tono", "Frase prototípica", "Voceros principales"]
al = [PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.LEFT, PP_ALIGN.LEFT,
      PP_ALIGN.LEFT]
for i, h in enumerate(heads):
    simple(s, cx[i], ty, cols[i] - 10, 28, h, size=15, b=True, c=N500, tr=0.1,
           upper=True, align=al[i])
hline(s, tx, ty + 38, sum(cols), INK, thick=2)
narr = [
    ("1", "Catálogo propio de marca", "39%", ACC, "Neutro", "neu",
     "\"BKR, nuestra marca de Cascos Premium, está presente en este Seminario MRM 2026 GDL.\"",
     "Cuentas propias, distribuidores aliados"),
    ("2", "Seminario MRM 2026 (B2B)", "22%", INK, "Positivo", "pos",
     "\"Arrancamos el Seminario de marcas MRM 2026 Guadalajara.\"",
     "Submarcas, expositores, distribuidores"),
    ("3", "Seguridad y certificación del casco", "17%", INK, "Positivo", "pos",
     "\"Nuestros cascos BKR no solo cumplen con la ley, superan las expectativas.\"",
     "BKR, Roda, distribuidores, ciudadanía"),
    ("4", "Activación mundialista y giveaways", "11%", INK, "Positivo", "pos",
     "\"Participa en el GIVEAWAY futbolero. Comenta QUIÉN METERÁ EL 1er GOL…\"",
     "Roda, BKR, Motocore, ciudadanía participante"),
    ("5", "Comunidad y lifestyle biker", "10%", INK, "Neutro", "neu",
     "\"La felicidad empieza en la ruta. ¿Eres buen observador? Adivina qué moto se esconde…\"",
     "Cuentas propias, motociclistas participantes"),
    ("6", "Crítica puntual a la movilidad", "1%", INK, "Negativo", "neg",
     "\"apostar a la moto como solución es y será un error\"",
     "Ciudadanía crítica · marginal"),
]
ry = ty + 50; rh = 78
for (num, nombre, share, sc, tono, tk, frase, voceros) in narr:
    simple(s, cx[0], ry, cols[0] - 10, rh, num, size=20, b=True, c=INK,
           anchor=MSO_ANCHOR.MIDDLE)
    simple(s, cx[1], ry, cols[1] - 10, rh, nombre, size=20, b=True, c=INK,
           anchor=MSO_ANCHOR.MIDDLE, line=1.1)
    simple(s, cx[2], ry, cols[2] - 10, rh, share, size=20, b=True, c=sc,
           align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    pill(s, cx[3], ry + rh / 2 - 19, 134, 38, tono, tk, fsize=28)
    simple(s, cx[4], ry, cols[4] - 10, rh, frase, size=17, c=N600, f=MONO,
           anchor=MSO_ANCHOR.MIDDLE, line=1.2)
    simple(s, cx[5], ry, cols[5] - 10, rh, voceros, size=19, c=N500,
           anchor=MSO_ANCHOR.MIDDLE, line=1.2)
    hline(s, tx, ry + rh, sum(cols), N100)
    ry += rh
simple(s, 96, ry + 12, 1700, 70,
       "\"Share\" = proporción estimada de las menciones de marca por marco discursivo. "
       "El catálogo de producto y la comunidad se clasifican mayoritariamente como "
       "neutros (~49,7%); las narrativas positivas (Seminario, certificación, "
       "activación mundialista) suman ~50%.", size=18, c=N400, line=1.4)
footer(s, "06 · Narrativas y sentimiento", right="artool.")

# ══════════════════════════════════════════════════════════════════
# 07 · DIVIDER
divider("07", ["Ecosistema moto", "en México."],
        "Quién es el motociclista digital mexicano, qué conversaciones sostiene y qué "
        "espacios están disponibles para que MRM y sus submarcas los habiten con "
        "relevancia.", "07 · Ecosistema moto en México")

# 07.1 · Perfil del motociclista digital
s = slide()
header(s, "07 · Ecosistema moto en México", ["7.1", "Perfil del motociclista digital"])
simple(s, 96, 200, 560, 34, "Quién habla de motos en México", size=22, b=True, c=N500,
       tr=0.14, upper=True)
tf = box(s, 96, 250, 560, 320)
for i, ln in enumerate(["El usuario", "de moto habla", "de utilidad,", "no de estilo."]):
    p = para(tf, first=(i == 0), line=1.0)
    run(p, ln, s=58, b=True, c=INK, f=DISP, tr=-0.02)
simple(s, 96, 600, 520, 140,
       "La conversación orgánica sobre motocicletas en México está dominada por cuatro "
       "arquetipos. Ninguno de ellos es hoy un interlocutor activo de MRM.", size=22,
       c=N500, line=1.45)
arq = [
    (INK, "Arquetipo A", "El mensajero\ny el repartidor", INK,
     "Usa la moto como herramienta de trabajo. Le preocupan el costo de mantenimiento, "
     "la durabilidad de las refacciones y la seguridad vial. Es el cliente más cercano "
     "al catálogo MRM."),
    (INK, "Arquetipo B", "El aficionado\nde fin de semana", INK,
     "Habla de rutas, experiencias de comunidad y equipamiento. Tiene mayor disposición "
     "al gasto en accesorios y cascos. Sensible a la marca y al estatus."),
    (N300, "Arquetipo C", "El crítico\nde la movilidad", N600,
     "Cuestiona a la moto como solución urbana. Voz activa en redes; no es cliente pero "
     "sí formador de opinión. Su narrativa aparece en el 4 % del corpus."),
    (N300, "Arquetipo D", "El espectador\ninformado", N600,
     "Consume noticias de movilidad y seguridad vial sin ser usuario activo. Audiencia "
     "relevante para la comunicación de responsabilidad y seguridad vial."),
]
gx = 750; gw = 510
for i, (top, eyeb, title, tc, body) in enumerate(arq):
    cx = gx + (i % 2) * (gw + 32)
    cy = 200 + (i // 2) * 330
    hline(s, cx, cy, gw, top, thick=3)
    simple(s, cx, cy + 16, gw, 26, eyeb, size=14, b=True, c=N400, tr=0.14, upper=True)
    simple(s, cx, cy + 50, gw, 90, title, size=32, b=True, c=tc, f=DISP, line=1.0)
    simple(s, cx, cy + 156, gw, 140,
           body, size=22, c=(N500 if tc == N600 else N600), line=1.4)
footer(s, "07 · Ecosistema moto en México", right="artool.")

# 07.2 · Mapa temático
s = slide()
header(s, "07 · Ecosistema moto en México", ["7.2", "Mapa temático del ecosistema"])
simple(s, 96, 150, 1100, 30, "Qué se conversa alrededor de las motos en México",
       size=22, b=True, c=N500, tr=0.14, upper=True)
simple(s, 96, 188, 1000, 130, "Tres grandes territorios temáticos — MRM ocupa uno solo.",
       size=56, b=True, c=INK, f=DISP, tr=-0.025, line=1.02)
simple(s, 1480, 196, 344, 120,
       "Basado en lectura cualitativa del corpus (n = 433). Tamaño proporcional al "
       "volumen de conversación estimado.", size=18, c=N400, align=PP_ALIGN.RIGHT, line=1.4)
terr = [
    (True, "Territorio I", "~56%", "Producto, refacción y equipamiento",
     "Catálogos, precios, disponibilidad, certificación de cascos, seminario B2B, "
     "lanzamientos de marca. Aquí vive la mayor parte del corpus analizado.",
     "MRM presente", ACC),
    (False, "Territorio II", "~29%", "Cultura, comunidad y rutas",
     "Viajes, grupos de rodada, foros de mecánica amateur, tutoriales de mantenimiento, "
     "identidad del motociclista. Espacio abierto con audiencia calificada.",
     "MRM ausente — oportunidad", N400),
    (False, "Territorio III", "~15%", "Movilidad, política y crítica",
     "Debate urbano, crítica al motociclista, extorsión vial, propuestas legislativas. "
     "Conversación de riesgo reputacional difuso. Baja prioridad de participación activa.",
     "MRM ausente — vigilar", N500),
]
cw = 560; cy = 360; chh = 560
for i, (dark, eyeb, pct, title, body, tag, tagc) in enumerate(terr):
    cx = 96 + i * (cw + 24)
    if dark:
        rect(s, cx, cy, cw, chh, fill=INK)
        ec = W55; tc = PAPER; bc = W70; lc = WLINE
    else:
        rect(s, cx, cy, cw, chh, fill=N50, line=N200)
        ec = N400; tc = INK; bc = N500 if i == 2 else N600; lc = N200
        if i == 2: tc = N600
    pad = 32
    simple(s, cx + pad, cy + 32, cw - 2 * pad - 100, 30, eyeb, size=15, b=True, c=ec,
           tr=0.14, upper=True)
    simple(s, cx + cw - pad - 160, cy + 24, 160, 60, pct, size=48, b=True, c=tc, f=DISP,
           tr=-0.02, align=PP_ALIGN.RIGHT)
    simple(s, cx + pad, cy + 90, cw - 2 * pad, 100, title, size=36, b=True, c=tc, f=DISP,
           line=1.05)
    simple(s, cx + pad, cy + 210, cw - 2 * pad, 220, body, size=21, c=bc, line=1.45)
    hline(s, cx + pad, cy + chh - 60, cw - 2 * pad, lc)
    simple(s, cx + pad, cy + chh - 44, cw - 2 * pad, 30, tag, size=16, b=True, c=tagc,
           tr=0.1, upper=True)
footer(s, "07 · Ecosistema moto en México", right="artool.")

# 07.3 · La brecha
s = slide()
header(s, "07 · Ecosistema moto en México", ["7.3", "La brecha de presencia"])
simple(s, 96, 240, 680, 34, "La lectura central de este capítulo", size=22, b=True,
       c=N500, tr=0.14, upper=True)
rect(s, 96, 300, 4, 230, fill=INK)
tf = box(s, 140, 300, 620, 230)
for i, ln in enumerate(["MRM domina su propia", "conversación, pero el",
                        "motociclista mexicano", "aún no la habita."]):
    p = para(tf, first=(i == 0), line=1.04)
    run(p, ln, s=52, b=True, c=INK, f=DISP, tr=-0.025)
simple(s, 96, 560, 640, 180,
       "El grueso de la conversación de marca es catálogo propio y contenido de "
       "distribuidores aliados. La conversación orgánica de terceros sobre el mundo "
       "moto existe y es activa —seguridad, rutas, comunidad—, pero en ese espacio MRM "
       "es casi invisible como voz editorial.", size=22, c=N500, line=1.45)
rect(s, 850, 230, 1, 560, fill=N100)
metr = [
    ("Conversación de marca MRM en corpus total", "56%", INK,
     "de las menciones provienen de las propias cuentas MRM y sus distribuidores aliados.",
     0.56),
    ("Conversación de terceros sobre cultura y vida moto", "29%", N300,
     "del corpus habla de comunidad, rutas y mantenimiento — sin que MRM aparezca como "
     "referente editorial en ese espacio.", 0.29),
]
for i, (eyeb, big, bc, body, frac) in enumerate(metr):
    cy = 280 + i * 320
    simple(s, 940, cy, 840, 30, eyeb, size=14, b=True, c=N500, tr=0.14, upper=True)
    simple(s, 935, cy + 36, 280, 130, big, size=110, b=True, c=bc, f=DISP, tr=-0.04)
    simple(s, 1240, cy + 64, 540, 130, body, size=22, c=N500, line=1.4)
    bar(s, 940, cy + 200, 800, 20, frac, bc)
footer(s, "07 · Ecosistema moto en México", right="artool.")

# 07.4 · Espacios de posicionamiento
s = slide()
header(s, "07 · Ecosistema moto en México", ["7.4", "Espacios de posicionamiento disponibles"])
simple(s, 96, 150, 1400, 30, "Dónde puede ganar terreno MRM en la conversación orgánica",
       size=22, b=True, c=N500, tr=0.14, upper=True)
simple(s, 96, 188, 1200, 120, "Cinco espacios sin dueño claro en el mundo moto digital mexicano.",
       size=56, b=True, c=INK, f=DISP, tr=-0.025, line=1.02)
esp = [
    (ACC, "A", "Educación en certificación de cascos",
     "El 14 % del corpus ya busca información sobre normas ECE / DOT. MRM-BKR tiene el "
     "conocimiento; le falta el contenido editorial para capitalizarlo."),
    (INK, "B", "Mantenimiento preventivo y tutoriales",
     "El motociclista de uso diario busca guías de cambio de aceite, cadena y frenos. "
     "Ninguna voz mayorista tiene autoridad editorial aquí."),
    (INK, "C", "Comunidad de distribuidores como embajadores",
     "El ecosistema B2B del Seminario GDL tiene voz propia en redes. Amplificarlo con "
     "contenido compartible prolonga el alcance orgánico del evento."),
    (INK, "D", "Activaciones con cultura popular (mundialista y más)",
     "Los giveaways temáticos ya demuestran tracción. El formato tiene potencial para "
     "enganchar al Arquetipo A —usuario funcional— con mecánicas de bajo costo."),
    (N300, "E", "Voz en movilidad urbana sostenible",
     "La conversación crítica (4 %) es pequeña pero repetible. Una postura proactiva de "
     "MRM en seguridad vial daría credibilidad institucional a largo plazo. Oportunidad "
     "secundaria."),
]
cw = 320
for i, (col, letter, h4, body) in enumerate(esp):
    cx = 96 + i * (cw + 24)
    hline(s, cx, 360, cw, col, thick=3)
    simple(s, cx, 376, cw, 70, letter, size=52, b=True, c=(N400 if col == N300 else col),
           f=DISP, tr=-0.02)
    simple(s, cx, 460, cw, 110, h4, size=26, b=True, c=(N600 if col == N300 else INK),
           f=DISP, line=1.05, tr=-0.015)
    simple(s, cx, 580, cw, 280, body, size=20, c=(N500 if col == N300 else N600), line=1.45)
footer(s, "07 · Ecosistema moto en México", right="artool.")

# ══════════════════════════════════════════════════════════════════
# 08 · DIVIDER
divider("08", ["Recomen-", "daciones."],
        "Líneas de acción para fortalecer la presencia digital de MRM, conectar con el "
        "motociclista mexicano y capitalizar los espacios de conversación detectados.",
        "08 · Recomendaciones")

# 08.1 · Vigilancia y monitoreo
s = slide()
header(s, "08 · Recomendaciones", ["8.1", "Vigilancia y monitoreo"])
simple(s, 96, 150, 1400, 30, "Qué conviene seguir de cerca en los próximos 90 días",
       size=22, b=True, c=N500, tr=0.14, upper=True)
simple(s, 96, 190, 1600, 80, "Cuatro señales que merecen atención sostenida.", size=56,
       b=True, c=INK, f=DISP, tr=-0.025)
vig = [
    ("01", "Sentimiento de la conversación de marca",
     "El tono de marca hoy es sano (≈50 % positivo, ≈49 % neutro y <1 % negativo) y no "
     "se detecta amenaza reputacional activa. Conviene monitorear que ese balance se "
     "sostenga y detectar a tiempo cualquier mención negativa que sí apunte a MRM o a "
     "sus submarcas."),
    ("02", "Evolución de la narrativa crítica al motociclista",
     "La conversación negativa sobre movilidad en moto es hoy marginal (4 %), pero "
     "tiende a activarse con eventos viales o propuestas legislativas. Vale la pena "
     "monitorear medios locales y legislaturas estatales para anticipar picos."),
    ("03", "Tracción de distribuidores aliados en redes",
     "Cuentas como Ghira, Motocore y refaccionarias regionales generan engagement "
     "propio. Rastrear cuál crece más rápido permite identificar qué perfiles activar "
     "primero en una estrategia de embajadores de canal."),
    ("04", "Peaks de conversación en hitos de temporada",
     "El peak del 9 de junio (96 menciones, ~22 % del corpus en un día) coincidió con "
     "activación puntual del Seminario. Conviene intensificar el monitoreo antes y "
     "después de cada evento B2B o lanzamiento de submarca."),
]
y = 320
for (num, h4, body) in vig:
    hline(s, 96, y, 96, INK, thick=3)
    simple(s, 96, y + 12, 96, 70, num, size=56, b=True, c=INK, f=DISP, tr=-0.02)
    simple(s, 224, y, 1500, 36, h4, size=30, b=True, c=INK, f=DISP, tr=-0.015)
    simple(s, 224, y + 42, 1500, 80, body, size=22, c=N600, line=1.45)
    y += 160
footer(s, "08 · Recomendaciones", right="artool.")

# 08.2 · Líneas de acción estratégicas
s = slide()
header(s, "08 · Recomendaciones", ["8.2", "Líneas de acción estratégicas"])
simple(s, 96, 145, 1400, 30, "Cómo cerrar la brecha entre marca y motociclista",
       size=22, b=True, c=N500, tr=0.14, upper=True)
simple(s, 96, 185, 1620, 80, "Seis oportunidades para que MRM habite la conversación orgánica.",
       size=52, b=True, c=INK, f=DISP, tr=-0.025)
acc = [
    (ACC, "A", "Crear contenido educativo de autoridad en certificación",
     "La narrativa de seguridad y certificación ya tiene demanda orgánica. BKR y Roda "
     "cuentan con el respaldo técnico para producir series (video corto, carrusel, "
     "ficha comparativa) que posicionen a MRM como la referencia en normas ECE/DOT en español."),
    (ACC, "B", "Desarrollar una voz editorial para el uso diario",
     "El Arquetipo A (mensajero / repartidor) carece de referentes digitales confiables "
     "en mantenimiento. Motocore o mrmrepuestos pueden producir tutoriales de refacción "
     "de bajo costo, en tono cercano, para extender la vida útil de la moto."),
    (ACC, "C", "Activar a los distribuidores como red de amplificación",
     "Los distribuidores aliados ya producen contenido con engagement real. Un kit "
     "editorial —plantillas, hashtags, mecánicas de giveaway— les permitiría amplificar "
     "el mensaje MRM sin depender solo de las cuentas corporativas."),
    (INK, "D", "Consolidar el Seminario MRM como evento de conversación digital",
     "El Seminario GDL 2026 generó el pico más alto del período. Conviene diseñar la "
     "próxima edición con estrategia de contenido en vivo (stories, reels, tweets en "
     "tiempo real) para que trascienda la sala."),
    (INK, "E", "Explorar activaciones de cultura popular con anclaje en producto",
     "Los giveaways mundialistas funcionaron a bajo costo. Una evolución es atar el "
     "mecanismo de participación a un dato de producto (\"¿qué casco usarías?\") para "
     "cualificar la audiencia y generar base de datos."),
    (N300, "F", "Evaluar una postura institucional en seguridad vial",
     "A largo plazo, MRM podría ganar credibilidad si toma voz en el debate de "
     "movilidad segura: alianzas con organizaciones de motociclistas, respaldo a "
     "campañas de casco, comunicados ante iniciativas legislativas. Requiere brief separado."),
]
cw = 540
for i, (col, letter, h4, body) in enumerate(acc):
    cx = 96 + (i % 3) * (cw + 24)
    cy = 320 + (i // 3) * 320
    hline(s, cx, cy, cw, (N300 if col == N300 else col), thick=3)
    simple(s, cx, cy + 14, cw, 56, letter, size=40, b=True,
           c=(N400 if col == N300 else col), f=DISP, tr=-0.02)
    simple(s, cx, cy + 78, cw, 70, h4, size=25, b=True, c=(N600 if col == N300 else INK),
           f=DISP, line=1.05, tr=-0.015)
    simple(s, cx, cy + 150, cw, 150, body, size=19, c=(N500 if col == N300 else N600), line=1.45)
footer(s, "08 · Recomendaciones", right="artool.")

# 08.3 · Cierre (dark)
s = slide(dark=True)
simple(s, 96, 96, 1500, 40, "MRM · Escucha Social · Mayo–Junio 2026", size=18, b=True,
       c=W45, tr=0.18, upper=True)
simple(s, 96, 330, 1500, 40, "Síntesis del análisis", size=18, b=True, c=W45, tr=0.18,
       upper=True)
tf = box(s, 96, 390, 1730, 380)
for i, ln in enumerate(["MRM domina su propia conversación,",
                        "pero el motociclista mexicano",
                        "aún no la habita."]):
    p = para(tf, first=(i == 0), line=0.98)
    run(p, ln, s=100, b=True, c=PAPER, f=DISP, tr=-0.035)
simple(s, 96, 770, 1150, 140,
       "La marca tiene infraestructura de distribución, submarcas con voz propia y un "
       "ecosistema B2B activo. El siguiente paso es convertir esa red en autoridad "
       "editorial dentro del mundo moto —y ocupar los territorios temáticos que hoy no "
       "tienen dueño.", size=28, c=W70, line=1.45)
simple(s, 96, 1004, 1200, 36,
       "Reporte preparado por Artool · Mayo–Junio 2026 · Uso interno", size=14, b=True,
       c=C("595959"), tr=0.14, upper=True, anchor=MSO_ANCHOR.MIDDLE)
tf = box(s, 1424, 1004, 400, 36, anchor=MSO_ANCHOR.MIDDLE)
p = para(tf, first=True, align=PP_ALIGN.RIGHT)
run(p, "artool.", s=22, b=True, c=W70, f=DISP, tr=-0.02)

OUT_PPTX = os.path.join(HERE, "MRM_Escucha_Social_Mayo-Junio_2026.pptx")
prs.save(OUT_PPTX)
print("Guardado:", OUT_PPTX, "·", len(prs.slides.__iter__.__self__._sldIdLst), "slides")
