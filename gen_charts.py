#!/usr/bin/env python3
"""Genera las imagenes de los graficos del reporte MRM en estilo Artool
(monocromo + acento naranja #FF5A1F). Salida: build/charts/*.png"""
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm

# ── Paleta Artool ────────────────────────────────────────────────
INK   = "#0A0A0A"
PAPER = "#FFFFFF"
ACC   = "#FF5A1F"
N600  = "#3A3A38"
N500  = "#5C5C59"
N400  = "#8B8B87"
N300  = "#B8B8B4"
N200  = "#D4D4D1"
N100  = "#EAEAE8"
N50   = "#F5F5F4"
NEG   = "#B5251D"
NEU   = "#EAEAE8"
POS   = "#1B9E4B"

# Fuente: Liberation Sans (metricamente compatible con Arial)
for cand in ["Liberation Sans", "DejaVu Sans", "Arial"]:
    try:
        fm.findfont(cand, fallback_to_default=False)
        plt.rcParams["font.family"] = cand
        break
    except Exception:
        continue
plt.rcParams["font.family"] = "Liberation Sans"
plt.rcParams["svg.fonttype"] = "none"
plt.rcParams["axes.unicode_minus"] = False

OUT = os.path.join(os.path.dirname(__file__), "build", "charts")
os.makedirs(OUT, exist_ok=True)


def save(fig, name):
    path = os.path.join(OUT, name)
    fig.savefig(path, dpi=200, transparent=True, bbox_inches="tight", pad_inches=0.04)
    plt.close(fig)
    print("ok", name)


# ── 2.2 · Curva diaria de menciones ──────────────────────────────
def curva_diaria():
    ment = [17,6,14,8,5,11,8,10,6,17,32,2,6,11,17,8,12,11,1,3,
            15,16,31,19,12,4,7,14,96,14]
    eng  = [5.05,1.26,17.7,5.05,1.26,7.58,6.3,8.8,5.05,22.7,37.9,0.5,5.05,
            10.1,15.2,6.3,12.6,10.1,0,2.0,13.9,17.7,32.8,20.2,11.4,2.5,5.6,
            13.1,72,11.4]
    x = list(range(len(ment)))
    fig, ax = plt.subplots(figsize=(16, 5.0))
    # area + linea menciones
    ax.fill_between(x, ment, color=INK, alpha=0.10, zorder=1)
    ax.plot(x, ment, color=INK, lw=2.6, solid_capstyle="round",
            solid_joinstyle="round", zorder=4, label="Menciones")
    # engagement relativo (cualitativo)
    ax.plot(x, eng, color=ACC, lw=1.8, ls=(0, (6, 4)), zorder=3,
            label="Interacciones relativas")
    # anotaciones de picos
    ax.axvline(10, color=INK, lw=1, ls=(0, (2, 4)), zorder=2)
    ax.scatter([10], [32], s=55, color=INK, zorder=6)
    ax.annotate("22 MAY · PRE-SEMINARIO GDL · 32", xy=(10, 32),
                xytext=(10, 70), fontsize=11, fontweight="bold", color=PAPER,
                ha="center", va="center",
                bbox=dict(boxstyle="square,pad=0.5", fc=INK, ec="none"))
    ax.axvline(28, color=ACC, lw=1, ls=(0, (2, 4)), zorder=2)
    ax.scatter([28], [96], s=55, color=ACC, zorder=6)
    ax.annotate("9 JUN · CONTENIDO SEMINARIO · 96", xy=(28, 96),
                xytext=(22.5, 96), fontsize=11, fontweight="bold", color=PAPER,
                ha="center", va="center",
                bbox=dict(boxstyle="square,pad=0.5", fc=ACC, ec="none"))
    # ejes
    ax.set_ylim(0, 104)
    ax.set_xlim(-0.5, 29.5)
    ax.set_yticks([0, 24, 48, 72, 96])
    ax.set_xticks([0, 5, 10, 15, 20, 25, 28, 29])
    ax.set_xticklabels(["12 may","17 may","22 may","27 may","1 jun","6 jun",
                        "9 jun","10 jun"], fontsize=12, color=N500)
    ax.tick_params(axis="y", labelsize=12, colors=N400, length=0)
    ax.tick_params(axis="x", colors=N500, length=0)
    ax.grid(axis="y", color=N100, lw=1, ls=(0, (3, 6)))
    for s in ["top", "right", "left", "bottom"]:
        ax.spines[s].set_visible(False)
    fig.tight_layout()
    save(fig, "c22_curva.png")


# ── helper barras horizontales ───────────────────────────────────
def hbars(name, rows, figsize=(7.6, 4.6), maxval=None, fmt="{:.1f}%",
          label_w=0.30):
    """rows = [(label, value, barcolor, textcolor, valuestr)]"""
    labels = [r[0] for r in rows]
    vals   = [r[1] for r in rows]
    bcols  = [r[2] for r in rows]
    tcols  = [r[3] for r in rows]
    vstr   = [r[4] for r in rows]
    n = len(rows)
    mv = maxval if maxval else max(vals)
    fig, ax = plt.subplots(figsize=figsize)
    y = list(range(n))[::-1]
    bh = 0.62
    for yi, v, bc in zip(y, vals, bcols):
        ax.barh(yi, mv, height=bh, color=N100, zorder=1)
        ax.barh(yi, v, height=bh, color=bc, zorder=2)
    for yi, lab, tc in zip(y, labels, tcols):
        ax.text(-mv*0.02, yi, lab, ha="right", va="center", fontsize=13.5,
                color=tc, fontweight="bold")
    for yi, vs, tc in zip(y, vstr, tcols):
        ax.text(mv*1.02, yi, vs, ha="left", va="center", fontsize=14,
                color=tc, fontweight="bold")
    ax.set_xlim(-mv*label_w, mv*(1+0.16))
    ax.set_ylim(-0.7, n-0.3)
    ax.axis("off")
    fig.tight_layout()
    save(fig, name)


def inversion_volumen():
    hbars("c32_volumen.png", [
        ("X / Twitter",     28.9, INK,  INK,  "28,9%"),
        ("Noticias online", 22.6, N400, N500, "22,6%"),
        ("Instagram",       13.4, N400, N500, "13,4%"),
        ("Facebook",        10.4, N400, N500, "10,4%"),
        ("TikTok",           6.9, N400, N500, "6,9%"),
    ], maxval=28.9)


def inversion_engagement():
    hbars("c32_engagement.png", [
        ("Facebook",     90.5, ACC,  ACC, "90,5%"),
        ("Instagram",     6.5, INK,  INK, "6,5%"),
        ("TikTok",        2.8, N400, N500,"2,8%"),
        ("YouTube",       0.2, N400, N500,"0,2%"),
        ("X / Twitter",   0.0, N400, N500,"0%"),
    ], maxval=90.5)


def eficiencia_bkr():
    hbars("c53_eficiencia.png", [
        ("BKR Helmets",    484, ACC,  ACC, "484"),
        ("RODA Totalmoto", 307, INK,  INK, "307"),
        ("GHIRA",          211, INK,  INK, "211"),
        ("Motocore",       197, INK,  INK, "197"),
        ("mrmrepuestos",    11, N400, N400,"11"),
    ], figsize=(8.2, 4.6), maxval=484)


def propias_terceros():
    hbars("c13_propias.png", [
        ("Cuentas propias", 95, INK,  INK, "~95%"),
        ("Terceros aliados", 5, N400, N500,"~5%"),
    ], figsize=(7.8, 2.1), maxval=100)


# ── 6.1 · Sentimiento (barra apilada horizontal) ─────────────────
def sentimiento():
    fig, ax = plt.subplots(figsize=(15.5, 1.7))
    segs = [(0.7, NEG, "", PAPER), (49.7, NEU, "49,7%", INK),
            (49.6, POS, "49,6%", PAPER)]
    left = 0
    for w, col, lab, tc in segs:
        ax.barh(0, w, left=left, height=1.0, color=col,
                edgecolor=PAPER, lw=1.5)
        if lab:
            ax.text(left + w/2, 0, lab, ha="center", va="center",
                    fontsize=26, fontweight="bold", color=tc)
        left += w
    ax.set_xlim(0, 100)
    ax.set_ylim(-0.5, 0.5)
    ax.axis("off")
    fig.tight_layout()
    save(fig, "c61_sentimiento.png")


if __name__ == "__main__":
    curva_diaria()
    inversion_volumen()
    inversion_engagement()
    eficiencia_bkr()
    propias_terceros()
    sentimiento()
    print("Charts listos en", OUT)
