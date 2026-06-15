#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Renderizador de verificacion: lee el .pptx y dibuja cada lamina a PNG
usando PIL (rectangulos, lineas, textos, imagenes). No es PowerPoint real,
pero permite revisar el encuadre y los solapes."""
import os, sys
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from PIL import Image, ImageDraw, ImageFont

EMU = 6350  # emu por px (canvas 1920)
REG = "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"
BLD = "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"
ITA = "/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf"
MONO = "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf"
for f in (ITA,):
    if not os.path.exists(f): ITA = REG
_fc = {}
def font(px, bold, ital, mono):
    px = max(6, int(round(px)))
    key = (px, bold, ital, mono)
    if key not in _fc:
        path = MONO if mono else (BLD if bold else (ITA if ital else REG))
        _fc[key] = ImageFont.truetype(path, px)
    return _fc[key]

def emupx(v): return int(round(v / EMU))

def color(rgb, default=(0, 0, 0)):
    try:
        return (rgb[0], rgb[1], rgb[2])
    except Exception:
        return default

def shp_fill(sh):
    try:
        if sh.fill.type is not None and sh.fill.type == 1:  # solid
            return color(sh.fill.fore_color.rgb)
    except Exception:
        pass
    return None

def shp_line(sh):
    try:
        if sh.line.fill.type == 1:
            return color(sh.line.color.rgb), max(1, int(sh.line.width.pt * 2)) if sh.line.width else 1
    except Exception:
        pass
    return None, 0

def wrap(draw, text, fnt, maxw):
    out = []
    for raw in text.split("\n"):
        words = raw.split(" ")
        cur = ""
        for w in words:
            t = w if not cur else cur + " " + w
            if draw.textlength(t, font=fnt) <= maxw or not cur:
                cur = t
            else:
                out.append(cur); cur = w
        out.append(cur)
    return out

def render(prs, idx, slide, outdir):
    img = Image.new("RGB", (1920, 1080), (255, 255, 255))
    d = ImageDraw.Draw(img)
    for sh in slide.shapes:
        try:
            x, y = emupx(sh.left), emupx(sh.top)
            w, h = emupx(sh.width), emupx(sh.height)
        except Exception:
            continue
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                im = sh.image; from io import BytesIO
                pic = Image.open(BytesIO(im.blob)).convert("RGBA")
                pic = pic.resize((max(1, w), max(1, h)))
                img.paste(pic, (x, y), pic)
            except Exception as e:
                pass
            continue
        fill = shp_fill(sh)
        lc, lw = shp_line(sh)
        if fill is not None or lc is not None:
            rounded = sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and "ROUND" in str(getattr(sh, "auto_shape_type", ""))
            box = [x, y, x + w, y + h]
            if rounded:
                d.rounded_rectangle(box, radius=min(w, h) / 2, fill=fill,
                                    outline=lc, width=lw or 1)
            else:
                d.rectangle(box, fill=fill, outline=lc, width=(lw or 1) if lc else 0)
        # texto
        if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
            tf = sh.text_frame
            anchor = tf.vertical_anchor  # None/ TOP / MIDDLE
            paras = []
            for p in tf.paragraphs:
                runs = [r for r in p.runs]
                if not runs:
                    paras.append((10, [], "l", 1.0)); continue
                szpx = max((r.font.size.pt * 2 if r.font.size else 28) for r in runs)
                al = {1: "l", 2: "c", 3: "r"}.get(int(p.alignment) if p.alignment else 1, "l")
                ls = 1.16
                try:
                    if p.line_spacing: ls = float(p.line_spacing)
                except Exception:
                    pass
                paras.append((szpx, runs, al, ls))
            # alto total
            total = 0
            laidout = []
            for (szpx, runs, al, ls) in paras:
                if not runs:
                    total += 12; laidout.append((szpx, [], al, ls, [""])); continue
                full = "".join(r.text for r in runs)
                bold = any(r.font.bold for r in runs)
                ital = any(r.font.italic for r in runs)
                mono = any((r.font.name or "") .startswith(("Consolas", "DejaVu")) for r in runs)
                fnt = font(szpx, bold, ital, mono)
                lines = wrap(d, full, fnt, w if w > 4 else 9999)
                laidout.append((szpx, runs, al, ls, lines))
                total += len(lines) * szpx * ls
            cy = y
            if anchor == 3:  # middle
                cy = y + max(0, (h - total) / 2)
            for (szpx, runs, al, ls, lines) in laidout:
                bold = any(r.font.bold for r in runs) if runs else False
                ital = any(r.font.italic for r in runs) if runs else False
                mono = any((r.font.name or "").startswith(("Consolas", "DejaVu")) for r in runs) if runs else False
                col = color(runs[0].font.color.rgb) if runs and runs[0].font.color and runs[0].font.color.type is not None else (0, 0, 0)
                fnt = font(szpx, bold, ital, mono)
                for ln in lines:
                    tx = x
                    tlen = d.textlength(ln, font=fnt)
                    if al == "c": tx = x + (w - tlen) / 2
                    elif al == "r": tx = x + w - tlen
                    d.text((tx, cy), ln, font=fnt, fill=col)
                    cy += szpx * ls
    out = os.path.join(outdir, f"slide_{idx:02d}.png")
    img.save(out)
    return out

if __name__ == "__main__":
    pptx = sys.argv[1] if len(sys.argv) > 1 else "MRM_Escucha_Social_Mayo-Junio_2026.pptx"
    outdir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "build", "preview")
    os.makedirs(outdir, exist_ok=True)
    prs = Presentation(pptx)
    for i, s in enumerate(prs.slides, 1):
        render(prs, i, s, outdir)
    print("Previews en", outdir)
