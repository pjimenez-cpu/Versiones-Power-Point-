#!/usr/bin/env python3
"""Build an editable PPTX: each slide = a high-res graphics background image
(charts/panels/bars baked in) + native editable text boxes positioned with the
real browser geometry and computed styles."""
import json, pathlib, re
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn

HERE = pathlib.Path(__file__).resolve().parent
DATA = json.loads((HERE / "slides.json").read_text())
ASSETS = HERE / "assets"
OUT = HERE.parent / "Moto_Repuestos_Monterrey.pptx"

# Native slide = 1920x1080 px mapped 1:1 at 96 dpi -> 20in x 11.25in (16:9).
PX_PER_IN = 96.0
def px_emu(px): return Emu(int(round(px / PX_PER_IN * 914400)))
def px_pt(px):  return px * 72.0 / 96.0   # css px -> points

ALIGN = {"left": PP_ALIGN.LEFT, "start": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
         "right": PP_ALIGN.RIGHT, "end": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}

def parse_color(css):
    """rgb()/rgba() -> (RGBColor, alpha_pct or None)."""
    m = re.findall(r"[\d.]+", css or "")
    if len(m) < 3:
        return RGBColor(0, 0, 0), None
    r, g, b = (int(float(m[i])) for i in range(3))
    alpha = float(m[3]) if len(m) >= 4 else 1.0
    return RGBColor(r, g, b), (None if alpha >= 0.999 else int(alpha * 100000))

def apply_transform(text, t):
    if t == "uppercase":  return text.upper()
    if t == "lowercase":  return text.lower()
    if t == "capitalize": return text.title()
    return text

prs = Presentation()
prs.slide_width = px_emu(1920)
prs.slide_height = px_emu(1080)
blank = prs.slide_layouts[6]

for s in DATA:
    slide = prs.slides.add_slide(blank)
    img = ASSETS / f"slide_{s['index']:02d}.png"
    if img.exists():
        slide.shapes.add_picture(str(img), 0, 0, px_emu(1920), px_emu(1080))

    for b in s["blocks"]:
        text = apply_transform(b["text"], b.get("textTransform"))
        if not text.strip():
            continue
        # small breathing room so PP metrics don't clip the last wrapped line
        tb = slide.shapes.add_textbox(px_emu(b["x"]), px_emu(b["y"]),
                                      px_emu(b["w"]), px_emu(b["h"] + 6))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.margin_left = px_emu(b.get("padL", 0))
        tf.margin_right = px_emu(b.get("padR", 0))
        tf.margin_top = px_emu(b.get("padT", 0))
        tf.margin_bottom = px_emu(b.get("padB", 0))

        align = ALIGN.get(b.get("textAlign", "left"), PP_ALIGN.LEFT)
        line_pt = px_pt(b["lineHeight"])

        # Build run list, splitting into paragraphs on <br>.
        runs = b.get("runs") or [{"text": b["text"], "color": b["color"],
                                  "fontWeight": b["fontWeight"], "fontStyle": b["fontStyle"],
                                  "fontSize": b["fontSize"], "fontFamily": b["fontFamily"],
                                  "textTransform": b.get("textTransform"),
                                  "letterSpacing": b.get("letterSpacing", 0)}]
        paragraphs, cur = [], []
        for r in runs:
            if r.get("br"):
                paragraphs.append(cur); cur = []
            else:
                cur.append(r)
        paragraphs.append(cur)

        first = True
        for prun in paragraphs:
            para = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            para.alignment = align
            if line_pt > 0:
                para.line_spacing = Pt(line_pt)
            for r in prun:
                t = apply_transform(r["text"], r.get("textTransform"))
                if not t:
                    continue
                color, alpha = parse_color(r["color"])
                try:
                    weight = int(r["fontWeight"])
                except (ValueError, TypeError):
                    weight = 700 if r["fontWeight"] == "bold" else 400
                run = para.add_run()
                run.text = t
                f = run.font
                f.size = Pt(px_pt(r["fontSize"]))
                f.bold = weight >= 600
                f.italic = r.get("fontStyle") == "italic"
                f.name = re.split(r"\s*,\s*", r["fontFamily"])[0].strip("'\" ")
                f.color.rgb = color
                rPr = run._r.get_or_add_rPr()
                spc = int(round(px_pt(r.get("letterSpacing", 0)) * 100)) if r.get("letterSpacing") else 0
                if spc:
                    rPr.set("spc", str(spc))
                if alpha is not None:
                    fill = rPr.find(qn("a:solidFill"))
                    clr = fill.find(qn("a:srgbClr")) if fill is not None else None
                    if clr is not None:
                        clr.append(clr.makeelement(qn("a:alpha"), {"val": str(alpha)}))

prs.save(str(OUT))
print("saved", OUT, "slides:", len(prs.slides._sldIdLst))
