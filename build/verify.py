#!/usr/bin/env python3
"""Visual QA proxy mirroring the PPTX: background image + abs-positioned text
boxes built from slides.json runs. Image embedded as data-URI; waits for fonts."""
import json, pathlib, html, base64
from playwright.sync_api import sync_playwright

HERE = pathlib.Path(__file__).resolve().parent
DATA = json.loads((HERE / "slides.json").read_text())
ASSETS = HERE / "assets"
QA = HERE / "qa"; QA.mkdir(exist_ok=True)
SAMPLES = [0, 4, 5, 8, 18]

def data_uri(p):
    return "data:image/png;base64," + base64.b64encode(p.read_bytes()).decode()

def tt(text, t):
    return text.upper() if t == "uppercase" else text

def overlay_html(s):
    boxes = []
    for b in s["blocks"]:
        runs_html = []
        for r in (b.get("runs") or []):
            if r.get("br"):
                runs_html.append("<br>")
                continue
            txt = html.escape(tt(r["text"], r.get("textTransform")))
            runs_html.append(
                f"<span style=\"color:{r['color']};font-weight:{r['fontWeight']};"
                f"font-style:{r['fontStyle']};font-size:{r['fontSize']}px;"
                f"font-family:{r['fontFamily']};letter-spacing:{r.get('letterSpacing',0)}px;\">{txt}</span>")
        style = (f"position:absolute;left:{b['x']}px;top:{b['y']}px;"
                 f"width:{b['w']}px;height:{b['h']+6}px;line-height:{b['lineHeight']}px;"
                 f"text-align:{b['textAlign']};overflow:hidden;box-sizing:border-box;"
                 f"padding:{b['padT']}px {b['padR']}px {b['padB']}px {b['padL']}px;")
        boxes.append(f"<div style=\"{style}\">{''.join(runs_html)}</div>")
    return (f"<!doctype html><html><head><meta charset='utf-8'>"
            "<link href='https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;900&display=swap' rel='stylesheet'>"
            "<style>*{margin:0;box-sizing:border-box}</style></head><body>"
            f"<div id='stage' style='position:relative;width:1920px;height:1080px;'>"
            f"<img src='{data_uri(ASSETS / ('slide_%02d.png' % s['index']))}' "
            "style='position:absolute;inset:0;width:1920px;height:1080px'>"
            + "".join(boxes) + "</div></body></html>")

def main():
    with sync_playwright() as p:
        br = p.chromium.launch()
        pg = br.new_page(viewport={"width": 1920, "height": 1080}, device_scale_factor=1)
        for i in SAMPLES:
            pg.set_content(overlay_html(DATA[i]), wait_until="networkidle")
            pg.evaluate("document.fonts.ready")
            pg.wait_for_timeout(1000)
            pg.locator("#stage").screenshot(path=str(QA / f"over_{i:02d}.png"))
            print("qa", i)
        br.close()

if __name__ == "__main__":
    main()
