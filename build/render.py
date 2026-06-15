#!/usr/bin/env python3
"""Render each HTML slide to a background PNG (graphics only, text hidden) and
extract editable text blocks with their geometry + computed styles."""
import json, pathlib
from playwright.sync_api import sync_playwright

HERE = pathlib.Path(__file__).resolve().parent
SRC = (HERE / "source.html").as_uri()
ASSETS = HERE / "assets"
ASSETS.mkdir(exist_ok=True)

# JS that walks each .slide, returning slide rect + leaf text blocks.
EXTRACT_JS = r"""
() => {
  function isBlock(el){
    const d = getComputedStyle(el).display;
    return d && !d.startsWith('inline');
  }
  function inSvg(el){ return el.closest('svg') !== null; }
  // innerText of an element EXCLUDING any text that lives inside <svg> subtrees,
  // so chart axis labels / annotations stay baked in the background image only.
  function textNoSvg(el){
    const svgs = [...el.querySelectorAll('svg')];
    const prev = svgs.map(s => s.style.display);
    svgs.forEach(s => s.style.display = 'none');
    const t = el.innerText || '';
    svgs.forEach((s, i) => s.style.display = prev[i]);
    return t;
  }
  function hasText(el){
    return textNoSvg(el).trim().length > 0;
  }
  // Split a leaf block into inline runs, preserving per-span color/weight/style.
  function getRuns(el){
    const raw = [];
    (function walk(node){
      for (const ch of node.childNodes){
        if (ch.nodeType === 3){
          const v = ch.nodeValue.replace(/\s+/g, ' ');
          if (v) raw.push({ text: v, el: node });
        } else if (ch.nodeType === 1){
          if (ch.tagName === 'BR'){ raw.push({ br: true }); continue; }
          if (ch.closest('svg')) continue;
          if (ch.tagName === 'SCRIPT' || ch.tagName === 'STYLE') continue;
          walk(ch);
        }
      }
    })(el);
    // trim leading/trailing whitespace of the whole block
    const txt = raw.filter(r => !r.br);
    if (txt.length){
      txt[0].text = txt[0].text.replace(/^\s+/, '');
      txt[txt.length-1].text = txt[txt.length-1].text.replace(/\s+$/, '');
    }
    return raw.map(r => {
      if (r.br) return { br: true };
      const cs = getComputedStyle(r.el);
      return { text: r.text, color: cs.color, fontWeight: cs.fontWeight,
               fontStyle: cs.fontStyle, fontSize: parseFloat(cs.fontSize),
               fontFamily: cs.fontFamily, textTransform: cs.textTransform,
               letterSpacing: cs.letterSpacing === 'normal' ? 0 : parseFloat(cs.letterSpacing) };
    }).filter(r => r.br || (r.text && r.text.length));
  }

  const slides = [...document.querySelectorAll('section > .slide')];
  const out = [];

  slides.forEach((slide, idx) => {
    const sr = slide.getBoundingClientRect();
    const blocks = [];

    function collect(el){
      if (el.tagName === 'SCRIPT' || el.tagName === 'STYLE') return;
      if (inSvg(el)) return;                 // svg labels stay baked in the image
      const blockKids = [...el.children].filter(c =>
        c.tagName !== 'SCRIPT' && c.tagName !== 'STYLE' &&
        !inSvg(c) && hasText(c) && isBlock(c));
      if (blockKids.length > 0){
        blockKids.forEach(collect);
        return;
      }
      // leaf text block
      if (!hasText(el)) return;
      const r = el.getBoundingClientRect();
      if (r.width < 1 || r.height < 1) return;
      const cs = getComputedStyle(el);
      blocks.push({
        text: textNoSvg(el),
        runs: getRuns(el),
        x: r.left - sr.left, y: r.top - sr.top,
        w: r.width, h: r.height,
        fontSize: parseFloat(cs.fontSize),
        lineHeight: cs.lineHeight === 'normal' ? parseFloat(cs.fontSize) * 1.2 : parseFloat(cs.lineHeight),
        fontWeight: cs.fontWeight,
        fontStyle: cs.fontStyle,
        fontFamily: cs.fontFamily,
        color: cs.color,
        textAlign: cs.textAlign,
        textTransform: cs.textTransform,
        letterSpacing: cs.letterSpacing === 'normal' ? 0 : parseFloat(cs.letterSpacing),
        padL: parseFloat(cs.paddingLeft), padR: parseFloat(cs.paddingRight),
        padT: parseFloat(cs.paddingTop), padB: parseFloat(cs.paddingBottom),
      });
    }
    collect(slide);

    const label = slide.closest('section').getAttribute('data-label') || ('slide '+(idx+1));
    out.push({ index: idx, label, width: sr.width, height: sr.height, blocks });
  });
  return out;
}
"""

HIDE_CSS = """
*:not(svg):not(svg *){ color: transparent !important; text-shadow: none !important;
  -webkit-text-fill-color: transparent !important; caret-color: transparent !important; }
"""

def main():
    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": 1980, "height": 1120},
                                device_scale_factor=2)
        page.goto(SRC, wait_until="networkidle")
        # Kill the responsive scale transform so we measure/render at native 1920x1080.
        page.add_style_tag(content="deck-stage section, section { transform: none !important; "
                                   "margin: 0 !important; box-shadow: none !important; } "
                                   ".presenter-controls { display: none !important; }")
        page.wait_for_timeout(1500)  # let webfonts settle

        data = page.evaluate(EXTRACT_JS)
        (HERE / "slides.json").write_text(json.dumps(data, ensure_ascii=False, indent=2))
        print(f"extracted {len(data)} slides")

        # Hide text, then screenshot each slide element (graphics-only background).
        page.add_style_tag(content=HIDE_CSS)
        page.wait_for_timeout(300)
        slides = page.query_selector_all("section > .slide")
        for i, el in enumerate(slides):
            el.scroll_into_view_if_needed()
            png = ASSETS / f"slide_{i:02d}.png"
            el.screenshot(path=str(png))
            print("rendered", png.name)
        browser.close()

if __name__ == "__main__":
    main()
