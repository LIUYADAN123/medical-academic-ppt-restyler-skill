# -*- coding: utf-8 -*-
"""Stage 3 — render slide_model.json -> HTML preview.

One page per slide (slide_NN.html, exactly slide-sized, browser-QA-ready) plus
an index.html contact sheet. Coordinates come straight from the slide model in
centimetres, scaled by PX_PER_CM; the page aspect always follows the source
deck (never hard-coded 16:9). Images are referenced as real files.
"""
import json
import math
import os
import shutil

from .layouts import remap

PX_PER_CM = 37.795  # 96 dpi


def _esc(s):
    return (s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _c(hexcolor, default="#F4FAFD"):
    if isinstance(hexcolor, dict):
        g = hexcolor.get("gradient") or [None, None]
        c0 = "#" + remap(g[0]) if remap(g[0]) else default
        c1 = "#" + remap(g[1]) if remap(g[1]) else default
        return f"linear-gradient(180deg,{c0},{c1})"
    h = remap(hexcolor) if hexcolor else None
    return f"#{h}" if h else default


def _pt2px(pt):
    return pt * PX_PER_CM / 28.3465


def el_html(e, media_dir):
    k = e["kind"]
    x, y, w, h = (e.get("x", 0), e.get("y", 0), e.get("w", 0), e.get("h", 0))
    style_pos = (f"left:{x*PX_PER_CM:.1f}px;top:{y*PX_PER_CM:.1f}px;"
                 f"width:{w*PX_PER_CM:.1f}px;height:{h*PX_PER_CM:.1f}px;")
    if k == "text":
        paras = []
        for p in e["paras"]:
            size = _pt2px(p.get("size") or 14)
            col = "#" + (remap(p.get("color")) or "263443")
            weight = "700" if p.get("bold", True) else "400"
            align = {"l": "left", "c": "center", "r": "right", "j": "justify"}[
                p.get("align", "l")]
            indent = p.get("indent", 0) * PX_PER_CM
            paras.append(
                f'<p style="font-size:{size:.1f}px;color:{col};font-weight:{weight};'
                f'text-align:{align};margin:0 0 0.18em 0;text-indent:{indent:.0f}px;'
                f'line-height:1.32">{_esc(p.get("t",""))}</p>')
        valign = e.get("valign", "t")
        flex = {"t": "flex-start", "c": "center", "b": "flex-end"}[valign]
        style = (style_pos + f"display:flex;flex-direction:column;justify-content:{flex};"
                 f"overflow:hidden;")
        body = "".join(paras)
        return (f'<div class="el el-text" data-el style="{style}">{body}</div>')
    if k == "rule":
        return (f'<div class="el" data-el style="{style_pos}'
                f'background:{_c(e.get("color"))};"></div>')
    if k == "card":
        fill = _c(e.get("fill"))
        line = ("#" + remap(e.get("line")) if remap(e.get("line")) else "transparent")
        rad = e.get("radius", 0.38) * PX_PER_CM
        shadow = ("box-shadow:0 5px 12px rgba(10,52,104,.10);" if e.get("shadow")
                  else "")
        return (f'<div class="el" data-el style="{style_pos}background:{fill};'
                f'border:1px solid {line};border-radius:{rad:.0f}px;{shadow}"></div>')
    if k == "capsule":
        fill = _c(e.get("fill"), "#1663B4")
        t = _esc(e.get("text") or "")
        size = _pt2px(e.get("size") or 13.5)
        col = "#" + (remap(e.get("color")) or "FFFFFF")
        return (f'<div class="el el-capsule" data-el style="{style_pos}'
                f'background:{fill};color:{col};font-size:{size:.1f}px;'
                f'border-radius:999px;display:flex;align-items:center;justify-content:center;'
                f'box-shadow:0 5px 10px rgba(10,52,104,.18);'
                f'font-weight:700;overflow:hidden;padding:0 0.4em">{t}</div>')
    if k == "badge":
        d = e.get("d", 1) * PX_PER_CM
        fill = _c(e.get("fill"), "#1663B4")
        col = "#" + (remap(e.get("color")) or "FFFFFF")
        size = _pt2px(e.get("size") or 15)
        t = _esc(e.get("text") or "")
        return (f'<div class="el" data-el style="left:{e["x"]*PX_PER_CM:.1f}px;'
                f'top:{e["y"]*PX_PER_CM:.1f}px;width:{d:.1f}px;height:{d:.1f}px;'
                f'border-radius:50%;background:{fill};color:{col};font-size:{size:.1f}px;'
                f'display:flex;align-items:center;justify-content:center;font-weight:700;'
                f'box-shadow:0 4px 10px rgba(10,52,104,.18);overflow:hidden">{t}</div>')
    if k == "shape":
        geoms = {"ellipse": "50%", "diamond": "0"}
        rad = {"roundRect": "14px", "rect": "0"}.get(e.get("geom") or "rect",
                                                     geoms.get(e.get("geom"), "0"))
        if e.get("geom") == "ellipse":
            rad = "50%"
        fill = _c(e.get("fill"), "transparent") if e.get("fill") else "transparent"
        line = ("#" + remap(e.get("line")) if remap(e.get("line")) else "transparent")
        rot = e.get("rotation") or 0
        lw = e.get("line_w", 1.0) or 1.0
        diamond = ""
        if e.get("geom") == "diamond":
            diamond = (f"clip-path:polygon(50% 0,100% 50%,50% 100%,0 50%);"
                       f"background:{'#' + remap(e.get('fill')) if remap(e.get('fill')) else 'transparent'};")
            fill = "none"
        if e.get("geom") in ("arc", "blockArc"):
            import math as _m
            av = e.get("av") or []
            a1 = (av[0] / 60000.0) if len(av) > 0 else 270.0
            a2 = (av[1] / 60000.0) if len(av) > 1 else 0.0
            w2, h2 = w * PX_PER_CM / 2, h * PX_PER_CM / 2
            cxp, cyp = x * PX_PER_CM + w2, y * PX_PER_CM + h2
            rad1 = (a1 % 360) * _m.pi / 180
            rad2 = (a2 % 360) * _m.pi / 180
            x1p, y1p = cxp + w2 * _m.cos(rad1), cyp + h2 * _m.sin(rad1)
            x2p, y2p = cxp + w2 * _m.cos(rad2), cyp + h2 * _m.sin(rad2)
            sweep = ((a2 - a1) % 360)
            large = 1 if sweep > 180 else 0
            return (f'<svg class="el" data-el style="position:absolute;left:0;top:0;'
                    f'width:100%;height:100%;overflow:visible">'
                    f'<path d="M {x1p:.1f} {y1p:.1f} A {w2:.1f} {h2:.1f} 0 {large} 1 '
                    f'{x2p:.1f} {y2p:.1f}" fill="none" stroke="{line}" '
                    f'stroke-width="{max(2.0, lw * 2.4)}"/></svg>')
        return (f'<div class="el" data-el style="{style_pos}background:{fill};'
                f'border:{lw:.1f}px solid {line};border-radius:{rad};'
                f'transform:rotate({rot}deg);{diamond}"></div>')
    if k == "picture":
        src = e.get("file") or ""
        try:
            rel = os.path.relpath(src, media_dir).replace("\\", "/")
        except ValueError:
            rel = os.path.basename(src)
        crop = e.get("crop") or {}
        cl, ct, cr, cb = (crop.get("l", 0), crop.get("t", 0),
                          crop.get("r", 0), crop.get("b", 0))
        inner = ""
        if any(abs(v) > 1e-6 for v in (cl, ct, cr, cb)):
            vw = (1 - cl - cr) * 100
            vh = (1 - ct - cb) * 100
            inner = (f'<img src="{rel}" style="width:{vw:.2f}%;height:{vh:.2f}%;'
                     f'object-fit:fill;position:absolute;'
                     f'left:{-cl*100:.2f}%;top:{-ct*100:.2f}%;max-width:none">')
            return (f'<div class="el" data-el style="{style_pos}overflow:hidden">'
                    f'{inner}</div>')
        return (f'<div class="el" data-el style="{style_pos}">'
                f'<img src="{rel}" style="width:100%;height:100%;object-fit:fill"></div>')
    if k == "arrow":
        x1, y1 = e["x1"] * PX_PER_CM, e["y1"] * PX_PER_CM
        x2, y2 = e["x2"] * PX_PER_CM, e["y2"] * PX_PER_CM
        col = "#" + (remap(e.get("color")) or "1663B4")
        wd = max(1.0, (e.get("width_pt") or 2.2) * PX_PER_CM / 28.3465)
        head = e.get("head", True)
        marker = (f'<marker id="ah{_arrow_id[0]}" markerWidth="7" markerHeight="7" '
                  f'refX="5.5" refY="3.5" orient="auto">'
                  f'<path d="M0,0 L7,3.5 L0,7 z" fill="{col}"/></marker>')
        _arrow_id[0] += 1
        dash = 'stroke-dasharray="6,4"' if e.get("dash") else ""
        return (f'<svg class="el" data-el '
                f'style="position:absolute;left:0;top:0;width:100%;height:100%;overflow:visible">'
                f'<defs>{marker}</defs>'
                f'<line x1="{x1:.1f}" y1="{y1:.1f}" x2="{x2:.1f}" y2="{y2:.1f}" '
                f'stroke="{col}" stroke-width="{wd:.1f}" {dash} '
                f'marker-end="url(#ah{_arrow_id[0]-1})"/></svg>')
    if k == "table":
        return table_html(e)
    return ""


_arrow_id = [0]


def table_html(e):
    rows, cols = e["rows"], e["cols"]
    cells = e["cells"]
    header_rows = e.get("header_rows", 1)
    total_w = sum(e.get("col_w") or [e["w"] / cols] * cols) or 1.0
    col_px = [cw / total_w * e["w"] * PX_PER_CM for cw in
              (e.get("col_w") or [e["w"] / cols] * cols)]
    row_h = e.get("row_h") or [e["h"] / rows] * rows
    html = ['<table class="el el-table" data-el style="left:' +
            f'{e["x"]*PX_PER_CM:.1f}px;top:{e["y"]*PX_PER_CM:.1f}px;'
            f'width:{e["w"]*PX_PER_CM:.1f}px;height:{e["h"]*PX_PER_CM:.1f}px;'
            'border-collapse:collapse;table-layout:fixed">']
    html.append("<colgroup>" + "".join(
        f'<col style="width:{w:.1f}px">' for w in col_px) + "</colgroup>")
    for ri in range(rows):
        html.append(f'<tr style="height:{row_h[ri]*PX_PER_CM:.1f}px">')
        ci = 0
        while ci < cols:
            c = cells[ri][ci] if ci < len(cells[ri]) else None
            if c is None:
                ci += 1
                continue
            st = c.get("style") or {}
            fill = "#" + (remap(c.get("fill")) if remap(c.get("fill")) else
                          (st.get("fill") or "FFFFFF"))
            col = "#" + (st.get("color") or "263443")
            size = _pt2px(st.get("size") or 12)
            align = st.get("align", "c")
            span = c.get("span") or {"w": 1, "h": 1}
            colspan = f' colspan="{span["w"]}"' if span["w"] > 1 else ""
            txt = _esc(c.get("text") or "")
            tag = "th" if ri < header_rows else "td"
            html.append(
                f'<{tag}{colspan} style="background:{fill};color:{col};'
                f'font-size:{size:.1f}px;font-weight:700;text-align:{align};'
                f'padding:4px 7px;border:1px solid #D9E4EC;'
                f'vertical-align:middle;overflow:hidden">{txt}</{tag}>')
            ci += span["w"]
        html.append("</tr>")
    html.append("</table>")
    return "".join(html)


QA_JS = """
(function(){
  try {
  var slide = document.querySelector('.slide');
  var sr = slide.getBoundingClientRect();
  var issues = [];
  var els = [].slice.call(document.querySelectorAll('[data-el]'));
  var rects = [];
  els.forEach(function(el, i){
    var r = el.getBoundingClientRect();
    if (r.width === 0 && r.height === 0) return;
    rects.push({i:i, r:r});
    if (r.left < sr.left - 2 || r.right > sr.right + 2 ||
        r.top < sr.top - 2 || r.bottom > sr.bottom + 2) {
      issues.push({type:'out_of_bounds', el:i,
        text:(el.textContent||'').slice(0,30)});
    }
    var st = getComputedStyle(el);
    if (el.classList.contains('el-text') || el.classList.contains('el-capsule')) {
      if (el.scrollHeight > el.clientHeight + 4) {
        issues.push({type:'text_overflow', el:i,
          text:(el.textContent||'').slice(0,30),
          sh:el.scrollHeight, ch:el.clientHeight});
      }
    }
  });
  for (var a = 0; a < rects.length; a++){
    for (var b = a+1; b < rects.length; b++){
      var A = rects[a].r, B = rects[b].r;
      var ox = Math.min(A.right,B.right) - Math.max(A.left,B.left);
      var oy = Math.min(A.bottom,B.bottom) - Math.max(A.top,B.top);
      if (ox > 4 && oy > 4){
        var contained = (A.left<=B.left+2&&A.right>=B.right-2&&A.top<=B.top+2&&A.bottom>=B.bottom-2)||
                        (B.left<=A.left+2&&B.right>=A.right-2&&B.top<=A.top+2&&B.bottom>=A.bottom-2);
        var ea = els[rects[a].i], eb = els[rects[b].i];
        var aA = (ea.textContent || '').trim(), aB = (eb.textContent || '').trim();
        if (contained) continue;
        if (!aA || !aB) continue;
        var inter = ox*oy;
        var minA = Math.min(A.width*A.height, B.width*B.height);
        if (inter > 0.30*minA) {
          issues.push({type:'collision', el:rects[a].i, el2:rects[b].i,
            text:aA.slice(0,20), text2:aB.slice(0,20)});
        }
      }
    }
  }
  document.getElementById('qa-report').textContent = JSON.stringify({
    slide_w: sr.width, slide_h: sr.height, elements: els.length, issues: issues});
  } catch(err) {
    document.getElementById('qa-report').textContent = 'QA_ERR: ' + (err && err.message);
  }
})();
"""


def render_slide_page(model, outdir, media_dir, deck_w, deck_h):
    idx = model["index"]
    W = deck_w * PX_PER_CM
    H = deck_h * PX_PER_CM
    _arrow_id[0] = 0
    body = []
    for e in model["elements"]:
        try:
            body.append(el_html(e, media_dir))
        except Exception as ex:
            body.append(f'<!-- render error {e.get("kind")}: {ex} -->')
    html = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<style>
*{{box-sizing:border-box}} body{{margin:0;background:#555}}
.slide{{position:relative;width:{W:.0f}px;height:{H:.0f}px;background:#FFFFFF;
  font-family:"Microsoft YaHei","微软雅黑",sans-serif;overflow:hidden;margin:0 auto}}
.el{{position:absolute}}
img{{display:block}}
</style></head>
<body><div class="slide">
{chr(10).join(body)}
<pre id="qa-report" style="display:none"></pre>
</div>
<script>{QA_JS}</script>
</body></html>"""
    path = os.path.join(outdir, f"slide_{idx:02d}.html")
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)
    return path


def render_index(model, outdir, deck_w, deck_h):
    W = deck_w * PX_PER_CM
    scale = min(1.0, 480 / W)
    items = []
    for s in model["slides"]:
        items.append(
            f'<a class="thumb" href="slide_{s["index"]:02d}.html">'
            f'<iframe src="slide_{s["index"]:02d}.html" scrolling="no"></iframe>'
            f'<span>P{s["index"]:02d} · {s["layout_id"]} {s["layout_name"]}</span></a>')
    tw = W * scale
    th = deck_h * PX_PER_CM * scale
    html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"><title>HTML Preview</title>
<style>body{{background:#333;font-family:"Microsoft YaHei",sans-serif;margin:0;padding:24px}}
h1{{color:#fff;font-size:20px}}
.grid{{display:flex;flex-wrap:wrap;gap:18px}}
.thumb{{display:block;color:#ccc;font-size:12px;text-decoration:none}}
.thumb iframe{{width:{tw:.0f}px;height:{th:.0f}px;border:0;
  transform-origin:0 0;pointer-events:none;display:block;background:#fff}}
.thumb{{width:{tw:.0f}px}}</style></head><body>
<h1>HTML Preview — {model["deck"]["source"]} ({deck_w:.2f} × {deck_h:.2f} cm)</h1>
<div class="grid">{''.join(items)}</div></body></html>"""
    path = os.path.join(outdir, "preview.html")
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)
    return path


def render(model, outdir):
    deck = model["deck"]
    media_dir = deck.get("media_dir") or outdir
    os.makedirs(outdir, exist_ok=True)
    # copy media next to html so relative refs work
    for s in model["slides"]:
        for e in s["elements"]:
            if e["kind"] == "picture" and e.get("file"):
                dst = os.path.join(outdir, os.path.basename(e["file"]))
                if not os.path.exists(dst):
                    try:
                        shutil.copy2(e["file"], dst)
                    except Exception:
                        pass
    pages = []
    for s in model["slides"]:
        pages.append(render_slide_page(s, outdir, outdir,
                                       deck["width_cm"], deck["height_cm"]))
    idx = render_index(model, outdir, deck["width_cm"], deck["height_cm"])
    return {"pages": pages, "index": idx}


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("model")
    ap.add_argument("--outdir", required=True)
    a = ap.parse_args()
    with open(a.model, encoding="utf-8") as f:
        model = json.load(f)
    out = render(model, a.outdir)
    print(f"HTML OK: {len(out['pages'])} pages -> {out['index']}")


if __name__ == "__main__":
    main()
