# -*- coding: utf-8 -*-
"""Stage 4 — build_html_preview: manifest -> self-contained preview.html.

HTML is a design preview mirroring manifest geometry (16:9, scaled), NOT a
rasterized page. Never screenshot it back into the PPTX.
"""
import argparse
import html
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import load_profile  # noqa: E402

PX_PER_CM = 37.79  # 1280px / 33.87cm
PT2CM = 0.0353


def esc(s):
    return html.escape(str(s), quote=True)


def render_element(el):
    l, t, w, h = el['l'] * PX_PER_CM, el['t'] * PX_PER_CM, el['w'] * PX_PER_CM, el['h'] * PX_PER_CM
    style = (f'left:{l:.1f}px;top:{t:.1f}px;width:{max(w,2):.1f}px;height:{max(h,2):.1f}px;')
    kind = el.get('kind')
    pal = PROFILE['palette']
    if kind == 'picture':
        return (f'<div class="pic" style="{style}">&#128444;</div>')
    if kind == 'table':
        rows = el.get('rows') or []
        trs = ''.join('<tr>' + ''.join(f'<td>{esc(c)}</td>' for c in row) + '</tr>' for row in rows)
        return (f'<div class="tblwrap" style="{style}"><table class="tbl">{trs}</table></div>')
    if kind == 'chart':
        return f'<div class="chart" style="{style}">chart</div>'
    fill = el.get('fill') or ''
    dark = set(pal['dark_fills']) | {'173A66'}
    light = set(pal['light_fills'])
    css = ''
    role = el.get('role') or ''
    if fill in dark:
        css = f'background:#{fill};color:#FFFFFF;'
        if role == 'capsule_title' or el.get('prst') == 'roundRect':
            css += 'border-radius:999px;'
        if w > 25 * PX_PER_CM:
            css += 'border-radius:8px;'
    elif fill in light:
        css = f'background:#{fill};border-radius:10px;box-shadow:0 2px 6px rgba(10,52,104,.12);'
    elif fill == 'FFFFFF':
        css = 'background:#FFFFFF;border-radius:50%;box-shadow:0 1px 4px rgba(10,52,104,.15);'
    elif fill:
        css = f'background:#{fill};'
    if el.get('line') and el.get('line') != fill:
        css += f'border:1px solid #{el["line"]};'
    inner = ''
    if kind == 'text':
        sizes = el.get('sizes') or [14]
        colors = el.get('colors') or []
        color = colors[0] if colors else '#263443'
        if fill in dark:
            color = 'FFFFFF'
        fpx = sizes[0] * PT2CM * PX_PER_CM
        inner = (f'<div class="tx" style="font-size:{max(fpx,6):.1f}px;color:#{color};'
                 f'text-align:{el.get("align","").lower().replace("justify_all","left") or "left"};'
                 f'display:flex;flex-direction:column;justify-content:'
                 f'{"center" if el.get("anchor")=="ctr" else "flex-end" if el.get("anchor")=="b" else "flex-start"};">'
                 f'{esc(el.get("text",""))}</div>')
    elif role == 'dot':
        css += 'border-radius:50%;'
    return f'<div class="el" style="{style}{css}">{inner}</div>'


def render_slide(s, thumb=False):
    els = ''.join(render_element(e) for e in s['elements'])
    label = f"{s['n']}. {esc(s.get('title') or s.get('type',''))}"
    if thumb:
        return (f'<div class="thumb-cell"><div class="thumb-cap">{label}</div>'
                f'<div class="thumb-wrap"><div class="slide thumb-slide" id="t{s["n"]}">{els}</div></div></div>')
    return (f'<div class="slide full" id="f{s["n"]}"><div class="slide-label">{label}</div>{els}</div>')


PROFILE = load_profile()


def build(manifest_path, out_path):
    with open(manifest_path, 'r', encoding='utf-8') as f:
        man = json.load(f)
    global PROFILE
    PROFILE = load_profile()
    thumbs = ''.join(render_slide(s, True) for s in man['slides'])
    fulls = ''.join(render_slide(s, False) for s in man['slides'])
    doc = f"""<!DOCTYPE html>
<html lang="zh"><head><meta charset="utf-8">
<title>PPT Preview — {esc(os.path.basename(man['source']))}</title>
<style>
:root {{
  --blue:#{PROFILE['palette']['primary_blue']};--navy:#{PROFILE['palette']['navy']};
  --red:#{PROFILE['palette']['primary_red']};--body:#{PROFILE['palette']['body_text']};
}}
body {{ background:#2b3138; font-family:"Microsoft YaHei",sans-serif; margin:0; }}
#bar {{ position:sticky; top:0; background:#1d2228; color:#cfd8e3; padding:8px 16px;
  font-size:14px; z-index:9; }}
#bar button {{ margin-right:8px; cursor:pointer; }}
#grid {{ display:grid; grid-template-columns:repeat(auto-fill,minmax(240px,1fr)); gap:14px; padding:16px; }}
.slide {{ position:relative; width:1280px; height:720px; background:#FFFFFF;
  overflow:hidden; box-shadow:0 4px 18px rgba(0,0,0,.4); }}
.thumb-cell {{ cursor:pointer; }}
.thumb-cap {{ font-size:12px; color:#cfd8e3; margin-bottom:4px; white-space:nowrap;
  overflow:hidden; text-overflow:ellipsis; }}
.thumb-wrap {{ width:320px; height:180px; overflow:hidden; }}
.thumb-slide {{ transform:scale(.25); transform-origin:top left; width:1280px; height:720px; }}
.full {{ display:none; margin:24px auto; }}
.slide-label {{ position:absolute; top:2px; left:6px; right:6px; font-size:13px;
  color:transparent; z-index:5; white-space:nowrap; overflow:hidden; }}
body.single .thumb-slide {{ display:none; }}
body.grid .full {{ display:none; }}
body.grid .thumb-slide {{ width:100%; height:auto; }}
body.single .full {{ display:block; }}
.el {{ position:absolute; box-sizing:border-box; }}
.tx {{ width:100%; height:100%; white-space:pre-wrap; word-break:break-all;
  line-height:1.28; font-weight:700; overflow:hidden; padding:2px; }}
.pic {{ position:absolute; display:flex; align-items:center; justify-content:center;
  background:#eef2f6; border:1px dashed #b9bec5; border-radius:6px; color:#8b949e; font-size:11px; }}
.tblwrap {{ position:absolute; overflow:hidden; }}
.tbl {{ border-collapse:collapse; width:100%; height:100%; font-size:11px; }}
.tbl td {{ border:1px solid #b9bec5; padding:2px 4px; color:#263443; background:#fff; }}
.chart {{ position:absolute; background:#f2f6fa; border:1px solid #b9bec5;
  display:flex; align-items:center; justify-content:center; color:#687586; font-size:11px; }}
</style></head><body class="grid">
<div id="bar">
  <strong>{esc(os.path.basename(man['source']))}</strong> — {man['n_slides']} slides
  <button onclick="document.body.className='grid'">All pages</button>
  <span style="color:#8b949e">Click a thumbnail to view a single page; click a full page to go back</span>
</div>
<div id="grid">{thumbs}</div>
<div id="fulls">{fulls}</div>
<script>
document.querySelectorAll('.thumb-slide').forEach(function(el){{
  el.addEventListener('click', function(){{
    document.body.className='single';
    var t=document.getElementById('f'+el.id.slice(1));
    document.querySelectorAll('.full').forEach(function(f){{f.style.display='none';}});
    if(t) t.style.display='block';
    window.scrollTo(0,0);
  }});
}});
document.querySelectorAll('.full').forEach(function(el){{
  el.addEventListener('click', function(){{ document.body.className='grid'; }});
}});
</script>
</body></html>"""
    with open(out_path, 'w', encoding='utf-8') as f:
        f.write(doc)
    return out_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('manifest')
    ap.add_argument('--out', default=None)
    a = ap.parse_args()
    out = a.out or os.path.join(os.path.dirname(os.path.abspath(a.manifest)), 'preview.html')
    build(a.manifest, out)
    print('preview ->', out)


if __name__ == '__main__':
    main()
