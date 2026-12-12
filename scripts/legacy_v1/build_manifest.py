# -*- coding: utf-8 -*-
"""Stage 2 — build_manifest: structured slide model (single source of truth).

Emits manifest.json consumed by classify_slides, build_html_preview,
validate_html and validate_pptx. Prints only a compact summary — raw
geometry stays in the file so the model never re-reads whole decks.
"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (iter_shapes, cm, get_fill_rgb, get_ln_srgb,  # noqa: E402
                    palette, slide_size_cm, est_text_rect)

from pptx import Presentation  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402


def prst_of(sh):
    try:
        g = sh._element.spPr.find(qn('a:prstGeom'))
        return g.get('prst') if g is not None else None
    except Exception:
        return None


def run_info(tf):
    sizes, colors, bold = [], [], True
    for para in tf.paragraphs:
        for r in para.runs:
            if r.font.size:
                sizes.append(r.font.size.pt)
            try:
                c = r.font.color
                colors.append(str(c.rgb) if (c and c.type is not None) else None)
            except Exception:
                colors.append(None)
            bold = bold and bool(r.font.bold)
    return sizes, colors, bold


def classify_role(sh, fill, w, h, dark, light):
    if fill in dark and 0.8 <= h <= 1.6 and w >= 3.5 and w < 25:
        return 'capsule_title'
    if w > 25 and 0.5 < h < 1.6:
        return 'bottom_bar'
    if fill in light and w * h >= 5:
        return 'card'
    if fill in dark and 0.25 <= w <= 0.45 and 0.25 <= h <= 0.45:
        return 'dot'
    return None


def build(src):
    prs = Presentation(src)
    w_cm, h_cm = slide_size_cm(prs)
    pal, dark, light, allowed = palette()
    man = {
        'source': src,
        'slide_width_cm': round(w_cm, 2),
        'slide_height_cm': round(h_cm, 2),
        'n_slides': len(prs.slides),
        'palette': {k: v for k, v in pal.items() if k in
                    ('primary_red', 'primary_blue', 'deep_blue', 'navy', 'maroon',
                     'body_text', 'secondary_text', 'divider_gray', 'white')},
        'slides': [],
    }
    for i, slide in enumerate(prs.slides, 1):
        rec = {'n': i, 'type': 'content', 'title': '', 'elements': [],
               'pictures': 0, 'tables': 0}
        shapes = list(iter_shapes(slide.shapes))
        texts = [sh for sh in shapes if sh.shape_type == 17 and sh.has_text_frame
                 and sh.text_frame.text.strip()]
        # title = biggest top text
        best = None
        for tb in texts:
            szs = [r.font.size.pt for p in tb.text_frame.paragraphs for r in p.runs if r.font.size]
            sz = max(szs) if szs else 0
            top = cm(tb, 'top')
            if top < 3.0 and (best is None or sz > best[0]):
                best = (sz, tb.text_frame.text.strip().splitlines()[0])
        if best:
            rec['title'] = best[1][:80]
        for sh in shapes:
            try:
                l, t, w, h = cm(sh, 'left'), cm(sh, 'top'), cm(sh, 'width'), cm(sh, 'height')
            except Exception:
                continue
            st = sh.shape_type
            el = {'l': round(l, 2), 't': round(t, 2), 'w': round(w, 2), 'h': round(h, 2)}
            if st == 13:
                el['kind'] = 'picture'
                rec['pictures'] += 1
                rec['elements'].append(el)
                continue
            if st == 19:
                rec['tables'] += 1
                cells = []
                try:
                    tbl = sh.table
                    for row in tbl.rows:
                        cells.append([c.text.strip() for c in row.cells])
                except Exception:
                    pass
                el.update({'kind': 'table', 'rows': cells})
                rec['elements'].append(el)
                continue
            if st == 3:
                el['kind'] = 'chart'
                rec['elements'].append(el)
                continue
            fill = get_fill_rgb(sh) if st == 1 else None
            el['fill'] = fill
            el['line'] = get_ln_srgb(sh) if st == 1 else None
            el['prst'] = prst_of(sh) if st == 1 else None
            if sh.has_text_frame and sh.text_frame.text.strip():
                el['kind'] = 'text'
                el['text'] = sh.text_frame.text
                sizes, colors, bold = run_info(sh.text_frame)
                el['sizes'] = sorted(set(sizes), reverse=True)
                el['colors'] = sorted(set(c for c in colors if c))
                el['bold'] = bold
                bodyPr = sh.text_frame._txBody.find(qn('a:bodyPr'))
                el['anchor'] = bodyPr.get('anchor') if bodyPr is not None else None
                try:
                    el['align'] = str(sh.text_frame.paragraphs[0].alignment)
                except Exception:
                    el['align'] = None
                r = est_text_rect(sh)
                if r:
                    el['ink'] = [round(x, 2) for x in r]
                # role hint for text: label vs body vs title
                n = len(sh.text_frame.text.strip())
                if best and sh.text_frame.text.strip().startswith(rec['title'][:20]) and t < 3:
                    el['role'] = 'slide_title'
                elif fill in dark and h < 1.8 and w < 25:
                    el['role'] = 'capsule_text'
                elif fill in dark and w > 25:
                    el['role'] = 'bar_text'
                elif n <= 6:
                    el['role'] = 'label'
                else:
                    el['role'] = 'body'
            elif st == 1:
                el['kind'] = 'shape'
                el['role'] = classify_role(sh, fill, w, h, dark, light)
            else:
                el['kind'] = 'other'
                continue
            rec['elements'].append(el)
        man['slides'].append(rec)
    return man


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src')
    ap.add_argument('--out', default=None)
    ap.add_argument('--quiet', action='store_true')
    a = ap.parse_args()
    man = build(a.src)
    out = a.out or os.path.join(os.path.dirname(os.path.abspath(a.src)), 'manifest.json')
    os.makedirs(os.path.dirname(out) or '.', exist_ok=True)
    with open(out, 'w', encoding='utf-8') as f:
        json.dump(man, f, ensure_ascii=False)
    if not a.quiet:
        n_el = sum(len(s['elements']) for s in man['slides'])
        print(f"slides={man['n_slides']} elements={n_el} tables="
              f"{sum(s['tables'] for s in man['slides'])} pictures="
              f"{sum(s['pictures'] for s in man['slides'])} -> {out}")


if __name__ == '__main__':
    main()
