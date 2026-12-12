# -*- coding: utf-8 -*-
"""Stage 6 — apply_theme: frozen visual spec onto a source PPTX.

Preserves all text content, page count and page order. Ported from the
verified restyle+enhance pipeline. Steps:
  1. optional institution-mark removal (opt-in only)
  2. hue-mapped recolor of off-palette fills/lines/runs into red-blue system
  3. bottom conclusion bars -> primary blue, overlay text -> white bold
  4. font tier scaling + all-bold + numeric emphasis + single-line shrink
  5. capsule titles (gradient+shadow), cards (round+shadow), dots->ellipse
  6. white check badge on each bottom bar
"""
import argparse
import colorsys
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (iter_shapes, emu_cm, cm, get_fill_rgb, get_ln_srgb,  # noqa: E402
                    set_ln_srgb, add_shadow, to_round, to_ellipse, make_gradient,
                    NUM_RE, load_profile, check_empty_ln_solidfill)

from pptx import Presentation  # noqa: E402
from pptx.util import Pt, Cm  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402


def hue_family(hex6):
    """Map an arbitrary hex color into the red-blue palette by hue/lightness."""
    r, g, b = (int(hex6[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    deg = h * 360
    if s < 0.08:  # neutral
        if l < 0.30:
            return '263443'
        if l < 0.55:
            return '687586'
        if l < 0.80:
            return 'B9BEC5'
        return 'F4FAFD'
    blue_side = 70 <= deg < 320  # green/cyan/blue/purple hues
    if l >= 0.88:
        return 'E4EDF8' if blue_side else 'FBE9EA'
    if l <= 0.32:
        return '0A3468' if blue_side else '6B2630'
    return '124AA8' if blue_side else 'C92535'


def remove_institutions(prs, names):
    """Opt-in: delete header marks and scrub runs. Never on by default."""
    removed = 0
    for slide in prs.slides:
        shapes = list(iter_shapes(slide.shapes))
        H = emu_cm(prs.slide_height)
        for sh in shapes:
            if not sh.has_text_frame:
                continue
            t = sh.text_frame.text.strip()
            if t in names:
                l, tp = cm(sh, 'left'), cm(sh, 'top')
                if l > emu_cm(prs.slide_width) * 0.72 and tp < H * 0.15:
                    sh._element.getparent().remove(sh._element)
                    removed += 1
        for sh in iter_shapes(slide.shapes):
            if not sh.has_text_frame:
                continue
            for para in sh.text_frame.paragraphs:
                for r in para.runs:
                    for nm in names:
                        if nm in r.text:
                            r.text = r.text.replace(nm, '').strip(' |｜')
                            removed += 1
    return removed


def apply(src, dst, profile=None, institutions=None):
    P = profile or load_profile()
    pal, dark, light, allowed = palette_ = P['palette'], set(P['palette']['dark_fills']), \
        set(P['palette']['light_fills']), set(P['palette']['allowed'])
    BLUE = pal['primary_blue']
    RED = pal['primary_red']
    NAVY = pal['navy']
    F = P['fonts']['tiers']
    stats = {'recolored': 0, 'scaled': 0, 'num_emph': 0, 'capsule': 0, 'grad': 0,
             'round': 0, 'dots': 0, 'bars': 0, 'badges': 0, 'shrink': 0,
             'institution': 0}

    prs = Presentation(src)
    W = emu_cm(prs.slide_width)
    H = emu_cm(prs.slide_height)
    recolor_cache = {}

    def map_color(hex6):
        if hex6 is None:
            return None
        if hex6 in allowed:
            return hex6
        if hex6 not in recolor_cache:
            recolor_cache[hex6] = hue_family(hex6)
        return recolor_cache[hex6]

    if institutions:
        stats['institution'] = remove_institutions(prs, institutions)

    for slide in prs.slides:
        shapes = list(iter_shapes(slide.shapes))
        is_footer = lambda sh: (cm(sh, 'top') > H - 0.85 and cm(sh, 'height') < 0.6) \
            if sh.has_text_frame else False

        # ---- fonts: tier scaling, bold, numeric emphasis ----
        for sh in shapes:
            if not sh.has_text_frame:
                continue
            try:
                small_box = cm(sh, 'width') < 5.5 and cm(sh, 'height') < 2.5
            except Exception:
                small_box = False
            footer = is_footer(sh)
            for para in sh.text_frame.paragraphs:
                for r in para.runs:
                    sz = r.font.size.pt if r.font.size else None
                    if sz:
                        if sz >= 20:
                            nsz = F['slide_title_pt']
                        elif small_box:
                            nsz = sz * F['small_box_scale']
                        elif sz >= 13:
                            nsz = sz * F['body_scale_mid']
                        elif sz >= 10:
                            nsz = sz * F['body_scale_std']
                        else:
                            nsz = sz * F['body_scale_small']
                        r.font.size = Pt(round(nsz, 1))
                        stats['scaled'] += 1
                    r.font.bold = True
                    try:
                        c = r.font.color
                        cur = str(c.rgb) if (c and c.type is not None) else None
                    except Exception:
                        cur = None
                    if cur and cur not in allowed and cur != 'FFFFFF':
                        c.rgb = RGBColor.from_string(map_color(cur))
                        stats['recolored'] += 1
                        cur = map_color(cur)
                    if not footer and cur in (pal['body_text'], pal['secondary_text'],
                                              pal['deep_blue'], pal['primary_blue'],
                                              '173A66', pal['muted_text']):
                        if cur == pal['muted_text']:
                            r.font.color.rgb = RGBColor.from_string(pal['secondary_text'])
                        t = r.text.strip()
                        if t and len(t) <= 10 and NUM_RE.search(t):
                            r.font.color.rgb = RGBColor.from_string(RED)
                            if r.font.size and r.font.size.pt < 20:
                                r.font.size = Pt(round(r.font.size.pt * F['numeric_emph_scale'], 1))
                            stats['num_emph'] += 1

        # ---- shape morphology ----
        bar_rects = []
        for sh in shapes:
            if sh.shape_type != 1:
                continue
            try:
                w, h = cm(sh, 'width'), cm(sh, 'height')
            except Exception:
                continue
            rgb = get_fill_rgb(sh)
            if rgb and rgb not in allowed:
                new = map_color(rgb)
                try:
                    sh.fill.fore_color.rgb = RGBColor.from_string(new)
                    rgb = new
                    stats['recolored'] += 1
                except Exception:
                    pass
            ln = get_ln_srgb(sh)
            if ln and ln not in allowed:
                set_ln_srgb(sh, map_color(ln))
                stats['recolored'] += 1
            if rgb in dark and 0.8 <= h <= 1.6 and 3.5 <= w < W * 0.8:
                to_round(sh, 50000)
                stats['capsule'] += 1
                pair = pal['gradient_pairs'].get(rgb)
                if pair and pair[1] != pair[0]:
                    make_gradient(sh, pair[0], pair[1])
                    stats['grad'] += 1
                add_shadow(sh, pal and 22, dist_emu=30000, blur_emu=70000)
            elif rgb in light and w * h >= 5 and w >= 2.5 and h >= 1.5:
                to_round(sh, 10000)
                add_shadow(sh, 14)
                stats['round'] += 1
            elif rgb == 'FFFFFF' and 1.0 <= w <= 4 and 1.0 <= h <= 4:
                to_ellipse(sh)
                add_shadow(sh, 10, dist_emu=22000, blur_emu=50000)
            elif rgb in dark and 0.25 <= w <= 0.45 and 0.25 <= h <= 0.45:
                to_ellipse(sh)
                stats['dots'] += 1
            if w > W * 0.8 and 0.5 < h < 1.6 and cm(sh, 'top') > H - 2.6:
                bar_rects.append(sh)

        # ---- bottom bars -> primary blue; overlay text -> white bold ----
        for bar in bar_rects:
            rgb = get_fill_rgb(bar)
            if rgb in light:
                try:
                    bar.fill.fore_color.rgb = RGBColor.from_string(BLUE)
                    stats['bars'] += 1
                except Exception:
                    pass
            bl, bt, bw, bh = cm(bar, 'left'), cm(bar, 'top'), cm(bar, 'width'), cm(bar, 'height')
            for sh in shapes:
                if not sh.has_text_frame or not sh.text_frame.text.strip():
                    continue
                l, tp, w, h = cm(sh, 'left'), cm(sh, 'top'), cm(sh, 'width'), cm(sh, 'height')
                if l < bl + bw and l + w > bl and tp < bt + bh and tp + h > bt:
                    for para in sh.text_frame.paragraphs:
                        for r in para.runs:
                            try:
                                c = r.font.color
                                if not (c and c.type is not None) or str(c.rgb) != 'FFFFFF':
                                    r.font.color.rgb = RGBColor.from_string('FFFFFF')
                            except Exception:
                                pass
                            r.font.bold = True
            # white check badge
            try:
                d = 0.52
                circ = slide.shapes.add_shape(
                    MSO_SHAPE.OVAL, Cm(bl + 0.35), Cm(bt + (bh - d) / 2), Cm(d), Cm(d))
                circ.fill.solid()
                circ.fill.fore_color.rgb = RGBColor.from_string('FFFFFF')
                circ.line.fill.background()
                circ.shadow.inherit = False
                tf = circ.text_frame
                tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
                p = tf.paragraphs[0]
                run = p.add_run()
                run.text = chr(0x2713)
                run.font.size = Pt(12)
                run.font.bold = True
                run.font.color.rgb = RGBColor.from_string(BLUE)
                run.font.name = P['fonts']['cjk']
                p.alignment = 2
                stats['badges'] += 1
            except Exception:
                pass

        # ---- single-line overflow shrink ----
        for sh in shapes:
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            try:
                w, h = cm(sh, 'width'), cm(sh, 'height')
            except Exception:
                continue
            paras = sh.text_frame.paragraphs
            if len(paras) != 1 or h > 1.6:
                continue
            text = ''.join(r.text for r in paras[0].runs)
            if not text.strip():
                continue
            szs = [r.font.size.pt for r in paras[0].runs if r.font.size]
            if not szs:
                continue
            sz = max(szs)
            est_w = len(text) * sz * 0.0353 * 0.92
            if est_w > w * 1.04:
                fit = max(1.0, (w * 0.95) / est_w)
                for r in paras[0].runs:
                    if r.font.size:
                        r.font.size = Pt(max(F['min_body_pt'], round(r.font.size.pt * fit, 1)))
                        stats['shrink'] += 1

    prs.save(dst)
    # regressions
    prs2 = Presentation(dst)
    bad_ln = check_empty_ln_solidfill(prs2)
    stats['empty_ln_regressions'] = len(bad_ln)
    return stats


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src')
    ap.add_argument('dst')
    ap.add_argument('--remove-institution', default='',
                    help='comma-separated institution names to remove (default: none, preserve all)')
    a = ap.parse_args()
    inst = [s.strip() for s in a.remove_institution.split(',') if s.strip()] or None
    stats = apply(a.src, a.dst, institutions=inst)
    print('apply_theme:', stats)


if __name__ == '__main__':
    main()
