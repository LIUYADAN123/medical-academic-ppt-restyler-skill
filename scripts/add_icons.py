# -*- coding: utf-8 -*-
"""Stage 8 — add_icons: lucide icons + soft-3D badges, text untouched.

Ported from the verified patch_icons pipeline. Behavior:
  * existing cached icons are identified by SHA-256 and re-placed in place,
    enlarged (capsule glyphs 0.56-0.70cm bold; badges 0.66cm)
  * dark title capsules get a bold white glyph
  * small labels in the left gutter of light cards get soft-3D badges,
    sized adaptively so they never crowd the label or collide with body text
  * consistency: every sibling label row in a card gets a badge (all-or-none)
Only adds icons; never modifies text content. Positions are deterministic.
"""
import argparse
import math
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (iter_shapes, cm, get_fill_rgb, est_text_rect,  # noqa: E402
                    build_icon_hashmap, get_icon_png, get_icon_badge,
                    add_pic_shadow, pick_icon, load_profile)

from pptx import Presentation  # noqa: E402
from pptx.util import Emu, Cm  # noqa: E402


def add(src, dst, profile=None):
    P = profile or load_profile()
    pal = P['palette']
    BLUE, RED = pal['primary_blue'], pal['primary_red']
    NAVY, DEEPNAVY = pal['deep_blue'], pal['navy']
    dark = set(pal['dark_fills'])
    light = set(pal['light_fills'])
    hashmap = build_icon_hashmap()
    stats = {'replaced_cap': 0, 'replaced_badge': 0, 'added_badge': 0,
             'added_cap': 0, 'skipped_render': 0}

    prs = Presentation(src)
    W = Emu(prs.slide_width).cm
    for slide in prs.slides:
        shapes = list(iter_shapes(slide.shapes))
        pics = [sh for sh in shapes if sh.shape_type == 13]
        icon_spots = []

        # ---- 1. recognize & remove existing cached icons, remember spots ----
        plans = []
        for pic in pics:
            try:
                blob = pic.image.blob
            except Exception:
                continue
            import hashlib
            h = hashlib.sha256(blob).hexdigest()
            if h not in hashmap:
                continue
            name, color, kind = hashmap[h]
            cx = cm(pic, 'left') + cm(pic, 'width') / 2
            cy = cm(pic, 'top') + cm(pic, 'height') / 2
            old = cm(pic, 'width')
            if color == 'FFFFFF':
                plans.append((cx, cy, 'cap', name, None, old))
            elif color in P['icons']['badge_scheme']:
                plans.append((cx, cy, 'badge', name, color, old))
            pic._element.getparent().remove(pic._element)

        # ---- 2. rebuild in place, enlarged ----
        for (cx, cy, kind, name, base, old) in plans:
            if kind == 'cap':
                png = get_icon_png(name, 'FFFFFF')
                if not png:
                    stats['skipped_render'] += 1
                    continue
                isz = min(0.70, max(0.56, old * 1.34))
            else:
                png = get_icon_badge(name, base, P)
                if not png:
                    stats['skipped_render'] += 1
                    continue
                isz = 0.66
            pic = slide.shapes.add_picture(png, Cm(cx - isz / 2), Cm(cy - isz / 2),
                                           Cm(isz), Cm(isz))
            if kind == 'badge':
                add_pic_shadow(pic)
                stats['replaced_badge'] += 1
            else:
                stats['replaced_cap'] += 1
            icon_spots.append((cx, cy, isz))

        def has_icon_near(x, y, tol=0.55):
            return any(abs(x - sx) < tol and abs(y - sy) < tol
                       for sx, sy, _ in icon_spots)

        text_boxes = [sh for sh in shapes if sh.shape_type == 17 and sh.has_text_frame
                      and sh.text_frame.text.strip()]

        # ---- 3. fresh white glyphs inside dark capsules ----
        for sh in shapes:
            if sh.shape_type != 1:
                continue
            rgb = get_fill_rgb(sh)
            if rgb not in dark:
                continue
            try:
                w, h = cm(sh, 'width'), cm(sh, 'height')
                l, t = cm(sh, 'left'), cm(sh, 'top')
            except Exception:
                continue
            if not (0.8 <= h <= 1.6 and 3.5 <= w < W * 0.8):
                continue
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            txt = sh.text_frame.text.strip()
            if has_icon_near(l + 0.62, t + h / 2):
                continue
            png = get_icon_png(pick_icon(txt), 'FFFFFF')
            if not png:
                stats['skipped_render'] += 1
                continue
            isz = 0.60 if h < 1.1 else 0.70
            ix, iy = l + 0.30, t + h / 2 - isz / 2
            pic = slide.shapes.add_picture(png, Cm(ix), Cm(iy), Cm(isz), Cm(isz))
            add_pic_shadow(pic)
            icon_spots.append((ix + isz / 2, iy + isz / 2, isz))
            stats['added_cap'] += 1

        # ---- 4. label badges on light cards (consistency: all-or-none) ----
        for card in shapes:
            if card.shape_type != 1 or get_fill_rgb(card) not in light:
                continue
            try:
                cl, ct, cw, ch = cm(card, 'left'), cm(card, 'top'), cm(card, 'width'), cm(card, 'height')
            except Exception:
                continue
            if cw < 8 or ch < 1.2:
                continue
            for tb in text_boxes:
                txt = tb.text_frame.text.strip()
                if not txt or len(txt) > 6:
                    continue
                tl, tt = cm(tb, 'left'), cm(tb, 'top')
                if not (cl <= tl < cl + cw * 0.30 and ct <= tt <= ct + ch):
                    continue
                colors = []
                for p in tb.text_frame.paragraphs:
                    for r in p.runs:
                        try:
                            if r.font.color and r.font.color.type is not None:
                                colors.append(str(r.font.color.rgb))
                        except Exception:
                            pass
                if not colors or not any(c in (NAVY, BLUE, DEEPNAVY, RED) for c in colors):
                    continue
                icon_color = RED if any(c == RED for c in colors) else BLUE
                name = pick_icon(txt)
                # body-left gutter edge from the row's body text
                body_left = None
                band_a, band_b = tt, tt + cm(tb, 'height')
                for ob in text_boxes:
                    if ob is tb or len(ob.text_frame.text.strip()) < 8:
                        continue
                    ol = cm(ob, 'left')
                    if ol <= tl:
                        continue
                    ot = cm(ob, 'top')
                    oh = cm(ob, 'height')
                    if ot < band_b and ot + oh > band_a:
                        body_left = ol if body_left is None else min(body_left, ol)
                gutter_r = (body_left - 0.15) if body_left else (cl + cw * 0.30)
                r = est_text_rect(tb)
                est_w = (r[3] - r[2]) if r else 1.2
                placed = False
                for isz, ix in [(0.64, cl + 0.20), (0.56, cl + 0.14), (0.48, cl + 0.08)]:
                    if ix + isz + 0.10 + est_w <= gutter_r - 0.05 and \
                            not has_icon_near(ix + isz / 2, tt + cm(tb, 'height') / 2):
                        png = get_icon_badge(name, icon_color, P)
                        if not png:
                            stats['skipped_render'] += 1
                            continue
                        iy = tt + cm(tb, 'height') / 2 - isz / 2
                        pic = slide.shapes.add_picture(png, Cm(ix), Cm(iy), Cm(isz), Cm(isz))
                        add_pic_shadow(pic)
                        icon_spots.append((ix + isz / 2, iy + isz / 2, isz))
                        if r and ix + isz > r[2] - 0.08:
                            shift = (ix + isz + 0.10) - r[2]
                            if shift > 0:
                                tb.left = Emu(tb.left) + Cm(shift)
                        stats['added_badge'] += 1
                        placed = True
                        break
                if not placed:
                    isz, ix = 0.46, cl + 0.06
                    if has_icon_near(ix + isz / 2, tt + cm(tb, 'height') / 2):
                        continue
                    png = get_icon_badge(name, icon_color, P)
                    if not png:
                        stats['skipped_render'] += 1
                        continue
                    iy = tt + cm(tb, 'height') / 2 - isz / 2
                    if r and ix + isz > r[2] - 0.08:
                        shift = (ix + isz + 0.08) - r[2]
                        room_ok = (r[2] + shift + est_w < body_left - 0.15 if body_left
                                   else r[3] + shift <= cl + cw - 0.10)
                        if shift > 0 and room_ok:
                            tb.left = Emu(tb.left) + Cm(shift)
                    slide.shapes.add_picture(png, Cm(ix), Cm(iy), Cm(isz), Cm(isz))
                    add_pic_shadow(pic)
                    icon_spots.append((ix + isz / 2, iy + isz / 2, isz))
                    stats['added_badge'] += 1

        # ---- 4b. sibling-card title consistency (all-or-none across cards) ----
        card_titles = []  # (card, tb, txt)
        for card in shapes:
            if card.shape_type != 1 or get_fill_rgb(card) not in light:
                continue
            try:
                cl, ct, cw, ch = cm(card, 'left'), cm(card, 'top'), cm(card, 'width'), cm(card, 'height')
            except Exception:
                continue
            if cw < 8 or ch < 1.2:
                continue
            for tb in text_boxes:
                txt = tb.text_frame.text.strip()
                if not txt or len(txt) > 10:
                    continue
                tl, tt = cm(tb, 'left'), cm(tb, 'top')
                if cl <= tl < cl + cw * 0.30 and ct <= tt <= ct + 1.2:
                    colors = []
                    for p in tb.text_frame.paragraphs:
                        for r in p.runs:
                            try:
                                if r.font.color and r.font.color.type is not None:
                                    colors.append(str(r.font.color.rgb))
                            except Exception:
                                pass
                    if colors and any(c in (NAVY, BLUE, DEEPNAVY, RED) for c in colors):
                        card_titles.append((card, tb, txt))
        badged = [e for e in card_titles
                  if has_icon_near(cm(e[0], 'left') + 0.45, cm(e[1], 'top') + 0.4, 0.7)]
        if badged and len(badged) < len(card_titles):
            icon_color = BLUE
            for (card, tb, txt) in card_titles:
                cl, ct, cw = cm(card, 'left'), cm(card, 'top'), cm(card, 'width')
                tt = cm(tb, 'top')
                th = cm(tb, 'height')
                if has_icon_near(cl + 0.45, tt + th / 2, 0.7):
                    continue
                name = pick_icon(txt)
                r = est_text_rect(tb)
                est_w = (r[3] - r[2]) if r else 1.2
                for isz, ix in [(0.64, cl + 0.20), (0.56, cl + 0.14), (0.48, cl + 0.08)]:
                    if ix + isz + 0.10 + est_w <= cl + cw - 0.15 and \
                            not has_icon_near(ix + isz / 2, tt + th / 2):
                        png = get_icon_badge(name, icon_color, P)
                        if not png:
                            break
                        iy = tt + th / 2 - isz / 2
                        pic = slide.shapes.add_picture(png, Cm(ix), Cm(iy), Cm(isz), Cm(isz))
                        add_pic_shadow(pic)
                        icon_spots.append((ix + isz / 2, iy + isz / 2, isz))
                        if r and ix + isz > r[2] - 0.08:
                            shift = (ix + isz + 0.10) - r[2]
                            if shift > 0 and r[3] + shift <= cl + cw - 0.10:
                                tb.left = Emu(tb.left) + Cm(shift)
                        stats.setdefault('added_title_badge', 0)
                        stats['added_title_badge'] += 1
                        break

        # ---- 5. re-seat cramped labels back next to their badge ----
        for card in shapes:
            if card.shape_type != 1 or get_fill_rgb(card) not in light:
                continue
            try:
                cl, ct, cw, ch = cm(card, 'left'), cm(card, 'top'), cm(card, 'width'), cm(card, 'height')
            except Exception:
                continue
            if cw < 8 or ch < 1.2:
                continue
            for tb in text_boxes:
                txt = tb.text_frame.text.strip()
                if not txt or len(txt) > 6:
                    continue
                tl, tt = cm(tb, 'left'), cm(tb, 'top')
                if not (cl <= tl < cl + cw * 0.30 and ct <= tt <= ct + ch):
                    continue
                r = est_text_rect(tb)
                if not r:
                    continue
                body_left = None
                band_a, band_b = tt, tt + cm(tb, 'height')
                for ob in text_boxes:
                    if ob is tb or len(ob.text_frame.text.strip()) < 8:
                        continue
                    ol = cm(ob, 'left')
                    if ol <= tl:
                        continue
                    ot, oh = cm(ob, 'top'), cm(ob, 'height')
                    if ot < band_b and ot + oh > band_a:
                        body_left = ol if body_left is None else min(body_left, ol)
                if body_left is None:
                    continue
                badge_right = None
                for (sx, sy, sz) in icon_spots:
                    if sx < tl and abs(sy - (tt + cm(tb, 'height') / 2)) < 0.8:
                        badge_right = max(badge_right or 0, sx + sz / 2)
                if badge_right is None:
                    continue
                est_w = r[3] - r[2]
                text_start = badge_right + 0.10
                text_end = text_start + est_w
                if r[3] > body_left - 0.15 and text_end <= body_left - 0.15:
                    box_w = cm(tb, 'width')
                    new_left = text_start - (box_w - est_w) / 2
                    if abs(new_left - tl) > 0.05:
                        tb.left = Emu(int(round(new_left * 360000)))
                        stats.setdefault('reseat', 0)
                        stats['reseat'] += 1

    prs.save(dst)
    return stats


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src')
    ap.add_argument('dst')
    a = ap.parse_args()
    print('add_icons:', add(a.src, a.dst))


if __name__ == '__main__':
    main()
