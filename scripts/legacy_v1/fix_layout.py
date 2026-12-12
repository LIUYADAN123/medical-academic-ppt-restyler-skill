# -*- coding: utf-8 -*-
"""Stage 7 — fix_layout: deterministic text collision repair.

Ported from the verified enhance_pptx section D. Larger text settles first;
smaller overlapping text is pushed down to the nearest free slot in the same
column (horizontal overlap must exceed 0.3cm to count — avoids cascades from
column-edge touches). Never moves text between columns or across slides.
"""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import iter_shapes, est_text_rect  # noqa: E402

from pptx import Presentation  # noqa: E402
from pptx.util import Emu, Cm  # noqa: E402


def fix(src, dst):
    prs = Presentation(src)
    moved = 0
    for slide in prs.slides:
        text_boxes = [sh for sh in iter_shapes(slide.shapes)
                      if sh.has_text_frame and sh.text_frame.text.strip()
                      and sh.shape_type == 17]
        infos = []
        for sh in text_boxes:
            r = est_text_rect(sh)
            if not r:
                continue
            t0, b0, l0, r0 = r
            szs = [rr.font.size.pt for p in sh.text_frame.paragraphs
                   for rr in p.runs if rr.font.size]
            infos.append((sh, t0, b0 - t0, min(szs) if szs else 14, l0, r0))
        order = sorted(range(len(infos)), key=lambda i: -infos[i][3])
        for ai in order:
            sh_a, et_a, th_a, sz_a, l_a, r_a = infos[ai]
            for _round in range(6):
                hit = None
                for b in range(len(infos)):
                    if b == ai:
                        continue
                    sh_b, et_b, th_b, sz_b, l_b, r_b = infos[b]
                    if sz_b < sz_a:
                        continue
                    hov = min(r_a, r_b) - max(l_a, l_b)
                    if hov > 0.3 and et_a < et_b + th_b and et_a + th_a > et_b:
                        hit = (et_b, th_b)
                        break
                if hit is None:
                    break
                et_b, th_b = hit
                gap = (et_b + th_b + 0.18) - et_a
                if not (0 < gap < 3.0):
                    break
                target_top = et_a + gap
                for _ in range(6):
                    clash = None
                    for b in range(len(infos)):
                        if b == ai:
                            continue
                        sh_b, et_b, th_b, sz_b, l_b, r_b = infos[b]
                        hov = min(r_a, r_b) - max(l_a, l_b)
                        if hov > 0.3 and target_top < et_b + th_b and target_top + th_a > et_b:
                            if et_b + th_b > target_top and et_b >= target_top:
                                clash = et_b + th_b + 0.18
                        if clash:
                            break
                    if clash is None:
                        break
                    target_top = clash
                gap2 = target_top - et_a
                if not (0 < gap2 < 3.0):
                    break
                try:
                    sh_a.top = Emu(sh_a.top) + Cm(gap2)
                    infos[ai] = (sh_a, target_top, th_a, sz_a, l_a, r_a)
                    et_a = target_top
                    moved += 1
                except Exception:
                    break
    prs.save(dst)
    return {'collisions_fixed': moved}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src')
    ap.add_argument('dst')
    a = ap.parse_args()
    print('fix_layout:', fix(a.src, a.dst))


if __name__ == '__main__':
    main()
