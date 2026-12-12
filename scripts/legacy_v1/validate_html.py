# -*- coding: utf-8 -*-
"""Stage 5 — validate_html: rule checks on the manifest behind the preview.

The HTML mirrors manifest geometry, so all layout rules run deterministically
here (no browser needed): bounds, overflow, collisions, label stacks,
icon-text clashes, palette compliance, font floor, visual-anchor heuristic.
"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import palette  # noqa: E402

MIN_PT = 9.0
HOV_CM = 0.3      # horizontal overlap needed to call it a real collision
TOL = 0.12        # cm tolerance for bounds/overflow


def rects_overlap(a, b):
    return (a[0] < b[1] - 0.02 and a[1] > b[0] + 0.02 and
            a[2] < b[3] - 0.02 and a[3] > b[2] + 0.02)


def hov_area(a, b):
    w = min(a[3], b[3]) - max(a[2], b[2])
    h = min(a[1], b[1]) - max(a[0], b[0])
    return (w if w > 0 else 0) * (h if h > 0 else 0)


def validate(man):
    pal, dark, light, allowed = palette()
    W, H = man['slide_width_cm'], man['slide_height_cm']
    issues = []          # (severity, slide, message)
    stats = {'slides': man['n_slides'], 'errors': 0, 'warnings': 0}

    for s in man['slides']:
        n = s['n']
        texts = []
        pics = []
        for e in s['elements']:
            k = e.get('kind')
            if k == 'text':
                ink = e.get('ink')
                if ink:
                    texts.append((e, ink))
                # bounds
                l, t, w, h = e['l'], e['t'], e['w'], e['h']
                if l < -TOL or t < -TOL or l + w > W + TOL or t + h > H + TOL:
                    issues.append(('error', n, f"text box out of slide: '{e['text'][:18]}'"))
                if ink and (ink[1] > H + 0.3 or ink[3] > W + 0.3 or ink[0] < -0.3):
                    issues.append(('error', n, f"text ink out of slide: '{e['text'][:18]}'"))
                # overflow: est width beyond box on a single-line box
                if ink and w > 0:
                    est_w = ink[3] - ink[2]
                    if est_w > w * 1.06 + 0.2 and h <= 1.6:
                        issues.append(('warning', n, f"text wider than box: '{e['text'][:18]}'"))
                # font floor
                for sz in (e.get('sizes') or []):
                    if sz < MIN_PT:
                        issues.append(('warning', n, f"font {sz}pt < {MIN_PT}pt: '{e['text'][:14]}'"))
                # palette
                for c in (e.get('colors') or []):
                    if c and c.upper() not in allowed:
                        issues.append(('error', n, f"off-palette text color #{c}"))
            elif k == 'shape':
                f = e.get('fill')
                if f and f.upper() not in allowed:
                    issues.append(('error', n, f"off-palette fill #{f}"))
            elif k == 'picture':
                pics.append(e)
        # text-text collisions
        for i in range(len(texts)):
            for j in range(i + 1, len(texts)):
                ea, ra = texts[i]
                eb, rb = texts[j]
                hov = min(ra[3], rb[3]) - max(ra[2], rb[2])
                if hov > HOV_CM and rects_overlap(ra, rb):
                    issues.append(('error', n,
                                   f"text collision: '{ea['text'][:12]}' x '{eb['text'][:12]}'"))
        # label stacking: 3+ labels with nearly identical tops
        labels = [(e, r) for e, r in texts if e.get('role') == 'label']
        tops = [round(r[0], 1) for e, r in labels]
        dup = [t for t in set(tops) if tops.count(t) >= 3]
        if dup:
            issues.append(('error', n, f"stacked labels at top~{dup[0]}cm"))
        # icon-text clash
        for p in pics:
            for e, r in texts:
                if rects_overlap([p['t'], p['t'] + p['h'], p['l'], p['l'] + p['w']], r):
                    if p['w'] > 0.4 and p['h'] > 0.4:
                        issues.append(('warning', n,
                                       f"icon overlaps text: '{e['text'][:12]}'"))
        # visual-anchor heuristic: no pictures & no cards at all
        n_cards = sum(1 for e in s['elements'] if e.get('role') == 'card')
        if not pics and not n_cards and len(texts) > 6:
            issues.append(('warning', n, 'no visual anchors (no icons, no cards)'))
    stats['errors'] = sum(1 for sev, _, _ in issues if sev == 'error')
    stats['warnings'] = sum(1 for sev, _, _ in issues if sev == 'warning')
    return {'stats': stats,
            'issues': [{'sev': sev, 'slide': sn, 'msg': m} for sev, sn, m in issues]}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('manifest')
    ap.add_argument('--out', default=None)
    a = ap.parse_args()
    with open(a.manifest, 'r', encoding='utf-8') as f:
        man = json.load(f)
    rep = validate(man)
    out = a.out or os.path.join(os.path.dirname(os.path.abspath(a.manifest)), 'validation.json')
    with open(out, 'w', encoding='utf-8') as f:
        json.dump(rep, f, ensure_ascii=False, indent=1)
    print(f"slides={rep['stats']['slides']} errors={rep['stats']['errors']} "
          f"warnings={rep['stats']['warnings']}")
    for it in rep['issues'][:25]:
        print(f"  [{it['sev']}] s{it['slide']}: {it['msg']}")
    if len(rep['issues']) > 25:
        print(f"  ... {len(rep['issues'])-25} more in {out}")
    print('report ->', out)


if __name__ == '__main__':
    main()
