# -*- coding: utf-8 -*-
"""Stage 10 — validate_pptx: content integrity + style regression checks.

Two modes:
  --against SRC   compare a produced deck to its source: page count, ordered
                  per-slide text sequences (missing/changed/duplicated text),
                  slide size.
  single file     self-checks: off-palette colors, empty-ln-solidFill
                  regression, out-of-bounds text, font floor, icon counts.

Ordered comparison walks shapes in document order per slide — a sorted
multiset would hide reordering, which is treated as a change.
"""
import argparse
import json
import math
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (iter_shapes, emu_cm, palette, check_empty_ln_solidfill,  # noqa: E402
                    collect_text, slide_size_cm)

from pptx import Presentation  # noqa: E402

CHECK_MARK = chr(0x2713)


def text_diff(seq_a, seq_b):
    """Ordered per-slide text comparison. Returns list of issues."""
    issues = []
    if len(seq_a) != len(seq_b):
        issues.append(f"slide count changed: {len(seq_a)} -> {len(seq_b)}")
        return issues
    for i, (a, b) in enumerate(zip(seq_a, seq_b), 1):
        if a == b:
            continue
        # locate first divergence
        if len(a) != len(b):
            issues.append(f"slide {i}: text block count {len(a)} -> {len(b)}")
        import difflib
        sm = difflib.SequenceMatcher(a=a, b=b, autojunk=False)
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == 'equal':
                continue
            if tag == 'delete':
                issues.append(f"slide {i}: MISSING text block #{i1+1}: '{a[i1][:30]}'")
            elif tag == 'insert':
                issues.append(f"slide {i}: ADDED text block #{j1+1}: '{b[j1][:30]}'")
            else:
                issues.append(f"slide {i}: CHANGED block: '{' / '.join(a[i1:i2])[:30]}' "
                              f"-> '{' / '.join(b[j1:j2])[:30]}'")
    return issues


def self_check(path):
    prs = Presentation(path)
    pal, dark, light, allowed = palette()
    W, H = slide_size_cm(prs)
    issues = []
    stats = {'n_slides': len(prs.slides), 'pictures': 0, 'min_font': 999}
    for i, s in enumerate(prs.slides, 1):
        for sh in iter_shapes(s.shapes):
            try:
                l, t = emu_cm(sh.left), emu_cm(sh.top)
                w, h = emu_cm(sh.width), emu_cm(sh.height)
            except Exception:
                continue
            if sh.shape_type == 13:
                stats['pictures'] += 1
            if sh.has_text_frame and sh.text_frame.text.strip():
                if l < -0.3 or t < -0.3 or l + w > W + 0.3 or t + h > H + 0.3:
                    issues.append(('warning', i, f"text box out of bounds: '{sh.text_frame.text[:16]}'"))
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        if r.font.size:
                            stats['min_font'] = min(stats['min_font'], r.font.size.pt)
                        try:
                            c = r.font.color
                            if c and c.type is not None:
                                rgb = str(c.rgb)
                                if rgb not in allowed and rgb != 'FFFFFF':
                                    issues.append(('error', i, f"off-palette run #{rgb}"))
                        except Exception:
                            pass
            rgb_fill = None
            try:
                f = sh.fill
                if f.type is not None and 'SOLID' in str(f.type):
                    rgb_fill = str(f.fore_color.rgb)
            except Exception:
                pass
            if rgb_fill and rgb_fill not in allowed:
                issues.append(('error', i, f"off-palette fill #{rgb_fill}"))
    for i, name in check_empty_ln_solidfill(prs):
        issues.append(('error', i, f'empty ln/solidFill regression on {name}'))
    stats['issues'] = len(issues)
    return {'file': path, 'stats': stats,
            'issues': [{'sev': s, 'slide': n, 'msg': m} for s, n, m in issues]}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('target', help='deck to validate')
    ap.add_argument('--against', default=None, help='original source deck')
    ap.add_argument('--out', default=None)
    a = ap.parse_args()
    report = {'ordered_text_issues': [], 'self_check': None}
    if a.against:
        src = collect_text(Presentation(a.against))
        dst = collect_text(Presentation(a.target))
        # ignore the added check badges (they are shapes with only '✓')
        report['ordered_text_issues'] = text_diff(src, dst)
    sc = self_check(a.target)
    report['self_check'] = sc
    out = a.out or os.path.join(os.path.dirname(os.path.abspath(a.target)), 'validate-report.json')
    with open(out, 'w', encoding='utf-8') as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    ok = not report['ordered_text_issues'] and not sc['issues']
    print('INTEGRITY:', 'PASS' if not report['ordered_text_issues'] else 'FAIL')
    for m in report['ordered_text_issues'][:20]:
        print('  ', m)
    print(f"STYLE: errors={sum(1 for x in sc['issues'] if x['sev']=='error')} "
          f"warnings={sum(1 for x in sc['issues'] if x['sev']=='warning')} "
          f"min_font={sc['stats']['min_font']}pt pictures={sc['stats']['pictures']}")
    for it in sc['issues'][:20]:
        print(f"  [{it['sev']}] s{it['slide']}: {it['msg']}")
    print('OVERALL:', 'PASS' if ok else 'REVIEW NEEDED')
    print('report ->', out)


if __name__ == '__main__':
    main()
