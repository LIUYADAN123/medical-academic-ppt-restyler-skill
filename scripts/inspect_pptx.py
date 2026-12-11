# -*- coding: utf-8 -*-
"""Stage 1 — inspect_pptx: structural survey of a PPTX.

Reports per-slide shape counts, pictures, tables, charts, connectors,
unsupported objects (SmartArt/graphicFrame/OLE), slide size, and a compact
text dump. Output: JSON report (default <out-dir>/inspect.json).
"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import iter_shapes, emu_cm, slide_size_cm  # noqa: E402

from pptx import Presentation  # noqa: E402


def inspect(path):
    prs = Presentation(path)
    w, h = slide_size_cm(prs)
    report = {
        'source': path,
        'n_slides': len(prs.slides),
        'slide_width_cm': round(w, 2),
        'slide_height_cm': round(h, 2),
        'aspect_ok': abs(w / h - 16 / 9) < 0.02,
        'slides': [],
        'warnings': [],
    }
    for i, slide in enumerate(prs.slides, 1):
        shapes = list(iter_shapes(slide.shapes))
        info = {
            'n': i,
            'shapes': len(shapes),
            'texts': 0, 'pictures': 0, 'tables': 0, 'charts': 0,
            'connectors': 0, 'autos': 0, 'groups': 0, 'other': 0,
            'unsupported': [],
        }
        title = ''
        for sh in shapes:
            st = sh.shape_type
            if st == 17:
                info['texts'] += 1
            elif st == 13:
                info['pictures'] += 1
            elif st == 19:
                info['tables'] += 1
            elif st == 3:
                info['charts'] += 1
            elif st in (8, 20):
                info['connectors'] += 1
            elif st == 1:
                info['autos'] += 1
            elif st == 6:
                info['groups'] += 1
            else:
                info['other'] += 1
            if sh.has_text_frame and sh.text_frame.text.strip() and not title:
                t = sh.text_frame.text.strip().splitlines()[0]
                if len(t) <= 60:
                    title = t
            try:
                if sh.has_chart if hasattr(sh, 'has_chart') else False:
                    pass
            except Exception:
                pass
        # SmartArt / OLE / media detection via slide XML
        xml = slide._element.xml
        if 'smartArt' in xml or 'dgm' in xml:
            info['unsupported'].append('SmartArt')
        if 'oleObject' in xml:
            info['unsupported'].append('OLE')
        if '<p14:creationId' in xml and info['charts'] == 0 and 'chart' in xml:
            pass
        if 'a:videoFile' in xml or 'a:audioFile' in xml:
            info['unsupported'].append('media')
        info['title'] = title
        report['slides'].append(info)
        if info['unsupported']:
            report['warnings'].append(f"slide {i}: unsupported objects {info['unsupported']} — protect, do not rebuild")
    if not report['aspect_ok']:
        report['warnings'].append(
            f"non-16:9 page {report['slide_width_cm']}x{report['slide_height_cm']}cm — layout math must use actual size")
    # aggregate
    report['totals'] = {
        k: sum(s[k] for s in report['slides'])
        for k in ('texts', 'pictures', 'tables', 'charts', 'connectors', 'autos', 'groups')
    }
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src')
    ap.add_argument('--out', default=None, help='output JSON path')
    ap.add_argument('--quiet', action='store_true')
    a = ap.parse_args()
    rep = inspect(a.src)
    out = a.out or os.path.join(os.path.dirname(os.path.abspath(a.src)), 'inspect.json')
    os.makedirs(os.path.dirname(out) or '.', exist_ok=True)
    with open(out, 'w', encoding='utf-8') as f:
        json.dump(rep, f, ensure_ascii=False, indent=1)
    if not a.quiet:
        print(f"slides={rep['n_slides']} size={rep['slide_width_cm']}x{rep['slide_height_cm']}cm "
              f"aspect_ok={rep['aspect_ok']} totals={rep['totals']}")
        for wn in rep['warnings']:
            print('WARN:', wn)
        print('report ->', out)


if __name__ == '__main__':
    main()
