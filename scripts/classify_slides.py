# -*- coding: utf-8 -*-
"""Stage 3 — classify_slides: rule-based page-type detection.

Annotates manifest.json in place (slide.type). Types drive layout choice in
the HTML preview and icon density decisions — NOT a full redesign.
"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

TITLE_RULES = [
    (r'目录|CONTENTS|agenda', 'toc'),
    (r'参考文献|references', 'references'),
    (r'致谢|谢谢|thank', 'thanks'),
    (r'研究背景|临床背景|背景与意义', 'background'),
    (r'研究现状|国内外|文献回顾', 'current-status'),
    (r'科学问题|科学假设|拟解决', 'scientific-question'),
    (r'研究目标|总体目标|具体目标', 'objectives'),
    (r'研究内容', 'research-content'),
    (r'研究设计|总体设计|技术路线', 'design-roadmap'),
    (r'研究对象|分组|样本', 'subjects'),
    (r'指标体系|数据窗口|变量', 'variables'),
    (r'统计|样本量|分析原则', 'statistics'),
    (r'进度|时间安排|甘特', 'schedule'),
    (r'预期成果|成果与评价', 'expected-results'),
    (r'风险分析|替代方案', 'risk'),
    (r'伦理|数据安全|知识产权', 'ethics'),
    (r'经费|预算', 'budget'),
    (r'创新点|可行性与分工|总结|边界', 'innovation-summary'),
]


def classify(man):
    for s in man['slides']:
        texts = [e.get('text', '') for e in s['elements'] if e.get('kind') == 'text']
        joined = ' '.join(texts)
        n_text = len([t for t in texts if t.strip()])
        s['tables'] = sum(1 for e in s['elements'] if e.get('kind') == 'table')
        s['pictures'] = sum(1 for e in s['elements'] if e.get('kind') == 'picture')
        title = s.get('title') or ''
        if s['n'] == 1 and n_text <= 8 and not s['tables']:
            s['type'] = 'cover'
        elif any('目录' in t for t in texts) and n_text <= 15:
            s['type'] = 'toc'
        elif n_text <= 3 and not s['tables']:
            s['type'] = 'divider'
        else:
            ttype = None
            for pat, tt in TITLE_RULES:
                try:
                    import re
                    if re.search(pat, title) or re.search(pat, joined[:200]):
                        ttype = tt
                        break
                except Exception:
                    continue
            if s['tables'] >= 1 and s['tables'] * 2 > n_text:
                ttype = ttype or 'table'
            s['type'] = ttype or 'content'
    return man


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('manifest')
    a = ap.parse_args()
    with open(a.manifest, 'r', encoding='utf-8') as f:
        man = json.load(f)
    classify(man)
    with open(a.manifest, 'w', encoding='utf-8') as f:
        json.dump(man, f, ensure_ascii=False)
    import collections
    c = collections.Counter(s['type'] for s in man['slides'])
    print('types:', dict(c))


if __name__ == '__main__':
    main()
