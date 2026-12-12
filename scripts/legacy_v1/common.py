# -*- coding: utf-8 -*-
"""Shared helpers for medical-academic-ppt-restyler.

Ported from the verified 大创 pipeline (_scripts): restyle_pptx.py,
enhance_pptx.py, icons_pipeline.py, patch_icons.py. All XML-touching code
keeps the original safety rules (never create empty <a:ln><a:solidFill/>).
"""
import json
import math
import os
import re
import subprocess

from pptx.util import Emu, Pt, Cm
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ASSETS = os.path.join(SKILL_DIR, 'assets')
ICON_DIR = os.path.join(ASSETS, 'icons')
PROFILE_PATH = os.path.join(ASSETS, 'theme', 'style-profile.json')
ICON_MAP_PATH = os.path.join(ASSETS, 'theme', 'icon-map.json')

EDGE_CANDIDATES = [
    r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',
    r'C:\Program Files\Microsoft\Edge\Application\msedge.exe',
]

# GBK consoles crash on CJK/mojibake output — make stdout lossy-safe.
try:
    import sys as _sys
    _sys.stdout.reconfigure(encoding='utf-8', errors='backslashreplace')
    _sys.stderr.reconfigure(encoding='utf-8', errors='backslashreplace')
except Exception:
    pass


def load_profile():
    with open(PROFILE_PATH, 'r', encoding='utf-8') as f:
        return json.load(f)


def load_icon_map():
    with open(ICON_MAP_PATH, 'r', encoding='utf-8') as f:
        return json.load(f)


def palette(profile=None):
    p = profile or load_profile()
    pal = p['palette']
    dark = set(pal['dark_fills'])
    light = set(pal['light_fills'])
    allowed = set(pal['allowed'])
    return pal, dark, light, allowed


# ---------------------------------------------------------------- geometry
def iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:
            try:
                yield from iter_shapes(sh.shapes)
            except Exception:
                pass


def emu_cm(v):
    return Emu(v).cm


def cm(sh, attr):
    return Emu(getattr(sh, attr)).cm


def get_fill_rgb(sh):
    try:
        f = sh.fill
        if f.type is not None and 'SOLID' in str(f.type):
            return str(f.fore_color.rgb)
    except Exception:
        pass
    try:
        grad = sh._element.spPr.find(qn('a:gradFill'))
        if grad is not None:
            gs = grad.find(qn('a:gsLst')).find(qn('a:gs'))
            return gs.find(qn('a:srgbClr')).get('val')
    except Exception:
        pass
    return None


# ------------------------------------------------------- safe line colors
def get_ln_srgb(sh):
    """Return existing <a:ln><a:solidFill><a:srgbClr> value only.

    Never touch line color via sh.line.color — python-pptx creates an empty
    solidFill node that WPS renders as a black outline (regression #1).
    """
    try:
        spPr = sh._element.spPr
    except Exception:
        return None
    ln = spPr.find(qn('a:ln'))
    if ln is None:
        return None
    fill = ln.find(qn('a:solidFill'))
    if fill is None:
        return None
    clr = fill.find(qn('a:srgbClr'))
    return clr.get('val') if clr is not None else None


def set_ln_srgb(sh, val):
    ln = sh._element.spPr.find(qn('a:ln'))
    if ln is None:
        return
    fill = ln.find(qn('a:solidFill'))
    if fill is None:
        return
    clr = fill.find(qn('a:srgbClr'))
    if clr is not None:
        clr.set('val', val)


def check_empty_ln_solidfill(prs):
    """Regression check: any <a:ln><a:solidFill> with no color child."""
    bad = []
    for i, s in enumerate(prs.slides, 1):
        for sh in iter_shapes(s.shapes):
            try:
                spPr = sh._element.spPr
            except Exception:
                continue
            ln = spPr.find(qn('a:ln'))
            if ln is None:
                continue
            sf = ln.find(qn('a:solidFill'))
            if sf is not None and sf.find(qn('a:srgbClr')) is None \
                    and sf.find(qn('a:schemeClr')) is None:
                bad.append((i, sh.name))
    return bad


# ------------------------------------------------------------- text rects
def est_text_rect(sh):
    """Estimate real ink rect (t0,b0,l0,r0) in cm, anchor/align aware."""
    try:
        w, h = cm(sh, 'width'), cm(sh, 'height')
        l, t = cm(sh, 'left'), cm(sh, 'top')
    except Exception:
        return None
    if not sh.has_text_frame:
        return None
    bodyPr = sh.text_frame._txBody.find(qn('a:bodyPr'))
    anchor = bodyPr.get('anchor') if bodyPr is not None else None
    align = None
    for para in sh.text_frame.paragraphs:
        align = para.alignment
        break
    total_h, max_w = 0.0, 0.0
    for para in sh.text_frame.paragraphs:
        text = ''.join(r.text for r in para.runs)
        sz = max((r.font.size.pt for r in para.runs if r.font.size), default=14.0)
        char_w = sz * 0.0353 * 0.95
        line_h = sz * 0.0353 * 1.3
        per_line = max(1, int(w / char_w))
        nlines = max(1, math.ceil(len(text) / per_line)) if text else 1
        total_h += nlines * line_h
        max_w = max(max_w, min(len(text), per_line) * char_w)
    t0 = t
    if anchor == 'ctr':
        t0 = t + (h - total_h) / 2
    elif anchor == 'b':
        t0 = t + (h - total_h)
    l0 = l
    if align is not None and 'CENTER' in str(align):
        l0 = l + (w - max_w) / 2
    return (t0, t0 + total_h, l0, l0 + max_w)


def est_text_w(sh):
    r = est_text_rect(sh)
    return (r[3] - r[2]) if r else 0.0


# ---------------------------------------------------------------- effects
def add_shadow(sh, alpha_pct, dist_emu=36000, blur_emu=90000, color='0A3468'):
    """Inject soft outer shadow; skip if effectLst already present."""
    from lxml import etree
    try:
        spPr = sh._element.spPr
    except Exception:
        return
    if spPr.find(qn('a:effectLst')) is not None:
        return
    xml = (
        '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<a:outerShdw blurRad="{blur_emu}" dist="{dist_emu}" dir="5400000" rotWithShape="0">'
        f'<a:srgbClr val="{color}"><a:alpha val="{int(alpha_pct*1000)}"/></a:srgbClr>'
        '</a:outerShdw></a:effectLst>'
    )
    el = etree.fromstring(xml)
    ln = spPr.find(qn('a:ln'))
    if ln is not None:
        ln.addnext(el)
    else:
        spPr.append(el)


def add_pic_shadow(pic, alpha=32, dist=28000, blur=50000):
    add_shadow(pic, alpha, dist_emu=dist, blur_emu=blur)


def to_round(sh, adj):
    try:
        spPr = sh._element.spPr
        geom = spPr.find(qn('a:prstGeom'))
        if geom is None:
            return
        prst = geom.get('prst')
        if prst not in ('rect', 'roundRect'):
            return
        geom.set('prst', 'roundRect')
        av = geom.find(qn('a:avLst'))
        if av is None:
            av = etree_Subelement(geom, qn('a:avLst'))
        for gd in list(av.findall(qn('a:gd'))):
            av.remove(gd)
        etree_Subelement(av, qn('a:gd'), name='adj', fmla=f'val {adj}')
    except Exception:
        pass


def etree_Subelement(parent, tag, **attrs):
    from lxml import etree
    return etree.SubElement(parent, tag, **attrs)


def to_ellipse(sh):
    try:
        spPr = sh._element.spPr
        geom = spPr.find(qn('a:prstGeom'))
        if geom is not None and geom.get('prst') == 'rect':
            geom.set('prst', 'ellipse')
            av = geom.find(qn('a:avLst'))
            if av is not None:
                for gd in list(av.findall(qn('a:gd'))):
                    av.remove(gd)
    except Exception:
        pass


def make_gradient(sh, base, dark):
    try:
        f = sh.fill
        f.gradient()
        stops = f.gradient_stops
        stops[0].color.rgb = RGBColor.from_string(base)
        stops[0].position = 0.0
        stops[1].color.rgb = RGBColor.from_string(dark)
        stops[1].position = 1.0
        try:
            f.gradient_angle = 90.0
        except Exception:
            pass
    except Exception:
        pass


NUM_RE = re.compile(r'\d[\d.,%\s]*%|\d+\.\d+|\d{2,}')


# ------------------------------------------------------------ icon render
def _edge():
    for e in EDGE_CANDIDATES:
        if os.path.exists(e):
            return e
    return None


def _fetch_svg(name, extra=''):
    import urllib.request
    import urllib.parse
    url = f'https://api.iconify.design/lucide/{urllib.parse.quote(name)}.svg?height=512{extra}'
    req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
    data = urllib.request.urlopen(req, timeout=20).read()
    if b'<svg' not in data:
        return None
    s = data.decode('utf-8')
    return s[s.index('>') + 1: s.rindex('</svg>')]


def _render_svg(svg_str, out):
    edge = _edge()
    if not edge:
        return None
    svg_path = out.replace('.png', '.svg')
    with open(svg_path, 'w', encoding='utf-8') as f:
        f.write(svg_str)
    subprocess.run([edge, '--headless', '--disable-gpu',
                    '--default-background-color=00000000',
                    f'--screenshot={out}', '--window-size=512,512',
                    'file:///' + svg_path.replace('\\', '/')],
                   capture_output=True, timeout=60)
    if os.path.exists(out) and os.path.getsize(out) > 500:
        return out
    return None


def get_icon_png(name, color='FFFFFF', icon_dir=None):
    """Bold white glyph PNG (for capsules) from cache; render only on miss."""
    icon_dir = icon_dir or ICON_DIR
    out = os.path.join(icon_dir, f'{name}-{color}-bold.png')
    if os.path.exists(out) and os.path.getsize(out) > 500:
        return out
    try:
        inner = _fetch_svg(name, f'&color=%23{color}&stroke-width=2.6')
        if not inner:
            return None
        svg = f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">{inner}</svg>'
        return _render_svg(svg, out)
    except Exception:
        return None


def get_icon_badge(name, base, profile=None, icon_dir=None):
    """Soft-3D clay badge: vertical gradient + highlight + inner shade + rim."""
    icon_dir = icon_dir or ICON_DIR
    p = profile or load_profile()
    scheme = p['icons']['badge_scheme']
    light, rim = scheme.get(base, ('5B93D6', '124AA8'))
    out = os.path.join(icon_dir, f'badge-{name}-{base}.png')
    if os.path.exists(out) and os.path.getsize(out) > 500:
        return out
    try:
        inner = _fetch_svg(name, '&stroke-width=2.6')
        if not inner:
            return None
        svg = (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">'
            '<defs>'
            f'<linearGradient id="bg" x1="0" y1="0" x2="0" y2="1">'
            f'<stop offset="0" stop-color="#{light}"/><stop offset="1" stop-color="#{base}"/>'
            '</linearGradient>'
            '<radialGradient id="hi" cx="0.32" cy="0.22" r="0.85">'
            '<stop offset="0" stop-color="#FFFFFF" stop-opacity="0.5"/>'
            '<stop offset="0.55" stop-color="#FFFFFF" stop-opacity="0"/>'
            '</radialGradient>'
            f'<radialGradient id="sh" cx="0.5" cy="1.08" r="0.8">'
            f'<stop offset="0" stop-color="#{rim}" stop-opacity="0.55"/>'
            f'<stop offset="0.75" stop-color="#{rim}" stop-opacity="0"/>'
            '</radialGradient>'
            '</defs>'
            '<circle cx="50" cy="50" r="47" fill="url(#bg)"/>'
            '<circle cx="50" cy="50" r="47" fill="url(#sh)"/>'
            '<circle cx="50" cy="50" r="47" fill="url(#hi)"/>'
            f'<circle cx="50" cy="50" r="46.4" fill="none" stroke="#{rim}" '
            'stroke-opacity="0.45" stroke-width="1.4"/>'
            '<g transform="translate(22.6,22.6) scale(2.28)" stroke="#FFFFFF" '
            'stroke-width="2.6" fill="none" stroke-linecap="round" '
            'stroke-linejoin="round">' + inner + '</g>'
            '</svg>'
        )
        return _render_svg(svg, out)
    except Exception:
        return None


def build_icon_hashmap(icon_dir=None):
    """SHA-256 of cached PNGs -> (name, color, kind). kind: badge|cap|glyph."""
    import hashlib
    icon_dir = icon_dir or ICON_DIR
    hm = {}
    if not os.path.isdir(icon_dir):
        return hm
    for f in os.listdir(icon_dir):
        if not f.endswith('.png'):
            continue
        path = os.path.join(icon_dir, f)
        h = hashlib.sha256(open(path, 'rb').read()).hexdigest()
        m = re.match(r'badge-(.+)-([0-9A-F]{6})\.png$', f)
        if m:
            hm[h] = (m.group(1), m.group(2), 'badge')
            continue
        m = re.match(r'(.+)-FFFFFF-bold\.png$', f)
        if m:
            hm[h] = (m.group(1), 'FFFFFF', 'cap')
            continue
        m = re.match(r'(.+)-([0-9A-F]{6})\.png$', f)
        if m:
            hm[h] = (m.group(1), m.group(2), 'glyph')
    return hm


def pick_icon(text, icon_map=None):
    """Top-down regex match of label text against semantic map."""
    m = icon_map or load_icon_map()
    for pat, name in m['rules']:
        if pat == 'fallback':
            continue
        try:
            if re.search(pat, text):
                return name
        except Exception:
            continue
    return m['rules'][-1][1]


def collect_text(prs):
    """Ordered per-slide text sequences (shape order preserved).

    Returns list[list[str]] — one string per non-empty text block.
    Used by validate_pptx for order-aware integrity comparison.
    """
    out = []
    for s in prs.slides:
        seq = []
        for sh in iter_shapes(s.shapes):
            if not sh.has_text_frame:
                continue
            t = sh.text_frame.text.strip()
            if not t or t == chr(0x2713):
                continue
            seq.append(t)
        out.append(seq)
    return out


def slide_size_cm(prs):
    return emu_cm(prs.slide_width), emu_cm(prs.slide_height)
