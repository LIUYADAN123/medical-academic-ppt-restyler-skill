# -*- coding: utf-8 -*-
"""Design primitives, page chrome, colour remapping, composition helpers.

All builders emit ONLY the primitive kinds below, positioned in centimetres.
Both render_html.py and render_pptx.py consume exactly these primitives, so
the HTML preview and the native PPTX output cannot diverge.

Primitives:
  text    {x,y,w,h, paras:[{t,size,color,bold,align,indent}], valign, spacing}
  card    {x,y,w,h, fill,line,radius,shadow,line_w}
  capsule {x,y,w,h, fill,text,size,color}
  badge   {x,y,d, fill,text,size,color}          circle w/ number or glyph
  shape   {x,y,w,h, geom, fill,line,rotation}    raw preset shape (no text)
  rule    {x,y,w,h, color}
  picture {x,y,w,h, file,crop,rotation}
  arrow   {x1,y1,x2,y2, color,width_pt,head,dash, elbow}
  table   {x,y,w,h, rows,cols,cells,col_w,row_h,header_rows,dense}
"""
import colorsys
import math
import re

from .model import CM_PER_PT, clamp

# --------------------------------------------------------------------------
# primitive constructors
# --------------------------------------------------------------------------


def P(kind, **kw):
    kw["kind"] = kind
    return kw


def text(x, y, w, h, paras, align="l", valign="t", size=14, color="263443",
         bold=True, spacing=1.25):
    norm = []
    for p in paras:
        if isinstance(p, str):
            norm.append({"t": p, "size": size, "color": color, "bold": bold,
                         "align": p_align(p, align), "indent": 0})
        else:
            q = dict(p)
            q.setdefault("size", size)
            q.setdefault("color", color)
            q.setdefault("bold", bold)
            q.setdefault("align", q.get("align", align))
            q.setdefault("indent", q.get("indent", 0))
            norm.append(q)
    return P("text", x=x, y=y, w=w, h=h, paras=norm, valign=valign, spacing=spacing)


def p_align(s, default):
    s = (s or default or "").lower()
    if s.startswith("c") or "center" in s:
        return "c"
    if s.startswith("r") or "right" in s:
        return "r"
    if s.startswith("j"):
        return "j"
    return "l"


def card(x, y, w, h, fill="F4FAFD", line="B8D7E8", radius=0.38, shadow=True,
         line_w=1.0):
    return P("card", x=x, y=y, w=w, h=h, fill=fill, line=line, radius=radius,
             shadow=shadow, line_w=line_w)


def capsule(x, y, w, h, fill="1663B4", t="", size=13.5, color="FFFFFF"):
    return P("capsule", x=x, y=y, w=w, h=h, fill=fill, text=t, size=size,
             color=color)


def badge(x, y, d, fill="1663B4", t="1", size=15, color="FFFFFF"):
    return P("badge", x=x, y=y, d=d, fill=fill, text=t, size=size, color=color)


def shape(x, y, w, h, geom="rect", fill="F4FAFD", line=None, rotation=0,
          line_w=1.0):
    return P("shape", x=x, y=y, w=w, h=h, geom=geom, fill=fill, line=line,
             rotation=rotation, line_w=line_w)


def arrow(x1, y1, x2, y2, color="1663B4", width_pt=2.2, head=True, dash=None,
          elbow=False):
    return P("arrow", x1=x1, y1=y1, x2=x2, y2=y2, color=color,
             width_pt=width_pt, head=head, dash=dash, elbow=elbow)


def picture(x, y, w, h, file, crop=None, rotation=0):
    return P("picture", x=x, y=y, w=w, h=h, file=file, crop=crop or {},
             rotation=rotation or 0)


def table(x, y, w, h, tbl, header_rows=1, dense=False):
    return P("table", x=x, y=y, w=w, h=h, rows=tbl["rows"], cols=tbl["cols"],
             cells=tbl["cells"], col_w=tbl["col_w"], row_h=tbl["row_h"],
             header_rows=header_rows, dense=dense)


# --------------------------------------------------------------------------
# colour remapping — force every source colour into the red/blue palette
# --------------------------------------------------------------------------

_LIGHTS = ["F4FAFD", "EAF6FC", "E2E8EE", "EEF4F8", "D4E6F0", "B8D7E8"]
_BLUES = ["1663B4", "124AA8", "0A3468"]
_REDS = ["C92535", "6B2630"]
_SOFT = {"light": "EAF6FC", "mid": "5B93D6", "dark": "0A3468"}


def remap(color):
    """Map an arbitrary source colour to the Golden Sample palette.

    Returns uppercase hex without '#'. Unrecognised scheme: returns None.
    """
    if not color:
        return None
    c = str(color).strip().upper().lstrip("#")
    if c.startswith("SCHEME:"):
        c = c.split(":", 1)[1]
    if len(c) != 6:
        return None
    try:
        r, g, b = int(c[0:2], 16) / 255, int(c[2:4], 16) / 255, int(c[4:6], 16) / 255
    except ValueError:
        return None
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    hue = h * 360
    if s < 0.14:  # neutral
        if l > 0.82:
            return "FFFFFF"
        if l > 0.6:
            return "EEF4F8"
        if l > 0.35:
            return "B9BEC5"
        return "263443"
    if 330 <= hue or hue <= 20:  # red family
        if l < 0.28:
            return "6B2630"
        if l > 0.75:
            return "FBE9EA"
        return "C92535"
    # everything else (blue/purple/green/teal/yellow) -> blue family
    if l > 0.72:
        return "D4E6F0" if s > 0.3 else "EEF4F8"
    if l > 0.5:
        return "5B93D6" if s > 0.45 else "B8D7E8"
    if l > 0.3:
        return "1663B4"
    return "0A3468"


def remap_fill(fill):
    if fill is None:
        return None
    if isinstance(fill, dict):  # gradient
        g = fill.get("gradient") or [None, None]
        return {"gradient": [remap(g[0]) or "1663B4", remap(g[1]) or "124AA8"]}
    return remap(fill)


# --------------------------------------------------------------------------
# text fitting
# --------------------------------------------------------------------------

def fit_size(st, txt, w_cm, h_cm, start_pt, min_pt, line_h=1.32):
    size = start_pt
    while size > min_pt:
        cw = size * CM_PER_PT
        cpl = max(1, int(w_cm / cw))
        lines = 0
        for seg in txt.split("\n"):
            lines += max(1, math.ceil(len(seg) / cpl))
        if lines * size * CM_PER_PT * line_h <= h_cm + 1e-6:
            return size
        size -= 0.5
    return min_pt


def lines_needed(txt, w_cm, size_pt, line_h=1.32):
    cw = size_pt * CM_PER_PT
    cpl = max(1, int(w_cm / cw))
    return sum(max(1, math.ceil(len(seg) / cpl)) for seg in txt.split("\n"))


# --------------------------------------------------------------------------
# geometry helpers
# --------------------------------------------------------------------------

def area(e):
    return max(0.0, e["w"]) * max(0.0, e["h"])


def center(e):
    return (e["x"] + e["w"] / 2, e["y"] + e["h"] / 2)


def overlap(a, b):
    ox = max(0.0, min(a["x"] + a["w"], b["x"] + b["w"]) - max(a["x"], b["x"]))
    oy = max(0.0, min(a["y"] + a["h"], b["y"] + b["h"]) - max(a["y"], b["y"]))
    return ox * oy


def contains(outer, inner, frac=0.65):
    if area(outer) <= 1e-9:
        return False
    return overlap(outer, inner) >= frac * max(area(inner), 1e-9)


def bbox(els):
    x0 = min(e["x"] for e in els)
    y0 = min(e["y"] for e in els)
    x1 = max(e["x"] + e["w"] for e in els)
    y1 = max(e["y"] + e["h"] for e in els)
    return {"x": x0, "y": y0, "w": x1 - x0, "h": y1 - y0}


def dist(p, q):
    return math.hypot(p[0] - q[0], p[1] - q[1])


NUM_RE = re.compile(r"^\s*(\d+(\.\d+)*|[①②③④⑤⑥⑦⑧⑨⑩]|H\d|[A-D])[:：、.．\s]")


def is_numbered(t):
    return bool(NUM_RE.match(t or ""))


def body_lines(e):
    return [s.strip() for s in (e.get("text") or "").split("\n") if s.strip()]


def first_line(e):
    bl = body_lines(e)
    return bl[0] if bl else ""


# --------------------------------------------------------------------------
# page chrome — Golden Sample header / footer / conclusion bar
# --------------------------------------------------------------------------

def chrome(ctx, st, take=True):
    W, H = ctx["page_w"], ctx["page_h"]
    m = 0.039 * W
    ky = H / 19.05  # vertical scale vs Golden Sample
    els = []
    els.append(text(m, 0.024 * H, W - 2 * m - 4.8, 1.42 * ky + 0.28,
                    [{"t": ctx["title"], "size": 28, "color": st.red}],
                    valign="t"))
    rule_y = 2.31 * ky
    red_w = (W - 2 * m) * 0.64
    els.append(P("rule", x=m, y=rule_y, w=red_w, h=0.11, color=st.red))
    els.append(P("rule", x=m + red_w + 0.12, y=rule_y,
                 w=W - 2 * m - red_w - 0.12, h=0.11, color=st.rule_gray))
    if ctx.get("section"):
        els.append(text(m, rule_y + 0.10, 16.0, 0.72,
                        [{"t": ctx["section"], "size": 12, "color": st.deep}]))
    if ctx.get("page_no"):
        els.append(text(W - m - 3.2, H - 0.78, 3.2, 0.62,
                        [{"t": ctx["page_no"], "size": 9.9, "color": st.muted}],
                        align="r"))
    if take and ctx.get("takeaway"):
        bh = 0.94
        by = H - 0.62 - bh
        els.append(P("capsule", x=0.047 * W, y=by, w=W - 0.094 * W, h=bh,
                     fill=st.blue, text="", size=st.takeaway_pt, color="FFFFFF"))
        els.append(badge(0.047 * W + 0.35, by + (bh - 0.52) / 2, 0.52,
                         fill=st.white, t="✓", size=12, color=st.blue))
        els.append(text(0.047 * W + 1.1, by + 0.06, W - 0.094 * W - 1.4, bh - 0.12,
                        [{"t": ctx["takeaway"], "size": st.takeaway_pt,
                          "color": st.white}], valign="c"))
    return els


def content_zone(ctx, take=True):
    W, H = ctx["page_w"], ctx["page_h"]
    top = 3.3 * (H / 19.05)
    bottom = H - 1.15 - (1.15 if take else 0.35)
    return (0.039 * W, top, W - 0.039 * W, bottom)


# --------------------------------------------------------------------------
# composition: note strip, container normalisation, bullet rows
# --------------------------------------------------------------------------

def note_strip(st, x, y, w, txt, size=13, h=None):
    """Wide light-blue info strip with a blue left accent bar."""
    hh = h or max(0.95, lines_needed(txt, w - 1.3, size) * size * CM_PER_PT * 1.35 + 0.42)
    els = [card(x, y, w, hh, fill="EAF6FC", line=st.soft_stroke, radius=0.3,
                shadow=False),
           P("rule", x=x + 0.14, y=y + 0.16, w=0.09, h=hh - 0.32, color=st.blue),
           text(x + 0.45, y + 0.14, w - 0.7, hh - 0.28,
                [{"t": txt, "size": size, "color": st.ink}], valign="c")]
    return els, hh


def bullet_rows(st, x, y, w, items, row_h, size=13.5, numbered=False,
                color_cycle=None, dot_color=None):
    """items: list of strings (may contain \n). Renders dot/number + text rows."""
    els = []
    for i, it in enumerate(items):
        ry = y + i * row_h
        dot_c = dot_color or st.blue
        if numbered:
            n = re.match(r"^\s*((?:\d+(?:\.\d+)*)|[①②③④⑤⑥⑦⑧⑨⑩]|H\d)", it)
            label = n.group(1) if n else str(i + 1)
            els.append(badge(x, ry + 0.06, 0.62,
                             fill=(color_cycle or [st.blue, st.deep, st.navy])[i % 3],
                             t=label, size=12.5))
            tx = x + 0.82
        else:
            els.append(badge(x + 0.05, ry + 0.2, 0.26, fill=dot_c, t="", size=8))
            tx = x + 0.5
        clean = NUM_RE.sub("", it, count=1) if numbered else it
        els.append(text(tx, ry, w - (tx - x),
                        row_h - 0.08, [{"t": clean, "size": size,
                                        "color": st.ink}], valign="c"))
    return els


def container(st, x, y, w, h, header, items, header_fill=None, header_size=15,
              body_size=13.5, fill="F4FAFD", numbered=False, item_gap=0.32,
              min_body=None):
    """Semantic card: card bg + capsule header + evenly-spaced body rows."""
    els = [card(x, y, w, h, fill=fill, line=st.soft_stroke)]
    pad = 0.35
    cy = y + pad
    if header:
        hw = min(w - 2 * pad, max(3.0, 0.52 * len(header) + 2.4))
        els.append(capsule(x + pad, cy, hw, 0.88,
                           fill=header_fill or st.blue, t=header,
                           size=header_size - 1))
        cy += 0.88 + 0.30
    body_h = y + h - pad - cy
    n = max(1, len(items))
    row_h = min((body_h - item_gap * (n - 1)) / n, 2.6) if items else body_h
    total = row_h * n + item_gap * (n - 1)
    ry = cy + max(0.0, (body_h - total) / 2)
    sz = body_size
    if items:
        longest = max(items, key=len)
        sz = fit_size(st, NUM_RE.sub("", longest, count=1) if numbered else longest,
                      w - 2 * pad - 0.8, row_h, body_size,
                      min_body or st.body_min_pt)
    els += bullet_rows(st, x + pad, ry, w - 2 * pad, items, row_h + item_gap,
                       size=sz, numbered=numbered,
                       color_cycle=[st.blue, st.red, st.navy])
    return els
