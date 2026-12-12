# -*- coding: utf-8 -*-
"""Stage 5 — render slide_model.json -> native, fully editable PPTX.

Every primitive becomes a real PowerPoint object:
  text -> editable text box (runs with explicit size/bold/colour/微软雅黑)
  card/capsule -> rounded-rectangle autoshape (fill/line/gradient)
  badge -> oval autoshape with text
  shape -> preset-geometry autoshape (ellipse, diamond, roundRect, ...)
  rule -> thin rectangle
  arrow -> straight connector with triangle arrowhead
  picture -> native picture object (crop preserved)
  table -> native table (cell fill / colour / size / merges preserved)
No slide is ever rasterised.
"""
import json
import os

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Cm, Pt, Emu

from .layouts import remap

EMU_PER_CM = 360000
FONT = "微软雅黑"


def _rgb(hexstr, default="263443"):
    h = remap(hexstr) if hexstr else None
    if not h:
        h = default
    return RGBColor.from_string(h)


def _set_font(run, size=None, bold=True, color=None, font=FONT):
    f = run.font
    f.name = font
    if size:
        f.size = Pt(size)
    f.bold = bool(bold)
    if color:
        f.color.rgb = _rgb(color)
    # east-asian font
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", font)


_ALIGN = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT,
          "j": PP_ALIGN.JUSTIFY}


def _fill_of(shape_obj, fill):
    if fill is None:
        shape_obj.fill.background()
        return
    if isinstance(fill, dict):
        g = fill.get("gradient") or [None, None]
        c0 = remap(g[0]) or "1663B4"
        c1 = remap(g[1]) or "124AA8"
        shape_obj.fill.gradient()
        stops = shape_obj.fill.gradient_stops
        try:
            stops[0].color.rgb = RGBColor.from_string(c0)
            stops[0].position = 0.0
            stops[1].color.rgb = RGBColor.from_string(c1)
            stops[1].position = 1.0
        except Exception:
            shape_obj.fill.solid()
            shape_obj.fill.fore_color.rgb = _rgb(c0)
    else:
        shape_obj.fill.solid()
        shape_obj.fill.fore_color.rgb = _rgb(fill)


def _line_of(shape_obj, line, line_w=None):
    if not line:
        shape_obj.line.fill.background()
        return
    shape_obj.line.color.rgb = _rgb(line)
    shape_obj.line.width = Pt(line_w or 1.0)


def _shadow(shape_obj, on):
    # python-pptx has no shadow API; leave default (no explicit shadow = none)
    return


def add_text(slide, e):
    tb = slide.shapes.add_textbox(Cm(e["x"]), Cm(e["y"]), Cm(e["w"]), Cm(e["h"]))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    valign = e.get("valign", "t")
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "c": MSO_ANCHOR.MIDDLE,
                          "b": MSO_ANCHOR.BOTTOM}.get(valign, MSO_ANCHOR.TOP)
    spacing = e.get("spacing", 1.25)
    first = True
    for p in e["paras"]:
        para = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        para.alignment = _ALIGN.get(p.get("align", "l"), PP_ALIGN.LEFT)
        para.line_spacing = spacing
        t = p.get("t", "")
        if not t:
            continue
        run = para.add_run()
        run.text = t
        _set_font(run, p.get("size") or 14, p.get("bold", True), p.get("color"))
    return tb


def add_card(slide, e):
    sp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(e["x"]),
                                Cm(e["y"]), Cm(e["w"]), Cm(e["h"]))
    try:
        adj = min(0.5, max(0.03, e.get("radius", 0.38) / min(e["w"], e["h"])))
        sp.adjustments[0] = adj
    except Exception:
        pass
    _fill_of(sp, e.get("fill") or "F4FAFD")
    _line_of(sp, e.get("line"), e.get("line_w", 1.0))
    sp.shadow.inherit = False
    return sp


def add_capsule(slide, e):
    sp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(e["x"]),
                                Cm(e["y"]), Cm(e["w"]), Cm(e["h"]))
    try:
        sp.adjustments[0] = 0.5
    except Exception:
        pass
    _fill_of(sp, e.get("fill") or "1663B4")
    sp.line.fill.background()
    sp.shadow.inherit = False
    t = e.get("text") or ""
    tf = sp.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Cm(0.25)
    tf.margin_top = tf.margin_bottom = Cm(0.05)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    if t:
        run = p0.add_run()
        run.text = t
        _set_font(run, e.get("size") or 13.5, True, e.get("color") or "FFFFFF")
    return sp


def add_badge(slide, e):
    d = e.get("d", 1.0)
    sp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Cm(e["x"]), Cm(e["y"]),
                                Cm(d), Cm(d))
    _fill_of(sp, e.get("fill") or "1663B4")
    sp.line.fill.background()
    sp.shadow.inherit = False
    t = e.get("text") or ""
    tf = sp.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    if t:
        run = p0.add_run()
        run.text = t
        _set_font(run, e.get("size") or 15, True, e.get("color") or "FFFFFF")
    return sp


_GEOM_MAP = {
    "rect": MSO_SHAPE.RECTANGLE, "roundRect": MSO_SHAPE.ROUNDED_RECTANGLE,
    "ellipse": MSO_SHAPE.OVAL, "diamond": MSO_SHAPE.DIAMOND,
    "triangle": MSO_SHAPE.ISOSCELES_TRIANGLE, "hexagon": MSO_SHAPE.HEXAGON,
    "pentagon": MSO_SHAPE.PENTAGON, "arc": MSO_SHAPE.ARC,
    "rightArrow": MSO_SHAPE.RIGHT_ARROW, "downArrow": MSO_SHAPE.DOWN_ARROW,
    "chevron": MSO_SHAPE.CHEVRON, "pie": MSO_SHAPE.PIE,
    "donut": MSO_SHAPE.DONUT, "line": MSO_SHAPE.RECTANGLE,
    "star5": MSO_SHAPE.STAR_5_POINT, "star4": MSO_SHAPE.STAR_4_POINT,
    "star6": MSO_SHAPE.STAR_6_POINT, "star8": MSO_SHAPE.STAR_8_POINT,
    "blockArc": MSO_SHAPE.BLOCK_ARC, "moon": MSO_SHAPE.MOON,
    "plaque": MSO_SHAPE.PLAQUE, "round1Rect": MSO_SHAPE.ROUND_1_RECTANGLE,
}


def add_shape(slide, e):
    geom = _GEOM_MAP.get(e.get("geom") or "rect", MSO_SHAPE.RECTANGLE)
    sp = slide.shapes.add_shape(geom, Cm(e["x"]), Cm(e["y"]), Cm(e["w"]),
                                Cm(e["h"]))
    _fill_of(sp, e.get("fill"))
    _line_of(sp, e.get("line"), e.get("line_w", 1.0))
    sp.shadow.inherit = False
    av = e.get("av") or []
    if av:
        try:
            for i, v in enumerate(av[:len(sp.adjustments)]):
                sp.adjustments[i] = v / 100000.0
        except Exception:
            pass
    if e.get("rotation"):
        sp.rotation = e["rotation"]
    return sp


def add_rule(slide, e):
    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(e["x"]), Cm(e["y"]),
                                Cm(e["w"]), Cm(max(e["h"], 0.02)))
    _fill_of(sp, e.get("color") or "C92535")
    sp.line.fill.background()
    sp.shadow.inherit = False
    return sp


def add_arrow(slide, e):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Cm(e["x1"]),
                                      Cm(e["y1"]), Cm(e["x2"]), Cm(e["y2"]))
    conn.line.color.rgb = _rgb(e.get("color") or "1663B4")
    conn.line.width = Pt(e.get("width_pt") or 2.2)
    conn.shadow.inherit = False
    if e.get("head", True):
        ln = conn.line._get_or_add_ln()
        tail = ln.find(qn("a:tailEnd"))
        if tail is None:
            tail = ln.makeelement(qn("a:tailEnd"), {})
            ln.append(tail)
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
    if e.get("dash"):
        ln = conn.line._get_or_add_ln()
        d = ln.find(qn("a:prstDash"))
        if d is None:
            d = ln.makeelement(qn("a:prstDash"), {})
            ln.append(d)
        d.set("val", "dash")
    return conn


def add_picture(slide, e):
    f = e.get("file")
    if not f or not os.path.exists(f):
        return None
    pic = slide.shapes.add_picture(f, Cm(e["x"]), Cm(e["y"]), Cm(e["w"]),
                                   Cm(e["h"]))
    crop = e.get("crop") or {}
    try:
        if crop.get("l"):
            pic.crop_left = crop["l"]
        if crop.get("t"):
            pic.crop_top = crop["t"]
        if crop.get("r"):
            pic.crop_right = crop["r"]
        if crop.get("b"):
            pic.crop_bottom = crop["b"]
    except Exception:
        pass
    if e.get("rotation"):
        pic.rotation = e["rotation"]
    return pic


def add_table(slide, e):
    rows, cols = e["rows"], e["cols"]
    gf = slide.shapes.add_table(rows, cols, Cm(e["x"]), Cm(e["y"]),
                                Cm(e["w"]), Cm(e["h"]))
    tbl = gf.table
    # disable banded first-row styling from default theme
    try:
        tbl.first_row = False
        tbl.horz_banding = False
    except Exception:
        pass
    col_w = e.get("col_w") or [e["w"] / cols] * cols
    for ci, cw in enumerate(col_w[:cols]):
        try:
            tbl.columns[ci].width = Cm(cw)
        except Exception:
            pass
    row_h = e.get("row_h") or [e["h"] / rows] * rows
    for ri, rh in enumerate(row_h[:rows]):
        try:
            tbl.rows[ri].height = Cm(rh)
        except Exception:
            pass
    cells = e.get("cells") or []
    header_rows = e.get("header_rows", 1)
    for ri in range(rows):
        for ci in range(cols):
            try:
                c = tbl.cell(ri, ci)
            except Exception:
                continue
            src = cells[ri][ci] if ri < len(cells) and ci < len(cells[ri]) else None
            style = (src or {}).get("style") or {}
            fill = style.get("fill") or "FFFFFF"
            c.fill.solid()
            c.fill.fore_color.rgb = _rgb(fill)
            c.margin_left = c.margin_right = Cm(0.18)
            c.margin_top = c.margin_bottom = Cm(0.08)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = c.text_frame
            tf.word_wrap = True
            text_txt = (src or {}).get("text") or ""
            lines = text_txt.split("\n") if text_txt else [""]
            first = True
            for ln_txt in lines:
                para = tf.paragraphs[0] if first else tf.add_paragraph()
                first = False
                para.alignment = _ALIGN.get(style.get("align", "c"), PP_ALIGN.CENTER)
                if ln_txt:
                    run = para.add_run()
                    run.text = ln_txt
                    _set_font(run, style.get("size") or 12, True,
                              style.get("color") or "263443")
    # merges
    for ri in range(rows):
        for ci in range(cols):
            src = cells[ri][ci] if ri < len(cells) and ci < len(cells[ri]) else None
            if src is None:
                continue
            span = src.get("span") or {"w": 1, "h": 1}
            if span["w"] > 1 or span.get("h", 1) > 1:
                try:
                    r2 = min(rows - 1, ri + max(1, span.get("h", 1)) - 1)
                    c2 = min(cols - 1, ci + span["w"] - 1)
                    tbl.cell(ri, ci).merge(tbl.cell(r2, c2))
                except Exception:
                    pass
    return gf


def render(model, out_path):
    deck = model["deck"]
    prs = Presentation()
    if deck.get("width_emu"):
        prs.slide_width = Emu(int(deck["width_emu"]))
        prs.slide_height = Emu(int(deck["height_emu"]))
    else:
        prs.slide_width = Emu(int(deck["width_cm"] * EMU_PER_CM))
        prs.slide_height = Emu(int(deck["height_cm"] * EMU_PER_CM))
    blank = prs.slide_layouts[6]
    n = 0
    for s in model["slides"]:
        slide = prs.slides.add_slide(blank)
        for e in s["elements"]:
            k = e["kind"]
            try:
                if k == "text":
                    add_text(slide, e)
                elif k == "card":
                    add_card(slide, e)
                elif k == "capsule":
                    add_capsule(slide, e)
                elif k == "badge":
                    add_badge(slide, e)
                elif k == "shape":
                    add_shape(slide, e)
                elif k == "rule":
                    add_rule(slide, e)
                elif k == "arrow":
                    add_arrow(slide, e)
                elif k == "picture":
                    add_picture(slide, e)
                elif k == "table":
                    add_table(slide, e)
                n += 1
            except Exception as ex:
                print(f"  WARN slide {s['index']} {k}: {ex}")
    prs.save(out_path)
    return n


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("model")
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    with open(a.model, encoding="utf-8") as f:
        model = json.load(f)
    n = render(model, a.out)
    print(f"PPTX OK: {n} native objects -> {a.out}")


if __name__ == "__main__":
    main()
