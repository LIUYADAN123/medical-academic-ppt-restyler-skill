# -*- coding: utf-8 -*-
"""Stage 1 — full-fidelity source extraction (source_manifest.json).

Extracts everything the downstream semantic planner needs:
  * deck size / slide size / count
  * every shape in z-order: text (paragraphs + runs), autoshape (fill/line),
    picture (blob sha256 + crop + rotation), native table (cell-level:
    text/fill/color/size/bold/align/merge + col widths + row heights),
    connectors (real endpoints + arrowheads), groups (mapped to absolute cm)
  * media files saved to <outdir>/media/
Read-only: never modifies the source file.
"""
import hashlib
import json
import os
import re

from pptx import Presentation
from pptx.oxml.ns import qn

from .model import EMU_PER_CM

EMU = EMU_PER_CM


def _cm(emu):
    return round(emu / EMU, 3) if emu is not None else None


def _sha(blob):
    return hashlib.sha256(blob).hexdigest()


def _color_of(el, tag):
    """Resolve an srgbClr under first occurrence of tag path (a:solidFill etc)."""
    if el is None:
        return None
    node = el.find(qn(tag))
    if node is None:
        # search one level (e.g. a:ln/a:solidFill)
        for child in el:
            sub = child.find(qn(tag))
            if sub is not None:
                node = sub
                break
    if node is None:
        return None
    srgb = node.find(qn("a:srgbClr"))
    if srgb is not None:
        return srgb.get("val").upper()
    scheme = node.find(qn("a:schemeClr"))
    if scheme is not None:
        return "scheme:" + scheme.get("val")
    return None


def _solid_fill(shape):
    try:
        fill = shape.fill
        t = str(fill.type)
        if "SOLID" in t:
            c = fill.fore_color
            if c.type is not None and "SCHEME" in str(c.type):
                return "scheme:" + str(c.theme_color)
            return str(c.rgb) if c.rgb is not None else None
        if "GRADIENT" in t:
            stops = fill.gradient_stops
            if stops:
                s0 = stops[0].color
                s1 = stops[-1].color
                g0 = str(s0.rgb) if s0.rgb is not None else None
                g1 = str(s1.rgb) if s1.rgb is not None else None
                return {"gradient": [g0, g1]}
        return None
    except Exception:
        return None


def _line_of(shape):
    try:
        ln = shape.line
        w = ln.width.pt if ln.width else None
        c = None
        try:
            if ln.color and ln.color.type is not None:
                c = str(ln.color.rgb) if ln.color.rgb else "scheme:" + str(ln.color.theme_color)
        except Exception:
            pass
        dash = None
        try:
            if ln.dash_style is not None:
                dash = str(ln.dash_style)
        except Exception:
            pass
        return {"color": c, "width_pt": w, "dash": dash}
    except Exception:
        return None


def _runs(par):
    out = []
    for r in par.runs:
        col = None
        try:
            if r.font.color and r.font.color.type is not None:
                col = str(r.font.color.rgb) if r.font.color.rgb else "scheme:" + str(r.font.color.theme_color)
        except Exception:
            pass
        out.append({
            "t": r.text,
            "size": r.font.size.pt if r.font.size else None,
            "bold": r.font.bold,
            "color": col,
            "font": r.font.name,
        })
    # also capture text in a:fld (slide numbers) — ignore; keep bare a:t of br
    return out


def _paras(tf):
    out = []
    for p in tf.paragraphs:
        runs = _runs(p)
        txt = "".join(r["t"] for r in runs)
        out.append({
            "text": txt,
            "runs": runs,
            "align": str(p.alignment) if p.alignment is not None else None,
            "level": p.level,
            "line_spacing": p.line_spacing if isinstance(p.line_spacing, float) else None,
        })
    return out


def _group_xfrm(grp_shape, tf=(0.0, 0.0, 1.0, 1.0)):
    """Compose the incoming transform with this group's mapping.

    tf = (dx_emu, dy_emu, sx, sy) maps parent-local EMU -> absolute EMU.
    Returns the tf mapping this group's child-local EMU -> absolute EMU.
    """
    xfrm = grp_shape.element.find(qn("p:grpSpPr")).find(qn("a:xfrm"))
    off = xfrm.find(qn("a:off"))
    ext = xfrm.find(qn("a:ext"))
    ch_off = xfrm.find(qn("a:chOff"))
    ch_ext = xfrm.find(qn("a:chExt"))
    gx, gy = int(off.get("x")), int(off.get("y"))
    gw, gh = int(ext.get("cx")), int(ext.get("cy"))
    cx, cy = int(ch_off.get("x")), int(ch_off.get("y"))
    cw, chh = int(ch_ext.get("cx")), int(ch_ext.get("cy"))
    s = gw / cw if cw else 1.0
    t = gh / chh if chh else 1.0
    dx, dy, Sx, Sy = tf
    return (dx + (gx - cx * s) * Sx, dy + (gy - cy * t) * Sy, Sx * s, Sy * t)


def _picture_info(shape, media_dir, idx):
    try:
        blob = shape.image.blob
    except Exception:
        try:
            blob = shape._element.blip_rId and None
        except Exception:
            blob = None
        if blob is None:
            return None
    sha = _sha(blob)
    ext = (shape.image.ext or "png").lower().replace("jpeg", "jpg")
    fname = f"img_{idx:03d}_{sha[:10]}.{ext}"
    path = os.path.join(media_dir, fname)
    if not os.path.exists(path):
        with open(path, "wb") as f:
            f.write(blob)
    src_rect = shape._element.spPr.find(qn("a:blipFill"))
    crop = {"l": 0.0, "t": 0.0, "r": 0.0, "b": 0.0}
    try:
        sr = src_rect.find(qn("a:srcRect"))
        if sr is not None:
            for k in ("l", "t", "r", "b"):
                v = sr.get(k)
                if v is not None:
                    crop[k] = int(v) / 100000.0
    except Exception:
        pass
    return {"sha256": sha, "file": os.path.abspath(path), "crop": crop,
            "orig_size": [shape.image.size[0], shape.image.size[1]] if hasattr(shape.image, "size") else None}


def _table_info(shape):
    tbl = shape.table
    rows, cols = len(tbl.rows), len(tbl.columns)
    cells = []
    spanned = set()
    for ri, row in enumerate(tbl.rows):
        row_cells = []
        for ci in range(cols):
            if (ri, ci) in spanned:
                row_cells.append(None)
                continue
            c = tbl.cell(ri, ci)
            paras = _paras(c.text_frame)
            txt = "\n".join(p["text"] for p in paras)
            fills = set()
            colors_ = set()
            sizes = set()
            bolds = set()
            aligns = set()
            for p in paras:
                for r in p["runs"]:
                    if r["color"]:
                        colors_.add(r["color"])
                    if r["size"]:
                        sizes.add(r["size"])
                    if r["bold"] is not None:
                        bolds.add(r["bold"])
                if p["align"]:
                    aligns.add(p["align"])
            try:
                fc = _solid_fill(c)
            except Exception:
                fc = None
            span = {"w": 1, "h": 1}
            el = c._tc
            gs = el.find(qn("a:tcPr"))
            if gs is not None:
                gsv = gs.get("gridSpan")
                if gsv:
                    span["w"] = int(gsv)
                if gs.get("hMerge") in ("1", "true"):
                    span["h"] = 0  # continuation cell upward
                if gs.get("vMerge") in ("1", "true"):
                    span["h"] = 0
            # mark covered cells for gridSpan
            for dj in range(1, span["w"]):
                if ci + dj < cols:
                    spanned.add((ri, ci + dj))
            row_cells.append({
                "text": txt, "paras": paras, "fill": fc,
                "colors": sorted(colors_), "sizes": sorted(sizes),
                "bold": sorted(bolds), "aligns": sorted(aligns),
                "span": span, "row": ri, "col": ci,
            })
        cells.append(row_cells)
    col_w = [_cm(c.width) for c in tbl.columns]
    row_h = [_cm(r.height) for r in tbl.rows]
    return {"rows": rows, "cols": cols, "cells": cells, "col_w": col_w, "row_h": row_h}


def _base(shape, depth=0, tf=(0.0, 0.0, 1.0, 1.0)):
    """Common geometry. tf = (dx_emu, dy_emu, sx, sy) from ancestor groups."""
    dx, dy, sx, sy = tf
    x = dx + (shape.left or 0) * sx
    y = dy + (shape.top or 0) * sy
    w = (shape.width or 0) * sx
    h = (shape.height or 0) * sy
    rot = getattr(shape, "rotation", 0) or 0
    return {
        "id": None,  # assigned by caller
        "name": shape.name,
        "depth": depth,
        "x": round(x / EMU, 3), "y": round(y / EMU, 3),
        "w": round(w / EMU, 3), "h": round(h / EMU, 3),
        "rotation": rot,
    }


def extract(src_pptx, outdir):
    os.makedirs(os.path.join(outdir, "media"), exist_ok=True)
    media_dir = os.path.join(outdir, "media")
    src_sha256 = hashlib.sha256(open(src_pptx, "rb").read()).hexdigest()
    prs = Presentation(src_pptx)
    deck = {
        "source": os.path.abspath(src_pptx),
        "source_sha256": src_sha256,
        "width_cm": round(prs.slide_width / EMU, 3),
        "height_cm": round(prs.slide_height / EMU, 3),
        "width_emu": prs.slide_width,
        "height_emu": prs.slide_height,
        "n_slides": len(prs.slides._sldIdLst),
        "slides": [],
    }
    pic_idx = 0

    def walk(shapes, slide_els, depth=0, tf=(0.0, 0.0, 1.0, 1.0)):
        nonlocal pic_idx
        for sh in shapes:
            tag = sh.element.tag
            if tag.endswith("}grpSp"):
                el = _base(sh, depth, tf)
                child_tf = _group_xfrm(sh, tf)
                el["kind"] = "group"
                kids = []
                walk(sh.shapes, kids, depth + 1, child_tf)
                el["children"] = kids
                slide_els.append(el)
                continue
            if tag.endswith("}cxnSp"):
                el = _base(sh, depth, tf)
                el["kind"] = "connector"
                cxn = sh.element.find(qn("p:spPr")).find(qn("a:ln"))
                head = tail = None
                if cxn is not None:
                    he = cxn.find(qn("a:headEnd"))
                    te = cxn.find(qn("a:tailEnd"))
                    head = he.get("type") if he is not None else None
                    tail = te.get("type") if te is not None else None
                try:
                    el["begin"] = [round(sh.begin_x / EMU, 3), round(sh.begin_y / EMU, 3)]
                    el["end"] = [round(sh.end_x / EMU, 3), round(sh.end_y / EMU, 3)]
                except Exception:
                    el["begin"] = [el["x"], el["y"]]
                    el["end"] = [round(el["x"] + el["w"], 3), round(el["y"] + el["h"], 3)]
                el["arrow"] = bool(tail and tail not in ("none",))
                el["line"] = _line_of(sh)
                slide_els.append(el)
                continue
            if tag.endswith("}graphicFrame"):
                if getattr(sh, "has_table", False):
                    el = _base(sh, depth, tf)
                    el["kind"] = "table"
                    el["table"] = _table_info(sh)
                    slide_els.append(el)
                    continue
                if getattr(sh, "has_chart", False):
                    el = _base(sh, depth, tf)
                    el["kind"] = "chart"
                    slide_els.append(el)
                    continue
                el = _base(sh, depth, tf)
                el["kind"] = "graphicframe"
                slide_els.append(el)
                continue
            if tag.endswith("}pic"):
                pic_idx += 1
                el = _base(sh, depth, tf)
                el["kind"] = "picture"
                info = _picture_info(sh, media_dir, pic_idx)
                if info:
                    el["picture"] = info
                slide_els.append(el)
                continue
            # sp: autoshape / textbox
            el = _base(sh, depth, tf)
            st = str(sh.shape_type)
            if "TEXT_BOX" in st and not _solid_fill(sh):
                el["kind"] = "text"
            else:
                el["kind"] = "autoshape"
                geom = sh.element.find(qn("p:spPr")).find(qn("a:prstGeom"))
                el["geom"] = geom.get("prst") if geom is not None else None
                if geom is not None:
                    av = geom.find(qn("a:avLst"))
                    if av is not None:
                        el["av"] = [int(gd.get("fmla").split()[-1])
                                    for gd in av.findall(qn("a:gd"))
                                    if gd.get("fmla") and "val" in gd.get("fmla")]
                el["fill"] = _solid_fill(sh)
                el["line"] = _line_of(sh)
            if sh.has_text_frame and sh.text_frame.text.strip():
                el["paras"] = _paras(sh.text_frame)
                el["text"] = sh.text_frame.text
            slide_els.append(el)

    for i, slide in enumerate(prs.slides, 1):
        els = []
        walk(slide.shapes, els)
        for n, e in enumerate(els):
            e["id"] = f"s{i}e{n}"
        deck["slides"].append({"index": i, "elements": els})

    out = os.path.join(outdir, "source_manifest.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(deck, f, ensure_ascii=False, indent=1)
    deck["media_dir"] = media_dir
    return deck


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("--outdir", required=True)
    a = ap.parse_args()
    deck = extract(a.src, a.outdir)
    print(f"EXTRACT OK: {deck['n_slides']} slides {deck['width_cm']}x{deck['height_cm']}cm -> source_manifest.json")


if __name__ == "__main__":
    main()
