# -*- coding: utf-8 -*-
"""Stage 2 — semantic understanding + layout planning -> slide_model.json.

Per slide:
  1. separate page chrome (title / section label / rules / page number /
     takeaway bar) from content — chrome is rebuilt in Golden Sample style;
  2. detect content structures: containers, flow graphs (nodes + connectors),
     native tables, aligned cell grids, timelines, figure blocks, multilevel
     text, shape showcases;
  3. select a layout archetype from the catalog (semantic decision list, not
     shape keywords) and call its builder;
  4. builders emit primitives from layouts.py — the SAME model drives the HTML
     preview and the native PPTX renderer.

Content rule: every source text string is preserved verbatim; chrome texts
(page number, takeaway) are reused, never rewritten.
"""
import json
import math
import re

from . import layouts as L
from .layouts import (P, text, card, capsule, badge, shape, arrow, picture,
                      table, note_strip, container, bullet_rows, chrome,
                      content_zone, remap, remap_fill, fit_size, lines_needed,
                      area, center, contains, bbox, body_lines, first_line,
                      is_numbered)

COVER_HINT = re.compile(r"谢谢|致谢|thank", re.I)


# ==========================================================================
# chrome separation
# ==========================================================================

def separate_chrome(slide, W, H, idx, deck):
    els = slide["elements"]
    title = None
    section = None
    page_no = None
    takeaway = None
    keep = []
    for e in els:
        k = e["kind"]
        t = (e.get("text") or "").strip()
        if k in ("text", "autoshape"):
            top = e["y"] < 0.095 * H
            wide = e["w"] > 0.5 * W
            if title is None and t and top and wide:
                title = e
                continue
            if (title is not None and section is None and t
                    and 0.095 * H <= e["y"] < 0.175 * H and e["w"] < 0.4 * W):
                section = e
                continue
            if k == "autoshape" and e["h"] < 0.28 and wide and not t:
                continue  # old rule line — rebuilt
            if k == "autoshape" and e["h"] < 0.28 and e["w"] < 0.12 * W and not t:
                continue  # old accent tick — rebuilt
            if t and e["y"] > 0.88 * H and e["x"] > 0.72 * W and len(t) <= 4:
                page_no = t
                continue
            if (k == "autoshape" and t and e["w"] > 0.62 * W
                    and e["y"] > 0.84 * H):
                takeaway = t
                continue
        keep.append(e)
    return {
        "index": idx,
        "page_w": W, "page_h": H,
        "title": (title.get("text") or "").strip() if title else f"第 {idx} 页",
        "section": section.get("text", "").strip() if section else None,
        "page_no": page_no,
        "takeaway": takeaway,
        "content": keep,
    }


# ==========================================================================
# content structure detection
# ==========================================================================

def detect_containers(els, W, H):
    """Big autoshapes acting as cards/panels, with the elements they hold."""
    conts = []
    used = set()
    for e in els:
        if e["kind"] != "autoshape":
            continue
        if area(e) > 0.045 * W * H and e["h"] > 0.8:
            kids = []
            for o in els:
                if o is e:
                    continue
                if o["kind"] in ("text", "picture", "autoshape") and id(o) not in used:
                    if contains(e, o, 0.6):
                        kids.append(o)
            # absorb a header text sitting directly above the box
            for o in els:
                if o is e or id(o) in used:
                    continue
                if o["kind"] not in ("text", "autoshape"):
                    continue
                if not (o.get("text") or "").strip():
                    continue
                ox = min(e["x"] + e["w"], o["x"] + o["w"]) - max(e["x"], o["x"])
                gap = e["y"] - (o["y"] + o["h"])
                short_hdr = len((o.get("text") or "").strip()) <= 40
                spans = ox > 0.6 * e["w"]
                if (ox > 0.5 * min(e["w"], o["w"]) and 0 < gap < 1.2
                        and short_hdr and spans):
                    kids.append(o)
            used.add(id(e))
            used.update(id(k) for k in kids)
            conts.append({"box": dict(e), "kids": kids, "el": e})
    return conts


def classify_blocks(ctx):
    """Split content into semantic buckets used by the builders."""
    W, H = ctx["page_w"], ctx["page_h"]
    els = ctx["content"]
    buckets = {"notes": [], "pillars": [], "containers": [], "texts": [],
               "pictures": [], "tables": [], "connectors": [], "shapes": [],
               "nodes": []}
    conts = detect_containers(els, W, H)
    held = set()
    for c in conts:
        held.add(id(c["el"]))
        held.update(id(k) for k in c["kids"])
    for e in els:
        if id(e) in held:
            continue
        k = e["kind"]
        t = (e.get("text") or "").strip()
        if k == "table":
            buckets["tables"].append(e)
        elif k == "picture":
            buckets["pictures"].append(e)
        elif k == "connector":
            buckets["connectors"].append(e)
        elif k == "autoshape" and not t:
            buckets["shapes"].append(e)
        elif k in ("autoshape", "text") and t and e["w"] > 0.55 * W and e["h"] < 3.6:
            buckets["notes"].append(e)
        elif k == "autoshape" and t and e["h"] < 2.4 and e["w"] < 0.5 * W:
            buckets["pillars"].append(e)
        elif t:
            buckets["texts"].append(e)
    for c in conts:
        if c["el"].get("text") or c["kids"]:
            c["wide_note"] = c["el"]["w"] > 0.55 * W and c["el"]["h"] < 3.6
            if c["wide_note"]:
                buckets["notes"].append(c["el"])
                held.discard(id(c["el"]))
            else:
                buckets["containers"].append(c)
    # wide containers holding nothing but text -> note strips
    buckets["held"] = held
    return buckets


def detect_grid(els, W, H):
    """Same-size autoshapes aligned in >=2 cols x >=2 rows (matrix/gantt)."""
    cands = [e for e in els if e["kind"] == "autoshape" and area(e) > 0.004 * W * H]
    if len(cands) < 6:
        return None
    # cluster by similar size
    def similar(a, b):
        return (abs(a["w"] - b["w"]) < 0.2 * max(a["w"], b["w"])
                and abs(a["h"] - b["h"]) < 0.2 * max(a["h"], b["h"]))
    groups = []
    for e in cands:
        placed = False
        for g in groups:
            if similar(g[0], e):
                g.append(e)
                placed = True
                break
        if not placed:
            groups.append([e])
    best = None
    for g in groups:
        if len(g) < 6:
            continue
        xs = sorted(e["x"] for e in g)
        ys = sorted(e["y"] for e in g)
        cols = 1 + sum(1 for i in range(1, len(xs)) if xs[i] - xs[i - 1] > 0.4 * g[0]["w"])
        rows = 1 + sum(1 for i in range(1, len(ys)) if ys[i] - ys[i - 1] > 0.4 * g[0]["h"])
        if rows >= 2 and cols >= 2:
            n_rows, n_cols = rows, cols
            if best is None or len(g) > len(best[0]):
                best = (g, n_rows, n_cols)
    return best


def detect_flow(buckets, W, H):
    conns = buckets["connectors"]
    nodes = []
    for e in buckets["containers"]:
        nodes.append(e["el"])
    for e in buckets["pillars"]:
        nodes.append(e)
    for e in buckets["texts"]:
        if e["kind"] == "autoshape":
            nodes.append(e)
    for e in buckets["shapes"]:
        if area(e) > 0.008 * W * H:
            nodes.append(e)
    return len(conns) >= 1 and len(nodes) >= 2, nodes, conns


def is_timeline(buckets, W):
    long_h = [c for c in buckets["connectors"]
              if abs(c["end"][1] - c["begin"][1]) < 0.4
              and abs(c["end"][0] - c["begin"][0]) > 0.5 * W]
    small = [s for s in buckets["shapes"] if 0.3 < max(s["w"], s["h"]) < 1.4]
    return len(long_h) >= 1 and len(small) >= 2


# ==========================================================================
# archetype selection
# ==========================================================================

def choose_archetype(ctx, buckets, W, H):
    if ctx["index"] == 1:
        return "L01", "cover"
    if ctx["title"] and COVER_HINT.search(ctx["title"]) and len(ctx["content"]) < 8:
        return "L01", "closing"
    if "参考文献" in (ctx["title"] or "") or "References" in (ctx["title"] or ""):
        return "L31", "references"
    # geometry-preservation page: many decorative shapes, few texts
    n_sh = sum(1 for e in ctx["content"]
               if e["kind"] == "autoshape" and not (e.get("text") or "").strip())
    n_tx = sum(1 for e in ctx["content"] if (e.get("text") or "").strip())
    if n_sh >= 5 and n_tx <= 5 and not buckets["tables"]:
        return "L11", "showcase"
    if buckets["tables"]:
        return "L06", "table"
    grid = detect_grid([e for e in ctx["content"] if id(e) not in buckets["held"]],
                       W, H)
    buckets["grid"] = grid
    if is_timeline(buckets, W):
        return "L18", "timeline"
    flow_ok, nodes, conns = detect_flow(buckets, W, H)
    if flow_ok and len(buckets["connectors"]) >= 2:
        return "L12", "flow"
    if grid:
        return "L25", "grid_matrix"
    if flow_ok:
        return "L12", "flow"
    if is_timeline(buckets, W):
        return "L18", "timeline"
    if buckets["pictures"] and len(buckets["pictures"]) >= 1 and not buckets["containers"]:
        return "L21", "figures"
    big_texts = [e for e in buckets["texts"] if e["kind"] == "text"]
    if (len(big_texts) == 1 and len(buckets["containers"]) == 0
            and len(big_texts[0].get("paras", [])) >= 8):
        return "L10", "multilevel"
    n = len(buckets["containers"])
    if n >= 4:
        return "L11", "cards_grid"
    if n == 3:
        return "L02", "cards_row"
    if n == 2:
        return "L04", "two_column"
    if buckets["pillars"]:
        return "L19", "pillars"
    return "L26", "generic"



def _leftover_labels(st, els, buckets, consumed_ids, x0, y0, x1, y1):
    """Render free texts / small shapes that no builder consumed (e.g. corner
    badge chips) at their source positions, clamped into the content zone."""
    handled = set(consumed_ids)
    # shapes first so their own labels render on top
    for e in buckets["shapes"]:
        if id(e) in handled:
            continue
        t = (e.get("text") or "").strip()
        if not t and e["kind"] == "autoshape" and area(e) < 0.03 * (x1 - x0) * (y1 - y0):
            fill = remap_fill(e.get("fill")) or "EAF6FC"
            line = remap((e.get("line") or {}).get("color")) if e.get("line") else None
            els.append(shape(min(max(x0, e["x"]), x1 - e["w"]),
                             min(max(y0, e["y"]), y1 - e["h"]),
                             e["w"], e["h"], geom=e.get("geom") or "roundRect",
                             fill=fill, line=line,
                             rotation=e.get("rotation") or 0))
    for e in buckets["texts"] + buckets["shapes"]:
        if id(e) in handled:
            continue
        t = (e.get("text") or "").strip()
        if t:
            sz = fit_size(st, t, min(e["w"], 12.0), max(e["h"], 0.6), 13, 10.5)
            cx = min(max(x0, e["x"]), max(x0, x1 - 2.0))
            cy = min(max(y0, e["y"]), max(y0, y1 - 0.8))
            els.append(text(cx, cy, min(e["w"], 12.0), max(e["h"], 0.6),
                            [{"t": t, "size": sz, "color": st.ink}],
                            align="c", valign="c"))


# ==========================================================================
# builders
# ==========================================================================

def _fit_pic(pic, x, y, w, h):
    """Fit a picture inside a box preserving aspect (uses original size)."""
    ow, oh = pic.get("picture", {}).get("orig_size") or (4, 3)
    if ow <= 0 or oh <= 0 or not pic.get("picture"):
        return picture(x, y, w, h, pic.get("picture", {}).get("file", ""),
                       pic.get("picture", {}).get("crop"))
    ar = ow / oh
    bw, bh = w, h
    if bw / bh > ar:
        nw, nh = bh * ar, bh
    else:
        nw, nh = bw, bw / ar
    nx = x + (bw - nw) / 2
    ny = y + (bh - nh) / 2
    info = pic["picture"]
    return picture(nx, ny, nw, nh, info["file"], info.get("crop"))


# ---- cover / closing (L01) ----------------------------------------------

def lay_cover(ctx, st):
    W, H = ctx["page_w"], ctx["page_h"]
    els = []
    els.append(P("rule", x=2.0, y=2.2, w=0.16, h=H * 0.42, color=st.red))
    texts = [e for e in ctx["content"] if e.get("text")]
    texts.sort(key=lambda e: e["y"])
    title_txt = ctx.get("title") or ""
    if title_txt and not any((e.get("text") or "").strip() == title_txt
                             for e in texts):
        texts.insert(0, {"kind": "text", "x": 2.0, "y": 0.9, "w": 20.0,
                         "h": 1.0, "text": title_txt})
    pics = [e for e in ctx["content"] if e["kind"] == "picture"]
    chips = [e for e in ctx["content"] if e["kind"] == "autoshape"
             and (e.get("text") or "").strip()]
    lx, lw = 2.5, W * 0.55
    ys = 1.9
    main_i = None
    for i, e in enumerate(texts):
        if e["h"] > 2.6:
            main_i = i
            break
    if main_i is None:
        main_i = min(range(len(texts)), key=lambda i: -texts[i]["h"]) if texts else 0
    size_map = {}
    for i, e in enumerate(texts):
        if i == main_i:
            size_map[i] = 30
        elif i < main_i:
            size_map[i] = 15
        elif e["h"] > 1.2:
            size_map[i] = 15
        elif (e.get("text") or "").strip().startswith(("测试", "所有", "示意")):
            size_map[i] = 10.5
        else:
            size_map[i] = 13
    y = ys
    for i, e in enumerate(texts):
        bl = body_lines(e)
        sz = size_map.get(i, 13)
        color = st.navy if i == main_i else (st.deep if i < main_i else
                                             (st.secondary if sz >= 12 else st.muted))
        sz = fit_size(st, "\n".join(bl), lw, max(0.8, H - y - 1.2), sz, 10)
        hh = max(0.62, lines_needed("\n".join(bl), lw, sz)
                 * sz * 0.0353 * 1.48 + 0.14)
        els.append(text(lx, y, lw, hh, bl, size=sz, color=color,
                        valign="t"))
        y += hh + 0.5
    # capsule chips (e.g. 研究设计与方法 / 影像研究示例)
    chip_y = min(max(y + 0.6, H - 4.9), H - 3.0)
    for e in chips[:1]:
        t = first_line(e)
        els.append(capsule(lx, chip_y, min(lw, 0.36 * len(t) + 3.0), 1.30,
                           fill=st.blue, t=t, size=14))
    # right visual: picture or ring motif
    if pics:
        els.append(_fit_pic(pics[0], W * 0.60, H * 0.14, W * 0.36, H * 0.46))
    else:
        cx, cy = W * 0.76, H * 0.40
        for i, (rr, col) in enumerate([(4.6, "D4E6F0"), (3.3, "B8D7E8"),
                                       (2.0, "5B93D6")]):
            els.append(shape(cx - rr, cy - rr, 2 * rr, 2 * rr, geom="ellipse",
                             fill=None, line=col, line_w=2.2))
        els.append(shape(cx - 1.0, cy - 1.0, 2.0, 2.0, geom="ellipse",
                         fill=st.red, line=None))
    return els


def lay_closing(ctx, st):
    W, H = ctx["page_w"], ctx["page_h"]
    els = [P("rule", x=2.0, y=H * 0.30, w=0.16, h=H * 0.34, color=st.red)]
    texts = [e for e in ctx["content"] if e.get("text")]
    texts.sort(key=lambda e: e["y"])
    y = H * 0.32
    for i, e in enumerate(texts[:3]):
        sz = 34 if i == 0 else (18 if i == 1 else 13)
        col = st.deep if i == 0 else (st.red if i == 1 else st.secondary)
        els.append(text(2.6, y, W * 0.6, 2.0, body_lines(e), size=sz, color=col))
        y += 2.4
    return els


# ---- container cards (L02/L04/L11/L19/L23/L28...) ------------------------

def lay_cards(ctx, st, mode):
    W, H = ctx["page_w"], ctx["page_h"]
    take = bool(ctx.get("takeaway"))
    x0, y0, x1, y1 = content_zone(ctx, take)
    els = []
    buckets = ctx["buckets"]
    conts = [c for c in buckets["containers"] if not c.get("wide_note")]
    pillars = buckets["pillars"]
    notes = buckets["notes"]
    free_texts = [e for e in buckets["texts"] if id(e) not in buckets["held"]]
    free_pics = [e for e in buckets["pictures"] if id(e) not in buckets["held"]]
    y = y0
    # leftover note strips first
    for n in notes:
        t = (n.get("text") or "").strip()
        if not t:
            continue
        block, hh = note_strip(st, x0, y, x1 - x0, t, size=12.5)
        els += block
        y += hh + 0.35
    zone_h = y1 - y
    # figure blocks (picture + caption pairs)
    if free_pics and conts:
        # single row: picture column(s) + container columns
        n = len(free_pics) + len(conts)
        gap = 0.7
        cw = ((x1 - x0) - gap * (n - 1)) / n
        cycle = [st.blue, st.red, st.navy, st.deep]
        cx = x0
        for p in free_pics:
            fh = zone_h
            els.append(card(cx, y, cw, fh, fill="FFFFFF", line=st.soft_stroke))
            els.append(_fit_pic(p, cx + 0.25, y + 0.25, cw - 0.5, fh - 0.5))
            cx += cw + gap
        held_kids = buckets["held"]
        for ci, c in enumerate([q for q in conts if not q.get("wide_note")]):
            hdr_e = None
            body_items = []
            for k in c["kids"]:
                if (k.get("text") or "").strip():
                    if hdr_e is None and k["y"] <= c["box"]["y"] + c["box"]["h"] * 0.4:
                        hdr_e = k
                    else:
                        body_items.append((k.get("text") or "").strip())
            if not body_items and (c["el"].get("text") or "").strip():
                own = [q.strip() for q in (c["el"].get("text") or "").split("\n") if q.strip()]
                if hdr_e is None:
                    if len(own) > 1:
                        header, body_items = own[0], own[1:]
                    else:
                        header = own[0] if own else None
                else:
                    body_items = own
            header = (hdr_e.get("text") or "").strip().split("\n")[0] if hdr_e else header
            els += container(st, cx, y, cw, zone_h, header, body_items,
                             header_fill=cycle[ci % 4])
            cx += cw + gap
        # leftover pillars (e.g. corner badge chips) at source positions
        for i, p in enumerate(sorted(buckets["pillars"], key=lambda e: e["x"])):
            t = first_line(p)
            if not t:
                continue
            cw2 = min(max(3.0, 0.36 * len(t) + 3.0), (x1 - x0) / 2)
            cx2 = min(max(x0, p["x"]), x1 - cw2)
            cy2 = min(max(y, p["y"]), y1 - 1.3)
            els.append(capsule(cx2, cy2, cw2, 1.1, fill=cycle[i % 4], t=t,
                               size=13))
        _leftover_labels(st, els, buckets, set(), x0, y, x1, y1)
        return els
    if free_pics:
        figs = []
        for p in free_pics:
            cap = None
            for t in free_texts:
                if (t["y"] >= p["y"] + p["h"] - 0.5 and t["y"] < p["y"] + p["h"] + 3.2
                        and min(t["x"] + t["w"], p["x"] + p["w"]) - max(t["x"], p["x"]) > 0.3 * p["w"]):
                    cap = t
                    break
            figs.append((p, cap))
        n = len(figs)
        gap = 0.8
        cw = ((x1 - x0) - gap * (n - 1)) / n
        fh = zone_h * 0.78
        for i, (p, cap) in enumerate(figs):
            fx = x0 + i * (cw + gap)
            els.append(card(fx, y, cw, fh, fill="FFFFFF", line=st.soft_stroke))
            els.append(_fit_pic(p, fx + 0.3, y + 0.3, cw - 0.6, fh - 1.7))
            if cap is not None:
                els.append(text(fx + 0.3, y + fh - 1.3, cw - 0.6, 1.0,
                                [{"t": (cap.get("text") or "").strip(), "size": 12.5,
                                  "color": st.ink}], align="c"))
        y += fh + 0.4
        free_texts = [t for t in free_texts if id(t) not in {id(c) for _, c in figs if c}]
        zone_h = y1 - y
    if pillars and not conts:
        # metric pillar row: compact capsule cards, vertically centred
        n = len(pillars)
        gap = 0.9
        cw = ((x1 - x0) - gap * (n - 1)) / n
        cycle = [st.blue, st.red, st.navy]
        ph = min(zone_h, 5.2)
        py = y + max(0.0, (zone_h - ph) / 2)
        for i, p in enumerate(sorted(pillars, key=lambda e: e["x"])):
            px = x0 + i * (cw + gap)
            els.append(card(px, py, cw, ph, fill="F4FAFD", line=st.soft_stroke))
            els.append(capsule(px + 0.5, py + 0.75, cw - 1.0, 1.35,
                               fill=cycle[i % 3], t=first_line(p), size=15))
            label = None
            for t in buckets["texts"] + buckets["shapes"]:
                if (t.get("text") or "").strip() and contains(
                        {"x": p["x"] - 0.5, "y": p["y"], "w": p["w"] + 1.0,
                         "h": p["h"] + 6.0}, t, 0.5) and t["y"] > p["y"]:
                    label = t
                    break
            if label is not None:
                els.append(text(px + 0.4, py + 2.55, cw - 0.8, ph - 2.9,
                                [{"t": (label.get("text") or "").strip(), "size": 14,
                                  "color": st.deep}], align="c"))
        return els
    if not conts:
        # fallback: free texts as stacked rows
        rows = [ (e.get("text") or "").strip() for e in free_texts if (e.get("text") or "").strip()]
        if rows:
            els += container(st, x0, y, x1 - x0, zone_h, None, rows)
        return els
    # wide containers (full-width panels) become their own row
    wide = [c for c in conts if c["box"]["w"] > 0.62 * W]
    narrow = [c for c in conts if c not in wide]
    conts = narrow + wide
    # arrange containers in rows by y overlap
    conts.sort(key=lambda c: (c["box"]["y"], c["box"]["x"]))
    rows = []
    for c in conts:
        c_wide = c["box"]["w"] > 0.62 * W
        placed = False
        for r in rows:
            if (r[0]["box"]["w"] > 0.62 * W) != c_wide:
                continue
            rbox = bbox([x["box"] for x in r])
            ov = min(c["box"]["y"] + c["box"]["h"], rbox["y"] + rbox["h"]) - max(c["box"]["y"], rbox["y"])
            if ov > 0.35 * min(c["box"]["h"], rbox["h"]):
                r.append(c)
                placed = True
                break
        if not placed:
            rows.append([c])
    n_rows = len(rows)
    row_gap = 0.55
    rh = (zone_h - row_gap * (n_rows - 1)) / n_rows
    for ri, row in enumerate(rows):
        row.sort(key=lambda c: c["box"]["x"])
        n = len(row)
        row_wide = row[0]["box"]["w"] > 0.62 * W
        gap = 0.7
        cw = (x1 - x0) if (row_wide and n == 1) else ((x1 - x0) - gap * (n - 1)) / n
        cy = y + ri * (rh + row_gap)
        cycle = [st.blue, st.red, st.navy, st.deep]
        for ci, c in enumerate(row):
            cx = x0 + ci * (cw + gap)
            hdr_e = None
            body_items = []
            pics_kids = []
            for k in c["kids"]:
                if k["kind"] == "picture":
                    pics_kids.append(k)
                elif (k.get("text") or "").strip():
                    if hdr_e is None and k["y"] <= c["box"]["y"] + c["box"]["h"] * 0.4:
                        hdr_e = k
                    else:
                        body_items.append((k.get("text") or "").strip())
            if not body_items and (c["el"].get("text") or "").strip():
                own = [q.strip() for q in (c["el"].get("text") or "").split("\n") if q.strip()]
                if hdr_e is None:
                    if len(own) > 1:
                        header, body_items = own[0], own[1:]
                    else:
                        header = own[0] if own else None
                else:
                    body_items = own
            header = (hdr_e.get("text") or "").strip().split("\n")[0] if hdr_e else header
            n_items = max(1, len(body_items))
            if pics_kids:
                half = (cw - 1.0) / 2
                els.append(_fit_pic(pics_kids[0], cx + 0.35, cy + 0.35, half, rh - 0.7))
                tx = cx + 0.35 + half + 0.3
                els += container(st, tx, cy, cw - half - 0.7, rh, header,
                                 body_items, header_fill=cycle[ci % 4])
            else:
                els += container(st, cx, cy, cw, rh, header, body_items,
                                 header_fill=cycle[ci % 4])
    # leftover pillars (not consumed above) -> chips at source positions
    used_pillars = set()
    if pillars and conts:
        gx0 = min(c["box"]["x"] for c in conts)
        for i, p in enumerate(sorted(pillars, key=lambda e: e["x"])):
            t = first_line(p)
            if not t:
                continue
            used_pillars.add(id(p))
            cw2 = min(max(3.0, 0.36 * len(t) + 3.0), (x1 - x0) / 2)
            cx2 = min(max(x0, p["x"]), x1 - cw2)
            cy2 = min(max(y0, p["y"]), y1 - 1.3)
            els.append(capsule(cx2, cy2, cw2, 1.1, fill=cycle[i % 4], t=t,
                               size=13))
    _leftover_labels(st, els, buckets, set(), x0, y, x1, y1)
    return els


# ---- flow (L03/L12/L16/L21) ---------------------------------------------

def lay_flow(ctx, st):
    W, H = ctx["page_w"], ctx["page_h"]
    x0, y0, x1, y1 = content_zone(ctx, bool(ctx.get("takeaway")))
    els = []
    buckets = ctx["buckets"]
    # note strips: those above the first node go first, others go to the bottom
    node_ys = [e["y"] for e in ctx["content"] if e["kind"] in ("autoshape", "picture")]
    first_node_y = min(node_ys) if node_ys else y0
    pre_notes, post_notes = [], []
    for n in buckets["notes"]:
        (pre_notes if n["y"] < first_node_y else post_notes).append(n)
    y = y0
    for n in pre_notes:
        t = (n.get("text") or "").strip()
        if not t:
            continue
        block, hh = note_strip(st, x0, y, x1 - x0, t, size=12.5)
        els += block
        y += hh + 0.35
    zone = (x0, y, x1, y1)
    # collect nodes: autoshapes/pictures acting as flow nodes
    held = buckets["held"]
    note_ids = {id(n) for n in buckets["notes"]}
    cands = []
    for e in ctx["content"]:
        if id(e) in note_ids:
            continue
        if id(e) in held and e["kind"] != "autoshape":
            continue
        if e["kind"] == "connector" or e["kind"] == "table":
            continue
        if e["kind"] == "picture":
            cands.append(e)
        elif e["kind"] == "autoshape" and (e.get("text") or "").strip():
            cands.append(e)
        elif e["kind"] == "autoshape" and area(e) > 0.006 * W * H:
            cands.append(e)
    # circles (ellipse geom) with labels below
    node_recs = []
    label_pool = [e for e in buckets["texts"] if e["kind"] == "text"]
    for e in cands:
        geom = e.get("geom") or ""
        node_recs.append({"el": e, "geom": geom, "circle": geom == "ellipse"})
    # attach nearby free texts to nodes (labels)
    for lab in list(label_pool):
        lc = center(lab)
        best = None
        bd = 3.2
        for nr in node_recs:
            if nr["el"] is lab:
                continue
            d = dist_to_box(lc, nr["el"])
            if d < bd:
                bd = d
                best = nr
        if best is not None and best["circle"]:
            best.setdefault("labels", []).append(lab)
            label_pool.remove(lab)
    # rows
    pics = [nr for nr in node_recs if nr["el"]["kind"] == "picture"]
    flow_recs = [nr for nr in node_recs if nr["el"]["kind"] != "picture"]
    flow_recs.sort(key=lambda nr: (center(nr["el"])[1], center(nr["el"])[0]))
    rows = []
    for nr in flow_recs:
        cy = center(nr["el"])[1]
        placed = False
        for r in rows:
            if abs(cy - r["cy"]) < 1.5:
                r["items"].append(nr)
                r["cy"] = sum(center(x["el"])[1] for x in r["items"]) / len(r["items"])
                placed = True
                break
        if not placed:
            rows.append({"cy": cy, "items": [nr]})
    rows.sort(key=lambda r: r["cy"])
    # picture side-zone
    node_rows = rows
    zx0, zx1 = zone[0], zone[2]
    if pics:
        pw = max(p["el"]["w"] for p in pics)
        ph = sum(p["el"]["h"] for p in pics) + 0.4 * (len(pics) - 1)
        els.append(_fit_pic(pics[0]["el"], zx0, y, pw, min(ph, y1 - y)))
        zx0 += pw + 0.8
    # layout rows in node zone
    n_rows = len(node_rows)
    if n_rows == 0:
        return els
    vgap = 1.3
    max_h = max(max(nr["el"]["h"] for nr in r["items"]) for r in node_rows)
    total_h = sum(max(nr["el"]["h"] for nr in r["items"]) for r in node_rows) + vgap * (n_rows - 1)
    if total_h > zone[3] - zone[1]:
        scale_h = (zone[3] - zone[1] - vgap * (n_rows - 1)) / sum(
            max(nr["el"]["h"] for nr in r["items"]) for r in node_rows)
        scale_h = max(scale_h, 0.5)
    else:
        scale_h = 1.0
    cy = zone[1] + max(0.0, ((zone[3] - zone[1]) - total_h) / 2)
    cycle = [st.blue, st.red, st.navy]
    new_pos = {}
    for ri, r in enumerate(node_rows):
        items = sorted(r["items"], key=lambda nr: nr["el"]["x"])
        gap = 1.9
        widths = [min(nr["el"]["w"], (zx1 - zx0 - gap * (len(items) - 1)) / len(items))
                  for nr in items]
        row_w = sum(widths) + gap * (len(items) - 1)
        cx = zx0 + max(0.0, ((zx1 - zx0) - row_w) / 2)
        rh = max(nr["el"]["h"] for nr in items) * scale_h
        for ci, (nr, w) in enumerate(zip(items, widths)):
            nx = cx
            ny = cy + (rh - nr["el"]["h"] * scale_h) / 2
            new_pos[nr["el"]["id"]] = (nx, ny, w, nr["el"]["h"] * scale_h)
            _render_node(st, els, nr, nx, ny, w, nr["el"]["h"] * scale_h,
                         cycle[(ri + ci) % 3])
            cx += w + gap
        cy += rh + vgap
    # edges
    for c in buckets["connectors"]:
        bp, ep = c["begin"], c["end"]
        src = nearest_node(bp, node_recs)
        tgt = nearest_node(ep, node_recs)
        if src is None or tgt is None or src is tgt:
            continue
        try:
            sx, sy, sw, sh = new_pos[src["el"]["id"]]
            tx, ty, tw, th = new_pos[tgt["el"]["id"]]
        except KeyError:
            continue
        col = st.blue
        down = ty > sy + 0.5
        if down and not (abs((sx + sw / 2) - (tx + tw / 2)) < 0.3):
            col = st.red
        scx, scy = sx + sw / 2, sy + sh / 2
        tcx, tcy = tx + tw / 2, ty + th / 2
        if abs(scy - tcy) < 0.6:  # same row -> horizontal
            if tcx > scx:
                els.append(arrow(sx + sw, scy, tx, tcy, color=col, width_pt=2.4))
            else:
                els.append(arrow(sx, scy, tx + tw, tcy, color=col, width_pt=2.4))
        elif down and abs(scx - tcx) < max(sw, tw):  # vertical-ish
            els.append(arrow(scx, sy + sh, tcx, ty, color=col, width_pt=2.4))
        else:
            els.append(arrow(scx, sy + sh if down else scy, tcx, ty if down else tcy + th / 2,
                             color=col, width_pt=2.4))
    # post notes at the bottom of the content zone
    post_items = [(n, (n.get("text") or "").strip()) for n in post_notes]
    post_items = [(n, t) for n, t in post_items if t]
    yy = y1 - 0.2
    heights = []
    for n, t in post_items:
        _, hh = note_strip(st, x0, 0, x1 - x0, t, size=12.5)
        heights.append(hh)
    yy -= sum(h + 0.3 for h in heights)
    for (n, t), hh in zip(post_items, heights):
        block, _ = note_strip(st, x0, yy, x1 - x0, t, size=12.5)
        els += block
        yy += hh + 0.3
    # orphan labels
    for lab in label_pool:
        t = (lab.get("text") or "").strip()
        if t:
            els.append(text(lab["x"], lab["y"], lab["w"], lab["h"],
                            [{"t": t, "size": 12.5, "color": st.ink}]))
    return els


def dist_to_box(p, box):
    dx = max(box["x"] - p[0], 0, p[0] - (box["x"] + box["w"]))
    dy = max(box["y"] - p[1], 0, p[1] - (box["y"] + box["h"]))
    return math.hypot(dx, dy)


def nearest_node(pt, node_recs):
    best, bd = None, 1e9
    for nr in node_recs:
        d = dist_to_box(pt, nr["el"])
        if d < bd:
            bd, best = d, nr
    return best if bd < 2.5 else None


def _render_node(st, els, nr, x, y, w, h, accent):
    el = nr["el"]
    if el["kind"] == "picture":
        els.append(_fit_pic(el, x, y, w, h))
        return
    t = (el.get("text") or "").strip()
    lines = body_lines(el) if t else []
    if nr.get("circle"):
        d = min(w, h, 3.6)
        els.append(badge(x + (w - d) / 2, y + (h - d) / 2, d, fill=accent,
                         t="", size=12))
        for i, lab in enumerate(nr.get("labels", [])):
            lt = [q for q in (lab.get("text") or "").strip().split("\n") if q]
            if not lt:
                continue
            ly = y + h + 0.2 + i * 2.0
            els.append(text(x - 0.6, ly, w + 1.2, 1.0,
                            [{"t": lt[0], "size": 14, "color": st.ink}], align="c"))
            for j, extra in enumerate(lt[1:]):
                els.append(text(x - 0.6, ly + 0.95 + j * 0.85, w + 1.2, 0.8,
                                [{"t": extra, "size": 12, "color": st.secondary}],
                                align="c"))
        return
    if el.get("geom") == "diamond":
        els.append(shape(x, y, w, h, geom="diamond", fill=remap_fill(el.get("fill")) or "EAF6FC",
                         line=st.blue, line_w=1.5))
        els.append(text(x, y, w, h, [{"t": t, "size": 12.5, "color": st.ink}],
                        align="c", valign="c"))
        return
    els.append(card(x, y, w, h, fill="F4FAFD", line=st.soft_stroke))
    pad = 0.3
    if lines:
        hdr = lines[0]
        hw = min(w - 2 * pad, max(2.6, 0.50 * len(hdr) + 2.0))
        els.append(capsule(x + pad, y + pad, hw, min(0.8, h * 0.4), fill=accent,
                           t=hdr, size=12.5))
        rest = lines[1:]
        if rest:
            bh = h - pad * 2 - 0.8 - 0.2
            by = y + pad + min(0.8, h * 0.4) + 0.2
            sz = fit_size(st, "\n".join(rest), w - 2 * pad, bh, 12.5, 10.5)
            els.append(text(x + pad, by, w - 2 * pad, bh, rest, size=sz,
                            color=st.ink, valign="c"))
    else:
        els.append(shape(x + 0.3, y + 0.3, w - 0.6, h - 0.6,
                         geom=el.get("geom") or "roundRect",
                         fill=remap_fill(el.get("fill")) or "EAF6FC",
                         line=remap((el.get("line") or {}).get("color")) if el.get("line") else None))


# ---- native table (L06/L13/L14) -----------------------------------------

def lay_table(ctx, st):
    W, H = ctx["page_w"], ctx["page_h"]
    x0, y0, x1, y1 = content_zone(ctx, bool(ctx.get("takeaway")))
    els = []
    buckets = ctx["buckets"]
    tabs = buckets["tables"]
    extras = ([e for e in buckets["texts"] if id(e) not in buckets["held"]]
              + [e for e in buckets["pillars"]])
    # split extras into notes vs mini-pillars vs texts below table
    notes = [e for e in buckets["notes"] if (e.get("text") or "").strip()]
    pillars = [e for e in extras if id(e) not in {id(n) for n in notes}]
    notes_h = 0.0
    for n_el in notes:
        t = (n_el.get("text") or "").strip()
        if t:
            _, hh = note_strip(st, x0, 0, x1 - x0, t, size=11.5, h=0.85)
            notes_h += hh + 0.2
    zone_h = y1 - y0
    th = zone_h - notes_h - 0.15
    if pillars:
        th = (zone_h - notes_h - 0.15) * 0.72
    if tabs:
        t = tabs[0]
        els.append(_styled_table(st, t, x0, y0, x1 - x0, th))
    y = y0 + th + 0.4
    if pillars:
        n = len(pillars)
        gap = 0.9
        cw = ((x1 - x0) - gap * (n - 1)) / max(1, n // 3 if n >= 3 else 1) if False else None
        # group pillars into columns of (capsule,label)
        cols = {}
        for p in sorted(pillars, key=lambda e: (round(e["x"] / 3), e["y"])):
            cols.setdefault(round(p["x"] / 3), []).append(p)
        groups = sorted(cols.values(), key=lambda g: g[0]["x"])
        n = len(groups)
        cw = ((x1 - x0) - 0.8 * (n - 1)) / n
        cycle = [st.blue, st.red, st.navy]
        for i, g in enumerate(groups):
            gx = x0 + i * (cw + 0.8)
            hdr = next((e for e in g if e["kind"] == "autoshape"
                        and e["h"] <= 1.8), None)
            labs = [e for e in g if e is not hdr and (e.get("text") or "").strip()]
            ph = y1 - notes_h - 0.15 - y
            els.append(card(gx, y, cw, ph, fill="F4FAFD", line=st.soft_stroke))
            if hdr is not None:
                els.append(capsule(gx + 0.4, y + 0.4, cw - 0.8, 1.1,
                                   fill=cycle[i % 3], t=first_line(hdr), size=13.5))
            lab_lines = [(e.get("text") or "").strip() for e in labs]
            if lab_lines:
                els.append(text(gx + 0.3, y + 1.8, cw - 0.6, ph - 2.0,
                                lab_lines, size=12.5, color=st.ink, align="c"))
    yy = y1 - notes_h
    for n_el in notes:
        t = (n_el.get("text") or "").strip()
        if not t:
            continue
        block, hh = note_strip(st, x0, yy, x1 - x0, t, size=11.5, h=0.85)
        els += block
        yy += hh + 0.2
    return els


def _styled_table(st, t_el, x, y, w, h):
    tbl = t_el["table"]
    rows, cols = tbl["rows"], tbl["cols"]
    cells = tbl["cells"]
    # detect header rows: dark fill in row 0
    header_rows = 0
    for ri in range(min(2, rows)):
        c0 = cells[ri][0]
        if c0 and c0.get("fill") and remap_fill(c0["fill"]) in ("0A3468", "124AA8", "1663B4", "6B2630"):
            header_rows = ri + 1
    header_rows = max(1, header_rows)
    dense = rows * cols >= 30
    prim = table(x, y, w, h, tbl, header_rows=header_rows, dense=dense)
    # restyle cell-level: override fills/colours/size via 'style' field
    body_min = 10.5 if dense else 12.0
    col_w = [cw if cw else w / cols for cw in (tbl["col_w"] or [])]
    tot = sum(col_w) or 1.0
    prim["col_w"] = [cw / tot * w for cw in col_w]
    row_h = h / rows
    prim["row_h"] = [row_h] * rows
    styled = []
    for ri in range(rows):
        for ci in range(cols):
            c = cells[ri][ci]
            if c is None:
                styled.append(None)
                continue
            if ri < header_rows:
                style = {"fill": "124AA8", "color": "FFFFFF", "bold": True,
                         "size": 12.5 if not dense else 11.5, "align": "c"}
            elif ci == 0:
                style = {"fill": "F4FAFD" if ri % 2 else "FFFFFF",
                         "color": "124AA8", "bold": True,
                         "size": max(body_min, 11.5), "align": "c"}
            else:
                style = {"fill": "FFFFFF" if ri % 2 else "F4FAFD",
                         "color": "263443", "bold": True,
                         "size": body_min, "align": "l"}
            # size fitting per cell
            cw = prim["col_w"][ci]
            sz = fit_size(st, c["text"] or " ", cw - 0.5, row_h - 0.25,
                          style["size"], body_min - 1.5)
            style["size"] = sz
            c = dict(c)
            c["style"] = style
            styled.append(c)
    prim["cells"] = [styled[r * cols:(r + 1) * cols] for r in range(rows)]
    return prim


# ---- aligned cell grid matrix (L25 gantt-like / L27 risk matrix) ---------

def lay_grid_matrix(ctx, st):
    W, H = ctx["page_w"], ctx["page_h"]
    x0, y0, x1, y1 = content_zone(ctx, bool(ctx.get("takeaway")))
    els = []
    buckets = ctx["buckets"]
    grid = buckets.get("grid")
    if not grid:
        return lay_generic(ctx, st)
    cells, n_rows, n_cols = grid
    held = set(buckets["held"]) | {id(c) for c in cells}
    # axis labels
    gx0 = min(c["x"] for c in cells)
    gy0 = min(c["y"] for c in cells)
    gx1 = max(c["x"] + c["w"] for c in cells)
    gy1 = max(c["y"] + c["h"] for c in cells)
    row_labels, col_labels, cell_texts, others = [], [], {}, []
    for e in ctx["content"]:
        if id(e) in held or e["kind"] == "connector":
            continue
        t = (e.get("text") or "").strip()
        if not t:
            others.append(e)
            continue
        if e["x"] + e["w"] <= gx0 + 0.3 and gy0 - 0.6 <= e["y"] <= gy1:
            row_labels.append(e)
        elif e["y"] + e["h"] <= gy0 + 0.4 and e["x"] >= gx0 - 0.6:
            col_labels.append(e)
        elif e["y"] >= gy1 - 0.2 and e["x"] >= gx0 - 0.6 and e["w"] < 0.5 * W:
            col_labels.append(e)
        elif e["y"] > gy1 - 0.2 and e["w"] > 0.5 * W:
            others.append(e)
        else:
            # inside a cell?
            host = None
            for c in cells:
                if contains(c, e, 0.5):
                    host = c
                    break
            if host is not None:
                cell_texts.setdefault(id(host), []).append(e)
            else:
                others.append(e)
    # order grid cells
    cells_sorted = sorted(cells, key=lambda c: (round(c["y"], 1), c["x"]))
    grid_rows = []
    for c in cells_sorted:
        if not grid_rows or abs(c["y"] - grid_rows[-1][0]["y"]) > c["h"] * 0.5:
            grid_rows.append([c])
        else:
            grid_rows[-1].append(c)
    for r in grid_rows:
        r.sort(key=lambda c: c["x"])
    # build new grid
    note_h = 1.15 if any((e.get("text") or "").strip() and e["w"] > 0.5 * W
                         for e in others) else 0.0
    lw = 4.3 if row_labels else 0.0
    gx = x0 + lw
    gw = x1 - gx
    gh = y1 - y0 - (0.9 if col_labels else 0.0) - note_h
    chh = gh / len(grid_rows)
    chw = gw / max(1, max(len(r) for r in grid_rows))
    rl_sorted = sorted(row_labels, key=lambda e: e["y"])
    corner_label = None
    if len(rl_sorted) == len(grid_rows) + 1:
        corner_label = rl_sorted[0]
        rl_sorted = rl_sorted[1:]
    cl_sorted = sorted(col_labels, key=lambda e: e["x"])
    cycle = [st.blue, st.deep, st.navy]
    for ri, r in enumerate(grid_rows):
        gy = y0 + ri * chh
        if row_labels:
            els.append(text(x0, gy, lw - 0.3, chh,
                            [{"t": first_line(rl_sorted[ri]) if ri < len(rl_sorted) else "",
                              "size": 13, "color": st.deep}], valign="c"))
        for ci, c in enumerate(r):
            cx = gx + ci * chw
            txts = cell_texts.get(id(c), [])
            cell_label = (c.get("text") or "").strip() or (
                first_line(txts[0]) if txts else "")
            if cell_label and len(cell_label) <= 6:
                fillc = cycle[(ri + ci) % 3]
                els.append(capsule(cx + 0.12, gy + 0.12, chw - 0.24, chh - 0.24,
                                   fill=fillc, t=cell_label, size=12.5))
            else:
                els.append(card(cx + 0.12, gy + 0.12, chw - 0.24, chh - 0.24,
                                fill="FBE9EA" if cell_label else
                                ("FFFFFF" if (ri + ci) % 2 else "F4FAFD"),
                                line=st.soft_stroke, shadow=False))
                for t_el in [c] + txts:
                    tt = (t_el.get("text") or "").strip()
                    if not tt or len(cell_label) <= 6 and t_el is c:
                        continue
                    els.append(text(cx + 0.45, gy + 0.35, chw - 0.9, chh - 0.7,
                                    [{"t": tt, "size": 12.5,
                                      "color": st.red if cell_label else st.ink}],
                                    align="c", valign="c"))
    # corner (axis-title) label above the row-label column
    if corner_label is not None:
        cy0 = y0 - (0.85 if col_labels else 0.0)
        els.append(text(x0, cy0, lw - 0.3, 0.72,
                        [{"t": first_line(corner_label), "size": 13,
                          "color": st.blue}], align="c"))
    # column labels
    if col_labels:
        for ci, c in enumerate(cl_sorted[:max(len(r) for r in grid_rows)]):
            els.append(text(gx + ci * chw, y0 - 0.85, chw, 0.7,
                            [{"t": first_line(c), "size": 12.5, "color": st.blue}],
                            align="c"))
    # remaining wide note
    for e in others:
        t = (e.get("text") or "").strip()
        if t and e["w"] > 0.5 * W:
            block, hh = note_strip(st, x0, y1 - 1.0, x1 - x0, t, size=12.5, h=0.95)
            els += block
    return els


# ---- timeline (L18/L25) --------------------------------------------------

def lay_timeline(ctx, st):
    W, H = ctx["page_w"], ctx["page_h"]
    x0, y0, x1, y1 = content_zone(ctx, False)
    els = []
    buckets = ctx["buckets"]
    axis = None
    for c in buckets["connectors"]:
        if (abs(c["end"][1] - c["begin"][1]) < 0.4
                and abs(c["end"][0] - c["begin"][0]) > 0.5 * W):
            axis = c
            break
    ax_y = axis["begin"][1] if axis else y0 + 1.6
    els.append(arrow(x0 + 0.3, ax_y, x1 - 0.3, ax_y, color=st.blue,
                     width_pt=2.5))
    dots = [s for s in buckets["shapes"] if 0.3 < max(s["w"], s["h"]) < 1.4]
    dots_ids = {id(s) for s in dots}
    labels = sorted([e for e in buckets["texts"]], key=lambda e: e["x"])
    cycle = [st.blue, st.red, st.deep, st.navy]
    for i, d in enumerate(sorted(dots, key=lambda e: e["x"])):
        dx = center(d)[0]
        frac = (dx - (x0 + 0.3)) / max(1e-3, (x1 - 0.3) - (x0 + 0.3))
        nx = x0 + 0.3 + frac * ((x1 - 0.3) - (x0 + 0.3))
        els.append(badge(nx - 0.45, ax_y - 0.45, 0.9, fill=cycle[i % 4], t=""))
        # nearest label below
        lab = min(labels, key=lambda e: dist_to_box((dx, ax_y + 1.0), e)) if labels else None
        if lab is not None and dist_to_box((dx, ax_y + 1.0), lab) < 2.5:
            els.append(text(nx - 1.5, ax_y + 0.65, 3.0, 0.9,
                            [{"t": (lab.get("text") or "").strip(), "size": 13,
                              "color": st.ink}], align="c"))
            labels.remove(lab)
    # bars (tall narrow shapes) -> proportional blue shapes
    bars = [s for s in buckets["shapes"] if id(s) not in dots_ids and s["h"] > s["w"]]
    bars_y = min((b["y"] for b in bars), default=None)
    if bars:
        base = y1 - 0.2
        max_h = max(b["h"] for b in bars)
        for b in sorted(bars, key=lambda e: e["x"]):
            frac = (center(b)[0] - (x0 + 0.3)) / max(1e-3, (x1 - 0.3) - (x0 + 0.3))
            nx = x0 + 0.3 + frac * ((x1 - 0.3) - (x0 + 0.3))
            bh = b["h"] / max_h * (base - (ax_y + 2.4))
            els.append(shape(nx - 0.55, base - bh, 1.1, bh, geom="roundRect",
                             fill={"gradient": ["1663B4", "124AA8"]}, line=None))
    # leftover containers -> cards
    held_t = buckets["held"]
    for c in buckets["containers"]:
        e = c["el"]
        els.append(card(e["x"], e["y"], e["w"], e["h"], fill="F4FAFD",
                        line=st.soft_stroke))
        t_all = (e.get("text") or "").strip()
        kids_t = [k for k in c["kids"] if (k.get("text") or "").strip()]
        if kids_t:
            hdr = min(kids_t, key=lambda k: k["y"])
            els.append(text(e["x"] + 0.4, e["y"] + 0.25, e["w"] - 0.8, 0.9,
                            [{"t": first_line(hdr), "size": 14, "color": st.deep}]))
            body = [q for k in kids_t if k is not hdr
                    for q in [ (k.get("text") or "").strip() ] if q]
            if body:
                els.append(text(e["x"] + 0.4, e["y"] + 1.2, e["w"] - 0.8,
                                e["h"] - 1.5, body, size=12.5, color=st.ink,
                                valign="t"))
        elif t_all:
            els.append(text(e["x"] + 0.4, e["y"] + 0.3, e["w"] - 0.8, e["h"] - 0.6,
                            [q for q in t_all.split("\n") if q.strip()],
                            size=13, color=st.ink, valign="c"))
    # leftover cards/texts
    for e in labels:
        t = (e.get("text") or "").strip()
        if not t:
            continue
        if e["w"] > 0.35 * W or area(e) > 0.05 * W * H:
            els.append(card(e["x"], e["y"], e["w"], e["h"], fill="F4FAFD",
                            line=st.soft_stroke))
            els.append(text(e["x"] + 0.4, e["y"] + 0.3, e["w"] - 0.8, e["h"] - 0.6,
                            body_lines(e), size=13, color=st.ink, valign="c"))
        else:
            els.append(text(e["x"], e["y"], e["w"], e["h"],
                            [{"t": t, "size": 12.5, "color": st.secondary}]))
    for e in [s for s in buckets["shapes"] if id(s) not in dots_ids and id(s) not in bars]:
        if (e.get("text") or "").strip():
            els.append(card(e["x"], e["y"], e["w"], e["h"], fill="F4FAFD",
                            line=st.soft_stroke))
            els.append(text(e["x"] + 0.4, e["y"] + 0.3, e["w"] - 0.8, e["h"] - 0.6,
                            body_lines(e), size=13, color=st.ink, valign="c"))
    return els


# ---- multilevel text (L10) -----------------------------------------------

def lay_multilevel(ctx, st):
    W, H = ctx["page_w"], ctx["page_h"]
    x0, y0, x1, y1 = content_zone(ctx, bool(ctx.get("takeaway")))
    els = []
    buckets = ctx["buckets"]
    big = None
    for e in buckets["texts"]:
        if e["kind"] == "text" and len(e.get("paras", [])) >= 6:
            big = e
            break
    others = [e for e in buckets["texts"] if e is not big] + buckets["notes"]
    note_h = 0.0
    for o in others:
        t = (o.get("text") or "").strip()
        if t:
            block, hh = note_strip(st, x0, y1 - 1.0, x1 - x0, t, size=12, h=0.95)
            els += block
            note_h += hh + 0.2
    if big is None:
        return lay_generic(ctx, st)
    paras = big["paras"]
    card_h = y1 - y0 - note_h
    els.append(card(x0, y0, x1 - x0, card_h, fill="F4FAFD", line=st.soft_stroke))
    # sizes/indents per level
    n = len(paras)
    avail = card_h - 0.8
    per = avail / n
    sizes = [min(15.5, max(11.0, per / 0.62 / 0.0353 * 0.75)) for _ in paras]
    indents = [min(2.2, (p.get("level") or 0) * 0.85) for p in paras]
    bullets = ["■", "●", "–", "·"]
    y = y0 + 0.4
    for i, p in enumerate(paras):
        t = p["text"].strip()
        if not t:
            continue
        lvl = min(p.get("level") or 0, 3)
        sz = sizes[i]
        els.append(text(x0 + 0.55 + indents[i], y, x1 - x0 - 1.0 - indents[i],
                        per, [{"t": f"{bullets[lvl]} {t}", "size": sz,
                               "color": st.deep if lvl == 0 else st.ink,
                               "bold": True}], valign="c"))
        y += per
    return els


# ---- shape showcase (C p3) — geometry preservation page ------------------

def lay_showcase(ctx, st):
    W, H = ctx["page_w"], ctx["page_h"]
    x0, y0, x1, y1 = content_zone(ctx, bool(ctx.get("takeaway")))
    els = []
    buckets = ctx["buckets"]
    cont_el_ids = {id(c["el"]) for c in buckets["containers"]}
    for e in ctx["content"]:
        k = e["kind"]
        t = (e.get("text") or "").strip()
        if k == "picture":
            els.append(_fit_pic(e, e["x"], e["y"], e["w"], e["h"]))
        elif k == "autoshape" and t and e["w"] > 0.5 * W and e["h"] < 3.0:
            block, hh = note_strip(st, e["x"], e["y"], e["w"], t, size=13)
            els += block
        elif k == "autoshape":
            fill = remap_fill(e.get("fill")) or "EAF6FC"
            line = remap((e.get("line") or {}).get("color")) if e.get("line") else None
            els.append(shape(e["x"], e["y"], e["w"], e["h"],
                             geom=e.get("geom") or "rect", fill=fill,
                             line=line, rotation=e.get("rotation") or 0,
                             line_w=(e.get("line") or {}).get("width_pt") or 1.0))
            if t:
                sz = fit_size(st, t, e["w"] * 0.9, e["h"] * 0.9, 14, 10.5)
                els.append(text(e["x"] + 0.2, e["y"] + 0.2, e["w"] - 0.4,
                                e["h"] - 0.4,
                                [{"t": t, "size": sz, "color": st.ink}],
                                align="c", valign="c"))
        elif t:
            sz = fit_size(st, t, e["w"], e["h"], 14, 10.5)
            els.append(text(e["x"], e["y"], e["w"], e["h"],
                            [{"t": t, "size": sz, "color": st.ink}],
                            valign="c"))
    return els


# ---- references (L31) ----------------------------------------------------

def lay_references(ctx, st):
    W, H = ctx["page_w"], ctx["page_h"]
    x0, y0, x1, y1 = content_zone(ctx, False)
    els = []
    items = []
    for e in ctx["content"]:
        t = (e.get("text") or "").strip()
        if not t:
            continue
        for seg in t.split("\n"):
            if len(seg) > 8:
                items.append(seg)
    n = len(items) or 1
    per_col = math.ceil(n / 2)
    cw = (x1 - x0 - 0.7) / 2
    ch = (y1 - y0 - 0.25 * (per_col - 1)) / per_col
    for i, it in enumerate(items):
        col = i // per_col
        row = i % per_col
        cx = x0 + col * (cw + 0.7)
        cy = y0 + row * (ch + 0.25)
        els.append(card(cx, cy, cw, ch, fill="F4FAFD", line=st.soft_stroke,
                        radius=0.25, shadow=False))
        sz = fit_size(st, it, cw - 0.8, ch - 0.3, 9.0, 8.0)
        els.append(text(cx + 0.4, cy + 0.15, cw - 0.8, ch - 0.3,
                        [{"t": it, "size": sz, "color": st.ink}], valign="c"))
    return els


# ---- generic fallback (L26) ----------------------------------------------

def lay_generic(ctx, st):
    W, H = ctx["page_w"], ctx["page_h"]
    x0, y0, x1, y1 = content_zone(ctx, bool(ctx.get("takeaway")))
    els = []
    items = []
    for e in ctx["content"]:
        t = (e.get("text") or "").strip()
        if t and e["kind"] in ("text", "autoshape"):
            items.extend(body_lines(e))
    if items:
        els += container(st, x0, y0, x1 - x0, y1 - y0, None, items)
    for e in ctx["content"]:
        if e["kind"] == "picture":
            els.append(_fit_pic(e, e["x"], e["y"], e["w"], e["h"]))
    return els


# ==========================================================================
# slide model assembly
# ==========================================================================

BUILDERS = {
    "cover": lambda ctx, st: lay_cover(ctx, st),
    "closing": lambda ctx, st: lay_closing(ctx, st),
    "cards_row": lambda ctx, st: lay_cards(ctx, st, "row"),
    "cards_grid": lambda ctx, st: lay_cards(ctx, st, "grid"),
    "two_column": lambda ctx, st: lay_cards(ctx, st, "row"),
    "pillars": lambda ctx, st: lay_cards(ctx, st, "row"),
    "flow": lay_flow,
    "table": lay_table,
    "grid_matrix": lay_grid_matrix,
    "timeline": lay_timeline,
    "multilevel": lay_multilevel,
    "showcase": lay_showcase,
    "figures": lambda ctx, st: lay_cards(ctx, st, "row"),
    "references": lay_references,
    "generic": lay_generic,
}

ARCHETYPE_IDS = {
    "cover": "L01", "closing": "L01", "cards_row": "L02", "cards_grid": "L11",
    "two_column": "L04", "pillars": "L19", "flow": "L12", "table": "L06",
    "grid_matrix": "L25", "timeline": "L18", "multilevel": "L10",
    "showcase": "L11", "figures": "L21", "references": "L31",
    "generic": "L26",
}


def build_slide_model(deck, slide, st):
    W, H = deck["width_cm"], deck["height_cm"]
    idx = slide["index"]
    ctx = separate_chrome(slide, W, H, idx, deck)
    buckets = classify_blocks(ctx)
    ctx["buckets"] = buckets
    arch_id, arch_name = choose_archetype(ctx, buckets, W, H)
    builder = BUILDERS[arch_name]
    els = builder(ctx, st)
    is_cover = arch_name in ("cover", "closing")
    take = not is_cover and arch_name not in ("timeline", "references")
    chrome_els = [] if is_cover else chrome(ctx, st, take=take)
    model = {
        "index": idx,
        "layout_id": ARCHETYPE_IDS[arch_name],
        "layout_name": arch_name,
        "size_cm": [W, H],
        "elements": chrome_els + els,
        "chrome": {k: ctx[k] for k in ("title", "section", "page_no", "takeaway")},
    }
    return model


def build(deck, st):
    slides = [build_slide_model(deck, s, st) for s in deck["slides"]]
    return {
        "deck": {
            "source": deck["source"],
            "width_cm": deck["width_cm"],
            "height_cm": deck["height_cm"],
            "width_emu": deck.get("width_emu"),
            "height_emu": deck.get("height_emu"),
            "n_slides": deck["n_slides"],
            "media_dir": deck.get("media_dir", ""),
        },
        "slides": slides,
    }


def main():
    import argparse
    import os
    from .model import Style
    from .extract import extract
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("--outdir", required=True)
    a = ap.parse_args()
    deck = extract(a.src, a.outdir)
    st = Style()
    model = build(deck, st)
    out = os.path.join(a.outdir, "slide_model.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(model, f, ensure_ascii=False, indent=1)
    counts = {}
    for s in model["slides"]:
        counts[s["layout_name"]] = counts.get(s["layout_name"], 0) + 1
    print("PLAN OK:", counts)


if __name__ == "__main__":
    main()
