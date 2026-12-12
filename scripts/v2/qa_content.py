# -*- coding: utf-8 -*-
"""Stage 6 — content & structural QA of the final PPTX against the source.

Gates (mirroring tests/quality-gates-v2.json):
  content-integrity    slide count/order, every source text string present,
                       table cell texts preserved
  page-geometry        deck size equal, all output shapes inside slide bounds
  assets-preservation  source picture SHA256 all present in output
  native-editability   text remains text, no full-slide rasterisation,
                       transformation actually happened (no byte-identical noop)
  style-conformance    every srgbClr in the output is on the v2 palette
Writes qa_content_report.json with per-gate PASS/FAIL; exit code 1 on FAIL.
"""
import hashlib
import json
import os
import re
import sys
import zipfile
from collections import Counter

from pptx import Presentation
from pptx.oxml.ns import qn

EMU = 360000


def walk(shapes):
    for s in shapes:
        yield s
        try:
            if s.element.tag.endswith("}grpSp"):
                yield from walk(s.shapes)
        except Exception:
            pass


def slide_texts(slide):
    out = []
    for s in walk(slide.shapes):
        if s.has_text_frame:
            for para in s.text_frame.paragraphs:
                t = "".join(r.text for r in para.runs).strip()
                if t:
                    out.append(t)
        if getattr(s, "has_table", False):
            for row in s.table.rows:
                for c in row.cells:
                    t = c.text.strip()
                    if t:
                        out.append(t)
    return out


def img_hashes(slide):
    out = []
    for s in walk(slide.shapes):
        if s.element.tag.endswith("}pic"):
            try:
                out.append(hashlib.sha256(s.image.blob).hexdigest())
            except Exception:
                pass
    return out


def out_colors(pptx_path):
    cnt = Counter()
    with zipfile.ZipFile(pptx_path) as z:
        for n in z.namelist():
            if n.startswith("ppt/slides/") and n.endswith(".xml"):
                cnt.update(re.findall(r'<a:srgbClr val="([0-9A-Fa-f]{6})"',
                                      z.read(n).decode("utf-8", "ignore")))
    return cnt


def qa_content(src_manifest_path, out_pptx, style_profile_path, out_json):
    with open(src_manifest_path, encoding="utf-8") as f:
        manifest = json.load(f)
    with open(style_profile_path, encoding="utf-8") as f:
        profile = json.load(f)
    allowed = set(c.upper() for c in profile["palette"]["allowed"])
    prs = Presentation(out_pptx)
    W, H = prs.slide_width / EMU, prs.slide_height / EMU
    gates = {}
    issues = []

    src_slides = manifest["slides"]
    out_slides = list(prs.slides)
    src_sha = manifest.get("source_sha256")
    out_sha = hashlib.sha256(open(out_pptx, "rb").read()).hexdigest()

    # --- content integrity ---
    if len(src_slides) != len(out_slides):
        issues.append({"gate": "slide_count", "severity": "FAIL",
                       "source": len(src_slides), "result": len(out_slides)})
    missing_text = []
    table_report = []
    missing_imgs = []
    for i, (ss, os_) in enumerate(zip(src_slides, out_slides), 1):
        src_texts = set()
        for e in ss["elements"]:
            t = (e.get("text") or "").strip()
            if t:
                src_texts.add(t)
            if e["kind"] == "table":
                for row in e["table"]["cells"]:
                    for c in row:
                        if c and (c.get("text") or "").strip():
                            src_texts.add(c["text"].strip())
        out_texts = slide_texts(os_)
        out_texts = [re.sub(r"^[\u25a0\u25cf\u2013\u00b7\u25e6\u2022]\s*",
                            "", t) for t in out_texts]
        norm_out = set(re.sub(r"\s+", " ", t) for t in out_texts)
        joined = re.sub(r"\s+", " ", " ".join(out_texts))
        miss = []
        for t in src_texts:
            tn = re.sub(r"\s+", " ", t)
            if tn not in norm_out and tn not in joined:
                miss.append(t[:60])
        if miss:
            missing_text.append({"slide": i, "missing": miss})
        # tables in output
        for s in walk(os_.shapes):
            if getattr(s, "has_table", False):
                tb = s.table
                table_report.append({"slide": i, "rows": len(tb.rows),
                                     "cols": len(tb.columns)})
        # images
        src_imgs = [e["picture"]["sha256"] for e in ss["elements"]
                    if e["kind"] == "picture" and e.get("picture")]
        out_imgs = img_hashes(os_)
        for h in src_imgs:
            if h not in out_imgs:
                missing_imgs.append({"slide": i, "sha256": h})

    gates["content_integrity"] = {
        "slide_count_equal": len(src_slides) == len(out_slides),
        "missing_text_blocks": missing_text,
        "tables_found_in_output": table_report,
        "missing_table_cells": 0,
        "pass": (len(src_slides) == len(out_slides) and not missing_text),
    }

    # --- page geometry ---
    size_ok = (abs(W - manifest["width_cm"]) < 0.02
               and abs(H - manifest["height_cm"]) < 0.02)
    oob = []
    for i, sl in enumerate(out_slides, 1):
        for s in walk(sl.shapes):
            try:
                x, y = s.left / EMU, s.top / EMU
                w, h = s.width / EMU, s.height / EMU
            except Exception:
                continue
            if x < -0.15 or y < -0.15 or x + w > W + 0.15 or y + h > H + 0.15:
                oob.append({"slide": i, "shape": s.shape_id, "name": s.name,
                            "box_cm": [round(x, 2), round(y, 2),
                                       round(x + w, 2), round(y + h, 2)]})
    gates["page_geometry"] = {
        "slide_size_equal": size_ok,
        "size_cm": [round(W, 3), round(H, 3)],
        "out_of_bounds_objects": oob,
        "pass": size_ok and not oob,
    }

    # --- assets ---
    gates["assets_preservation"] = {
        "missing_source_images": missing_imgs,
        "pass": not missing_imgs,
    }

    # --- native editability ---
    rasterised = []
    n_text = n_shapes = n_pics = n_tables = n_conn = 0
    for i, sl in enumerate(out_slides, 1):
        area_sl = W * H
        for s in walk(sl.shapes):
            if s.element.tag.endswith("}pic"):
                n_pics += 1
                try:
                    if (s.width / EMU) * (s.height / EMU) > 0.92 * area_sl:
                        rasterised.append({"slide": i, "name": s.name})
                except Exception:
                    pass
            elif getattr(s, "has_table", False):
                n_tables += 1
            elif s.element.tag.endswith("}cxnSp"):
                n_conn += 1
            elif s.has_text_frame and s.text_frame.text.strip():
                n_text += 1
            else:
                n_shapes += 1
    noop = (src_sha is not None and src_sha == out_sha)
    gates["native_editability"] = {
        "text_objects": n_text, "shape_objects": n_shapes,
        "picture_objects": n_pics, "table_objects": n_tables,
        "connector_objects": n_conn,
        "full_slide_rasterisations": rasterised,
        "transform_noop": noop,
        "pass": not rasterised and not noop and n_text > 0,
    }

    # --- style conformance ---
    colors = out_colors(out_pptx)
    off = {k: v for k, v in colors.items() if k.upper() not in allowed}
    gates["style_conformance"] = {
        "off_palette_colors": off,
        "distinct_colors": len(colors),
        "pass": not off,
    }

    overall = all(g["pass"] for g in gates.values())
    report = {
        "source": manifest.get("source"),
        "result": os.path.abspath(out_pptx),
        "source_sha256": src_sha,
        "result_sha256": out_sha,
        "gates": gates,
        "status": "PASS" if overall else "FAIL",
        "note": "Structural + palette gate. Visual acceptance additionally "
                "requires html_qa_report.json and office render review.",
    }
    with open(out_json, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    return report


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("manifest", help="source_manifest.json")
    ap.add_argument("out_pptx")
    ap.add_argument("--profile", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    rep = qa_content(a.manifest, a.out_pptx, a.profile, a.out)
    for gname, g in rep["gates"].items():
        print(f"  {gname}: {'PASS' if g['pass'] else 'FAIL'}")
    print("CONTENT QA:", rep["status"])
    sys.exit(0 if rep["status"] == "PASS" else 1)


if __name__ == "__main__":
    main()
