# -*- coding: utf-8 -*-
"""Shared model primitives + style profile access for the v2 engine.

A *design element* is one of the primitive kinds understood by BOTH the HTML
renderer and the native PPTX renderer.  The slide_model.json produced by
semantics.py contains only these primitives plus page chrome, so the two
renderers cannot diverge.

Kinds:
  text     {x,y,w,h, align, valign, paras:[{runs:[{t,size,bold,color}], align, level, spacing}]}
  card     {x,y,w,h, fill, line, radius_cm, shadow}
  capsule  {x,y,w,h, fill, text, size, color, bold}
  badge    {x,y,d, fill, text, size, color}          (circle with number/letter)
  rule     {x,y,w,h, color}
  picture  {x,y,w,h, file, crop{l,t,r,b}, rotation}
  icon     {x,y,size, file}
  arrow    {x1,y1,x2,y2, color, width_pt, head, dash}
  table    {x,y,w,h, rows, cols, cells[[..]], col_w[], row_h[], header_rows, style}
"""
import json
import os

EMU_PER_CM = 360000
CM_PER_PT = 2.54 / 72.0
FONT = "微软雅黑"

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_ROOT = os.path.abspath(os.path.join(HERE, "..", ".."))


def load_style_profile():
    with open(os.path.join(SKILL_ROOT, "assets", "theme", "style-profile.v2.json"),
              encoding="utf-8") as f:
        return json.load(f)


def load_layout_catalog():
    with open(os.path.join(SKILL_ROOT, "assets", "layouts", "layout-catalog-v2.json"),
              encoding="utf-8") as f:
        return json.load(f)


class Style:
    """Convenience wrapper around style-profile.v2.json."""

    def __init__(self, profile=None):
        self.p = profile or load_style_profile()
        pal = self.p["palette"]
        self.red = pal["primary_red"]
        self.blue = pal["primary_blue"]
        self.deep = pal["deep_blue"]
        self.navy = pal["navy"]
        self.maroon = pal["maroon"]
        self.ink = pal["body_text"]
        self.secondary = pal["secondary_text"]
        self.muted = pal["muted_text"]
        self.rule_gray = pal["divider_gray"]
        self.card_fill = pal["light_fills"][0]
        self.white = pal["white"]
        self.soft_stroke = "B8D7E8"
        self.font = self.p["fonts"]["cjk"]
        tiers = self.p["fonts"]["tiers"]
        self.title_pt = tiers["slide_title_pt"]
        self.body_min_pt = tiers["min_body_pt"]
        self.ref_min_pt = tiers["min_reference_pt"]
        self.footer_pt = tiers["footer_pt"]
        self.takeaway_pt = self.p["conclusion_bar"]["text_font_pt"]
        self.header = self.p["header"]
        self.takeaway_bar = self.p["conclusion_bar"]
        self.footer_bar = self.p["footer"]
        self.allowed = set(c.upper() for c in pal["allowed"])

    # ---- text fitting -------------------------------------------------
    @staticmethod
    def char_w_cm(size_pt):
        """Rough advance width of one CJK glyph, cm."""
        return size_pt * CM_PER_PT

    def fit_size(self, text, w_cm, h_cm, start_pt, min_pt, line_h=1.3, cjk_ratio=1.0):
        """Largest size <= start_pt whose wrapped text fits in (w_cm, h_cm).

        cjk_ratio < 1 for mostly-latin text (latin glyphs are narrower).
        """
        size = start_pt
        while size >= min_pt:
            cw = self.char_w_cm(size) * cjk_ratio
            cpl = max(1, int(w_cm / cw))
            lines = 0
            for seg in text.split("\n"):
                lines += max(1, -(-len(seg) // cpl))
            need = lines * size * CM_PER_PT * line_h
            if need <= h_cm * 1.02:
                return size
            size -= 0.5
        return min_pt


def hexs(c):
    return (c or "").upper().lstrip("#")


def clamp(v, lo, hi):
    return max(lo, min(hi, v))
