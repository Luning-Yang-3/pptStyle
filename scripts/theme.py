# -*- coding: utf-8 -*-
"""设计令牌 + 绘图原语。

所有坐标、字号、颜色都从 tokens.yaml 读，任何页面渲染函数都不许出现硬编码色值。
单位统一 pt。
"""
from __future__ import annotations

import os

import yaml
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOKENS = os.path.join(ROOT, "tokens.yaml")


class Theme:
    def __init__(self, data: dict):
        self.d = data
        self.p = dict(data["palette"])
        self.t = data["type"]
        self.f = data["font"]
        self.g = data["grid"]

    @classmethod
    def load(cls, path: str | None = None) -> "Theme":
        with open(path or TOKENS, encoding="utf-8") as fh:
            return cls(yaml.safe_load(fh))

    def with_palette(self, preset: str) -> "Theme":
        """按预设名整体换色；preset 里没有的键保持默认。"""
        if not preset or preset not in self.d.get("presets", {}):
            return self
        t = Theme(self.d)
        t.p.update(self.d["presets"][preset])
        return t

    # ---- 取值 ----
    def c(self, key: str) -> RGBColor:
        value = self.p.get(key, key)
        return RGBColor.from_string(str(value).lstrip("#").upper())

    def s(self, key) -> Pt:
        value = self.t[key] if isinstance(key, str) and key in self.t else key
        return Pt(float(value))

    def font(self, kind: str = "body") -> str:
        return self.f[kind]

    def grid(self, key: str) -> float:
        return float(self.g[key])

    def page_w(self) -> float:
        return float(self.d["page"]["w"])

    def page_h(self) -> float:
        return float(self.d["page"]["h"])


def _set_ea_font(run, name: str) -> None:
    """python-pptx 只设 latin，中文要单独写 a:ea，否则 PowerPoint/WPS 会回落到宋体。"""
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = rpr.makeelement(qn("a:ea"), {})
        rpr.append(ea)
    ea.set("typeface", name)


def add_runs(
    slide,
    x, y, w, h,
    runs,
    th: Theme,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.MIDDLE,
    font_kind="body",
    inset_l=0.0,
    inset_r=0.0,
):
    """一行里混排多种字号/颜色（如中文标题后跟一个小号英文）。runs = [(text, size, color, bold), ...]"""
    box = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(inset_l)
    tf.margin_right = Pt(inset_r)
    tf.margin_top = Pt(0)
    tf.margin_bottom = Pt(0)
    tf.vertical_anchor = anchor
    tf.auto_size = None
    para = tf.paragraphs[0]
    para.alignment = align
    for text, size, color, bold in runs:
        run = para.add_run()
        run.text = text
        f = run.font
        f.size = th.s(size)
        f.bold = bold
        f.name = th.font(font_kind)
        f.color.rgb = th.c(color)
        _set_ea_font(run, th.font(font_kind))
    return box


def add_text(
    slide,
    x, y, w, h,
    text: str,
    th: Theme,
    size="body",
    color="text",
    bold=False,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.MIDDLE,
    font_kind="body",
    inset_l=0.0,
    inset_r=0.0,
    inset_t=0.0,
    line_spacing=None,
    space_after=0,
):
    box = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(inset_l)
    tf.margin_right = Pt(inset_r)
    tf.margin_top = Pt(inset_t)
    tf.margin_bottom = Pt(0)
    tf.vertical_anchor = anchor
    tf.auto_size = None

    lines = str(text).split("\n")
    for i, line in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        para.space_after = Pt(space_after)
        if line_spacing:
            para.line_spacing = line_spacing
        if not line:
            continue
        run = para.add_run()
        run.text = line
        f = run.font
        f.size = th.s(size)
        f.bold = bold
        f.name = th.font(font_kind)
        f.color.rgb = th.c(color)
        _set_ea_font(run, th.font(font_kind))
    return box


def add_rect(
    slide,
    x, y, w, h,
    th: Theme,
    fill=None,
    line=None,
    line_w=0.75,
    radius=None,
    oval=False,
    shadow=False,
    grad_to=None,
):
    if oval:
        shape_type = MSO_SHAPE.OVAL
    else:
        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Pt(x), Pt(y), Pt(w), Pt(h))
    shape.shadow.inherit = False
    # python-pptx 会带一个 <p:style>，里面的 effectRef 会让 LibreOffice/WPS 继续画阴影，
    # 光设 effectLst 不够，整个 style 必须摘掉。
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)
    spPr = shape._element.spPr
    if spPr.find(qn("a:effectLst")) is None:
        spPr.append(spPr.makeelement(qn("a:effectLst"), {}))
    if radius:
        short = min(w, h)
        shape.adjustments[0] = max(0.0, min(0.5, float(radius) / short)) if short else 0
    if fill and grad_to:
        # 极淡的竖向渐变：上深下浅，给大色块一点体积感，肉眼几乎看不出色差
        grad = spPr.makeelement(qn("a:gradFill"), {"rotWithShape": "1"})
        gs_list = grad.makeelement(qn("a:gsLst"), {})
        for pos, key in ((0, fill), (100000, grad_to)):
            gs = grad.makeelement(qn("a:gs"), {"pos": str(pos)})
            clr = gs.makeelement(qn("a:srgbClr"), {"val": str(th.p[key]).lstrip("#").upper()})
            gs.append(clr)
            gs_list.append(gs)
        grad.append(gs_list)
        grad.append(grad.makeelement(qn("a:lin"), {"ang": "5400000", "scaled": "0"}))
        for old in spPr.findall(qn("a:solidFill")):
            spPr.remove(old)
        spPr.insert(list(spPr).index(spPr.find(qn("a:prstGeom"))) + 1, grad)
    elif fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = th.c(fill)
    else:
        shape.fill.background()
    if shadow:
        eff = spPr.find(qn("a:effectLst"))
        shd = eff.makeelement(qn("a:outerShdw"), {
            "blurRad": "101600", "dist": "12700", "dir": "5400000",
            "algn": "ctr", "rotWithShape": "0",
        })
        clr = shd.makeelement(qn("a:srgbClr"), {"val": "003366"})
        clr.append(clr.makeelement(qn("a:alpha"), {"val": "11000"}))
        shd.append(clr)
        eff.append(shd)
    if line:
        shape.line.color.rgb = th.c(line)
        shape.line.width = Pt(line_w)
    else:
        shape.line.fill.background()
    shape.text_frame.word_wrap = True
    return shape
