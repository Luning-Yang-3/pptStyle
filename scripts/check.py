# -*- coding: utf-8 -*-
"""质检：色值、字体、标题、密度、禁词。

    python scripts/check.py examples/starter/deck.yaml --pptx out/demo.pptx

退出码 0 = 通过；1 = 有问题（打印逐条原因）。
"""
from __future__ import annotations

import argparse
import os
import re
import sys
import zipfile
from collections import Counter

import yaml
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from theme import Theme  # noqa: E402

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

BANNED = [
    "赋能", "助力", "打造", "抓手", "颗粒度", "全方位", "一站式", "深度融合",
    "首先", "其次", "再者", "综上所述", "总而言之", "值得注意的是", "不难发现",
    "显而易见", "众所周知", "让我们", "本文将", "在当今", "随着",
]

TITLE_MAX = 18
DENSITY = {"teaching": 320, "report": 600}


def walk_strings(obj, skip_keys=("code",)):
    if isinstance(obj, str):
        yield obj
    elif isinstance(obj, dict):
        for k, v in obj.items():
            if k in skip_keys:      # 代码块不算“正文密度”，它是代码不是散文
                continue
            yield from walk_strings(v, skip_keys)
    elif isinstance(obj, list):
        for v in obj:
            yield from walk_strings(v, skip_keys)


def width_cjk(s: str) -> float:
    """按全角当量算宽度：汉字/全角标点 1，ASCII 0.5。标题长度要用这个，不是字符数。"""
    return sum(1.0 if ord(ch) > 0x2E80 else 0.5 for ch in s if not ch.isspace())


def check_yaml(deck: dict, errors: list, warns: list) -> None:
    pages = deck.get("pages", [])
    if not pages:
        errors.append("deck.yaml 里没有 pages")
        return
    budget = DENSITY.get(deck.get("density", "teaching"), 320)

    for i, page in enumerate(pages, 1):
        kind = page.get("type")
        tag = "第 %d 页[%s]" % (i, kind)
        if kind not in ("cover", "map", "section", "concept", "compare",
                        "cards", "flow", "code", "chart", "takeaway", "task", "next"):
            errors.append("%s 未知页型" % tag)
        title = page.get("title", "")
        if title and width_cjk(title) > TITLE_MAX:
            errors.append("%s 标题宽 %.1f 个全角，超过 %d：%s"
                          % (tag, width_cjk(title), TITLE_MAX, title))
        if re.match(r"^(图|表|示意图|下图|上图)", title):
            errors.append("%s 标题以图表词开头，应写结论：%s" % (tag, title))
        if kind != "cover" and not page.get("kicker"):
            warns.append("%s 缺 kicker（右上角面包屑）" % tag)

        text = "".join(walk_strings(page))
        n = len(re.sub(r"\s", "", text))
        if n > budget:
            errors.append("%s 正文 %d 字，超过 %s 密度上限 %d" % (tag, n, deck.get("density", "teaching"), budget))
        lede = page.get("lede")
        if lede and width_cjk(lede) > 26:
            errors.append("%s lede 宽 %.1f 个全角，超过 26，会折行压住要点：%s"
                          % (tag, width_cjk(lede), lede))
        for w in BANNED:
            if w in text:
                errors.append("%s 出现禁词「%s」" % (tag, w))


def check_pptx(path: str, th: Theme, errors: list, warns: list) -> None:
    allowed = {str(v).lstrip("#").upper() for v in th.p.values()}
    fonts = {th.d["font"][k] for k in ("heading", "body", "latin", "mono") if k in th.d["font"]}
    seen_colors, seen_fonts = Counter(), Counter()

    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not re.match(r"ppt/slides/slide\d+\.xml$", name):
                continue
            root = etree.fromstring(z.read(name))
            for el in root.iter(A + "srgbClr"):
                seen_colors[el.get("val", "").upper()] += 1
            for el in root.iter(A + "latin"):
                seen_fonts[el.get("typeface", "")] += 1
            for el in root.iter(A + "ea"):
                seen_fonts[el.get("typeface", "")] += 1

    for color, n in seen_colors.items():
        if color not in allowed:
            errors.append("pptx 里出现调色板外的颜色 #%s（%d 处）" % (color, n))
    for font, n in seen_fonts.items():
        if font not in fonts:
            errors.append("pptx 里出现令牌外的字体 %s（%d 处）" % (font, n))


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("--pptx")
    ap.add_argument("--palette")
    args = ap.parse_args(argv)

    with open(args.deck, encoding="utf-8") as fh:
        deck = yaml.safe_load(fh)

    th = Theme.load().with_palette(args.palette or deck.get("palette"))
    errors, warns = [], []
    check_yaml(deck, errors, warns)
    if args.pptx and os.path.exists(args.pptx):
        check_pptx(args.pptx, th, errors, warns)
    elif args.pptx:
        warns.append("pptx 不存在，跳过色值/字体检查：%s" % args.pptx)

    for w in warns:
        print("WARN  " + w)
    for e in errors:
        print("ERROR " + e)
    print("\n%s  页数=%d  错误=%d  警告=%d" % (
        "FAIL" if errors else "PASS", len(deck.get("pages", [])), len(errors), len(warns)))
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
