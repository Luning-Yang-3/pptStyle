# -*- coding: utf-8 -*-
"""deck.yaml -> deck.pptx

用法：
    python scripts/build.py examples/starter/deck.yaml -o out/demo.pptx
    python scripts/build.py deck.yaml -o out/deck.pptx --palette ink
"""
from __future__ import annotations

import argparse
import os
import sys

import yaml
from pptx import Presentation
from pptx.util import Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import archetypes  # noqa: E402
from theme import Theme  # noqa: E402


def build(deck: dict, th: Theme, out_path: str, base_dir: str = ".") -> str:
    prs = Presentation()
    prs.slide_width = Pt(th.page_w())
    prs.slide_height = Pt(th.page_h())
    blank = prs.slide_layouts[6]

    pages = deck.get("pages", [])
    for n, page in enumerate(pages, start=1):
        kind = page.get("type")
        renderer = archetypes.REGISTRY.get(kind)
        if renderer is None:
            raise SystemExit(
                "第 %d 页：未知页型 %r，可用：%s"
                % (n, kind, ", ".join(sorted(archetypes.REGISTRY)))
            )
        # 图片路径相对 deck.yaml 所在目录解析，不依赖运行时 cwd
        if page.get("image") and not os.path.isabs(page["image"]):
            page["image"] = os.path.join(base_dir, page["image"])
        slide = prs.slides.add_slide(blank)
        renderer(slide, page, th, n)

    meta = deck.get("meta", {})
    prs.core_properties.title = meta.get("title", "")
    prs.core_properties.author = meta.get("author", "")

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    prs.save(out_path)
    return out_path


def main(argv=None):
    ap = argparse.ArgumentParser(description="用 PPT Style 版型生成 pptx")
    ap.add_argument("deck", help="deck.yaml 路径")
    ap.add_argument("-o", "--out", required=True, help="输出 pptx 路径")
    ap.add_argument("--palette", help="覆盖 deck.yaml 里的色卡预设")
    args = ap.parse_args(argv)

    with open(args.deck, encoding="utf-8") as fh:
        deck = yaml.safe_load(fh)

    th = Theme.load().with_palette(args.palette or deck.get("palette"))
    out = build(deck, th, args.out, os.path.dirname(os.path.abspath(args.deck)))
    print("WROTE %s  pages=%d  palette=%s" % (out, len(deck.get("pages", [])),
                                              args.palette or deck.get("palette") or "navy"))


if __name__ == "__main__":
    main()
