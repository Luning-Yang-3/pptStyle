# -*- coding: utf-8 -*-
"""导出：pptx -> pdf / png 预览。

    python scripts/render.py out/deck.pptx --pdf out/deck.pdf
    python scripts/render.py out/deck.pptx --png out/preview

优先用 LibreOffice Kit（快、无界面）；找不到就退回系统 soffice。
两个路径都通过环境变量配置，不写死在代码里：

    LOK_NODE  跑 CLI 的 node.exe
    LOK_CLI   libreoffice-kit 的 lib/cli.js
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys


def _lok():
    node, cli = os.environ.get("LOK_NODE"), os.environ.get("LOK_CLI")
    if node and cli and os.path.exists(node) and os.path.exists(cli):
        return [node, cli]
    return None


def to_pdf(src: str, dst: str) -> str:
    lok = _lok()
    if lok:
        subprocess.run(lok + ["convert", "--input", src, "--output", dst],
                       check=True, capture_output=True)
        return dst
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise SystemExit("找不到 LibreOffice：设置 LOK_NODE/LOK_CLI，或把 soffice 放进 PATH")
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir",
                    os.path.dirname(os.path.abspath(dst)), src], check=True)
    return dst


def to_png(src: str, out_dir: str, pages: str = "all", dpi: int = 144) -> list:
    lok = _lok()
    if not lok:
        raise SystemExit("PNG 预览需要 LibreOffice Kit：设置 LOK_NODE / LOK_CLI")
    proc = subprocess.run(
        lok + ["render", "--input", src, "--output-dir", out_dir,
               "--pages", pages, "--dpi", str(dpi)],
        check=True, capture_output=True, text=True, encoding="utf-8",
    )
    data = json.loads(proc.stdout)
    return [img["path"] for img in data.get("images", [])]


def main(argv=None):
    ap = argparse.ArgumentParser(description="pptx 导出 pdf / png")
    ap.add_argument("input")
    ap.add_argument("--pdf")
    ap.add_argument("--png")
    ap.add_argument("--pages", default="all")
    ap.add_argument("--dpi", type=int, default=144)
    args = ap.parse_args(argv)

    if args.pdf:
        print("PDF  " + to_pdf(args.input, args.pdf))
    if args.png:
        for p in to_png(args.input, args.png, args.pages, args.dpi):
            print("PNG  " + p)
    if not args.pdf and not args.png:
        ap.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
