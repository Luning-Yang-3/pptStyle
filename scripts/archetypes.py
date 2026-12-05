# -*- coding: utf-8 -*-
"""页面版型：每种页型一个函数，只允许用 theme 里的令牌。

坐标全部来自对原件的实测（见 tokens.yaml 注释），改动任何数字前先量一页原件。
"""
from __future__ import annotations

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from theme import Theme, add_rect, add_runs, add_text

CENTER = PP_ALIGN.CENTER
LEFT = PP_ALIGN.LEFT
RIGHT = PP_ALIGN.RIGHT


def accent(slide, y, h, th: Theme) -> None:
    """块左侧那条 4.6pt 的蓝竖条。全篇只有一种装饰，就是它。"""
    add_rect(slide, th.grid("margin_x"), y, th.grid("accent_w"), h, th, fill="blue")


def chrome(slide, page: dict, th: Theme, n: int) -> None:
    """每页共用页眉：细线 + 标题 + 右上角面包屑 + 右下页码。"""
    rule_x = th.grid("margin_x") + th.grid("header_inset")
    add_rect(
        slide,
        rule_x, th.grid("header_rule_y"),
        th.grid("content_w") - 2 * th.grid("header_inset"), th.grid("header_rule_h"),
        th, fill="ink",
    )
    cy = th.grid("title_center_y")
    add_text(
        slide, th.grid("margin_x"), cy - 25, 700, 50,
        page.get("title", ""), th,
        size="h1", color="ink", bold=True, align=LEFT,
        inset_l=th.grid("title_inset"),
    )
    if page.get("kicker"):
        add_text(
            slide, 600, th.grid("kicker_center_y") - 26, 315, 52,
            page["kicker"], th, size="body", color="muted", align=RIGHT,
        )
    right = th.grid("margin_x") + th.grid("content_w")
    add_text(
        slide, right - 60, th.grid("footer_center_y") - 20, 60, 40,
        str(n), th, size="caption", color="muted", align=RIGHT,
    )


def cover(slide, page: dict, th: Theme, n: int) -> None:
    band_y, band_h = 161.3, 127.4
    add_rect(slide, 0, band_y, th.page_w(), band_h, th, fill="blue", grad_to="blue2")
    add_rect(slide, 0, 269.4, th.page_w(), 1.2, th, fill="paper")

    add_text(slide, 60, 174, 840, 46, page.get("title", ""), th,
             size="cover", color="paper", bold=True, align=CENTER)
    add_text(slide, 60, 220, 840, 46, page.get("subtitle", ""), th,
             size="h2", color="paper", align=CENTER)
    add_text(slide, 60, 344, 840, 48, page.get("author", ""), th,
             size="lead", color="ink", bold=True, align=CENTER)
    add_text(slide, 60, 385, 840, 46, page.get("thesis", ""), th,
             size="h2", color="blue", align=CENTER)
    add_text(slide, 60, 436, 840, 42, page.get("keywords", ""), th,
             size="small", color="faint", align=CENTER)


def compare(slide, page: dict, th: Theme, n: int) -> None:
    """双列对比表：左行标签窄列 + 两个 360pt 宽的数据列 + 底部通栏结论。"""
    chrome(slide, page, th, n)

    x0 = th.grid("margin_x")
    col_w = 360.0
    cols = page["cols"]
    label_w = 150.0
    head_y, head_h = 97.5, 42.1
    row_y0, row_h, pitch = 145.5, 66.1, 72.0

    # 左上角“维度”只写文字，不画块
    add_text(slide, x0, head_y, label_w, head_h, page.get("corner", "维度"), th,
             size="h3", color="muted", align=LEFT, inset_l=21.9)

    for i, label in enumerate(cols):
        cx = x0 + label_w + i * col_w
        add_rect(slide, cx, head_y, col_w, head_h, th,
                 fill="ink" if i == 0 else "blue")
        add_text(slide, cx, head_y, col_w, head_h, label, th,
                 size="h2", color="paper", bold=True, align=CENTER)

    for r, row in enumerate(page["rows"]):
        ry = row_y0 + r * pitch
        bg = "panel" if r % 2 == 0 else "paper"
        # 行标签列：只有底色，没有描边
        add_rect(slide, x0, ry, label_w, row_h, th, fill=bg)
        add_text(slide, x0, ry, label_w, row_h, row[0], th,
                 size="h3", color="ink", bold=True, align=LEFT, inset_l=21.9)
        for i in range(2):
            cx = x0 + label_w + i * col_w
            value = row[i + 1] if i + 1 < len(row) else ""
            add_rect(slide, cx, ry, col_w, row_h, th, fill=bg, line="line", line_w=0.6)
            add_text(slide, cx, ry, col_w, row_h, value, th,
                     size="body", color="text", align=LEFT, inset_l=21.9)

    if page.get("takeaway"):
        add_rect(slide, x0, 442.5, th.grid("content_w"), 54.1, th, fill="panel")
        add_text(slide, x0, 442.5, th.grid("content_w"), 54.1, page["takeaway"], th,
                 size="body", color="text", align=LEFT, inset_l=26.4)


def section(slide, page: dict, th: Theme, n: int) -> None:
    """板块导航：左侧深色大块（编号 + 大标题 + 一句注解 + 三条要点）+ 右侧留白插图位 + 底部蓝条一句过场。"""
    chrome(slide, page, th, n)

    add_rect(slide, 45, 84, 870, 315, th, fill="ink", grad_to="ink2")
    if page.get("image"):
        slide.shapes.add_picture(page["image"], Pt(519), Pt(106.5), Pt(396), Pt(226.5))
    # 没有配图就整块留深色，不要画个白框占位——空白块看起来像渲染失败

    add_text(slide, 45, 122, 460, 36, page.get("tag", ""), th,
             size="lead", color="paper", inset_l=44.2)
    add_text(slide, 45, 166, 470, 60, page.get("title2", ""), th,
             size="display", color="paper", bold=True, inset_l=43.5)
    add_text(slide, 45, 228, 470, 38, page.get("lede", ""), th,
             size="sub", color="paper", inset_l=44)

    for i, line in enumerate(page.get("bullets", [])[:3]):
        cy = 309 + i * 34.5
        add_text(slide, 45, cy - 15, 470, 30, line, th,
                 size="h2", color="paper", inset_l=44)

    if page.get("meta_line"):
        add_text(slide, 640, 356, 217, 34, page["meta_line"], th,
                 size="small", color="paper", align=RIGHT)

    add_rect(slide, 45, 417, 870, 46.6, th, fill="blue")
    add_text(slide, 45, 417, 870, 46.6, page.get("punch", ""), th,
             size="h2", color="paper", align=CENTER)


def cards(slide, page: dict, th: Theme, n: int) -> None:
    """三栏编号卡 + 底部要点条：用于“三件事/三步/三指标”这类并列结构。"""
    chrome(slide, page, th, n)

    x0, dx, w = 45.0, 294.7, 279.8
    y, h = 112.5, 225.1
    items = page["items"][:3]

    for i, item in enumerate(items):
        cx = x0 + i * dx
        add_rect(slide, cx, y, w, h, th,
                 fill="panel" if i % 2 == 0 else "paper", line="line", line_w=0.75,
                 radius=th.grid("card_radius"), shadow=True)
        add_rect(slide, cx + 114.4, 132, 51, 51, th, fill="ink", oval=True)
        add_text(slide, cx + 114.4, 132, 51, 51, str(item.get("n", i + 1)), th,
                 size="num", color="paper", bold=True, align=CENTER)
        add_text(slide, cx, 196, w, 40, item.get("head", ""), th,
                 size="h2", color="ink", bold=True, align=CENTER)
        for j, line in enumerate(item.get("lines", [])[:3]):
            add_text(slide, cx, 247 + j * 30, w, 26, line, th,
                     size="body", color="text", inset_l=29.4)

    if page.get("note"):
        add_rect(slide, 45, 360, 870, 150, th, fill="paper", line="line", line_w=0.75,
                 radius=th.grid("card_radius"))
        accent(slide, 360, 150, th)
        add_text(slide, 45, 368, 870, 34, page["note"].get("head", ""), th,
                 size="h2", color="ink", bold=True, inset_l=26.4)
        for j, line in enumerate(page["note"].get("lines", [])[:3]):
            cy = 420 + j * 30
            add_rect(slide, 71.5, cy - 3, 6, 6, th, fill="ink")
            add_text(slide, 45, cy - 13, 800, 26, line, th,
                     size="body", color="text", inset_l=45.9)


def concept(slide, page: dict, th: Theme, n: int) -> None:
    """概念卡：左侧四条编号定义（中文 + 小号英文 + 一句解释），右侧一句话记住侧栏，底部一句话压轴。"""
    chrome(slide, page, th, n)

    y0, pitch, h, w = 97.5, 90.0, 75.1, 525.0
    for i, item in enumerate(page["items"][:4]):
        y = y0 + i * pitch
        add_rect(slide, 45, y, w, h, th, fill="panel")
        accent(slide, y, h, th)
        add_rect(slide, 72, y + 22.5, 30, 30, th, fill="ink", radius=15)
        add_text(slide, 72, y + 22.5, 30, 30, str(i + 1), th,
                 size="h3", color="paper", align=CENTER)
        add_runs(slide, 45, y + 5.2, w, 40, [
            (item.get("head", ""), "lead", "ink", True),
            ("   " + item["en"], "small", "muted", False),
        ], th, inset_l=74.2)
        add_text(slide, 45, y + 39.5, w, 28, item.get("sub", ""), th,
                 size="small", color="text", inset_l=74.2)

    note = page.get("note", {})
    if note:
        add_rect(slide, 592.5, 97.5, 322.5, 345.1, th, fill="panel", line="line")
        add_text(slide, 592.5, 108, 322.5, 24, note.get("head", ""), th,
                 size="h2", color="ink", bold=True, inset_l=21.9)
        y = 140.0
        for group in note.get("groups", []):
            for line in group:
                add_text(slide, 592.5, y, 322.5, 28, line, th,
                         size="small", color="text", inset_l=22)
                y += 30
            y += 30

    if page.get("punch"):
        add_rect(slide, 45, 459, 870, 43.6, th, fill="blue")
        add_text(slide, 45, 459, 870, 43.6, page["punch"], th,
                 size="h3", color="paper", align=CENTER)


def flow(slide, page: dict, th: Theme, n: int) -> None:
    """流程图：一排五格（当前格深色）+ 说明面板 + 底部蓝色结论带。"""
    chrome(slide, page, th, n)

    if page.get("subhead"):
        add_text(slide, 45, 80, 600, 26, page["subhead"], th,
                 size="h2", color="blue", inset_l=0)

    active = int(page.get("active", 1)) - 1
    x0, pitch, w, y, h = 45.0, 173.24, 162.0, 126.0, 112.6
    for i, st in enumerate(page.get("stages", [])[:5]):
        x = x0 + i * pitch
        on = i == active
        add_rect(slide, x, y, w, h, th,
                 fill="ink" if on else "panel", line=None if on else "line",
                 radius=th.grid("card_radius"))
        add_text(slide, x, 150, w, 30, st.get("name", ""), th,
                 size="h2", color="paper" if on else "ink", bold=True, align=CENTER)
        add_text(slide, x, 176, w, 28, st.get("sub", ""), th,
                 size="small", color="paper" if on else "muted", align=CENTER)
        if on and st.get("chip"):
            add_rect(slide, x + 43.5, 211.5, 75, 21.1, th, fill="paper", radius=10.5)
            add_text(slide, x + 43.5, 211.5, 75, 21.1, st["chip"], th,
                     size="caption", color="ink", align=CENTER)

    if page.get("note"):
        add_rect(slide, 45, 262.5, 870, 132.1, th, fill="panel", line="line",
                 radius=th.grid("card_radius"))
        add_text(slide, 45, 270, 870, 28, page["note"].get("head", ""), th,
                 size="h2", color="ink", bold=True, inset_l=26.4)
        for j, line in enumerate(page["note"].get("lines", [])[:3]):
            cy = 322 + j * 27
            add_rect(slide, 71.5, cy - 3, 6, 6, th, fill="ink")
            add_text(slide, 45, cy - 13, 800, 26, line, th,
                     size="body", color="text", inset_l=45.9)

    if page.get("punch"):
        add_rect(slide, 45, 405, 870, 90, th, fill="blue")
        head, tail = page["punch"], page.get("punch_sub", "")
        add_text(slide, 45, 412, 870, 40, head, th,
                 size="h2", color="paper", align=CENTER)
        add_text(slide, 45, 448, 870, 32, tail, th,
                 size="body", color="paper", align=CENTER)


def takeaway(slide, page: dict, th: Theme, n: int) -> None:
    """小结页：六格链路条（标出当前位置）+ 四句话面板 + 一句收束。"""
    chrome(slide, page, th, n)

    if page.get("subhead"):
        add_text(slide, 45, 100, 700, 26, page["subhead"], th,
                 size="h2", color="blue")

    active = int(page.get("active", 1)) - 1
    x0, pitch, w, y, h = 45.0, 147.0, 133.5, 139.5, 82.5
    for i, step in enumerate(page.get("steps", [])[:6]):
        x = x0 + i * pitch
        on = i == active
        add_rect(slide, x, y, w, h, th,
                 fill="ink" if on else "panel", line=None if on else "line",
                 radius=th.grid("card_radius"))
        add_text(slide, x, 158, w, 28, step.get("name", ""), th,
                 size="body", color="paper" if on else "muted", align=CENTER)
        if step.get("tag"):
            add_text(slide, x, 186, w, 26, step["tag"], th,
                     size="caption", color="paper" if on else "muted", align=CENTER)

    add_rect(slide, 45, 261, 870, 223.6, th, fill="paper", line="line",
             radius=th.grid("card_radius"))
    accent(slide, 261, 223.6, th)
    add_text(slide, 45, 272, 870, 30, page.get("head", ""), th,
             size="h2", color="ink", bold=True, inset_l=26.4)
    for j, line in enumerate(page.get("lines", [])[:4]):
        cy = 324 + j * 33
        add_rect(slide, 71.5, cy - 3, 6, 6, th, fill="ink")
        add_text(slide, 45, cy - 13, 800, 26, line, th,
                 size="h3", color="text", inset_l=45.9)
    if page.get("closing"):
        add_text(slide, 45, 446, 870, 28, page["closing"], th,
                 size="h3", color="blue", inset_l=26.4)


def map_page(slide, page: dict, th: Theme, n: int) -> None:
    """本讲地图：六条编号板块 + 右侧本讲主线 + 底部六格链路条（标出本讲位置）。"""
    chrome(slide, page, th, n)

    y0, pitch, h, w = 84.0, 51.0, 46.6, 607.5
    for i, item in enumerate(page.get("items", [])[:6]):
        y = y0 + i * pitch
        add_rect(slide, 45, y, w, h, th, fill="panel")
        add_rect(slide, 70.5, y + 9.7, 27.1, 27, th, fill="ink", radius=13.5)
        add_text(slide, 70.5, y + 9.7, 27.1, 27, str(i + 1), th,
                 size="h3", color="paper", align=CENTER)
        add_text(slide, 45, y + 2, w, 26, item.get("head", ""), th,
                 size="h2s", color="ink", bold=True, inset_l=66.9)
        add_text(slide, 45, y + 21, w, 22, item.get("sub", ""), th,
                 size="caption", color="muted", inset_l=67)

    note = page.get("note", {})
    if note:
        add_rect(slide, 667.4, 84, 247.6, 301.6, th, fill="panel", line="line",
                 radius=th.grid("card_radius"))
        add_text(slide, 667.4, 94, 247.6, 28, note.get("head", ""), th,
                 size="h2s", color="ink", bold=True, inset_l=19)
        y = 128.0
        for line in note.get("lines", []):
            if not line:
                y += 31.4
                continue
            add_text(slide, 667.4, y, 247.6, 26, line, th,
                     size="small", color="text", inset_l=19.1)
            y += 31.4

    if page.get("subhead"):
        add_text(slide, 45, 386, 700, 22, page["subhead"], th,
                 size="h2s", color="blue")

    active = int(page.get("active", 1)) - 1
    steps = page.get("steps", [])[:6]
    for i, step in enumerate(steps):
        x = 45 + i * 146.24
        on = i == active
        add_rect(slide, x, 417, 138.8, 48, th,
                 fill="ink" if on else "panel", line=None if on else "line",
                 radius=th.grid("card_radius"))
        add_text(slide, x, 417, 138.8, 48, step, th,
                 size="body", color="paper" if on else "muted", align=CENTER)
        if on and page.get("active_tag"):
            add_text(slide, x - 20, 466, 178.8, 22, page["active_tag"], th,
                     size="caption", color="mark", align=CENTER)


def code(slide, page: dict, th: Theme, n: int) -> None:
    """代码页：左边深色代码块，右边运行结果，底部逐行解释（琥珀色竖条）。"""
    chrome(slide, page, th, n)

    if page.get("subhead"):
        add_text(slide, 45, 76, 700, 22, page["subhead"], th,
                 size="h2s", color="blue")

    add_rect(slide, 45, 117, 420, 168, th, fill="code", radius=th.grid("card_radius"))
    add_text(slide, 45, 117, 420, 168, page.get("code", ""), th,
             size="code", color="paper", font_kind="mono", inset_l=26.4, inset_t=13,
             anchor=MSO_ANCHOR.TOP, line_spacing=1.32)

    add_rect(slide, 495, 117, 420, 168, th, fill="panel", line="line",
             radius=th.grid("card_radius"))
    if page.get("image"):
        slide.shapes.add_picture(page["image"], Pt(507), Pt(129), Pt(396), Pt(144))
    elif page.get("caption"):
        add_text(slide, 495, 117, 420, 168, page["caption"], th,
                 size="small", color="muted", align=CENTER, inset_l=20, inset_r=20)

    if page.get("note"):
        add_rect(slide, 45, 306, 870, 186, th, fill="panel")
        add_rect(slide, 45, 306, th.grid("accent_w"), 186, th, fill="amber")
        add_text(slide, 45, 316, 870, 30, page["note"].get("head", ""), th,
                 size="h2", color="ink", bold=True, inset_l=26.3)
        for j, line in enumerate(page["note"].get("lines", [])[:4]):
            add_text(slide, 45, 352 + j * 28.5, 870, 26, line, th,
                     size="small", color="text", inset_l=26.5)


def chart(slide, page: dict, th: Theme, n: int) -> None:
    """图表页：左边一张图（带衬板），右上代码片段，底部深色块写什么时候用这张图。"""
    chrome(slide, page, th, n)

    if page.get("subhead"):
        add_text(slide, 45, 76, 700, 22, page["subhead"], th,
                 size="h2s", color="blue")

    add_rect(slide, 45, 118.5, 495, 225.1, th, fill="panel", line="line",
             radius=th.grid("card_radius"))
    if page.get("image"):
        slide.shapes.add_picture(page["image"], Pt(79.1), Pt(148.1), Pt(441.9), Pt(183.9))
    else:
        add_text(slide, 45, 118.5, 495, 225.1, page.get("caption", "图"), th,
                 size="small", color="muted", align=CENTER)

    if page.get("code"):
        add_rect(slide, 570, 118.5, 345, 125.2, th, fill="code",
                 radius=th.grid("card_radius"))
        add_text(slide, 570, 118.5, 345, 125.2, page["code"], th,
                 size="code", color="paper", font_kind="mono", inset_l=22, inset_t=12,
                 anchor=MSO_ANCHOR.TOP, line_spacing=1.32)

    if page.get("note"):
        add_rect(slide, 45, 363, 870, 129, th, fill="ink", radius=th.grid("card_radius"), grad_to="ink2")
        add_text(slide, 45, 372, 870, 28, page["note"].get("head", ""), th,
                 size="h2s", color="paper", bold=True, inset_l=26.4)
        for j, line in enumerate(page["note"].get("lines", [])[:2]):
            add_text(slide, 45, 404 + j * 27, 870, 24, line, th,
                     size="small", color="paper", inset_l=26.5)


def task(slide, page: dict, th: Theme, n: int) -> None:
    """任务页：左随堂、右课后两张对照卡，底部一条必写声明。"""
    chrome(slide, page, th, n)

    cards = page.get("items", [])[:2]
    for i, item in enumerate(cards):
        x = 45 if i == 0 else 490.5
        w = 424.6
        dark = i == 1
        add_rect(slide, x, 84, w, 225, th,
                 fill="ink" if dark else "panel", line=None if dark else "line",
                 radius=th.grid("card_radius"), shadow=not dark,
                 grad_to="ink2" if dark else None)
        add_rect(slide, x + 22.5, 105, 33.1, 33.1, th,
                 fill="paper" if dark else "blue", radius=6)
        add_text(slide, x + 22.5, 105, 33.1, 33.1, str(i + 1), th,
                 size="h3", color="ink" if dark else "paper", align=CENTER)
        add_text(slide, x, 104, w, 26, item.get("head", ""), th,
                 size="h2", color="paper" if dark else "ink", bold=True, inset_l=69.8)
        for j, line in enumerate(item.get("lines", [])[:3]):
            add_text(slide, x, 142.6 + j * 30, w - 40, 26, line, th,
                     size="body", color="paper" if dark else "text", inset_l=21.9)
        if item.get("meta"):
            add_text(slide, x, 245, w - 40, 24, item["meta"], th,
                     size="small", color="paper" if dark else "blue", inset_l=21.9)
        if item.get("foot"):
            add_text(slide, x, 270, w - 40, 24, item["foot"], th,
                     size="caption", color="paper" if dark else "muted", inset_l=21.9)

    note = page.get("note", {})
    if note:
        add_rect(slide, 45, 324, 870, 160.6, th, fill="panel", line="line",
                 radius=th.grid("card_radius"))
        add_text(slide, 45, 332, 870, 28, note.get("head", ""), th,
                 size="h2s", color="ink", bold=True, inset_l=26.4)
        for i, col in enumerate(note.get("options", [])[:2]):
            x = 72 if i == 0 else 483
            add_text(slide, x, 376, 390, 24, col.get("label", ""), th,
                     size="small", color="blue", inset_l=17.5)
            add_text(slide, x, 402, 390, 24, col.get("line", ""), th,
                     size="caption", color="text", inset_l=17.5)
            add_text(slide, x, 428, 390, 24, col.get("foot", ""), th,
                     size="caption", color="muted", inset_l=17.5)


def next_page(slide, page: dict, th: Theme, n: int) -> None:
    """预告页：上半深色块讲下一讲是什么，下半两栏课前准备 / 带着问题回来。"""
    chrome(slide, page, th, n)

    add_rect(slide, 45, 91.5, 870, 217.5, th, fill="ink")
    add_text(slide, 45, 112, 400, 26, page.get("tag", ""), th,
             size="h2", color="paper", inset_l=26.3)
    add_text(slide, 45, 143, 820, 46, page.get("title2", ""), th,
             size="display_s", color="paper", bold=True, inset_l=25.7)
    for j, line in enumerate(page.get("lines", [])[:2]):
        add_text(slide, 45, 196 + j * 30.5, 830, 26, line, th,
                 size="h2s", color="paper", inset_l=26.4)
    if page.get("foot"):
        add_text(slide, 45, 263, 830, 24, page["foot"], th,
                 size="small", color="paper", inset_l=26.5)

    for i, card in enumerate(page.get("cards", [])[:2]):
        x = 45 if i == 0 else 490.5
        add_rect(slide, x, 328.5, 424.6, 156.1, th,
                 fill="panel" if i == 0 else "paper", line="line",
                 radius=th.grid("card_radius"))
        add_text(slide, x, 340, 424.6, 26, card.get("head", ""), th,
                 size="h2s", color="ink", bold=True, inset_l=21.9)
        for j, line in enumerate(card.get("lines", [])[:3]):
            last = j == len(card["lines"][:3]) - 1
            add_text(slide, x, 367.6 + j * 30, 424.6 - 40, 26, line, th,
                     size="body", color="blue" if (last and card.get("accent_last")) else "text",
                     inset_l=21.9)


REGISTRY = {
    "cover": cover,
    "compare": compare,
    "section": section,
    "cards": cards,
    "concept": concept,
    "flow": flow,
    "takeaway": takeaway,
    "map": map_page,
    "code": code,
    "chart": chart,
    "task": task,
    "next": next_page,
}
