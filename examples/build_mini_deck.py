# -*- coding: utf-8 -*-
"""生成 3 页示例 deck（examples/mini-deck.pptx），用来自检工具链。

用法：
  python examples/build_mini_deck.py [--out examples/mini-deck.pptx]

坐标契约同 tools/json2pptx.py：画布 1280×720 px(96dpi)，pt = px × 0.75。
规格（调色板/进度条几何/备注字数）见 examples/deck-rules.json，闸门用 --rules 读同一份。
"""
import argparse, hashlib, os, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "tools"))

from pptx import Presentation                       # noqa: E402
from pptx.oxml.ns import qn                          # noqa: E402
from json2pptx import add_rect, add_text, add_text_center, emu   # noqa: E402

BG, INK, ACCENT, CYAN = "#120E18", "#F4F0E6", "#FFCE4D", "#3FB9C9"
MUTED, LINE, PANEL = "#A79FB8", "#3E2F52", "#241A2E"
CANVAS = (1280, 720)
FONT = "Microsoft YaHei"
PROG = {"y": 672, "x0": 948, "w": 16, "h": 8, "gap": 5, "cells": 13}

PAGES = [
    {"tag": "EP.01 · 封面", "num": "01", "title": "示例 deck",
     "lines": ["三页骨架，用来自检工具链", "闸门通过即说明环境就绪"], "on": [1],
     "notes": "开场先说明这页只是示例，用来验证环境与闸门是否打通。讲的时候不必念标题，直接交代两件事：其一，这份文件是脚本自动生成的；其二，只有后面两道检查都跑通，才算安装成功，否则先修环境再谈内容。"},
    {"tag": "EP.02 · 内容页", "num": "02", "title": "一页内容长什么样",
     "lines": ["标题、要点、页脚、进度条各就位", "画布 1280×720 px，转 pt 即乘 0.75",
               "所有文字都是可编辑文本框", "改这里，再跑一遍闸门"], "on": [2],
     "notes": "这页讲结构：标题区、要点区、页脚与进度条各有固定位置，改动任何一处都要回到同一份规格文件。强调两件事，一是文字全部是可编辑文本框，二是坐标以像素为单位，换算成 pt 时统一乘零点七五，别手算。"},
    {"tag": "EP.03 · 收束", "num": "03", "title": "替换成你的内容",
     "lines": ["把已核实的事实写进页面", "规格冻结后再批量生成"], "on": [3],
     "notes": "收束页只做两件事：提醒事实要先核实再上屏，提醒规格要先冻结再批量生产。讲完可以现场改一处文字，故意留一个不合规的地方，再跑一次闸门，让大家看到检查是真的会拦，而不是摆设。"},
]


def set_font(run, name):
    """latin 与 ea 两个槽都写死，避免渲染端回落到主题字体。"""
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", name)


def page(prs, p):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_rect(s, 0, 0, *CANVAS, fill=BG)
    add_rect(s, 62, 96, 1156, 2, fill=LINE)
    for b in ({"x": 62, "y": 56, "w": 700, "h": 28, "text": p["tag"], "fontSize": 15, "color": CYAN, "lineHeight": 1.0},
              {"x": 1080, "y": 40, "w": 138, "h": 80, "text": p["num"], "fontSize": 56, "color": MUTED,
               "align": "right", "lineHeight": 1.0},
              {"x": 62, "y": 120, "w": 980, "h": 70, "text": p["title"], "fontSize": 42, "color": INK,
               "bold": True, "lineHeight": 1.15}):
        set_font(add_text(s, b, FONT).text_frame.paragraphs[0].runs[0], FONT)
    y = 210
    for k, line in enumerate(p["lines"], 1):
        add_rect(s, 62, y, 44, 44, fill=PANEL, line=ACCENT, line_w=1.5)
        set_font(add_text_center(s, 62, y, 44, 44, "%02d" % k, 20, ACCENT, FONT).text_frame.paragraphs[0].runs[0], FONT)
        tb = add_text(s, {"x": 126, "y": y + 6, "w": 900, "h": 34, "text": line,
                          "fontSize": 22, "color": INK, "lineHeight": 1.2}, FONT)
        set_font(tb.text_frame.paragraphs[0].runs[0], FONT)
        y += 62
    foot = add_text(s, {"x": 62, "y": 668, "w": 700, "h": 24, "text": "示例页 · <项目名>",
                        "fontSize": 14, "color": MUTED, "lineHeight": 1.0}, FONT)
    set_font(foot.text_frame.paragraphs[0].runs[0], FONT)
    for c in range(PROG["cells"]):
        x = PROG["x0"] + c * (PROG["w"] + PROG["gap"])
        lit = (c + 1) in p["on"]
        add_rect(s, x, PROG["y"], PROG["w"], PROG["h"],
                 fill=(ACCENT if lit else None), line=(ACCENT if lit else LINE), line_w=1.0)
    s.notes_slide.notes_text_frame.text = p["notes"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=os.path.join(HERE, "mini-deck.pptx"))
    a = ap.parse_args()
    prs = Presentation()
    prs.slide_width, prs.slide_height = emu(CANVAS[0]), emu(CANVAS[1])
    for p in PAGES:
        page(prs, p)
    prs.save(a.out)
    b = open(a.out, "rb").read()
    print('{"out": "%s", "bytes": %d, "sha1": "%s", "slides": %d}'
          % (a.out.replace("\\", "/"), len(b), hashlib.sha1(b).hexdigest().upper(), len(PAGES)))


if __name__ == "__main__":
    main()