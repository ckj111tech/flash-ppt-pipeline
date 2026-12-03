#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""deck-spec.json -> pptx（确定性生成，不含 AI）。

一份规格描述整份 deck：画布、调色板、字体、进度条、页脚、每页版式与文字。
本脚本只做"规格 -> 文件"，不做内容创作；内容由 Agent 产出到 deck-spec 里。

版式预设：cover / section / bullets / two_col / quote / end

用法：
  python tools/build_deck.py --spec examples/deck-spec.example.json --out out/deck.pptx

坐标契约：画布 1280x720 px(96dpi)，pt = px x 0.75（与 tools/json2pptx.py 相同）。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from pptx import Presentation          # noqa: E402
from pptx.oxml.ns import qn            # noqa: E402
from json2pptx import add_rect, add_text, add_text_center, emu   # noqa: E402

DEFAULT_SPEC = {
    "meta": {"canvas": [1280, 720], "font": "Microsoft YaHei"},
    "palette": {
        "bg": "#120E18", "panel": "#241A2E", "line": "#3E2F52", "ink": "#F4F0E6",
        "accent": "#FFCE4D", "warm": "#E2542B", "info": "#3FB9C9", "muted": "#A79FB8",
    },
    "progress": {"count": 13, "y": 672, "x0": 948, "w": 16, "h": 8, "gap": 5},
    "footer": "",
}


def set_font(run, name):
    """latin 与 ea 两个槽都显式写死，避免渲染端回落主题字体。"""
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", name)


def _text(s, box, font, color, size=None, bold=None):
    b = dict(box)
    b.setdefault("fontSize", size or 22)
    b.setdefault("color", color)
    if bold is not None:
        b.setdefault("bold", bold)
    tb = add_text(s, b, font)
    for p in tb.text_frame.paragraphs:
        for r in p.runs:
            set_font(r, font)
    return tb


def _rule(s, x, y, w, h, color):
    add_rect(s, x, y, w, h, fill=color)


def _dotgrid(s, x, y, cols, rows, color, cell=6, gap=14):
    """点阵装饰：纯几何，不进文字层，也就不参与对比度判定。"""
    for c in range(cols):
        for r in range(rows):
            add_rect(s, x + c * (cell + gap), y + r * (cell + gap), cell, cell, fill=color)


def _claim(s, spec, text, y=556):
    """底部一句话结论条：面板色底 + 品牌色左条。可选字段 claim。"""
    if not text:
        return
    pal = spec["palette"]; font = spec["meta"]["font"]
    add_rect(s, 62, y, 1016, 74, fill=pal["panel"])
    _rule(s, 62, y, 6, 74, pal["accent"])
    _text(s, {"x": 90, "y": y + 21, "w": 960, "h": 34, "text": text,
              "fontSize": 20, "color": pal["ink"], "lineHeight": 1.2}, font, pal["ink"])


def chrome(s, P, spec, idx, total):
    pal, m = spec["palette"], spec["meta"]
    font = m.get("font", "Microsoft YaHei")
    W, H = spec["meta"]["canvas"]
    add_rect(s, 0, 0, W, H, fill=pal["bg"])
    add_rect(s, 0, 0, W, 6, fill=pal["panel"])          # 顶部细带，给页面一个上边界
    add_rect(s, 62, 96, 1156, 1, fill=pal["line"])      # 页眉分割线
    add_rect(s, 62, 96, 120, 3, fill=pal["accent"])     # 品牌色短条
    if P.get("tag"):
        _text(s, {"x": 62, "y": 52, "w": 760, "h": 26, "text": P["tag"],
                  "fontSize": 15, "color": pal["info"], "lineHeight": 1.0}, font, pal["info"])
    _text(s, {"x": 1040, "y": 36, "w": 178, "h": 86, "text": "%02d" % idx,
              "fontSize": 64, "color": pal["muted"], "align": "right", "lineHeight": 1.0},
          font, pal["muted"])
    if spec.get("footer"):
        _rule(s, 62, 692, 6, 6, pal["accent"])          # 页脚引导方块
        _text(s, {"x": 78, "y": 684, "w": 700, "h": 22, "text": spec["footer"],
                  "fontSize": 13, "color": pal["muted"], "lineHeight": 1.0}, font, pal["muted"])
    pg = spec["progress"]
    for c in range(int(pg.get("count", 13))):
        x = pg["x0"] + c * (pg["w"] + pg["gap"])
        lit = (c + 1) == idx
        add_rect(s, x, pg["y"], pg["w"], pg["h"],
                 fill=(pal["accent"] if lit else None),
                 line=(pal["accent"] if lit else pal["line"]), line_w=1.0)


def lay_cover(s, P, spec, idx, total):
    pal = spec["palette"]; font = spec["meta"]["font"]
    chrome(s, P, spec, idx, total)
    _dotgrid(s, 940, 360, 9, 9, pal["line"], cell=6, gap=16)
    _rule(s, 62, 236, 72, 6, pal["accent"])
    _text(s, {"x": 62, "y": 262, "w": 820, "h": 200, "text": P.get("title", ""),
              "fontSize": 56, "color": pal["ink"], "bold": True, "lineHeight": 1.18},
          font, pal["ink"])
    if P.get("subtitle"):
        _text(s, {"x": 62, "y": 470, "w": 820, "h": 60, "text": P["subtitle"],
                  "fontSize": 24, "color": pal["muted"], "lineHeight": 1.35}, font, pal["muted"])
    if P.get("lines"):
        _rule(s, 62, 566, 240, 1, pal["line"])
        _text(s, {"x": 62, "y": 586, "w": 1000, "h": 30, "text": "    ·    ".join(P["lines"]),
                  "fontSize": 17, "color": pal["info"], "lineHeight": 1.2}, font, pal["info"])


def lay_section(s, P, spec, idx, total):
    pal = spec["palette"]; font = spec["meta"]["font"]
    chrome(s, P, spec, idx, total)
    _dotgrid(s, 900, 392, 8, 8, pal["line"], cell=6, gap=16)
    _rule(s, 900, 348, 26, 26, pal["warm"])
    _text(s, {"x": 62, "y": 196, "w": 420, "h": 120, "text": P.get("num", "%02d" % idx),
              "fontSize": 96, "color": pal["warm"], "bold": True, "lineHeight": 1.0},
          font, pal["warm"])
    _rule(s, 62, 330, 72, 6, pal["accent"])
    _text(s, {"x": 62, "y": 356, "w": 900, "h": 100, "text": P.get("title", ""),
              "fontSize": 46, "color": pal["ink"], "bold": True, "lineHeight": 1.2},
          font, pal["ink"])
    if P.get("subtitle"):
        _text(s, {"x": 62, "y": 470, "w": 900, "h": 70, "text": P["subtitle"],
                  "fontSize": 22, "color": pal["muted"], "lineHeight": 1.35}, font, pal["muted"])


def _bullets(s, P, spec, items, x, y, w, dot_color, step=72, chip=46, size=23):
    """编号块 = 实心方块（品牌色填充 + 底色字），比描边更醒目；条目间加细分割线。"""
    pal = spec["palette"]; font = spec["meta"]["font"]
    n = len(items)
    for k, line in enumerate(items, 1):
        add_rect(s, x, y, chip, chip, fill=dot_color)
        _text(s, {"x": x, "y": y + (chip - 26) // 2, "w": chip, "h": 26, "text": "%02d" % k,
                  "fontSize": 18, "color": pal["bg"], "bold": True, "align": "center",
                  "lineHeight": 1.0}, font, pal["bg"])
        _text(s, {"x": x + chip + 22, "y": y + 4, "w": w - chip - 22, "h": chip,
                  "text": line, "fontSize": size, "color": pal["ink"], "lineHeight": 1.2},
              font, pal["ink"])
        if k < n:
            _rule(s, x + chip + 22, y + chip + 12, w - chip - 22, 1, pal["line"])
        y += step
    return y


def lay_bullets(s, P, spec, idx, total):
    pal = spec["palette"]; font = spec["meta"]["font"]
    chrome(s, P, spec, idx, total)
    _text(s, {"x": 62, "y": 116, "w": 980, "h": 64, "text": P.get("title", ""),
              "fontSize": 40, "color": pal["ink"], "bold": True, "lineHeight": 1.15},
          font, pal["ink"])
    _rule(s, 62, 188, 48, 4, pal["accent"])
    _bullets(s, P, spec, P.get("items", []), 62, 232, 1010, pal["accent"])
    _claim(s, spec, P.get("claim"))


def lay_two_col(s, P, spec, idx, total):
    pal = spec["palette"]; font = spec["meta"]["font"]
    chrome(s, P, spec, idx, total)
    _text(s, {"x": 62, "y": 116, "w": 1100, "h": 64, "text": P.get("title", ""),
              "fontSize": 40, "color": pal["ink"], "bold": True, "lineHeight": 1.15},
          font, pal["ink"])
    _rule(s, 62, 188, 48, 4, pal["accent"])
    for label, key, x, cw, color in (("左栏", "left", 62, 450, pal["accent"]),
                                     ("右栏", "right", 680, 520, pal["info"])):
        _rule(s, x, 216, cw, 1, pal["line"])
        _rule(s, x, 216, 40, 3, color)
        if P.get(label + "_title"):
            _text(s, {"x": x, "y": 230, "w": cw, "h": 34, "text": P[label + "_title"],
                      "fontSize": 20, "color": color, "bold": True, "lineHeight": 1.1},
                  font, color)
        _bullets(s, P, spec, P.get(key, []), x, 286, cw, color, step=64, chip=36, size=21)
    _claim(s, spec, P.get("claim"))


def lay_quote(s, P, spec, idx, total):
    pal = spec["palette"]; font = spec["meta"]["font"]
    chrome(s, P, spec, idx, total)
    _rule(s, 62, 230, 96, 4, pal["warm"])          # 引文上方一条暖色短线代替巨大引号
    _rule(s, 62, 286, 6, 220, pal["accent"])
    _dotgrid(s, 1060, 340, 5, 5, pal["line"], cell=6, gap=16)
    _text(s, {"x": 100, "y": 278, "w": 900, "h": 250, "text": P.get("text", ""),
              "fontSize": 36, "color": pal["ink"], "lineHeight": 1.5}, font, pal["ink"])
    if P.get("source"):
        _text(s, {"x": 100, "y": 540, "w": 900, "h": 34, "text": "— " + P["source"],
                  "fontSize": 18, "color": pal["muted"], "align": "right", "lineHeight": 1.0},
              font, pal["muted"])


def lay_end(s, P, spec, idx, total):
    pal = spec["palette"]; font = spec["meta"]["font"]
    chrome(s, P, spec, idx, total)
    _text(s, {"x": 62, "y": 286, "w": 1156, "h": 110, "text": P.get("title", ""),
              "fontSize": 52, "color": pal["ink"], "bold": True, "align": "center",
              "lineHeight": 1.2}, font, pal["ink"])
    _rule(s, 592, 404, 96, 6, pal["accent"])
    y = 442
    for ln in P.get("lines", []):
        _text(s, {"x": 62, "y": y, "w": 1156, "h": 34, "text": ln,
                  "fontSize": 21, "color": pal["muted"], "align": "center", "lineHeight": 1.3},
              font, pal["muted"])
        y += 42


LAYOUTS = {"cover": lay_cover, "section": lay_section, "bullets": lay_bullets,
           "two_col": lay_two_col, "quote": lay_quote, "end": lay_end}


def build(spec, out_path):
    meta = spec["meta"]
    prs = Presentation()
    prs.slide_width, prs.slide_height = emu(meta["canvas"][0]), emu(meta["canvas"][1])
    pages = spec["pages"]
    for i, P in enumerate(pages, 1):
        layout = P.get("layout", "bullets")
        if layout not in LAYOUTS:
            raise SystemExit("未知版式 %r（页 %d），可用：%s" % (layout, i, ",".join(LAYOUTS)))
        s = prs.slides.add_slide(prs.slide_layouts[6])
        LAYOUTS[layout](s, P, spec, i, len(pages))
        if P.get("note"):
            s.notes_slide.notes_text_frame.text = P["note"]
    prs.save(out_path)
    b = open(out_path, "rb").read()
    return {"out": out_path.replace("\\", "/"), "bytes": len(b),
            "sha1": hashlib.sha1(b).hexdigest().upper(), "slides": len(pages)}


def load_spec(path):
    spec = json.loads(open(path, encoding="utf-8").read())
    merged = json.loads(json.dumps(DEFAULT_SPEC))
    for k, v in spec.items():
        if isinstance(v, dict) and isinstance(merged.get(k), dict):
            merged[k].update(v)
        else:
            merged[k] = v
    for key in ("meta", "palette", "progress", "pages"):
        if key not in merged:
            raise SystemExit("规格缺少字段：%s" % key)
    return merged


def main():
    ap = argparse.ArgumentParser(description="deck-spec.json -> pptx")
    ap.add_argument("--spec", required=True, help="deck 规格 JSON")
    ap.add_argument("--out", required=True, help="输出 pptx 路径")
    a = ap.parse_args()
    d = os.path.dirname(os.path.abspath(a.out))
    if d:
        os.makedirs(d, exist_ok=True)
    print(json.dumps(build(load_spec(a.spec), a.out), ensure_ascii=False))


if __name__ == "__main__":
    main()
