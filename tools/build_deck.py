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


def chrome(s, P, spec, idx, total):
    pal, m = spec["palette"], spec["meta"]
    font = m.get("font", "Microsoft YaHei")
    add_rect(s, 0, 0, *spec["meta"]["canvas"], fill=pal["bg"])
    add_rect(s, 62, 96, 1156, 2, fill=pal["line"])
    if P.get("tag"):
        _text(s, {"x": 62, "y": 56, "w": 760, "h": 28, "text": P["tag"],
                  "fontSize": 15, "color": pal["info"], "lineHeight": 1.0}, font, pal["info"])
    _text(s, {"x": 1040, "y": 40, "w": 178, "h": 80, "text": "%02d" % idx,
              "fontSize": 56, "color": pal["muted"], "align": "right", "lineHeight": 1.0},
          font, pal["muted"])
    if spec.get("footer"):
        _text(s, {"x": 62, "y": 668, "w": 760, "h": 24, "text": spec["footer"],
                  "fontSize": 14, "color": pal["muted"], "lineHeight": 1.0}, font, pal["muted"])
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
    _text(s, {"x": 62, "y": 250, "w": 1040, "h": 110, "text": P.get("title", ""),
              "fontSize": 54, "color": pal["ink"], "bold": True, "lineHeight": 1.15},
          font, pal["ink"])
    if P.get("subtitle"):
        _text(s, {"x": 62, "y": 380, "w": 1040, "h": 80, "text": P["subtitle"],
                  "fontSize": 24, "color": pal["muted"], "lineHeight": 1.3}, font, pal["muted"])
    if P.get("lines"):
        y = 480
        for ln in P["lines"]:
            _text(s, {"x": 62, "y": y, "w": 1040, "h": 34, "text": ln,
                      "fontSize": 20, "color": pal["info"], "lineHeight": 1.2}, font, pal["info"])
            y += 40


def lay_section(s, P, spec, idx, total):
    pal = spec["palette"]; font = spec["meta"]["font"]
    chrome(s, P, spec, idx, total)
    _text(s, {"x": 62, "y": 200, "w": 300, "h": 160, "text": P.get("num", "%02d" % idx),
              "fontSize": 120, "color": pal["warm"], "bold": True, "lineHeight": 1.0},
          font, pal["warm"])
    _text(s, {"x": 62, "y": 380, "w": 1100, "h": 90, "text": P.get("title", ""),
              "fontSize": 44, "color": pal["ink"], "bold": True, "lineHeight": 1.2},
          font, pal["ink"])
    if P.get("subtitle"):
        _text(s, {"x": 62, "y": 490, "w": 1100, "h": 60, "text": P["subtitle"],
                  "fontSize": 22, "color": pal["muted"], "lineHeight": 1.3}, font, pal["muted"])


def _bullets(s, P, spec, items, x, y, w, dot_color):
    pal = spec["palette"]; font = spec["meta"]["font"]
    for k, line in enumerate(items, 1):
        add_rect(s, x, y, 44, 44, fill=pal["panel"], line=dot_color, line_w=1.5)
        _text(s, {"x": x, "y": y, "w": 44, "h": 44, "text": "%02d" % k, "fontSize": 20,
                  "color": dot_color, "align": "center", "lineHeight": 1.0}, font, dot_color)
        _text(s, {"x": x + 64, "y": y + 6, "w": w - 64, "h": 34, "text": line,
                  "fontSize": 22, "color": pal["ink"], "lineHeight": 1.2}, font, pal["ink"])
        y += 62
    return y


def lay_bullets(s, P, spec, idx, total):
    pal = spec["palette"]; font = spec["meta"]["font"]
    chrome(s, P, spec, idx, total)
    _text(s, {"x": 62, "y": 120, "w": 980, "h": 70, "text": P.get("title", ""),
              "fontSize": 42, "color": pal["ink"], "bold": True, "lineHeight": 1.15},
          font, pal["ink"])
    _bullets(s, P, spec, P.get("items", []), 62, 210, 1000, pal["accent"])


def lay_two_col(s, P, spec, idx, total):
    pal = spec["palette"]; font = spec["meta"]["font"]
    chrome(s, P, spec, idx, total)
    _text(s, {"x": 62, "y": 120, "w": 1100, "h": 70, "text": P.get("title", ""),
              "fontSize": 42, "color": pal["ink"], "bold": True, "lineHeight": 1.15},
          font, pal["ink"])
    for label, key, x, color in (("左栏", "left", 62, pal["accent"]), ("右栏", "right", 680, pal["info"])):
        if P.get(label + "_title"):
            _text(s, {"x": x, "y": 208, "w": 520, "h": 34, "text": P[label + "_title"],
                      "fontSize": 20, "color": color, "bold": True, "lineHeight": 1.1},
                  font, color)
        _bullets(s, P, spec, P.get(key, []), x, 256, 520, color)


def lay_quote(s, P, spec, idx, total):
    pal = spec["palette"]; font = spec["meta"]["font"]
    chrome(s, P, spec, idx, total)
    add_rect(s, 62, 230, 6, 220, fill=pal["warm"])
    _text(s, {"x": 96, "y": 210, "w": 1040, "h": 260, "text": P.get("text", ""),
              "fontSize": 34, "color": pal["ink"], "lineHeight": 1.4}, font, pal["ink"])
    if P.get("source"):
        _text(s, {"x": 96, "y": 490, "w": 1040, "h": 34, "text": "— " + P["source"],
                  "fontSize": 18, "color": pal["muted"], "lineHeight": 1.0}, font, pal["muted"])


def lay_end(s, P, spec, idx, total):
    pal = spec["palette"]; font = spec["meta"]["font"]
    chrome(s, P, spec, idx, total)
    _text(s, {"x": 62, "y": 260, "w": 1100, "h": 100, "text": P.get("title", ""),
              "fontSize": 48, "color": pal["ink"], "bold": True, "lineHeight": 1.2},
          font, pal["ink"])
    y = 380
    for ln in P.get("lines", []):
        _text(s, {"x": 62, "y": y, "w": 1100, "h": 36, "text": ln,
                  "fontSize": 22, "color": pal["info"], "lineHeight": 1.2}, font, pal["info"])
        y += 46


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
