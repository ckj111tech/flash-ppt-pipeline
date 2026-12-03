# -*- coding: utf-8 -*-
"""flash-html-sample/v1 layout JSON -> 原生可编辑 pptx（1 页原型 v0.1）

坐标契约：画布 1280×720 px（96dpi）；pt = px × 0.75；画布 = 13.333in × 7.5in。
文字一律用真文本框（可编辑），不转图片；装饰（页眉线/序号块/进度条/页脚）用形状或文本框绘制。
用法：
  python json2pptx.py --json sample-page02-layout.json --out sample-page02.pptx [--font Zpix]
"""
import argparse, json, io, sys, hashlib, os
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

PX = 914400 / 96.0          # 96dpi -> EMU per px
CANVAS_W, CANVAS_H = 1280, 720
ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}


def emu(px):
    return Emu(int(round(px * PX)))


def hexrgb(s):
    s = (s or "#000000").lstrip("#")
    return RGBColor.from_string(s.upper()[:6])


def add_text(slide, b, font_name):
    x = emu(b["x"]); y = emu(b["y"])
    w = emu(max(8, b.get("w") or 200))
    h = emu(max(8, b.get("h") or round((b.get("fontSize", 20) * (b.get("lineHeight", 1.3)) * 1.6))))
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP
    lines = (b.get("text") or "").split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = ALIGN.get(b.get("align") or "left", PP_ALIGN.LEFT)
        p.line_spacing = float(b.get("lineHeight") or 1.3)
        r = p.add_run()
        r.text = line
        f = r.font
        f.name = font_name
        f.size = Pt(round(b.get("fontSize", 20) * 0.75, 2))
        f.bold = bool(b.get("bold"))
        f.color.rgb = hexrgb(b.get("color"))
    return tb


def add_rect(slide, x, y, w, h, fill=None, line=None, line_w=1.0):
    from pptx.enum.shapes import MSO_SHAPE
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, emu(x), emu(y), emu(max(1, w)), emu(max(1, h)))
    sh.shadow.inherit = False
    if fill:
        sh.fill.solid(); sh.fill.fore_color.rgb = hexrgb(fill)
    else:
        sh.fill.background()
    if line:
        sh.line.color.rgb = hexrgb(line); sh.line.width = Pt(line_w)
    else:
        sh.line.fill.background()
    if sh.has_text_frame:
        sh.text_frame.text = ""
    return sh


def add_text_center(slide, x, y, w, h, text, size_px, color, font_name, bold=False):
    tb = add_text(slide, {"x": x, "y": y, "w": w, "h": h, "text": text, "fontSize": size_px,
                          "color": color, "align": "center", "bold": bold, "lineHeight": 1.0}, font_name)
    tf = tb.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    return tb


def build(data, out_path, font_name="Zpix", canvas=(CANVAS_W, CANVAS_H)):
    prs = Presentation()
    prs.slide_width = emu(canvas[0])
    prs.slide_height = emu(canvas[1])
    slide = prs.slides.add_slide(prs.slide_layouts[6])   # blank
    pal = data.get("palette") or {}
    # 背景
    add_rect(slide, 0, 0, canvas[0], canvas[1], fill=pal.get("bg", "#120E18"))
    d = data.get("decor") or {}
    if d.get("line"):
        L = d["line"]; add_rect(slide, L["x"], L["y"], L["w"], L.get("h", 2), fill=L.get("color", "#3E2F52"))
    if d.get("headerTag"):
        T = d["headerTag"]; add_text(slide, {"x": T["x"], "y": T["y"], "w": T.get("w", 600), "h": T.get("h", 30),
                                             "text": T["text"], "fontSize": T.get("fontSize", 15),
                                             "color": T.get("color", "#3FB9C9"), "align": "left", "lineHeight": 1.0}, font_name)
    if d.get("headerNum"):
        N = d["headerNum"]; add_text(slide, {"x": N["x"], "y": N["y"], "w": N.get("w", 160), "h": N.get("h", 80),
                                             "text": N["text"], "fontSize": N.get("fontSize", 56),
                                             "color": N.get("color", "#3E2F52"), "align": "right", "lineHeight": 1.0}, font_name)
    for it in d.get("idx") or []:
        add_rect(slide, it["x"], it["y"], it.get("size", 44), it.get("size", 44),
                 fill=it.get("fill", "#1A1326"), line=it.get("line", "#FFCE4D"), line_w=1.5)
        add_text_center(slide, it["x"], it["y"], it.get("size", 44), it.get("size", 44),
                        it["text"], it.get("fontSize", 22), it.get("color", "#FFCE4D"), font_name)
    if d.get("foot"):
        F = d["foot"]; add_text(slide, {"x": F["x"], "y": F["y"], "w": F.get("w", 500), "h": F.get("h", 24),
                                        "text": F["text"], "fontSize": F.get("fontSize", 14),
                                        "color": F.get("color", "#A79FB8"), "align": "left", "lineHeight": 1.0}, font_name)
    if d.get("progress"):
        P = d["progress"]; cell = P.get("cell", 14); gap = P.get("gap", 4); on = set(P.get("on") or [])
        for i in range(P.get("cells", 13)):
            x = P["x"] + i * (cell + gap)
            active = (i + 1) in on
            add_rect(slide, x, P["y"], cell, cell,
                     fill=(P.get("onFill", "#FFCE4D") if active else None),
                     line=(P.get("onFill", "#FFCE4D") if active else P.get("line", "#3E2F52")), line_w=1.0)
    # 文字块
    for b in data.get("blocks") or []:
        add_text(slide, b, font_name)
    prs.save(out_path)
    b = open(out_path, "rb").read()
    return {"out": out_path, "bytes": len(b), "sha1": hashlib.sha1(b).hexdigest().upper(),
            "slides": len(prs.slides.__iter__.__self__._sldIdLst), "font": font_name}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--json", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--font", default="Zpix")
    a = ap.parse_args()
    data = json.load(io.open(a.json, encoding="utf-8"))
    info = build(data, a.out, a.font)
    print(json.dumps(info, ensure_ascii=False))


if __name__ == "__main__":
    main()