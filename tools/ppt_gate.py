# -*- coding: utf-8 -*-
r"""ppt_gate.py — PPT deck 自检闸门 v2.0 (2026-11-25)

v2 新增三开关：
  --ban-file <清单>        替换默认禁说清单（每行一条，# 注释）
  --stage sample|final     sample=样张段（只查风格与规格）｜final=成片段（查全部）
  --compare A.pptx B.pptx  双线一致性对比：页脚/基线/chevron/进度条/字体/图底色

用法：
  python ppt_gate.py --pptx "x.pptx" --stage final
  python ppt_gate.py --pptx "x.pptx" --stage sample --ban-file ban.txt
  python ppt_gate.py --png-dir "_build\\final_png"
  python ppt_gate.py --compare "A.pptx" "B.pptx" --out cmp.json

输出：stdout 单个 JSON {"pass":bool,"block":[...],"note":[...],"meta":{...}}
退出码：0 通过；1 有阻断/有差异/文件打不开/参数错误。
坐标口径：设计 px = EMU/9525（画布 1280x720 设计 px = 13.333x7.5in）。
"""
import argparse
import hashlib
import json
import os
import re
import sys
import time

DESIGN_W = 1280.0
DESIGN_H = 720.0
EMU_PX = 9525.0
TOL = 0.5

ALLOW_HEX = {
    "120E18", "241A2E", "3E2F52", "5A4570", "F4F0E6", "E2542B",
    "FFCE4D", "3FB9C9", "A79FB8", "7BD455", "0A0710",
}
BAN_HEX = {"1A1C2C", "EF8A3C", "2B2F4A", "3A4266", "0F1020"}
DEFAULT_BAN = ["挡下天雷", "一直不知道", "没人教他", "是他先把自己", "临终遗言"]
EXTRA_STRINGS = ["Fact IDs", "来源", "research.md", "出处"]
LEFT_COL_RIGHT = 520.0
PROG_Y = 672.0
PROG_X0 = 948.0
PROG_W, PROG_H, PROG_GAP = 16.0, 8.0, 5.0
CHEVRON_Y = 549.0
CHEVRON_WORDS = ("画面", "片中", "现实", "追问", "冲突", "行动", "收束")
PROG_COUNT = 13
PROG_ACCENT = "FFCE4D"
NOTES_MIN, NOTES_MAX = 90, 100
RULES = {"notes_required": True, "progress_required": True}
NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


class Rep(object):
    def __init__(self):
        self.block, self.note, self.meta = [], [], {}
        self._seen = set()

    def _add(self, bucket, check, slide, msg, ev=""):
        key = (check, slide, msg)
        if key in self._seen:
            return
        self._seen.add(key)
        item = {"check": check, "slide": slide, "msg": msg}
        if ev:
            item["ev"] = str(ev)[:200]
        bucket.append(item)

    def b(self, check, slide, msg, ev=""):
        self._add(self.block, check, slide, msg, ev)

    def n(self, check, slide, msg, ev=""):
        self._add(self.note, check, slide, msg, ev)

    def out(self):
        return {"pass": not self.block, "block": self.block,
                "note": self.note, "meta": self.meta}


def _rgb_of(color):
    try:
        return str(color.rgb).upper()
    except Exception:
        return None


def shape_fill(sh):
    try:
        if sh.fill.type == 1:
            return _rgb_of(sh.fill.fore_color)
    except Exception:
        pass
    return None


def shape_line(sh):
    try:
        if sh.line.fill.type == 1:
            return _rgb_of(sh.line.color)
    except Exception:
        pass
    return None


def is_group(sh):
    try:
        return int(sh.shape_type) == 6
    except Exception:
        return False


def iter_leaves(shapes):
    for sh in shapes:
        if is_group(sh):
            yield sh, True
            for k in iter_leaves(sh.shapes):
                yield k
        else:
            yield sh, False


def px(v):
    return (v or 0) / EMU_PX


def box(sh):
    return (px(sh.left), px(sh.top), px(sh.width), px(sh.height))


def walk_collect(slide):
    leaves, texts, empty = [], [], []
    for sh, isgrp in iter_leaves(slide.shapes):
        if isgrp:
            if len(list(sh.shapes)) == 0:
                x, y, w, h = box(sh)
                empty.append({"name": sh.name, "box": (round(x), round(y), round(w), round(h))})
            continue
        x, y, w, h = box(sh)
        try:
            st = int(sh.shape_type)
        except Exception:
            st = -1
        txt = sh.text_frame.text if sh.has_text_frame else ""
        if txt.strip():
            texts.append(txt)
        leaves.append({"name": sh.name, "st": st, "x": x, "y": y, "w": w, "h": h,
                       "fill": shape_fill(sh), "ln": shape_line(sh), "txt": txt, "sh": sh})
    return leaves, texts, empty


def apply_rules(path):
    """--rules 覆盖写死的规格：调色板/禁用串/备注字数/进度条几何/chevron 带。"""
    global ALLOW_HEX, BAN_HEX, EXTRA_STRINGS, NOTES_MIN, NOTES_MAX
    global PROG_Y, PROG_X0, PROG_W, PROG_H, PROG_GAP, CHEVRON_Y, CHEVRON_WORDS, LEFT_COL_RIGHT
    global PROG_COUNT, PROG_ACCENT
    R = json.load(open(path, encoding="utf-8"))
    if "palette_allow" in R:
        ALLOW_HEX = set(h.upper().lstrip("#") for h in R["palette_allow"])
    if "palette_ban" in R:
        BAN_HEX = set(h.upper().lstrip("#") for h in R["palette_ban"])
    if "extra_strings" in R:
        EXTRA_STRINGS = list(R["extra_strings"])
    if "notes_range" in R:
        NOTES_MIN, NOTES_MAX = int(R["notes_range"][0]), int(R["notes_range"][1])
    pg = R.get("progress") or {}
    PROG_Y = float(pg.get("y", PROG_Y))
    PROG_X0 = float(pg.get("x0", PROG_X0))
    PROG_W = float(pg.get("w", PROG_W))
    PROG_H = float(pg.get("h", PROG_H))
    PROG_GAP = float(pg.get("gap", PROG_GAP))
    PROG_COUNT = int(pg.get("count", PROG_COUNT))
    ch = R.get("chevron") or {}
    CHEVRON_Y = float(ch.get("y", CHEVRON_Y))
    if ch.get("words"):
        CHEVRON_WORDS = tuple(ch["words"])
    RULES["notes_required"] = bool(R.get("notes_required", True))
    if R.get("accent"):
        PROG_ACCENT = str(R["accent"]).upper().lstrip("#")
    RULES["progress_required"] = bool(R.get("progress_required", True))
    return R


def load_ban(path):
    if not path:
        return list(DEFAULT_BAN)
    terms = []
    with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
        for ln in f:
            t = ln.strip()
            if t and not t.startswith("#"):
                terms.append(t)
    return terms or list(DEFAULT_BAN)


# ---------------------------------------------------------------- PPTX 检查
def check_pptx(rep, path, expect_slides, ban_terms, stage="final"):
    from pptx import Presentation

    if not os.path.isfile(path):
        rep.b("1文件", 0, "文件不存在", path)
        return None
    with open(path, "rb") as f:
        rep.meta["sha1"] = hashlib.sha1(f.read()).hexdigest().upper()
    rep.meta["bytes"] = os.path.getsize(path)
    rep.meta["mtime"] = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(os.path.getmtime(path)))
    rep.meta["stage"] = stage
    try:
        prs = Presentation(path)
    except Exception as e:
        rep.b("1文件", 0, "文件打不开", repr(e))
        return None

    n = len(prs.slides)
    rep.meta["slides"] = n
    if expect_slides and n != expect_slides:
        rep.b("1文件", 0, "页数不符：实际 %d，期望 %d" % (n, expect_slides))

    sizes, notes_lens, hexseen, prog_stat = {}, {}, {}, []
    for si, slide in enumerate(prs.slides, 1):
        leaves, texts, empties = walk_collect(slide)
        if not "".join(texts).strip():
            rep.b("1文件", si, "本页无非空文本")

        xml = slide.element.xml
        hexes = set(h.upper() for h in re.findall(r'srgbClr val="([0-9A-Fa-f]{6})"', xml))
        hexseen[si] = sorted(hexes)
        for h in sorted(hexes):
            if h in BAN_HEX:
                rep.b("2颜色", si, "命中禁用旧色 #%s" % h)
            elif h not in ALLOW_HEX:
                rep.b("2颜色", si, "非白名单色 #%s" % h)
        for lf in leaves:
            for c, kind in ((lf["fill"], "fill"), (lf["ln"], "line")):
                if c and c in BAN_HEX:
                    rep.b("2颜色", si, "%s 命中禁用旧色 #%s" % (kind, c), lf["name"])
                elif c and c not in ALLOW_HEX:
                    rep.b("2颜色", si, "%s 非白名单色 #%s" % (kind, c), lf["name"])

        for lf in leaves:
            if not lf["sh"].has_text_frame:
                continue
            for p in lf["sh"].text_frame.paragraphs:
                for r in p.runs:
                    t = r.text
                    if not t.strip():
                        continue
                    nm, sz = r.font.name, r.font.size
                    if not nm:
                        rep.b("3字体", si, "run 未显式字体", t[:20])
                    if not sz:
                        rep.b("3字体", si, "run 未显式字号", t[:20])
                        continue
                    pt = round(sz / 12700.0, 1)
                    sizes[pt] = sizes.get(pt, 0) + 1
                    if re.search(r"[\u4e00-\u9fff]", t):
                        rPr = r._r.find(NS + "rPr")
                        has_ea = has_lat = False
                        if rPr is not None:
                            has_ea = rPr.find(NS + "ea") is not None
                            has_lat = rPr.find(NS + "latin") is not None
                        if not (has_ea and has_lat):
                            rep.b("3字体", si, "中文 run 缺 ea/latin 槽（会回落）",
                                  "%s ea=%s latin=%s %s" % (nm, has_ea, has_lat, t[:12]))

        for lf in leaves:
            x, y, w, h = lf["x"], lf["y"], lf["w"], lf["h"]
            if x < -TOL or y < -TOL or x + w > DESIGN_W + TOL or y + h > DESIGN_H + TOL:
                rep.b("4版式", si, "越出画布 x=%.0f y=%.0f w=%.0f h=%.0f" % (x, y, w, h), lf["name"])
            if lf["st"] == 13 or (lf["st"] == 1 and w < 600 and y < 640):
                if x < LEFT_COL_RIGHT and x + w > LEFT_COL_RIGHT + TOL:
                    rep.n("4版式", si, "左栏元素右缘越 5.42in（x2=%.0f）" % (x + w), lf["name"])

        body = "\n".join(texts)
        notes = ""
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text
        if stage == "final":
            for term in ban_terms:
                if term and (term in body or term in notes):
                    rep.b("5禁用串", si, "%s 命中「%s」" % ("上屏" if term in body else "备注", term))
            for term in EXTRA_STRINGS:
                if term in body or term in notes:
                    rep.n("5b残留串", si, "出现「%s」（Fact 行口径已撤回）" % term)
            if re.search(r"\d{2}\s*/\s*13", body) or re.search(r"No\.\s*\d", body):
                rep.n("5b残留串", si, "出现旧页码形式（NN/13 或 No.xx）")
            if "「" in body or "」" in body:
                rep.n("5b残留串", si, "上屏出现直角引号「」")
            cnt = len(re.sub(r"\s", "", notes))
            notes_lens[si] = cnt
            if cnt == 0 and RULES.get("notes_required", True):
                rep.b("1文件", si, "备注为空")
            elif cnt < NOTES_MIN or cnt > NOTES_MAX:
                rep.n("6备注", si, "备注 %d 字，偏离 %d-%d" % (cnt, NOTES_MIN, NOTES_MAX))
        else:
            notes_lens[si] = len(re.sub(r"\s", "", notes))

        cells = [lf for lf in leaves
                 if abs(lf["y"] - PROG_Y) <= 3.0 and 10 <= lf["w"] <= 24 and 5 <= lf["h"] <= 12
                 and not lf["txt"].strip()]
        prog_stat.append((si, len(cells)))
        if not cells:
            if RULES.get("progress_required", True):
                rep.n("7进度", si, "未见 %d 格进度条" % PROG_COUNT)
        elif RULES.get("progress_required", True):
            if len(cells) != PROG_COUNT:
                rep.b("7进度", si, "进度格 %d 个（应 %d）" % (len(cells), PROG_COUNT))
            xs = sorted(round(c["x"]) for c in cells)
            if xs and abs(xs[0] - PROG_X0) > 1.5:
                rep.n("7进度", si, "进度条起点 x=%s（规范 948）" % xs[0])
            cur = [c for c in cells if c["fill"] == PROG_ACCENT]
            if len(cur) != 1:
                rep.n("7进度", si, "当前格 %s 数量=%d（应 1）" % (PROG_ACCENT, len(cur)))

        stray = [lf for lf in leaves
                 if lf["st"] != 13 and 16 <= lf["w"] <= 40 and 16 <= lf["h"] <= 40
                 and 560 <= lf["y"] <= 615]
        if stray:
            rep.b("8残留", si, "内容区残留 %d 个四方形装饰块" % len(stray),
                  ";".join("%s@(%.0f,%.0f) %s" % (s["name"], s["x"], s["y"], s["fill"]) for s in stray[:9]))
        for g in empties:
            rep.n("8残留", si, "空组残留 %s box=%s" % (g["name"], g["box"]))

        chev = [(lf["txt"].strip(), round(lf["x"]), round(lf["y"])) for lf in leaves
                if lf["txt"].strip() in CHEVRON_WORDS and abs(lf["y"] - CHEVRON_Y) <= 12]
        if chev:
            seq = sorted(chev, key=lambda c: c[1])
            rep.meta.setdefault("chevron", {})[si] = [c[0] for c in seq]
            if len(seq) != 3:
                rep.n("9一致", si, "chevron 标签 %d 个（应 3）" % len(seq))
        other = [lf for lf in leaves if lf["txt"].strip() in CHEVRON_WORDS and abs(lf["y"] - CHEVRON_Y) > 12]
        if other:
            rep.n("9一致", si, "chevron 关键词出现在非 chevron 位（疑段标签重复）",
                  [(lf["txt"].strip(), round(lf["x"]), round(lf["y"])) for lf in other])

    seqs = {}
    for si, labels in rep.meta.get("chevron", {}).items():
        seqs.setdefault(tuple(labels), []).append(si)
    if len(seqs) > 1:
        rep.b("9一致", 0, "chevron 文案跨页不一致：%d 种" % len(seqs),
              "; ".join("%s→页%s" % ("·".join(k), v) for k, v in seqs.items()))
    rep.meta["chevron_sets"] = [{"labels": "·".join(k), "slides": v} for k, v in seqs.items()]
    rep.meta["font_sizes"] = sorted((k, v) for k, v in sizes.items())
    rep.meta["notes_len"] = notes_lens
    rep.meta["prog_cells"] = {str(s): c for s, c in prog_stat}
    rep.meta["hex_by_slide"] = hexseen
    return prs


# ---------------------------------------------------------------- PNG 模式
PNG_ALLOW_RGB = set()
for _h in ALLOW_HEX:
    PNG_ALLOW_RGB.add((int(_h[0:2], 16), int(_h[2:4], 16), int(_h[4:6], 16)))
PNG_ALLOW_RGB.add((18, 14, 24))


def check_png(rep, png_dir, expect_slides):
    from PIL import Image
    if not os.path.isdir(png_dir):
        rep.b("1文件", 0, "目录不存在", png_dir)
        return
    names = sorted((f for f in os.listdir(png_dir) if re.match(r"^p\d+\.png$", f, re.I)),
                   key=lambda f: int(re.findall(r"\d+", f)[0]))
    rep.meta["png_count"] = len(names)
    rep.meta["png_files"] = names
    if expect_slides and len(names) != expect_slides:
        rep.b("1文件", 0, "渲染图 %d 张（期望 %d）" % (len(names), expect_slides))
    seq = [int(re.findall(r"\d+", f)[0]) for f in names]
    if seq and seq != list(range(1, len(seq) + 1)):
        rep.b("1文件", 0, "渲染图编号不连续", seq)
    corners = {}
    for f in names:
        si = int(re.findall(r"\d+", f)[0])
        try:
            im = Image.open(os.path.join(png_dir, f)).convert("RGB")
        except Exception as e:
            rep.b("8渲染图", si, "打不开", repr(e))
            continue
        w, h = im.size
        if (w, h) not in ((1280, 720), (1920, 1080)):
            rep.b("8渲染图", si, "尺寸 %dx%d 非 1280x720/1920x1080" % (w, h))
        cs = [im.getpixel(xy) for xy in ((0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1))]
        corners[f] = [list(c) for c in cs]

        def _near(c):
            return any(abs(c[0] - a[0]) <= 2 and abs(c[1] - a[1]) <= 2 and abs(c[2] - a[2]) <= 2
                       for a in PNG_ALLOW_RGB)
        bad = [c for c in cs if not _near(c)]
        if bad:
            rep.n("8渲染图", si, "角像素非调色板底色", bad[:4])
    rep.meta["corners"] = corners


# ---------------------------------------------------------------- 双线对比
def _theme_fonts(prs):
    """读 theme1.xml：{'mj-lt':..., 'mj-ea':..., 'mn-lt':..., 'mn-ea':...}"""
    out = {}
    try:
        part = prs.part.package.part_related_by  # noqa: F841  (仅确保存在)
    except Exception:
        pass
    try:
        for rel in prs.part.rels.values():
            if rel.reltype.endswith("/theme"):
                xml = rel.target_part.blob.decode("utf-8", "ignore")
                for tag, key in (("majorFont", "mj"), ("minorFont", "mn")):
                    m = re.search(r"<a:%s>.*?</a:%s>" % (tag, tag), xml, re.S)
                    if not m:
                        continue
                    blk = m.group(0)
                    lat = re.search(r'<a:latin typeface="([^"]*)"', blk)
                    ea = re.search(r'<a:ea typeface="([^"]*)"', blk)
                    out[key + "-lt"] = lat.group(1) if lat else None
                    out[key + "-ea"] = ea.group(1) if ea else None
                break
    except Exception:
        pass
    return out


def _norm_font(name, theme):
    if not name:
        return name
    if name.startswith("+"):
        k = name.lstrip("+").replace("mj", "mj").replace("mn", "mn")
        # "+mj-lt" / "+mj-ea" / "+mn-lt" / "+mn-ea"
        return theme.get(k, name)
    return name


def _sig(prs):
    """抽取每页可对比签名：页脚/基线/chevron/进度/字体/图底色。只取内容页做基线对比。"""
    from PIL import Image
    import io
    theme = _theme_fonts(prs)
    slides = []
    for si, slide in enumerate(prs.slides, 1):
        leaves, _, _ = walk_collect(slide)
        footer, title_ys, body_ys, imgs = [], [], [], []
        for lf in leaves:
            if lf["st"] == 1 and lf["w"] >= 1200 and 30 <= lf["h"] <= 90:
                footer.append({"y": round(lf["y"], 1), "h": round(lf["h"], 1), "fill": lf["fill"]})
            if lf["sh"].has_text_frame:
                for p in lf["sh"].text_frame.paragraphs:
                    for r in p.runs:
                        if not r.text.strip() or not r.font.size:
                            continue
                        pt = r.font.size / 12700.0
                        if pt >= 30:
                            title_ys.append(int(round(lf["y"])))
                        elif 19 <= pt <= 21:
                            body_ys.append(int(round(lf["y"])))
            if lf["st"] == 13:
                try:
                    im = Image.open(io.BytesIO(lf["sh"].image.blob)).convert("RGBA")
                    w, h = im.size
                    if im.getpixel((0, 0))[3] == 0:
                        continue  # 透明装饰图不参与底色对比
                    cs = [im.getpixel(xy)[:3] for xy in ((0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1))]
                    dom = max(set(cs), key=cs.count)
                    imgs.append(list(dom))
                except Exception:
                    pass
        chev = sorted((round(lf["x"]), lf["txt"].strip()) for lf in leaves
                      if lf["txt"].strip() in CHEVRON_WORDS and abs(lf["y"] - CHEVRON_Y) <= 12)
        prog = sorted((lf for lf in leaves if abs(lf["y"] - PROG_Y) <= 3 and 10 <= lf["w"] <= 24
                       and 5 <= lf["h"] <= 12), key=lambda z: z["x"])
        fonts = set()
        for lf in leaves:
            if lf["sh"].has_text_frame:
                for p in lf["sh"].text_frame.paragraphs:
                    for r in p.runs:
                        if r.text.strip() and r.font.name:
                            fonts.add(_norm_font(r.font.name, theme))
        slides.append({
            "slide": si,
            "content": bool(chev),
            "footer": footer,
            "title_y": sorted(set(title_ys)),
            "body_y": sorted(set(body_ys)),
            "chevron": [c[1] for c in chev],
            "prog_count": len(prog),
            "prog_delta": (next((i for i, lf in enumerate(prog) if lf["fill"] == PROG_ACCENT), -1) - (si - 1)),
            "fonts": sorted(fonts),
            "imgs": sorted(set(tuple(x) for x in imgs)),
            "theme": theme,
        })
    return slides


def compare(rep, a_path, b_path):
    from pptx import Presentation
    try:
        pa, pb = Presentation(a_path), Presentation(b_path)
    except Exception as e:
        rep.b("C文件", 0, "打不开对比文件", repr(e))
        return
    sa, sb = _sig(pa), _sig(pb)

    def setof(slides, key, content_only=False):
        vals = set()
        for s in slides:
            if content_only and not s["content"]:
                continue
            v = s[key]
            if key == "imgs" and not v:
                continue  # 本页图片均透明装饰，跳过
            vals.add(json.dumps(v, ensure_ascii=False, sort_keys=True))
        return vals

    checks = [
        ("页脚", "footer", False),
        ("基线-title_y", "title_y", True),
        ("基线-body_y", "body_y", True),
        ("chevron", "chevron", True),
        ("进度条", "prog_count", False),
        ("图底色", "imgs", False),
    ]
    for label, key, content_only in checks:
        va, vb = setof(sa, key, content_only), setof(sb, key, content_only)
        if va != vb:
            only_a = sorted(va - vb)
            only_b = sorted(vb - va)

            def slides_of(slides, key, val, content_only):
                return [s["slide"] for s in slides
                        if (not content_only or s["content"]) and
                        json.dumps(s[key], ensure_ascii=False, sort_keys=True) == val]
            rep.b("C-" + label, 0, "双线%s不一致" % label,
                  "A=%s（页%s）｜B=%s（页%s）" % (
                      ";".join(x[:120] for x in only_a[:3]),
                      sum((slides_of(sa, key, x, content_only) for x in only_a[:3]), []),
                      ";".join(x[:120] for x in only_b[:3]),
                      sum((slides_of(sb, key, x, content_only) for x in only_b[:3]), [])))
    # 字体：跨线比「全片用到的字体集合」，不逐页比（每页该用几种因版式而异）
    fa = sorted({f for s in sa for f in s["fonts"]})
    fb = sorted({f for s in sb for f in s["fonts"]})
    if fa != fb:
        rep.b("C-字体", 0, "双线字体集合不一致", "A=%s｜B=%s" % (fa, fb))
    # 进度当前格只看各自内部一致性（分段文件起始页不同，绝对偏移不跨线比）
    for name, sigs in (("A", sa), ("B", sb)):
        bad = [s["slide"] for s in sigs if s["prog_delta"] != sigs[0]["prog_delta"]]
        if bad:
            rep.b("C-进度当前格", 0, "%s 线进度当前格偏移不一致" % name,
                  "基准偏移=%d，异常页=%s" % (sigs[0]["prog_delta"], bad))
    # 逐页明细放 meta（去掉 theme 重复）
    for s in sa + sb:
        s.pop("theme", None)
    rep.meta["compare"] = {"A": {"path": a_path, "slides": len(sa)},
                           "B": {"path": b_path, "slides": len(sb)},
                           "A_sig": sa, "B_sig": sb}


# ---------------------------------------------------------------- main
def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description="PPT deck 自检闸门 v2.0")
    ap.add_argument("--pptx")
    ap.add_argument("--png-dir")
    ap.add_argument("--ban-file", "--ban", dest="ban_file", help="禁说清单文件（每行一条）")
    ap.add_argument("--stage", choices=["sample", "final"], default="final")
    ap.add_argument("--compare", nargs=2, metavar=("A", "B"))
    ap.add_argument("--expect-slides", type=int, default=13)
    ap.add_argument("--rules", help="规格文件（palette_allow/notes_range/progress/chevron 等）")
    ap.add_argument("--out")
    a = ap.parse_args(argv)

    rep = Rep()
    rep.meta["version"] = "2.0"
    if a.rules:
        apply_rules(a.rules)
    if a.compare:
        rep.meta["mode"] = "compare"
        compare(rep, a.compare[0], a.compare[1])
    elif a.png_dir and not a.pptx:
        rep.meta["mode"] = "png"
        rep.meta["expect_slides"] = a.expect_slides
        check_png(rep, a.png_dir, a.expect_slides)
    elif a.pptx:
        rep.meta["mode"] = "pptx"
        rep.meta["expect_slides"] = a.expect_slides
        try:
            ban = load_ban(a.ban_file)
        except Exception as e:
            rep.b("5禁用串", 0, "禁说清单读不了", repr(e))
            ban = list(DEFAULT_BAN)
        rep.meta["ban_terms"] = ban
        check_pptx(rep, a.pptx, a.expect_slides, ban, a.stage)
    else:
        rep.b("0参数", 0, "须给 --pptx 或 --png-dir 或 --compare")
    res = rep.out()
    print(json.dumps(res, ensure_ascii=False))
    if a.out:
        with open(a.out, "w", encoding="utf-8") as f:
            f.write(json.dumps(res, ensure_ascii=False, indent=1))
    return 0 if res["pass"] else 1


if __name__ == "__main__":
    sys.exit(main())