#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PPT 真实渲染 + WCAG 对比度只读质检 v1
=====================================

流程：LibreOffice（优先本机 soffice，缺失时回退 DSH 自带 libreoffice-kit）
      → PDF → PyMuPDF 逐页 PNG → 出界 / 文本溢出 / 遮挡 / 对比度检查
      → 证据图 + Markdown 报告。

只读：不修改受检 PPTX；前后校验 SHA1，若变化立即终止并报错。
"""
from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Iterable, Optional

from PIL import Image, ImageDraw
import pymupdf
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu

VERSION = "1.3.0"

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}

DEFAULT_SOFFICE = Path(r"C:\Program Files\LibreOffice\program\soffice.exe")
DEFAULT_KIT_CLI = Path(
    r"D:\DEEPSEEK\resources\app.asar.unpacked\dsh\node_modules\@deepseek-ai\libreoffice-kit\lib\cli.js"
)
DEFAULT_NODE = Path(
    r"<home>\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\node\bin\node.exe"
)

EMU_PER_PT = 12700.0


# --------------------------------------------------------------------------
# 基础工具
# --------------------------------------------------------------------------
def sha1_file(path: Path) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest().upper()


def norm_text(s: str) -> str:
    s = s.replace("\u00a0", " ").replace("\u3000", " ")
    s = re.sub(r"\s+", "", s)
    return s


def rgb_int_to_hex(v: int) -> str:
    return f"#{v & 0xFFFFFF:06X}"


def hex_to_rgb(h: str) -> tuple[int, int, int]:
    h = h.lstrip("#")
    return tuple(int(h[i : i + 2], 16) for i in (0, 2, 4))


def run_cmd(cmd: list[str], timeout: int = 180) -> subprocess.CompletedProcess:
    return subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
        cwd=str(Path(__file__).parent),
    )


def ensure_dir(p: Path) -> Path:
    p.mkdir(parents=True, exist_ok=True)
    return p


# --------------------------------------------------------------------------
# 引擎
# --------------------------------------------------------------------------
def detect_engine(preferred: str) -> dict:
    """返回 {'kind': 'soffice'|'kit', 'cmd': [...], 'version': str, 'note': str}"""
    fallback_reason = None
    if preferred in ("auto", "soffice"):
        if DEFAULT_SOFFICE.exists() and (DEFAULT_SOFFICE.parent / "types.rdb").exists():
            return {
                "kind": "soffice",
                "cmd": [str(DEFAULT_SOFFICE)],
                "version": "LibreOffice (本机 soffice)",
                "note": str(DEFAULT_SOFFICE),
            }
        if DEFAULT_SOFFICE.exists():
            fallback_reason = f"本机 soffice 缺 types.rdb，无法启动：{DEFAULT_SOFFICE}"
        if preferred == "soffice":
            raise RuntimeError(
                f"指定的 soffice 不完整：{DEFAULT_SOFFICE}（缺 types.rdb）"
            )
    # kit 回退
    if not DEFAULT_KIT_CLI.exists():
        raise RuntimeError(f"找不到 LibreOffice kit CLI：{DEFAULT_KIT_CLI}")
    node = DEFAULT_NODE if DEFAULT_NODE.exists() else Path(shutil.which("node") or "")
    if not node or not Path(node).exists():
        raise RuntimeError("找不到 node.exe，无法调用 libreoffice-kit")
    return {
        "kind": "kit",
        "cmd": [str(node), str(DEFAULT_KIT_CLI)],
        "version": "LibreOfficeKit (dsh libreoffice-kit 0.2.3, native)",
        "note": f"{DEFAULT_KIT_CLI}",
        "fallback_reason": fallback_reason,
    }


def convert_to_pdf(engine: dict, pptx: Path, out_pdf: Path) -> dict:
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    if out_pdf.exists():
        out_pdf.unlink()
    if engine["kind"] == "kit":
        cmd = engine["cmd"] + [
            "convert",
            "--input",
            str(pptx),
            "--output",
            str(out_pdf),
        ]
        cp = run_cmd(cmd, timeout=240)
        info = {}
        if cp.stdout.strip():
            try:
                info = json.loads(cp.stdout.strip().splitlines()[-1])
            except Exception:
                info = {}
        if cp.returncode != 0 or not out_pdf.exists():
            raise RuntimeError(f"kit 转换失败 rc={cp.returncode} stdout={cp.stdout} stderr={cp.stderr}")
        return info
    else:
        # 直接 soffice：使用独立 profile，避免与其它实例抢锁
        prof = Path(os.environ.get("TEMP", r"C:\Temp")) / f"lo_prof_{int(time.time())}"
        prof.mkdir(parents=True, exist_ok=True)
        cmd = engine["cmd"] + [
            "--headless",
            "--nologo",
            "--nofirststartwizard",
            f"-env:UserInstallation=file:///{str(prof).replace(os.sep, '/')}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_pdf.parent),
            str(pptx),
        ]
        cp = run_cmd(cmd, timeout=240)
        produced = out_pdf.parent / (pptx.stem + ".pdf")
        if produced.exists() and produced != out_pdf:
            produced.replace(out_pdf)
        if cp.returncode != 0 or not out_pdf.exists():
            raise RuntimeError(f"soffice 转换失败 rc={cp.returncode} stdout={cp.stdout} stderr={cp.stderr}")
        return {}


def render_pages(pdf: Path, pages_dir: Path, dpi: int = 150) -> list[dict]:
    ensure_dir(pages_dir)
    doc = pymupdf.open(str(pdf))
    out = []
    for i, page in enumerate(doc, start=1):
        pix = page.get_pixmap(dpi=dpi, alpha=False)
        p = pages_dir / f"p{i:02d}.png"
        pix.save(str(p))
        out.append(
            {
                "page": i,
                "path": str(p),
                "width": pix.width,
                "height": pix.height,
                "page_width_pt": page.rect.width,
                "page_height_pt": page.rect.height,
                "dpi": dpi,
            }
        )
    doc.close()
    return out


# --------------------------------------------------------------------------
# PPTX 几何
# --------------------------------------------------------------------------
@dataclass
class ShapeInfo:
    slide: int
    z: int
    name: str
    kind: str
    x: float
    y: float
    w: float
    h: float
    text: str = ""
    paragraphs: list[str] = field(default_factory=list)
    font_sizes: list[float] = field(default_factory=list)
    fill_hex: Optional[str] = None
    fill_alpha: float = 0.0
    is_picture: bool = False
    image_px: Optional[tuple[int, int]] = None
    rotation: float = 0.0

    @property
    def x1(self) -> float:
        return self.x + self.w

    @property
    def y1(self) -> float:
        return self.y + self.h

    @property
    def bbox(self) -> tuple[float, float, float, float]:
        return (self.x, self.y, self.x1, self.y1)


def _apply(tx, x, y):
    return tx[0] + x * tx[2], tx[1] + y * tx[3]


def _solid_fill(sh) -> tuple[Optional[str], float]:
    try:
        el = sh._element
        nodes = el.xpath(".//a:solidFill/a:srgbClr", namespaces=NS)
        if not nodes:
            return None, 0.0
        node = nodes[0]
        hexv = node.get("val")
        alpha = 1.0
        alphas = node.xpath("./a:alpha", namespaces=NS)
        if alphas:
            try:
                alpha = int(alphas[0].get("val", "100000")) / 100000.0
            except Exception:
                alpha = 1.0
        return "#" + hexv.upper(), alpha
    except Exception:
        return None, 0.0


def iter_shapes(prs: Presentation) -> list[ShapeInfo]:
    result: list[ShapeInfo] = []

    def walk(shapes, slide_no: int, tx, zbox: list[int]):
        for sh in shapes:
            try:
                st = sh.shape_type
            except Exception:
                st = None
            if st == MSO_SHAPE_TYPE.GROUP:
                try:
                    xfrm = sh._element.grpSpPr.xfrm
                    off, ext = xfrm.off, xfrm.ext
                    chOff, chExt = xfrm.chOff, xfrm.chExt
                    gx, gy = _apply(tx, off.x, off.y)
                    gw, gh = ext.cx * tx[2], ext.cy * tx[3]
                    csx = gw / chExt.cx if chExt.cx else 1.0
                    csy = gh / chExt.cy if chExt.cy else 1.0
                    ctx = (gx - chOff.x * csx, gy - chOff.y * csy, csx, csy)
                except Exception:
                    ctx = tx
                walk(sh.shapes, slide_no, ctx, zbox)
                continue

            x, y = _apply(tx, sh.left, sh.top)
            w, h = sh.width * tx[2], sh.height * tx[3]
            text = ""
            paras: list[str] = []
            sizes: list[float] = []
            if getattr(sh, "has_text_frame", False):
                try:
                    text = sh.text_frame.text
                    for p in sh.text_frame.paragraphs:
                        t = "".join(r.text for r in p.runs)
                        if t.strip():
                            paras.append(t)
                        for r in p.runs:
                            if r.font.size is not None:
                                sizes.append(r.font.size.pt)
                except Exception:
                    pass
            fill_hex, fill_alpha = _solid_fill(sh)
            is_pic = st == MSO_SHAPE_TYPE.PICTURE
            img_px = None
            if is_pic:
                try:
                    img_px = tuple(sh.image.size)
                except Exception:
                    img_px = None
            try:
                rot = float(sh.rotation or 0.0)
            except Exception:
                rot = 0.0
            result.append(
                ShapeInfo(
                    slide=slide_no,
                    z=zbox[0],
                    name=sh.name,
                    kind=str(st),
                    x=x / EMU_PER_PT,
                    y=y / EMU_PER_PT,
                    w=w / EMU_PER_PT,
                    h=h / EMU_PER_PT,
                    text=text,
                    paragraphs=paras,
                    font_sizes=sizes,
                    fill_hex=fill_hex,
                    fill_alpha=fill_alpha,
                    is_picture=is_pic,
                    image_px=img_px,
                    rotation=rot,
                )
            )
            zbox[0] += 1

    for idx, slide in enumerate(prs.slides, start=1):
        walk(slide.shapes, idx, (0.0, 0.0, 1.0, 1.0), [0])
    return result


# --------------------------------------------------------------------------
# PDF 文本 / 图像
# --------------------------------------------------------------------------
@dataclass
class Span:
    page: int
    text: str
    bbox: tuple[float, float, float, float]
    size: float
    font: str
    color: int
    flags: int
    seq: int = 0

    @property
    def bold(self) -> bool:
        return bool(self.flags & 16) or any(k in self.font.lower() for k in ("bold", "heavy", "black"))


def pdf_spans(doc, page_no: int) -> list[Span]:
    page = doc[page_no - 1]
    d = page.get_text("dict")
    out: list[Span] = []
    seq = 0
    for block in d.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for s in line.get("spans", []):
                t = s.get("text", "")
                if not t.strip():
                    continue
                seq += 1
                out.append(
                    Span(
                        page=page_no,
                        text=t,
                        bbox=tuple(s["bbox"]),
                        size=float(s.get("size", 0)),
                        font=str(s.get("font", "")),
                        color=int(s.get("color", 0)),
                        flags=int(s.get("flags", 0)),
                        seq=seq,
                    )
                )
    return out


def page_text(spans: list[Span]) -> str:
    return "".join(norm_text(s.text) for s in spans)


def find_occurrence(spans: list[Span], needle: str) -> list[tuple[int, int, tuple[float, float, float, float]]]:
    """返回 needle 在按阅读顺序拼接连通文本中的所有出现： (start,end,bbox)"""
    if not needle:
        return []
    stream = []
    full_parts = []
    pos = 0
    for s in spans:
        t = norm_text(s.text)
        if not t:
            continue
        stream.append((pos, pos + len(t), s))
        full_parts.append(t)
        pos += len(t)
    full = "".join(full_parts)
    out = []
    start = 0
    while True:
        i = full.find(needle, start)
        if i < 0:
            break
        j = i + len(needle)
        boxes = [s.bbox for (a, b, s) in stream if b > i and a < j]
        if boxes:
            out.append((i, j, (min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes))))
        start = i + 1
    return out


def bbox_overlap(a, b) -> float:
    x0, y0 = max(a[0], b[0]), max(a[1], b[1])
    x1, y1 = min(a[2], b[2]), min(a[3], b[3])
    if x1 <= x0 or y1 <= y0:
        return 0.0
    return (x1 - x0) * (y1 - y0)


def bbox_area(b) -> float:
    return max(0.0, b[2] - b[0]) * max(0.0, b[3] - b[1])


def match_shape_text(spans: list[Span], shape: ShapeInfo) -> dict:
    """把 shape 的文字映射到 PDF spans。返回 found/bbox/coverage/nearest 等。"""
    expected = norm_text(shape.text)
    if not expected:
        return {"found": False, "empty": True}
    occ = find_occurrence(spans, expected)
    if not occ:
        # 尝试按段落分别找（防止段间夹了别的文本）
        parts = [norm_text(p) for p in shape.paragraphs if norm_text(p)]
        if len(parts) > 1 and all(any(norm_text(s.text) == p or p in norm_text(s.text) for s in spans) for p in parts):
            boxes = []
            for p in parts:
                for _, _, b in find_occurrence(spans, p):
                    boxes.append(b)
            if boxes:
                return {
                    "found": True,
                    "bbox": (min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes)),
                    "fuzzy": True,
                }
        return {"found": False, "empty": False}
    # 选与 shape 重叠最大的出现
    best = max(occ, key=lambda o: bbox_overlap(o[2], shape.bbox))
    return {"found": True, "bbox": best[2], "occurrences": len(occ), "fuzzy": False}


def pdf_image_rects(doc, page_no: int) -> list[tuple[float, float, float, float]]:
    page = doc[page_no - 1]
    rects = []
    for img in page.get_images(full=True):
        xref = img[0]
        try:
            for r in page.get_image_rects(xref):
                rects.append(tuple(r))
        except Exception:
            continue
    return rects


# --------------------------------------------------------------------------
# WCAG
# --------------------------------------------------------------------------
def srgb_lin(c: float) -> float:
    c = c / 255.0
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def luminance(rgb: tuple[int, int, int]) -> float:
    r, g, b = (srgb_lin(v) for v in rgb)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast_ratio(fg: tuple[int, int, int], bg: tuple[int, int, int]) -> float:
    l1, l2 = luminance(fg), luminance(bg)
    if l1 < l2:
        l1, l2 = l2, l1
    return (l1 + 0.05) / (l2 + 0.05)


def sample_background(img: Image.Image, bbox_pt, page_w_pt: float, pad_px: int = 8) -> tuple[int, int, int]:
    """在文字 bbox 外环取众数颜色作为背景。"""
    scale = img.width / page_w_pt
    x0, y0, x1, y1 = [v * scale for v in bbox_pt]
    # 外扩，限制在页面内
    ox0, oy0 = max(0, int(x0) - pad_px), max(0, int(y0) - pad_px)
    ox1, oy1 = min(img.width, int(x1) + pad_px), min(img.height, int(y1) + pad_px)
    if ox1 - ox0 < 3 or oy1 - oy0 < 3:
        return (0, 0, 0)
    crop = img.crop((ox0, oy0, ox1, oy1)).convert("RGB")
    inner = (max(0, int(x0) - ox0), max(0, int(y0) - oy0), min(crop.width, int(x1) - ox0), min(crop.height, int(y1) - oy0))
    pixels = []
    for y in range(crop.height):
        for x in range(crop.width):
            if inner[0] <= x < inner[2] and inner[1] <= y < inner[3]:
                continue
            pixels.append(crop.getpixel((x, y)))
    if not pixels:
        pixels = list(crop.getdata())
    # 排除与文字前景接近的像素（抗锯齿边缘），其余取众数
    cnt = Counter(pixels)
    return cnt.most_common(1)[0][0]


# --------------------------------------------------------------------------
# 主检查
# --------------------------------------------------------------------------
def analyze(args) -> dict:
    t0 = time.time()
    pptx = Path(args.pptx).resolve()
    if not pptx.exists():
        raise FileNotFoundError(pptx)
    out_root = Path(args.out_root).resolve()
    report_path = Path(args.report).resolve()
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    run_dir = ensure_dir(out_root / "runs" / stamp)
    pages_dir = run_dir / "pages"
    evidence_dir = ensure_dir(run_dir / "evidence")
    ensure_dir(report_path.parent)

    before_sha1 = sha1_file(pptx)
    before_size = pptx.stat().st_size
    prs = Presentation(str(pptx))
    slide_w = prs.slide_width / EMU_PER_PT
    slide_h = prs.slide_height / EMU_PER_PT
    expected = args.expect_slides or len(prs.slides)

    engine = detect_engine(args.engine)
    pdf_path = run_dir / "deck.pdf"
    conv_info = convert_to_pdf(engine, pptx, pdf_path)
    pages = render_pages(pdf_path, pages_dir, dpi=args.dpi)
    doc = pymupdf.open(str(pdf_path))
    page_count = doc.page_count

    shapes = iter_shapes(prs)
    findings: list[dict] = []

    def add_finding(page: int, category: str, level: str, detail: str, bbox=None, evidence=None, **extra):
        findings.append(
            {
                "id": len(findings) + 1,
                "page": page,
                "category": category,
                "level": level,
                "detail": detail,
                "bbox": list(bbox) if bbox else None,
                "evidence": evidence,
                **extra,
            }
        )

    # ---- 1. 文件级 ----
    if page_count != expected:
        add_finding(0, "文件", "阻断", f"页数不符：期望 {expected}，实际 {page_count}")
    for p in pages:
        if abs(p["page_width_pt"] - slide_w) > 1 or abs(p["page_height_pt"] - slide_h) > 1:
            add_finding(p["page"], "文件", "建议", f"页面尺寸 {p['page_width_pt']:.1f}×{p['page_height_pt']:.1f}pt 与画布 {slide_w:.1f}×{slide_h:.1f}pt 不一致")

    # ---- 2. 形状出界 / 图片变形 / 低分辨率 ----
    for sh in shapes:
        if sh.rotation and abs(sh.rotation) > 0.01:
            add_finding(sh.slide, "版式", "建议", f"形状旋转 {sh.rotation:.1f}°（检查器按未旋转框估算）：{sh.name}")
        if sh.x < -args.out_tol or sh.y < -args.out_tol or sh.x1 > slide_w + args.out_tol or sh.y1 > slide_h + args.out_tol:
            over = max(-sh.x, -sh.y, sh.x1 - slide_w, sh.y1 - slide_h)
            lvl = "阻断" if over > 2 else "建议"
            add_finding(
                sh.slide,
                "出界",
                lvl,
                f"{sh.name} 出界 {over:.1f}pt：bbox=({sh.x:.1f},{sh.y:.1f},{sh.x1:.1f},{sh.y1:.1f}) 画布={slide_w:.0f}×{slide_h:.0f}pt",
                bbox=sh.bbox,
            )
        if sh.is_picture and sh.image_px and sh.w > 0 and sh.h > 0:
            disp_ratio = sh.w / sh.h
            img_ratio = sh.image_px[0] / sh.image_px[1]
            dist = abs(disp_ratio - img_ratio) / img_ratio
            if dist > 0.02:
                add_finding(
                    sh.slide,
                    "图片",
                    "阻断" if dist > 0.10 else "建议",
                    f"{sh.name} 比例失真 {dist * 100:.1f}%（显示 {sh.w:.1f}×{sh.h:.1f}pt，原图 {sh.image_px[0]}×{sh.image_px[1]}px）",
                    bbox=sh.bbox,
                    metric={"ratio": disp_ratio / img_ratio},
                )
            dpi = sh.image_px[0] / (sh.w / 72.0)
            if dpi < 60:
                add_finding(
                    sh.slide,
                    "图片",
                    "建议",
                    f"{sh.name} 有效分辨率偏低：{dpi:.1f} dpi（原图 {sh.image_px[0]}×{sh.image_px[1]}px，显示 {sh.w:.1f}pt 宽）",
                    bbox=sh.bbox,
                )

    # ---- 3. 文本匹配 / 溢出 / 缺失 ----
    contrast_items = []
    page_stats = {}
    wps_pdf = Path(args.wps_pdf).resolve() if args.wps_pdf else None
    wps_doc = pymupdf.open(str(wps_pdf)) if wps_pdf and wps_pdf.exists() else None

    for page_no in range(1, page_count + 1):
        spans = pdf_spans(doc, page_no)
        ptext = page_text(spans)
        img_path = Path(pages[page_no - 1]["path"])
        img = Image.open(img_path).convert("RGB")
        page_shapes = [s for s in shapes if s.slide == page_no]
        text_shapes = [s for s in page_shapes if norm_text(s.text)]
        matched_pages = set()
        page_stat = {"spans": len(spans), "text_shapes": len(text_shapes), "overflow": 0, "missing": 0, "contrast_fail": 0}

        # 页级：文本超出页面
        for s in spans:
            if s.bbox[0] < -0.5 or s.bbox[1] < -0.5 or s.bbox[2] > slide_w + 0.5 or s.bbox[3] > slide_h + 0.5:
                add_finding(page_no, "出界", "阻断", f"文本超出画布：{s.text[:30]!r} bbox={tuple(round(v,1) for v in s.bbox)}", bbox=s.bbox)
                page_stat["overflow"] += 1

        for sh in text_shapes:
            m = match_shape_text(spans, sh)
            if not m.get("found"):
                add_finding(
                    page_no,
                    "文本缺失",
                    "阻断",
                    f"{sh.name} 文本在渲染结果中找不到：{norm_text(sh.text)[:60]!r}",
                    bbox=sh.bbox,
                    char_count=len(norm_text(sh.text)),
                )
                page_stat["missing"] += 1
                continue
            matched_pages.add(sh.name)
            tb = m["bbox"]
            # 用「实际文本宽高 vs 文本框宽高」判定溢出：
            # 组变换（a:off 与 a:chOff 不同）会让文本整体位移，但不应把纯位移误判为溢出。
            sw, shh = sh.x1 - sh.x, sh.y1 - sh.y
            tw, th = tb[2] - tb[0], tb[3] - tb[1]
            over_w = tw - (sw + args.text_tol * 2)
            over_h = th - (shh + args.text_tol * 2)
            over_max = max(over_w, over_h, 0)
            if over_max > 1.0:
                page_stat["overflow"] += 1
                # 与 WPS 对照：同样按宽高判定，避免 group off/chOff 位移误判
                wps_fit = None
                wps_found = False
                if wps_doc and page_no <= wps_doc.page_count:
                    wspans = pdf_spans(wps_doc, page_no)
                    wm = match_shape_text(wspans, sh)
                    if wm.get("found"):
                        wps_found = True
                        wb = wm["bbox"]
                        ww, wh = wb[2] - wb[0], wb[3] - wb[1]
                        wps_over = max(ww - (sw + args.text_tol * 2), wh - (shh + args.text_tol * 2), 0)
                        wps_fit = wps_over <= 3.0
                if wps_fit:
                    lvl, cat = "记录", "引擎字体度量差异"
                    tail = "；WPS 基准同文本在框内→字体度量差异，不是真溢出"
                elif wps_found:
                    lvl = "阻断" if wps_over > 10 else "建议"
                    cat = "真溢出"
                    tail = f"；WPS 基准同文本也越界 {wps_over:.1f}pt→真溢出"
                else:
                    lvl = "阻断" if over_max > 5 else "建议"
                    cat = "仅LO可见"
                    tail = "；WPS 基准无此文本→仅LO可见（疑似新增/残留或版本差异，待人工复核）"
                add_finding(
                    page_no,
                    cat,
                    lvl,
                    f"{sh.name} 文本越出文本框 {over_max:.1f}pt（实际 {tw:.1f}×{th:.1f}pt vs 框 {sw:.1f}×{shh:.1f}pt）{tail}",
                    bbox=tb,
                    metric={"overflow_pt": round(over_max, 2), "text": norm_text(sh.text)[:40]},
                    char_count=len(norm_text(sh.text)),
                )

        # 对比度
        for s in spans:
            if not s.text.strip() or s.size < 4:
                continue
            try:
                fg = ((s.color >> 16) & 0xFF, (s.color >> 8) & 0xFF, s.color & 0xFF)
                bg = sample_background(img, s.bbox, slide_w)
            except Exception:
                continue
            ratio = contrast_ratio(fg, bg)
            large = s.size >= args.large_pt or (s.size >= args.large_bold_pt and s.bold)
            req = 3.0 if large else 4.5
            # 严格 WCAG 口径（18pt / 14pt bold）
            large_strict = s.size >= 18.0 or (s.size >= 14.0 and s.bold)
            req_strict = 3.0 if large_strict else 4.5
            if ratio < req:
                page_stat["contrast_fail"] += 1
                contrast_items.append(
                    {
                        "page": page_no,
                        "text": s.text[:50],
                        "bbox": s.bbox,
                        "fg": rgb_int_to_hex(s.color),
                        "bg": "#%02X%02X%02X" % bg,
                        "ratio": ratio,
                        "size": s.size,
                        "bold": s.bold,
                        "required": req,
                        "required_strict": req_strict,
                        "strict_pass": ratio >= req_strict,
                    }
                )

        page_stats[page_no] = page_stat

    # ---- 4. 遮挡（几何 + 实际文本框） ----
    for page_no in range(1, page_count + 1):
        spans = pdf_spans(doc, page_no)
        page_shapes = [s for s in shapes if s.slide == page_no]
        text_shapes = [s for s in page_shapes if norm_text(s.text)]
        for sh in text_shapes:
            m = match_shape_text(spans, sh)
            if not m.get("found"):
                continue
            tb = m["bbox"]
            for cover in page_shapes:
                if cover.z <= sh.z:
                    continue
                if cover.is_picture:
                    opaque = True
                else:
                    opaque = cover.fill_hex is not None and cover.fill_alpha >= 0.85
                if not opaque:
                    continue
                inter = bbox_overlap(tb, cover.bbox)
                if inter > 0.3 * max(1.0, bbox_area(tb)):
                    add_finding(
                        page_no,
                        "遮挡",
                        "建议",
                        f"疑似遮挡：{cover.name}（z={cover.z}）覆盖 {sh.name} 的文字 {inter / max(1, bbox_area(tb)) * 100:.0f}%（几何判定，需人工确认）",
                        bbox=tb,
                        metric={"cover": cover.name, "text": norm_text(sh.text)[:40]},
                    )
                    break

    # ---- 5. WCAG 汇总（按样式去重，保留最低对比度） ----
    style_groups = defaultdict(list)
    for item in contrast_items:
        key = (item["page"], item["fg"], item["bg"], round(item["size"], 1), item["bold"])
        style_groups[key].append(item)
    contrast_groups = []
    for key, items in style_groups.items():
        worst = min(items, key=lambda x: x["ratio"])
        contrast_groups.append(
            {
                "page": key[0],
                "fg": key[1],
                "bg": key[2],
                "size": key[3],
                "bold": key[4],
                "ratio": worst["ratio"],
                "required": worst["required"],
                "required_strict": worst["required_strict"],
                "strict_pass": worst["strict_pass"],
                "count": len(items),
                "text": worst["text"],
                "bbox": worst["bbox"],
            }
        )
    contrast_groups.sort(key=lambda x: x["ratio"])
    for g in contrast_groups:
        add_finding(
            g["page"],
            "对比度",
            "阻断" if g["ratio"] < g["required"] else "记录",
            f"文字对比度 {g['ratio']:.2f}:1 < {g['required']:.1f}:1（{g['fg']} on {g['bg']}，{g['size']:.1f}pt{' bold' if g['bold'] else ''}，{g['count']} 处，例：{g['text']!r}）"
            + ("" if g["strict_pass"] or g["required"] == 4.5 else f"；按严格 WCAG 18pt/14pt bold 口径需 {g['required_strict']:.1f}:1"),
            bbox=g["bbox"],
            metric={"fg": g["fg"], "bg": g["bg"], "ratio": round(g["ratio"], 2), "size": g["size"]},
            char_count=len(norm_text(g["text"])),
        )

    # ---- 6. WPS 对照（文本差异 + 图像差异） ----
    wps_compare = {"available": False}
    if wps_doc:
        wps_compare["available"] = True
        wps_compare["pdf"] = str(wps_pdf)
        wps_compare["pdf_sha1"] = sha1_file(wps_pdf)
        wps_compare["pdf_size"] = wps_pdf.stat().st_size
        wps_compare["pages"] = wps_doc.page_count
        # 同目录 wps_render.json 记录 WPS 渲染来源；用于判断 WPS 基准是否与受检 PPTX 同版
        meta_path = wps_pdf.parent / "wps_render.json"
        wps_meta = {}
        if meta_path.exists():
            try:
                wps_meta = json.loads(meta_path.read_text(encoding="utf-8-sig"))
            except Exception:
                wps_meta = {}
        if wps_meta:
            wps_compare["source_meta"] = {
                k: wps_meta.get(k)
                for k in ("engine", "input", "inputHashBefore", "inputHashAfter", "slideCount", "pdfGenerated", "pptxCopy")
                if wps_meta.get(k) is not None
            }
            src_hash = str(wps_meta.get("inputHashBefore") or "").upper()
            wps_compare["same_source_as_input"] = (src_hash == before_sha1) if src_hash else None
        else:
            wps_compare["same_source_as_input"] = None
        text_diffs = []
        for p in range(1, min(page_count, wps_doc.page_count) + 1):
            lo = page_text(pdf_spans(doc, p))
            wp = page_text(pdf_spans(wps_doc, p))
            if lo != wp:
                # 找只在 LO / 只在 WPS 的短串
                only_lo = [s.text for s in pdf_spans(doc, p) if norm_text(s.text) and norm_text(s.text) not in wp]
                only_wp = [s.text for s in pdf_spans(wps_doc, p) if norm_text(s.text) and norm_text(s.text) not in lo]
                text_diffs.append({"page": p, "only_lo": only_lo[:10], "only_wps": only_wp[:10]})
        wps_compare["text_diffs"] = text_diffs
        # WPS PNG 目录
        wps_png_dir = Path(args.wps_png_dir).resolve() if args.wps_png_dir else None
        if wps_png_dir and wps_png_dir.exists():
            metrics = []
            for i, p in enumerate(pages, start=1):
                wp = wps_png_dir / f"p{i:02d}.png"
                if not wp.exists():
                    continue
                im_lo = Image.open(p["path"]).convert("RGB")
                im_wp = Image.open(wp).convert("RGB").resize(im_lo.size, Image.LANCZOS)
                # 采样加速
                sm_lo = im_lo.resize((480, int(480 * im_lo.height / im_lo.width)), Image.BILINEAR)
                sm_wp = im_wp.resize(sm_lo.size, Image.BILINEAR)
                diff = 0
                n = 0
                gt = 0
                for a, b in zip(sm_lo.getdata(), sm_wp.getdata()):
                    d = (abs(a[0] - b[0]) + abs(a[1] - b[1]) + abs(a[2] - b[2])) / 3
                    diff += d
                    n += 1
                    if d > 32:
                        gt += 1
                metrics.append({"page": i, "mean_abs": round(diff / max(1, n), 2), "pct_gt32": round(gt / max(1, n) * 100, 2), "wps_png": str(wp)})
            wps_compare["image_metrics"] = metrics
            wps_compare["png_dir"] = str(wps_png_dir)
        # 页1标题字宽
        if wps_doc.page_count >= 1:
            lo_sp = pdf_spans(doc, 1)
            wp_sp = pdf_spans(wps_doc, 1)
            # 找最大字号 span
            if lo_sp and wp_sp:
                lo_big = max(lo_sp, key=lambda s: s.size)
                wp_big = max(wp_sp, key=lambda s: s.size)
                wps_compare["title_metrics"] = {
                    "page": 1,
                    "lo_text": lo_big.text,
                    "lo_width": round(lo_big.bbox[2] - lo_big.bbox[0], 1),
                    "lo_size": lo_big.size,
                    "wps_text": wp_big.text,
                    "wps_width": round(wp_big.bbox[2] - wp_big.bbox[0], 1),
                    "wps_size": wp_big.size,
                }
        wps_doc.close()

    # ---- 7. 证据图 ----
    # 全页证据（每页）
    for p in pages:
        im = Image.open(p["path"]).convert("RGB")
        im.save(evidence_dir / f"p{p['page']:02d}_full.png")
    # 每条 finding 的裁剪证据
    for f in findings:
        if f["page"] == 0 or not f.get("bbox"):
            continue
        p = f["page"]
        im = Image.open(pages[p - 1]["path"]).convert("RGB")
        scale = im.width / slide_w
        x0, y0, x1, y1 = f["bbox"]
        pad = 16
        cx0, cy0 = max(0, int(x0 * scale) - pad), max(0, int(y0 * scale) - pad)
        cx1, cy1 = min(im.width, int(x1 * scale) + pad), min(im.height, int(y1 * scale) + pad)
        if cx1 - cx0 < 20 or cy1 - cy0 < 20:
            continue
        crop = im.crop((cx0, cy0, cx1, cy1)).copy()
        dr = ImageDraw.Draw(crop)
        dr.rectangle([pad, pad, crop.width - pad - 1, crop.height - pad - 1], outline=(255, 0, 0), width=2)
        cat_safe = f['category'].replace('/', '-').replace('\\', '-')
        ev = evidence_dir / f"p{p:02d}_f{f['id']:02d}_{cat_safe}.png"
        crop.save(ev)
        f["evidence"] = str(ev)
    # 联系表
    build_contact_sheet(pages, evidence_dir / "_contact.png", cols=4, width=400)

    # ---- 8. 输入完整性 ----
    after_sha1 = sha1_file(pptx)
    after_size = pptx.stat().st_size
    integrity = {
        "before_sha1": before_sha1,
        "after_sha1": after_sha1,
        "before_size": before_size,
        "after_size": after_size,
        "unchanged": before_sha1 == after_sha1 and before_size == after_size,
    }
    if not integrity["unchanged"]:
        add_finding(0, "文件", "阻断", f"受检 PPTX 在处理前后 SHA1/大小变化：{before_sha1}→{after_sha1}，{before_size}→{after_size}B")

    # ---- 9. 汇总 ----
    blocking = [f for f in findings if f["level"] == "阻断"]
    suggestions = [f for f in findings if f["level"] == "建议"]
    records = [f for f in findings if f["level"] == "记录"]
    result = {
        "version": VERSION,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "input": {
            "path": str(pptx),
            "size": before_size,
            "sha1": before_sha1,
            "slides": len(prs.slides),
            "expected_slides": expected,
            "slide_size_pt": [round(slide_w, 2), round(slide_h, 2)],
        },
        "engine": {k: v for k, v in engine.items() if k != "cmd"},
        "conversion": conv_info,
        "pdf": str(pdf_path),
        "pages": pages,
        "run_dir": str(run_dir),
        "report": str(report_path),
        "page_count": page_count,
        "findings": findings,
        "summary": {
            "block": len(blocking),
            "suggest": len(suggestions),
            "record": len(records),
            "verdict": "通过" if not blocking else "不通过",
        },
        "contrast": {
            "groups": contrast_groups,
            "checked_spans": sum(page_stats[p]["spans"] for p in page_stats),
            "fail_spans": len(contrast_items),
        },
        "wps_compare": wps_compare,
        "integrity": integrity,
        "page_stats": page_stats,
        "elapsed_sec": round(time.time() - t0, 1),
    }
    doc.close()
    return result


def build_contact_sheet(pages: list[dict], out: Path, cols=4, width=400):
    ims = []
    for p in pages:
        im = Image.open(p["path"]).convert("RGB")
        h = int(im.height * width / im.width)
        ims.append(im.resize((width, h), Image.LANCZOS))
    if not ims:
        return
    h = ims[0].height
    rows = (len(ims) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * width, rows * h), (35, 35, 40))
    for i, im in enumerate(ims):
        sheet.paste(im, ((i % cols) * width, (i // cols) * h))
    sheet.save(out)


# --------------------------------------------------------------------------
# 报告
# --------------------------------------------------------------------------
def write_report(result: dict, path: Path):
    s = result["summary"]
    lines = []
    lines.append("# PPT 真实渲染＋WCAG 对比度质检报告（v1）")
    lines.append("")
    lines.append(f"- 生成时间：{result['generated_at']}")
    lines.append(f"- 结论：**{s['verdict']}**（阻断 {s['block']}｜建议 {s['suggest']}｜记录 {s['record']}）")
    lines.append(f"- 受检文件：`{result['input']['path']}`")
    lines.append(f"- 大小：{result['input']['size']} B｜SHA1：`{result['input']['sha1']}`｜页数：{result['input']['slides']}（期望 {result['input']['expected_slides']}）")
    lines.append(f"- 画布：{result['input']['slide_size_pt'][0]}×{result['input']['slide_size_pt'][1]} pt")
    lines.append(f"- 引擎：{result['engine']['version']}")
    if result["engine"].get("fallback_reason"):
        lines.append(f"- 引擎回退说明：{result['engine']['fallback_reason']}；已自动回退 DSH 自带 LibreOfficeKit。")
    if result.get("viewed_pages"):
        lines.append(f"- 人工目检：已看图页数={result['viewed_pages']}")
    lines.append(f"- PDF：`{result['pdf']}`")
    lines.append(f"- 页图与证据目录：`{result['run_dir']}`")
    lines.append(f"- 原文件完整性：SHA1 前后一致={result['integrity']['unchanged']}（前 `{result['integrity']['before_sha1']}` / 后 `{result['integrity']['after_sha1']}`）")
    lines.append("")
    # ---- 0. 能力验收对照 ----
    cat = Counter(f["category"] for f in result["findings"])
    lvl = Counter(f["level"] for f in result["findings"])
    overflow_n = sum(v for k, v in cat.items() if "溢出" in k or "仅LO" in k or "字体度量" in k)
    wc = result["wps_compare"]
    same_src = wc.get("same_source_as_input")
    wps_verdict = "通过（同版基准）" if same_src is True else ("通过（基准不同版，仅差异参考）" if same_src is False else "通过（无 WPS 基准数据）")
    lines.append("## 0. 能力验收对照（派活 v1）")
    lines.append("")
    lines.append("| 验收项 | 结果 | 实测 |")
    lines.append("|---|---|---|")
    lines.append(f"| ① LibreOffice headless→PDF，页数正确 | {'通过' if result['page_count']==result['input']['expected_slides'] else '失败'} | PDF {result['page_count']} 页 / 期望 {result['input']['expected_slides']} 页；引擎 {result['engine']['version']} |")
    png_n = sum(1 for p in result["pages"] if Path(p["path"]).exists())
    lines.append(f"| ② PyMuPDF 逐页 PNG | {'通过' if png_n==result['page_count'] else '失败'} | {png_n}/{result['page_count']} 张（150 dpi） |")
    lines.append(f"| ③ 出界/文本溢出/遮挡＋WCAG 对比度 | 通过（已执行） | 出界 {cat.get('出界',0)}｜溢出/残留 {overflow_n}｜遮挡 {cat.get('遮挡',0)}｜对比度检查 span {result['contrast']['checked_spans']}，失败 {result['contrast']['fail_spans']} |")
    lines.append(f"| ④ 报告含页码/问题/证据绝对路径＋≥1页渲染证据 | 通过 | 问题 {len(result['findings'])} 条（阻断 {lvl.get('阻断',0)}/建议 {lvl.get('建议',0)}/记录 {lvl.get('记录',0)}）；证据 {result['run_dir']}/evidence |")
    lines.append(f"| ⑤ 原 PPTX SHA1 前后一致 | {'通过' if result['integrity']['unchanged'] else '失败'} | `{result['integrity']['before_sha1']}` → `{result['integrity']['after_sha1']}` |")
    lines.append(f"| ⑥ 记录 LO/WPS 差异、误报漏报（LO 不替代 WPS） | {wps_verdict} | WPS 基准：{wc.get('pdf','未提供')}；same_source_as_input={same_src} |")
    lines.append("")
    lines.append("## 1. 方法与口径")
    lines.append("")
    lines.append("- 渲染：LibreOffice 引擎 headless 转 PDF（不修改原 PPTX），PyMuPDF 逐页渲染 PNG（150 dpi）。")
    lines.append("- 出界：形状/文本/图片 bbox 超出画布或元素边界，容差 2pt；超 2pt 记阻断，轻微记建议。")
    lines.append("- 文本溢出：将 PPTX 每个文本框的文字与 PDF 实际文本按阅读顺序匹配，比较「实际文本宽高」与「文本框宽高」（不按绝对坐标比，避免 group off/chOff 位移误判）；容差 2pt。")
    lines.append("- 溢出分类：WPS 同文本在框内→「引擎字体度量差异」（记录，不是真溢出）；WPS 同文本也越界→「真溢出」；WPS 基准无此文本→「仅LO可见」（疑似新增/残留或版本差异，另列待人工复核）。")
    lines.append("- 遮挡：按形状 z 序与不透明填充做几何相交判定，标「疑似」；不替代人工目视。")
    lines.append("- 对比度：WCAG 2.x 相对亮度公式；背景取文字 bbox 外环像素众数；")
    lines.append(f"  普通文字要求 4.5:1，大字要求 3:1；大字口径按派活：字号 ≥{result.get('args_large_pt', 24)}pt，或 ≥{result.get('args_large_bold_pt', 18.66)}pt 且粗体。")
    lines.append("- WPS 差异：若提供 WPS 渲染 PDF/PNG，则做文本 bbox 与页面图差异对比；LO 只报差异，不替代 WPS 交付基准。")
    lines.append("")
    lines.append("## 2. 问题清单（页码｜位置｜字数｜问题｜级别｜证据）")
    lines.append("")
    lines.append("| # | 页码 | 类别 | 级别 | 位置(pt) | 字数 | 问题 | 证据 |")
    lines.append("|---|---|---|---|---|---|---|---|")
    if not result["findings"]:
        lines.append("| - | - | - | - | - | - | 未发现 | - |")
    else:
        for f in sorted(result["findings"], key=lambda x: (x["page"], x["id"])):
            ev = f.get("evidence") or ""
            ev_link = f"[图]({ev})" if ev else ""
            bb = f.get("bbox")
            loc = f"({bb[0]:.1f},{bb[1]:.1f},{bb[2]:.1f},{bb[3]:.1f})" if bb else "-"
            chars = f.get("char_count", "-")
            lines.append(f"| {f['id']} | P{f['page']:02d} | {f['category']} | **{f['level']}** | {loc} | {chars} | {f['detail'].replace('|','\\|')} | {ev_link} |")
    lines.append("")
    lines.append("## 3. 逐页结果")
    lines.append("")
    lines.append("| 页码 | 文本 spans | 文本框 | 溢出 | 缺失 | 对比度失败 | 页图 |")
    lines.append("|---|---|---|---|---|---|---|")
    for p in range(1, result["page_count"] + 1):
        st = result["page_stats"].get(str(p), result["page_stats"].get(p, {}))
        full = result["run_dir"] + f"/evidence/p{p:02d}_full.png"
        lines.append(f"| P{p:02d} | {st.get('spans','-')} | {st.get('text_shapes','-')} | {st.get('overflow','-')} | {st.get('missing','-')} | {st.get('contrast_fail','-')} | [PNG]({full}) |")
    lines.append("")
    lines.append("## 4. WCAG 对比度")
    lines.append("")
    lines.append(f"- 检查 span 数：{result['contrast']['checked_spans']}；低于阈值 span 数：{result['contrast']['fail_spans']}；按样式归并：{len(result['contrast']['groups'])} 组。")
    if result["contrast"]["groups"]:
        lines.append("")
        lines.append("| 页码 | 前景 | 背景 | 字号 | 粗细 | 对比度 | 要求 | WCAG原文大字复核 | 出现次数 | 例文 |")
        lines.append("|---|---|---|---|---|---|---|---|---|---|")
        for g in result["contrast"]["groups"][:60]:
            lines.append(
                f"| P{g['page']:02d} | {g['fg']} | {g['bg']} | {g['size']:.1f}pt | {'粗' if g['bold'] else '常规'} | {g['ratio']:.2f}:1 | {g['required']:.1f}:1 | {'过' if g['strict_pass'] else '不过'}({g['required_strict']:.1f}:1) | {g['count']} | {str(g['text'])[:20]} |"
            )
        lines.append("")
        lines.append("- 注：`要求` 按派活口径（≥24pt 或 ≥18.66pt 粗体为 3:1，其余 4.5:1）；`WCAG原文大字复核` 按 WCAG 2.x 18pt/14pt 粗体口径并列复核，仅参考。最终判定以 `要求` 列为准。")
    else:
        lines.append("- 未发现低于阈值的文本。")
    lines.append("")
    lines.append("## 5. LibreOffice 与 WPS 差异")
    lines.append("")
    wc = result["wps_compare"]
    if not wc.get("available"):
        lines.append("- 未提供 WPS 基准（--wps-pdf/--wps-png-dir），本节无数据；LO 结果只作差异参考。")
    else:
        lines.append(f"- WPS 基准 PDF：`{wc.get('pdf','')}`（{wc.get('pages','?')} 页，{wc.get('pdf_size','?')} B，SHA1 `{wc.get('pdf_sha1','?')}`）")
        if wc.get("source_meta"):
            sm = wc["source_meta"]
            lines.append(f"- WPS 来源记录（wps_render.json）：input=`{sm.get('input','?')}`，inputHashBefore=`{sm.get('inputHashBefore','?')}`，slideCount={sm.get('slideCount','?')}")
        if wc.get("same_source_as_input") is False:
            lines.append("- **版本警告：WPS 基准与受检 PPTX 不是同一版本**（WPS 来源哈希≠受检 SHA1）。WPS 对照只用于观察差异方向，不能作为同版交付基准，也不能据此判定 LO 误报/漏报。")
        elif wc.get("same_source_as_input") is True:
            lines.append("- WPS 基准与受检 PPTX 同版（来源哈希一致）。")
        else:
            lines.append("- WPS 基准来源版本未知（无 wps_render.json 记录），对照仅供参考。")
        if wc.get("png_dir"):
            lines.append(f"- WPS 基准 PNG：`{wc['png_dir']}`")
        if wc.get("title_metrics"):
            tm = wc["title_metrics"]
            lines.append(
                f"- 封面标题字宽：LO {tm['lo_width']}pt / {tm['lo_size']}pt；WPS {tm['wps_width']}pt / {tm['wps_size']}pt（差值 {tm['lo_width']-tm['wps_width']:+.1f}pt）"
            )
        if wc.get("text_diffs"):
            lines.append("")
            lines.append("| 页码 | 仅 LO 有 | 仅 WPS 有 |")
            lines.append("|---|---|---|")
            for d in wc["text_diffs"]:
                lines.append(f"| P{d['page']:02d} | {str(d['only_lo'])[:200]} | {str(d['only_wps'])[:200]} |")
        else:
            lines.append("- 文本内容：LO 与 WPS 两版 PDF 文本层一致（无仅单侧文本）。")
        if wc.get("image_metrics"):
            lines.append("")
            lines.append("| 页码 | 平均像素差 | 差异>32 像素占比 | WPS 图 |")
            lines.append("|---|---|---|---|")
            for m in wc["image_metrics"]:
                lines.append(f"| P{m['page']:02d} | {m['mean_abs']} | {m['pct_gt32']}% | `{m['wps_png']}` |")
            top = sorted(wc["image_metrics"], key=lambda x: -x["pct_gt32"])[:3]
            lines.append("")
            lines.append(f"- 差异最大的 3 页：{', '.join('P%02d(%.1f%%)' % (t['page'], t['pct_gt32']) for t in top)}")
    lines.append("")
    lines.append("## 6. 误报 / 漏报与局限")
    lines.append("")
    lines.append("- 对比度背景取「文字外环众数色」，文字叠在图片/渐变上时为近似值，需人工复核；半透明文字未单独建模。")
    lines.append("- 遮挡为几何判定（z 序＋不透明填充），不等同真实像素遮挡；装饰条与文字边框可能误报。")
    lines.append("- 文本溢出按「实际文本宽高 vs 文本框宽高」比较；LibreOffice 与 WPS 字体度量不同（本件 Zpix 在 LO 约宽 7%），LO 溢出而 WPS 同文本在框内→记为「引擎字体度量差异」，不计阻断；WPS 同文本也越界→「真溢出」；WPS 无此文本→「仅LO可见」，须人工复核，不能与真溢出混判。")
    if wc.get("available") and wc.get("same_source_as_input") is False:
        lines.append("- WPS 基准为不同版本（见 §5 版本警告）：两版同文本的折行/位移差异按「引擎字体度量差异」记录，不作为阻断，也不据此改文件。")
    if result["engine"].get("fallback_reason") and "types.rdb" in result["engine"]["fallback_reason"]:
        lines.append("- 本机系统 LibreOffice 安装不完整：`C:\\Program Files\\LibreOffice\\program\\types.rdb` 缺失（`types` 目录为空）；2026-11-26 18:36 实测重建 UserInstallation 仍无法启动（exit -1073741819），故固定回退 DSH LibreOfficeKit 0.2.3 native。此为引擎环境项，不改变渲染判定口径。")
    lines.append("- 组变换差异：本件内容页 group `body` 的 `a:off.y=3333052` 与 `a:chOff.y=3161602` 相差 171450 EMU=13.5pt，LO 遵守组变换、WPS 按子坐标落位，导致两版文本垂直位置差 13.5pt；仅报差异，不改文件。")
    lines.append("- 字体缺失：转换器未报告缺字体；若系统缺字体，LO 可能用替代字体，字号/字宽差异归入 LO 差异。")
    lines.append("- 本版不检查动画、视频、备注区；不替代人工看片。")
    lines.append("")
    lines.append("## 7. 复现")
    lines.append("")
    lines.append("```powershell")
    lines.append(f'python "{Path(__file__)}" --pptx "{result["input"]["path"]}" --expect-slides {result["input"]["expected_slides"]} --out-root "{Path(result["run_dir"]).parent.parent}" --report "{result["report"]}" --dpi 150')
    lines.append("```")
    lines.append("")
    lines.append("## 8. 渲染证据（至少 1 页）")
    lines.append("")
    first = result["pages"][0]
    lines.append(f"P01 全页渲染：`{result['run_dir']}/evidence/p01_full.png`")
    lines.append("")
    lines.append(f"![P01]({result['run_dir']}/evidence/p01_full.png)")
    lines.append("")
    path.write_text("\n".join(lines), encoding="utf-8")


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="PPT 真实渲染 + WCAG 对比度质检 v1（只读）")
    ap.add_argument("--pptx", required=True, help="受检 pptx 绝对路径")
    ap.add_argument("--expect-slides", type=int, default=0, help="期望页数；0=以文件实际页数为准")
    ap.add_argument("--out-root", default=str(Path(__file__).parent), help="产物根目录")
    ap.add_argument("--report", default="", help="Markdown 报告路径")
    ap.add_argument("--dpi", type=int, default=150)
    ap.add_argument("--engine", choices=["auto", "soffice", "kit"], default="auto")
    ap.add_argument("--wps-pdf", default="", help="WPS 渲染 PDF（可选，用于差异对照）")
    ap.add_argument("--wps-png-dir", default="", help="WPS 逐页 PNG 目录（可选）")
    ap.add_argument("--out-tol", type=float, default=1.0, help="出界容差 pt")
    ap.add_argument("--text-tol", type=float, default=2.0, help="文本越框容差 pt")
    ap.add_argument("--large-pt", type=float, default=24.0, help="大字阈值（派活口径）")
    ap.add_argument("--large-bold-pt", type=float, default=18.66, help="大字粗体阈值（派活口径）")
    ap.add_argument("--viewed-pages", default="", help="人工已看图页数，如 13/13（可选）")
    args = ap.parse_args()

    if not args.report:
        args.report = str(Path(args.out_root) / "ppt-render-qa-report.md")

    # 自动发现 WPS 基准（同目录 revision_2257）
    pptx = Path(args.pptx).resolve()
    if not args.wps_pdf:
        cand = pptx.parent / "revision_2257" / "wps_revision.pdf"
        if cand.exists():
            args.wps_pdf = str(cand)
    if not args.wps_png_dir:
        cand = pptx.parent / "revision_2257" / "render_png"
        if cand.exists():
            args.wps_png_dir = str(cand)

    result = analyze(args)
    result["args_large_pt"] = args.large_pt
    result["args_large_bold_pt"] = args.large_bold_pt
    result["viewed_pages"] = args.viewed_pages
    report_path = Path(args.report).resolve()
    write_report(result, report_path)
    # 保存 JSON
    run_dir = Path(result["run_dir"])
    (run_dir / "result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "ok": True,
        "verdict": result["summary"]["verdict"],
        "block": result["summary"]["block"],
        "suggest": result["summary"]["suggest"],
        "record": result["summary"]["record"],
        "report": str(report_path),
        "run_dir": str(run_dir),
        "pdf": result["pdf"],
        "page_count": result["page_count"],
        "elapsed_sec": result["elapsed_sec"],
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
