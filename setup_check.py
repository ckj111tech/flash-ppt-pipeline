#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""环境自检：依赖、渲染后端、submodule。一条命令看还缺什么。"""
from __future__ import annotations

import importlib
import json
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))


def ok(name, detail=""):
    return {"item": name, "ok": True, "detail": detail}


def bad(name, detail):
    return {"item": name, "ok": False, "detail": detail}


def main():
    rows = []
    # python
    rows.append(ok("python", sys.version.split()[0]))
    # deps
    for mod, pkg in (("pptx", "python-pptx"), ("fitz", "pymupdf"), ("PIL", "pillow")):
        try:
            m = importlib.import_module(mod)
            rows.append(ok(pkg, getattr(m, "__version__", "?")))
        except Exception as e:
            rows.append(bad(pkg, "未安装：%s" % e.__class__.__name__))
    # render backends
    kit, node = os.environ.get("DECKQA_KIT_CLI"), os.environ.get("DECKQA_NODE", "node")
    if kit and os.path.exists(kit) and shutil.which(node):
        rows.append(ok("LibreOfficeKit", kit))
    else:
        rows.append(bad("LibreOfficeKit", "未配置 DECKQA_KIT_CLI / DECKQA_NODE（可选）"))
    soffice = shutil.which("soffice") or (r"C:\Program Files\LibreOffice\program\soffice.exe"
                                          if os.path.exists(r"C:\Program Files\LibreOffice\program\soffice.exe") else None)
    rows.append(ok("LibreOffice", soffice) if soffice else bad("LibreOffice", "未安装（render_qa 需要）"))
    # submodule
    sub = os.path.join(HERE, "third_party", "ppt-master")
    have = os.path.isdir(sub) and os.listdir(sub)
    rows.append(ok("ppt-master submodule", sub) if have else
                bad("ppt-master submodule", "未拉取：git submodule update --init --recursive"))
    # git submodule status
    try:
        p = subprocess.run(["git", "-C", HERE, "submodule", "status"], capture_output=True, text=True)
        if p.stdout.strip():
            rows.append(ok("submodule 指针", p.stdout.strip().splitlines()[0]))
    except Exception:
        pass

    print(json.dumps(rows, ensure_ascii=False, indent=2))
    missing = [r["item"] for r in rows if not r["ok"]]
    must = [m for m in missing if m in ("python-pptx", "pymupdf", "pillow", "LibreOffice")]
    print("\n必备缺失：%s" % (", ".join(must) if must else "无"))
    print("可选缺失：%s" % (", ".join(m for m in missing if m not in must) or "无"))
    return 0 if not must else 1


if __name__ == "__main__":
    sys.exit(main())
