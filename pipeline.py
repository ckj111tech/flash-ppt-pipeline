#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""一条命令跑完流水线：build -> gate -> render -> 报告。

  python pipeline.py --spec examples/deck-spec.example.json --out out/deck.pptx

没有 --spec 时（只有一句需求），打印第一环怎么做：内容要由 Agent 写成 deck-spec，
本脚本不创作内容。详见 AGENT-START.md。

每一步的退出码原样汇总进报告；任何一步失败即停，报告写明失败步与原因。
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable


def run(cmd):
    p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    return p.returncode, (p.stdout or "").strip(), (p.stderr or "").strip()


def render_backend():
    """返回 ('kit'|'soffice'|None)。"""
    if os.environ.get("DECKQA_KIT_CLI") and (shutil.which(os.environ.get("DECKQA_NODE", "node"))):
        return "kit"
    if shutil.which("soffice") or os.path.exists(r"C:\Program Files\LibreOffice\program\soffice.exe"):
        return "soffice"
    return None


def main():
    ap = argparse.ArgumentParser(description="spec -> build -> gate -> render -> report")
    ap.add_argument("--spec", help="deck 规格 JSON（第一环产物）")
    ap.add_argument("--out", help="输出 pptx，默认 out/deck.pptx")
    ap.add_argument("--rules", default=os.path.join(HERE, "examples", "deck-rules.json"))
    ap.add_argument("--no-render", action="store_true", help="跳过渲染检查")
    ap.add_argument("--report", help="报告路径，默认与 pptx 同目录 pipeline-report.md")
    a = ap.parse_args()

    if not a.spec:
        print("还没有 deck-spec。第一环是内容：让 Agent 按 AGENT-START.md 把需求写成 deck-spec.json，")
        print("再回来跑：python pipeline.py --spec <deck-spec.json> --out out/deck.pptx")
        return 2

    out = a.out or os.path.join("out", "deck.pptx")
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    report = a.report or os.path.join(os.path.dirname(os.path.abspath(out)), "pipeline-report.md")
    rows, ok = [], True

    # 1 build
    code, so, se = run([PY, os.path.join(HERE, "tools", "build_deck.py"), "--spec", a.spec, "--out", out])
    rows.append(("build", code, so or se))
    if code != 0:
        ok = False
    info = {}
    if code == 0:
        try:
            info = json.loads(so)
        except Exception:
            pass

    # 2 gate
    gate_json = os.path.join(os.path.dirname(os.path.abspath(out)), "gate.json")
    if ok:
        n = info.get("slides")
        cmd = [PY, os.path.join(HERE, "tools", "ppt_gate.py"), "--pptx", out,
               "--expect-slides", str(n) if n else "1", "--stage", "final",
               "--rules", a.rules, "--out", gate_json]
        code, so, se = run(cmd)
        rows.append(("gate", code, so or se))
        if code != 0:
            ok = False

    # 3 render
    backend = render_backend()
    if ok and not a.no_render:
        if backend is None:
            rows.append(("render", 0, "跳过：未找到 LibreOffice / LibreOfficeKit"))
        else:
            code, so, se = run([PY, os.path.join(HERE, "tools", "render_qa.py"), "--pptx", out,
                                "--expect-slides", str(info.get("slides", 1)),
                                "--engine", backend,
                                "--out-root", os.path.join(os.path.dirname(os.path.abspath(out)), "_render"),
                                "--report", os.path.join(os.path.dirname(os.path.abspath(out)), "_render", "report.md")])
            rows.append(("render", code, (so or se)[:400]))
            if code != 0:
                ok = False

    # 4 report
    lines = ["# Pipeline 报告", "",
             "- 时间：%s" % datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
             "- 规格：`%s`" % os.path.abspath(a.spec),
             "- 产物：`%s`" % os.path.abspath(out),
             "- 大小：%s B" % info.get("bytes", "-"),
             "- SHA1：`%s`" % info.get("sha1", "-"),
             "- 页数：%s" % info.get("slides", "-"),
             "- 结论：**%s**" % ("通过" if ok else "不通过"), "",
             "| 步骤 | 退出码 | 输出摘要 |", "|---|---|---|"]
    for name, code, msg in rows:
        lines.append("| %s | %d | %s |" % (name, code, msg.replace("|", "\\|").replace("\n", " ")[:300]))
    open(report, "w", encoding="utf-8", newline="\n").write("\n".join(lines) + "\n")

    print(json.dumps({"ok": ok, "out": out, "sha1": info.get("sha1"), "slides": info.get("slides"),
                      "report": report, "steps": [r[0] + ":" + str(r[1]) for r in rows]}, ensure_ascii=False))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
