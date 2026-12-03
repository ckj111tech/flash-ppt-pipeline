#!/usr/bin/env sh
# flash-ppt-pipeline —— 环境准备（Linux / macOS）
# 用法：sh setup.sh
# 只装 Python 依赖、探测渲染后端，不写任何系统配置。

set -eu

echo "[setup] 开始检查环境"

if ! command -v python3 >/dev/null 2>&1; then
    echo "[setup] 缺少：python3（请装 3.10+）"
    exit 1
fi
PY=python3
echo "[setup] python = $($PY -c 'import sys;print(sys.executable)')"

# 渲染后端（二选一）
BACKEND="无"
for p in "/usr/bin/soffice" "/usr/local/bin/soffice" "/Applications/LibreOffice.app/Contents/MacOS/soffice"; do
    if [ -x "$p" ]; then BACKEND="LibreOffice ($p)"; break; fi
done
echo "[setup] 渲染后端 = $BACKEND"
if [ "$BACKEND" = "无" ]; then
    echo "[setup] 提示：未找到 LibreOffice，渲染检查将不可用（见 docs/deploy.md）"
fi

echo "[setup] 安装 Python 依赖"
$PY -m pip install --upgrade pip
$PY -m pip install "python-pptx>=1.0" pymupdf pillow

echo "[setup] 自检工具可用性"
$PY tools/ppt_gate.py --help
$PY tools/render_qa.py --help
$PY examples/build_mini_deck.py

echo "[setup] 环境就绪"
echo "[setup] 下一步："
echo "  python3 tools/ppt_gate.py --pptx examples/mini-deck.pptx --expect-slides 3 --stage final --rules examples/deck-rules.json"
echo "  python3 tools/render_qa.py --pptx examples/mini-deck.pptx --expect-slides 3 --engine kit --out-root examples/_render --report examples/_render/report.md"