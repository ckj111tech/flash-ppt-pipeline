# flash-ppt-pipeline —— 环境准备（Windows PowerShell）
# 用法：powershell -ExecutionPolicy Bypass -File setup.ps1
# 只装 Python 依赖、探测渲染后端，不写任何系统配置，不下载大件。

$ErrorActionPreference = "Stop"
Write-Host "[setup] 开始检查环境" -ForegroundColor Cyan

function Fail([string]$msg) {
    Write-Host "[setup] 缺少：" + $msg -ForegroundColor Yellow
    Write-Host "[setup] 请装好后重新运行本脚本"
    exit 1
}

# 1. Python
$py = (Get-Command python -ErrorAction SilentlyContinue).Source
if (-not $py) { Fail "python（请装 3.10+ 并加入 PATH）" }
Write-Host "[setup] python = $py"
$ver = & python -c "import sys;print(sys.version.split()[0])"
Write-Host "[setup] 版本 $ver"

# 2. 渲染后端探测（二选一即可，不强装）
$backend = "无"
$soffice = "C:\Program Files\LibreOffice\program\soffice.exe"
if (Test-Path $soffice) {
    $backend = "LibreOffice (soffice)"
} else {
    Write-Host "[setup] 未找到 LibreOffice，渲染检查将不可用" -ForegroundColor DarkYellow
}
Write-Host "[setup] 渲染后端 = $backend"

$kit = $env:DECKQA_KIT_CLI
if (-not $kit) {
    Write-Host "[setup] 如需 LibreOfficeKit 渲染，设置环境变量 DECKQA_KIT_CLI 指向其 cli.js；" -ForegroundColor DarkYellow
    Write-Host "        并把 DECKQA_NODE 指向 node。详见 docs/deploy.md。"
}

# 3. 依赖
Write-Host "[setup] 安装 Python 依赖"
& python -m pip install --upgrade pip
& python -m pip install "python-pptx>=1.0" pymupdf pillow
if ($LASTEXITCODE -ne 0) { Fail "pip 安装失败（检查网络或换镜像源）" }

# 4. 自检：跑通工具自身
Write-Host "[setup] 自检工具可用性"
& python tools\ppt_gate.py --help
if ($LASTEXITCODE -ne 0) { Fail "ppt_gate.py 无法运行" }
& python tools\render_qa.py --help
if ($LASTEXITCODE -ne 0) { Fail "render_qa.py 无法运行" }
& python examples\build_mini_deck.py
if ($LASTEXITCODE -ne 0) { Fail "示例 deck 生成失败" }

Write-Host "[setup] 环境就绪" -ForegroundColor Green
Write-Host "[setup] 下一步："
Write-Host "  python tools\ppt_gate.py --pptx examples\mini-deck.pptx --expect-slides 3 --stage final --rules examples\deck-rules.json"
Write-Host "  python tools\render_qa.py --pptx examples\mini-deck.pptx --expect-slides 3 --engine kit --out-root examples\_render --report examples\_render\report.md"
Write-Host "  （渲染需 LibreOffice 或 LibreOfficeKit，见 docs/deploy.md）"