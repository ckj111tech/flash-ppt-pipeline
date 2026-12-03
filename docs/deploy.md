# 部署与环境

这份是"换一台机器要装什么、会踩什么坑"。工具本身是 Python 脚本，Windows 优先，Linux/macOS 需自行替换渲染引擎。

## 1. 依赖矩阵

先试脚本：`powershell -ExecutionPolicy Bypass -File setup.ps1`（Windows）或 `sh setup.sh`（Linux/macOS）。它查 Python、探测渲染后端、装依赖、跑一遍自检。下面这张表是它做的事，脚本失败时可手工照做。

| 依赖 | 必需性 | 用途 | 备注 |
|---|---|---|---|
| Python 3.10+ | 必需 | 三个脚本 | 3.12 实测 |
| `python-pptx` ≥ 1.0 | 必需 | 读/写 pptx | 生成与检查都靠它 |
| `PyMuPDF` (`pymupdf`) | 必需 | 渲染结果分析 | 官方已改 `import pymupdf`，`fitz` 仍可用但有弃用告警 |
| `Pillow` | 必需 | 逐页图与像素比对 | |
| LibreOffice | 强烈建议 | 把 pptx 转 PDF/PNG | 命令行 `soffice --convert-to pdf` 即可，无需 GUI |
| LibreOfficeKit（可选） | 可选 | 更贴近投放端的渲染 | 需 `DECKQA_KIT_CLI` 指向其 `cli.js`、`DECKQA_NODE` 指向 node |
| node ≥ 18 | 可选 | 仅 kit 渲染路径需要 | 不配则回落 soffice |
| ffmpeg | 可选 | 动效导出 GIF/MP4 | 无 ffprobe 时用 `ffmpeg -i` 看时长 |

```bash
pip install python-pptx pymupdf pillow
```

## 2. 目录约定

```
<workspace>/
  docs/            # 你要发的文档
  tools/           # 脚本（ppt_gate.py / render_qa.py / json2pptx.py）
  projects/
    <项目名>/
      research.md  copy.md  style.md  qa.md
      <项目名>.pptx
      _build/
        a/  b/     # 两条制作线各自的工作区，互不覆盖
        live_svg/  # 预览用的逐页 SVG（可选）
```

规则：**两条制作线不共目录**。共用的是契约文件（坐标常量、生成函数、命名规则），不是文件夹。

## 3. 字体

- 中文必须显式指定字体名，不要依赖主题默认（主题字体在不同机器上会回落，行宽随之改变）。
- 像素/位图风格字体需要单独安装；未安装时渲染会回落普通无衬线，看起来"字变丑、换行了"，那是环境问题不是文件问题。
- 装了新字体，必须重跑一遍闸门与渲染——字面宽度变了，溢出判定会变。

## 4. 可选：SVG 逐页预览服务

需要"边改边看"时，把 pptx 拆成逐页 SVG，起一个本地静态服务：

```bash
python -m http.server 6060 --directory <项目>/_build/live_svg
```

注意：预览目录不要与服务写入目录是同一个（边转边写会文件占用报错）。转 SVG 先转到临时目录，再整体覆盖预览目录。

## 5. 已知坑（都真实踩过）

| 现象 | 原因 | 处理 |
|---|---|---|
| `unrecognized arguments` 退出码 2 | 把 `--pptx` 写成了位置参数 | 一律用选项形式：`--pptx deck.pptx` |
| 渲染报 `exit=-1073741819` | LibreOffice 缺 `types.rdb`（安装不完整） | 换 LibreOfficeKit 或重装完整版 |
| WPS COM 打不开文件（HRESULT `-2147467259`） | WPS 未正确注册或会话受限 | 用 python-pptx + zip 校验替代，别在报告里写"WPS 已通过" |
| 中文输出乱码 | 控制台代码页是 cp936 | `set PYTHONUTF8=1` 后再跑 |
| 下载工具链极慢 | 某些镜像限速 | 优先用 PyPI 官方包（如 `imageio-ffmpeg` 内含静态 ffmpeg） |
| `playwright install chromium` 卡死 | 浏览器二进制下载源不可达 | 改用本机已装的 Edge/Chrome：`channel="msedge"` |
| 同一份模板多副本、互相覆盖 | 装了两份 skill 目录 | 自研脚本一律放 `<workspace>/tools`，不改 skill 目录内部文件 |
| 报告写成功后文件仍是旧的 | 写盘非原子、或写到另一个副本 | 写后重算 SHA1 并落盘回执，比对 in/out |

## 6. 上线前自检

```bash
python examples/build_mini_deck.py
python tools/ppt_gate.py --pptx examples/mini-deck.pptx --expect-slides 3 --stage final --rules examples/deck-rules.json
python tools/render_qa.py --pptx examples/mini-deck.pptx --expect-slides 3 --engine soffice --out-root examples/_render --report examples/_render/report.md
```

第一条生成 3 页示例；第二条应当 `exit 0` 且输出 `"pass": true`；第三条出图后自己看一遍。

换成自己的项目时，把 `--rules` 指向你的规格文件（照 `examples/deck-rules.json` 抄：调色板白名单、禁用串、备注字数、进度条几何）。写完规格立刻用它跑一遍闸门，跑不通说明规格本身有冲突。

两条闸门都 `exit 0`，再人工看图。看图记录写进 `qa.md`（写了"已看图 N/N"才算过）。