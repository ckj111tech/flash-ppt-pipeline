# 两个检查器：怎么用、会误报什么

## ppt_gate.py —— 静态闸门（不开 PowerPoint）

```bash
python tools/ppt_gate.py --pptx deck.pptx --expect-slides 13 --stage final --rules examples/deck-rules.json
python tools/ppt_gate.py --pptx deck.pptx --stage sample --png-dir pages/
python tools/ppt_gate.py --compare a/deck.pptx b/deck.pptx
python tools/ppt_gate.py --pptx deck.pptx --ban-file banned.txt --out gate.json
```

| 参数 | 作用 |
|---|---|
| `--pptx` | 受检文件（**必须用选项形式，不要写成位置参数**） |
| `--expect-slides` | 期望页数，不符记阻断 |
| `--png-dir` | 逐页图目录，用于越界/溢出联合判断 |
| `--ban-file` | 禁用串清单，一行一条 |
| `--rules` | **规格文件**，覆盖写死的默认值：`palette_allow`/`palette_ban`/`extra_strings`/`notes_range`/`progress{y,x0,w,h,gap}`/`chevron{y,words}`/`notes_required`/`progress_required`。样例见 `examples/deck-rules.json` |
| `--stage sample\|final` | 两段口径：sample 只看规格项，final 全查 |
| `--compare A B` | 双线一致性对比（页脚、基线、色值、字号） |
| `--out` | JSON 输出路径 |

输出 JSON：`{"pass": bool, "block": n, "suggest": n, "note": n, "items": [...], "meta": {"sha1": ..., "bytes": ..., "slides": ...}}`。

退出码：`0` 通过 / `1` 阻断 / `2` 参数或契约错误 / `3` 环境错误。

查什么：文件可解析、页数、色值是否在白名单、字体是否显式设置（`font.name` 为空即回落主题字体）、元素是否越界、禁用串、备注字数区间、页脚与进度条是否存在且格数正确、双线差异。

不查什么：文字是否被挤压（需要真渲染）、对比度、图片比例。这些交给 `render_qa.py`。

## render_qa.py —— 真渲染 + WCAG 对比度

```bash
python tools/render_qa.py --pptx deck.pptx --expect-slides 13 --engine kit \
  --out-root _render --report _render/report.md --dpi 150
```

| 参数 | 作用 |
|---|---|
| `--engine auto\|soffice\|kit` | 渲染引擎；`kit` 走 LibreOfficeKit，`soffice` 走命令行 |
| `--out-tol` / `--text-tol` | 越界与溢出容差 |
| `--large-pt` / `--large-bold-pt` | 大字判定阈值，默认 18pt / 14pt bold（WCAG） |
| `--wps-pdf` / `--wps-png-dir` | 提供投放端基准，用于区分"真溢出"与"仅渲染器可见" |
| `--viewed-pages` | 人工看图记录，写进报告 |

`--engine kit` 需要外部渲染器：设 `DECKQA_KIT_CLI` 指向 LibreOfficeKit 的 `cli.js`、`DECKQA_NODE` 指向 node 可执行文件（不设则用 PATH 里的 `node`）。未配置时请用 `--engine soffice`，或 `--engine auto` 让脚本自己回落。

对比度算法（WCAG 2.1 SC 1.4.3）：

- 相对亮度 `L = 0.2126R + 0.7152G + 0.0722B`，sRGB 线性化阈值 `0.04045`
- 对比度 `(L1 + 0.05) / (L2 + 0.05)`
- 普通文本 ≥ 4.5:1，大字（≥18pt 或 ≥14pt bold）≥ 3:1

结论三分类，**这一点很关键**：

| 分类 | 含义 | 处理 |
|---|---|---|
| 真溢出 | 渲染器与实际投放端都越界 | 阻断，返工 |
| 仅渲染器可见 | 只有本机渲染引擎能看到该文本 | 单列待人工复核，不阻断 |
| 引擎字体度量差异 | 两侧字号/行高换算不同 | 记录 |

## 三个已知误报来源

1. **字体未装**：pptx 里写了字体名（如像素字体），但系统没装，渲染回落普通无衬线 → 看起来"字变丑/行宽变了"，不是文件错，是环境缺字体。
2. **文字被拉伸**：默认文本框开启"自动调整"，渲染端按容器缩放字号；要点是显式关掉 autofit 并给足宽度。
3. **装饰性元素对比度**：页码、压角标记常用低对比配色。按 WCAG 它确实不达标，但它是装饰而非信息 → 要么提亮到阈值，要么在质检口径里显式列为例外（并在报告里写清理由，别偷偷放过）。

## HTML 设计层 → pptx

```bash
python tools/json2pptx.py examples/sample-page02-layout.json out.pptx
```

- 画布：`1280×720 px` = `960×540 pt`；`pt = px × 0.75`，`EMU = px × 914400/96`
- 全部输出为原生文本框/矩形，可编辑；不使用图片贴图
- 位置可回环验证：读回 pptx 的 `sh.left/sh.top` 与 JSON 换算值比对，误差应当为 0 EMU
- 字面墨迹与会给出坐标存在 ascent 差异（常见 +1~2px），这是字体度量，不是定位错误

编辑页 `examples/sample-page02.html` 是自包含单文件（无 CDN）：文字可直接改，元素可拖拽，右侧面板改坐标/字号/颜色，导出 JSON 即可进转换器。