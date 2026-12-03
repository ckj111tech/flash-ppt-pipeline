# flash-ppt-pipeline

一套"多 Bot 协作产出 PPT"的工程化流水线：**规格冻结 → 内容 → 设计 → 双线制作 → 机器闸门 + 人工看图**，配套四个可直接用的脚本。

它不是模板库，也不是生成器。它解决的是一类具体的事故：几个人（或几个 Agent）并行做同一份 deck，没有冻结的规格、没有变更单、没有统一实现，最后 14 个版本互相推翻、5 类样式不一致、事实错误直到交付前才被发现。

> 结论先写在这里：**标准要先于生产。** 规格没冻结就开工，做多少遍都白做。

**适合谁**：用 Python 批量产出 pptx 的人；多个 Agent / 多人并行做同一份 deck 的人；被"做完了但没人知道 / 改了三轮还在改同一处 / 交付前才发现事实错"困住的人。**不适合**指望一条命令自动生成好看 PPT 的场景——这里没有模板，只有约束和检查。

## 目录

```
setup.ps1 / setup.sh   一键环境准备（查 python、探测渲染后端、装依赖、跑自检）
docs/       流水线约定(pipeline.md) · 两个检查器用法(qa-tooling.md) · 部署与环境(deploy.md)
tools/      ppt_gate.py（静态闸门） · render_qa.py（真渲染 + WCAG 对比度）
            json2pptx.py（HTML 设计层的 JSON 排版 → 原生 pptx）
examples/   build_mini_deck.py（生成 3 页自检 deck）· mini-deck.pptx · deck-rules.json（规格样例）
            sample-page02.html（可拖拽/可改字的 HTML 设计层样张）· sample-page02-layout.json
roster/     七个角色模板(roles/) · 群公告(group-notice.md) · 四套模板(templates.md)
            roster.example.json（角色/模型/能力清单）
skills/     multi-bot-delivery-gates（把门禁写成 Agent 可读的 skill）
.github/    workflows/ci.yml（每次 push 自动跑闸门 + 拦坏样本 + 画布契约回归）
```

## 三步起来

```bash
# 1. 环境（装依赖、探测渲染后端、跑自检）
powershell -ExecutionPolicy Bypass -File setup.ps1      # Windows
sh setup.sh                                             # Linux/macOS

# 2. 自检：生成示例 deck 并过闸门（应当 exit 0 且 pass=true）
python examples/build_mini_deck.py
python tools/ppt_gate.py --pptx examples/mini-deck.pptx --expect-slides 3 \
  --stage final --rules examples/deck-rules.json

# 3. 编队：把 roster/roles/*.md 填进各 Bot 指令，roster/group-notice.md 贴进群公告
```

`--rules` 把写死的规格变成可配：调色板白名单、禁用串、备注字数区间、进度条几何、chevron 关键词。仓库给了 `examples/deck-rules.json` 作样例，改它就把闸门改成你的项目的规格。

## 流水线（五环）

| 环 | 角色 | 产物 | 硬约束 |
|---|---|---|---|
| 1 | 资料研究员 | `research.md` | 必附**禁说清单**（不可断言 / 不可写成引号），不附不算交付 |
| 2 | 文案设计者 | `copy.md` | 上屏与备注分开，每句挂 `fact-id`，逐条对照禁说清单 |
| 3 | 风格敲定者 | `style.md` | 立项 15 分钟内出 v1.0 并冻结（页数/字数/色板/字体/主图区/页脚/进度/命名） |
| 4 | 制作者 A / B | `*.pptx` | 两个**平级并列**单元，各接派活、各自回执，互不派活互不审稿；共用同一套坐标常量与生成函数 |
| 5 | 质检员 | `qa.md` | 两段式：样张段查风格规格，成片段查事实与文件；只查不改 |

## 十道门禁

1. **规格冻结**：15 分钟内 `style.md` v1.0，无规格不开工
2. **变更单**：改什么 / 作废什么 / 影响哪几页 / 谁重做 / 多久；无单不执行
3. **事实门禁**：禁说清单前置，上屏每句挂 `fact-id`，禁用串扫描不为 0 不出图
4. **样张先行**：先 1 页定稿给人看过，点头才铺全片
5. **双线共用**：同一坐标常量 + 同一生成函数；合并前跑一致性对比
6. **质检两段**：先跑机器闸门，`exit 1` 不许交接，`note` 记录放行；再人工看图
7. **阻断分级**：事实错 / 打不开 / 溢出 / 禁用串 = 阻断；字号 ±1pt、留白、轻微越界 = 记录放行
8. **派活六项**：目标 / 输入路径 / 产物路径 / 验收 / 截止 / 超时预案；超时 5 分钟未报即当阻塞
9. **落盘即报**：路径 + SHA1 + 改了什么 + 点名质检；未报 = 未交付
10. **硬截止**：先交最小可用，再迭代

## 三个工具在做什么

- `ppt_gate.py` — 不开 PowerPoint 就能查：文件能否解析、页数、色值白名单、字体是否显式设置、元素是否越界、禁用串、备注字数、页脚与进度条、双线 `--compare` 差异。`--stage sample|final` 两段口径。
- `render_qa.py` — 真渲染后再查：逐页出图，按 WCAG 2.1 SC 1.4.3 算文字与背景对比度（普通文本 4.5:1，大字 3:1），文字溢出与图片比例失真。引擎可用 LibreOffice / LibreOfficeKit。
- `json2pptx.py` — 把 HTML 设计层导出的排版 JSON 转成**原生可编辑** pptx（文本框、矩形，非截图），px→pt 按 ×0.75、px→EMU 按 914400/96，位置误差 0 EMU。

三者串起来就是一条可交付的链路：**HTML 里排版 → JSON → 原生 pptx → 闸门 → 真渲染看图**。

## 快速上手

```bash
pip install python-pptx pyMuPDF pillow

# 静态闸门（--rules 可选，不传则用内置默认规格）
python tools/ppt_gate.py --pptx deck.pptx --expect-slides 13 --stage final --rules examples/deck-rules.json
# 真渲染 + 对比度
python tools/render_qa.py --pptx deck.pptx --expect-slides 13 --engine kit --out-root _render --report _render/report.md
# HTML 设计层 JSON → pptx
python tools/json2pptx.py examples/sample-page02-layout.json out.pptx
```

退出码约定：`0` 通过 / `1` 阻断 / `2` 契约或参数错误 / `3` 环境错误。

## 能到什么程度算"一键"

**工具层是两条命令**（`setup` + `build_mini_deck`→`ppt_gate`），跑通即说明环境与闸门都就绪。

**编队层不是**：创建 Bot、挂能力、发群公告都要在平台界面上点，仓库只能给模板。所以完整部署是：`setup` → 自检 → 照 `roster/` 建 Bot 贴指令 → 建群贴公告。约 20 分钟，之后每次立项只需走五环流水线。

## 边界与已知限制

- 只做**原生可编辑**产物；不把截图、PDF 贴进 pptx 冒充成品。
- 不承诺"任意 SVG ↔ PPTX 无损往返"；定点回写只改被点名的形状（运行级、字号、填充），改结构一律重排。
- 渲染引擎与投放端（PowerPoint / WPS / LibreOffice）的字体度量不同，同一份文本在 LO 可见的溢出可能在实际放映端不存在——报告里分 `真溢出` / `仅渲染器可见` / `引擎字体度量差异` 三类，别把后两类当返工理由。
- 字体必须显式指定；像素字体的字面宽度与普通无衬线不同，换字体会改行宽，需重跑闸门。

## 许可

代码 MIT（见 `LICENSE`）。仓库**不包含**任何第三方技能、字体二进制或受版权保护的演示素材；示例页只含占位文案。若你要用像素字体（如 Zpix），自行安装并遵守其许可。