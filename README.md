# flash-ppt-pipeline

一条能**自己跑完**的 PPT 流水线：**规格 → 生成 → 闸门 → 真渲染 → 交付**。
给一份 `deck-spec.json`，一条命令出一份可交付、可编辑、过了机器检查和渲染检查的 pptx。

它的定位是**流水线**，不是模板库，也不是"一句咒语出大片"的黑盒：内容与版式是决策，由 Agent（或你）写成规格；仓负责把你写的规格**稳定地**变成合格文件，并在每一步设卡。

> 两条原则写在最前面：**标准先于生产**（规格没冻结就开工，做几遍都白做）；**检查先于人眼**（能机器判的先跑脚本，人只看图）。

## 30 秒上手

```bash
git clone --recurse-submodules <this repo>
powershell -ExecutionPolicy Bypass -File setup.ps1     # 或 sh setup.sh
python pipeline.py --spec examples/deck-spec.example.json --out out/deck.pptx
```

最后一条会依次跑 **生成 → 闸门 → 渲染**，并写出 `out/pipeline-report.md`；结尾打印 `{"ok": true, "sha1": ..., "steps": ["build:0","gate:0","render:0"]}` 就算全通。

## 一句话怎么开工

真的只想说一句「帮我做一份讲 XXX 的 PPT」？看 **[AGENT-START.md](AGENT-START.md)**。
它把这句话拆成五环，每环写清输入、产物、验收；任何 Agent 读它就能接手。第 2–5 环是一条命令。

## 目录

```
AGENT-START.md      一句话开工的五环流程（人和 Agent 都读这个）
pipeline.py         一条命令：build -> gate -> render -> 报告
setup.ps1 / setup.sh / setup_check.py   环境准备与自检
spec/               deck-spec.schema.json（规格格式）
tools/              build_deck.py（规格->pptx，六个版式预设）
                    ppt_gate.py（静态闸门）· render_qa.py（真渲染 + WCAG 对比度）
                    json2pptx.py（单页排版 JSON -> 原生 pptx）
examples/           deck-spec.example.json · spec-deck.pptx · deck-rules.json（闸门规格样例）
                    deck-spec.warm.json · deck-rules.warm.json · deck-warm.pptx（暖色六页全套示例）
                    build_mini_deck.py · mini-deck.pptx · sample-page02.html/json
docs/preview/       暖色示例六页的渲染图（warm-deck.png 是 2×3 总览）
docs/               pipeline.md（五环与十门禁）· qa-tooling.md（检查器）· deploy.md（部署）· dependencies.md（外部依赖）
roster/             七个角色模板(roles/) · 群公告(group-notice.md) · 四套模板(templates.md) · roster.example.json
skills/             multi-bot-delivery-gates（把门禁写成 Agent 可读的 skill）
third_party/        ppt-master（submodule，MIT，排版引擎；不拷源码进主仓）
.github/workflows/  ci.yml（每次 push 跑：生成 + 闸门 + 拦坏样本 + 画布契约）
```

## 五环

| 环 | 谁做 | 产物 | 命令 / 验收 |
|---|---|---|---|
| 1 内容 | 你或 Agent | `deck-spec.json` | 照 `spec/deck-spec.schema.json`；事实核实，每页一个观点，备注 60–150 字 |
| 2 生成 | `build_deck.py` | `out/deck.pptx` | exit 0 |
| 3 闸门 | `ppt_gate.py` | `gate.json` | exit 0（色板/字体/越界/禁用串/进度条/备注/双线差异） |
| 4 渲染 | `render_qa.py` | 页图 + `qa.md` | exit 0，且 `qa.md` 写「已看图 N/N」 |
| 5 交付 | 你 | `pipeline-report.md` | 结论=通过，含 SHA1 与页数 |

多人 / 多 Agent 并行时，五环再叠一层角色分工与十门禁（详见 `docs/pipeline.md` 与 `roster/`）。

## 六个版式预设

`cover`（封面）· `section`（章节）· `bullets`（要点）· `two_col`（两栏）· `quote`（引用）· `end`（收束）。
坐标与字号都在 `tools/build_deck.py` 里按 1280×720 栅格定死；想改版式改代码，不要改规格里的坐标——那会破坏栅格一致性。

## 示例页（暖色，六页全套）

仓库里带一份完整的暖色示例：`examples/deck-spec.warm.json`（规格）+ `examples/deck-rules.warm.json`（闸门规格）+ `examples/deck-warm.pptx`（成品）。
六页分别演示六个版式，配色是暖棕底 + 琥珀主色 + 陶土强调色，全部过了闸门与真渲染检查。

![暖色示例六页](docs/preview/warm-deck.png)

单页图在 `docs/preview/warm-p01.png` … `warm-p06.png`。自己重跑一遍：

```bash
python tools/build_deck.py --spec examples/deck-spec.warm.json --out out/warm.pptx
python tools/ppt_gate.py --pptx out/warm.pptx --expect-slides 6 --stage final --rules examples/deck-rules.warm.json
python tools/render_qa.py --pptx out/warm.pptx --expect-slides 6 --engine kit --out-root out/render --report out/render/report.md
```

换配色只改 `palette`（bg/panel/line/ink/accent/warm/info/muted 八个值），再把同样八个色号写进 `deck-rules*.json` 的 `palette_allow`、`accent` 写上主色，闸门就跟着你的新配色判。

## 十道门禁（多 Agent 并行时强制）

1. **规格冻结**：15 分钟内规格 v1.0，无规格不开工
2. **变更单**：改什么 / 作废什么 / 影响哪几页 / 谁重做 / 多久；无单不执行
3. **事实门禁**：禁说清单前置，上屏每句挂 `fact-id`，禁用串扫描不为 0 不出图
4. **样张先行**：先 1 页定稿给人看过，点头才铺全片
5. **双线共用**：同一坐标常量 + 同一生成函数；合并前跑 `--compare`
6. **质检两段**：先跑机器闸门，`exit 1` 不许交接；再人工看图
7. **阻断分级**：事实错 / 打不开 / 溢出 / 禁用串 = 阻断；字号 ±1pt、留白、轻微越界 = 记录放行
8. **派活六项**：目标 / 输入 / 产物 / 验收 / 截止 / 超时预案
9. **落盘即报**：路径 + SHA1 + 改了什么 + 点名质检
10. **硬截止**：先交最小可用，再迭代

## 三个检查/生成器在做什么

- `build_deck.py` — 规格 JSON → pptx。六个版式预设，文字全部可编辑文本框，latin 与 ea 字体槽都显式写死（避免回落），进度条/页脚按规格生成。
- `ppt_gate.py` — 不开 PowerPoint 就能查：文件可解析、页数、色值白名单、字体显式、越界、禁用串、备注字数、页脚与进度条、双线 `--compare`。`--rules` 把规格外置，`--stage sample|final` 两段口径。
- `render_qa.py` — 真渲染后查：逐页出图，按 WCAG 2.1 SC 1.4.3 算对比度（普通文本 4.5:1，大字 3:1），查文字溢出与图片比例失真。引擎 LibreOffice / LibreOfficeKit。

退出码统一：`0` 通过 / `1` 阻断 / `2` 契约或参数错误 / `3` 环境错误。

## 想要"更好看"

`build_deck.py` 给的是**确定性排版**：位置准、可编辑、能过闸，视觉上限是"干净规整"。
要模板级视觉（复杂版式、动画、转场、字体嵌入、视频），接 `third_party/ppt-master`（MIT，submodule）——就是当初做精美 deck 用的那套 SVG 排版引擎。用法见 `AGENT-START.md` 与 `docs/dependencies.md`。

## 边界与已知限制

- 只做**原生可编辑**产物；不把截图、PDF 贴进 pptx 冒充成品。
- 不承诺"任意 SVG ↔ PPTX 无损往返"；定点回写只改被点名的形状（运行级、字号、填充），改结构一律重排。
- 渲染引擎与投放端（PowerPoint / WPS / LibreOffice）的字体度量不同：LO 里可见的溢出在实际放映端可能不存在，报告分 `真溢出` / `仅渲染器可见` / `引擎字体度量差异` 三类，别把后两类当返工理由。
- 字体必须显式指定；换字体会改行宽，需重跑闸门。

## 许可

本仓代码 MIT（见 `LICENSE`）。
`third_party/ppt-master` 为 **MIT**（作者 Hugo He，https://github.com/hugohe3/ppt-master ），以 submodule 指针方式引用，其 `LICENSE` 随源码保留。
仓库**不包含**字体二进制或受版权保护的演示素材；示例页只含占位文案。用像素字体（如 Zpix）自行安装并遵守其许可。
