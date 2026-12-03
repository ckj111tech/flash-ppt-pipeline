# AGENT-START —— 一句话开工

在这个仓库里，任何人（或任何 Agent）说出 **「帮我把 XXX 做成一份 PPT」**，就照这份文件跑。
不需要先懂工具，五环按顺序走，每一环都有明确的输入、输出和验收。

> 这个仓不替你创作内容——内容与版式是决策，要有 Agent 在场。仓提供的是：规格格式、生成器、闸门、渲染检查、依赖接入。

## 五环

| 环 | 做什么 | 输入 | 产物 | 验收 |
|---|---|---|---|---|
| 1 内容 | 把需求写成 deck spec：每页标题/要点/备注 | 一句需求或 `brief.md` | `deck-spec.json`（照 `spec/deck-spec.schema.json`） | 事实核实过；每页一个观点；备注 60–150 字 |
| 2 生成 | 规格转 pptx | `deck-spec.json` | `out/deck.pptx` | `build_deck.py` exit 0 |
| 3 闸门 | 静态检查：色板/字体/越界/禁用串/进度条/备注 | `out/deck.pptx` + `deck-rules.json` | `gate.json` | `ppt_gate.py` exit 0 |
| 4 渲染 | 转图看完，并查对比度/溢出 | `out/deck.pptx` | 页图 + `qa.md` | `render_qa.py` exit 0，且 `qa.md` 写明「已看图 N/N」 |
| 5 交付 | 汇总证据 | 2–4 环产物 | `pipeline-report.md` | 结论=通过，含 SHA1 与页数 |

第 2–5 环一条命令跑完：

```bash
python pipeline.py --spec deck-spec.json --out out/deck.pptx
```

只跑第 2–3 环（无渲染环境时）：加 `--no-render`。

## 第 1 环怎么做才对

1. **先定规格再写内容**：页数、每页字数、调色板、字体、主图区、页脚、进度条。这些进 `deck-spec.json` 的 `meta`/`palette`/`progress`/`footer`。
2. **每页只讲一个观点**。标题是结论，不是话题。
3. **备注写讲稿**，60–150 字，能照着讲；不是复述标题。
4. **事实先核实再上屏**。查不到的写「待定」，不要编。要引用的原文单独放，别混进上屏文字。
5. 版式从六个预设里选：`cover / section / bullets / two_col / quote / end`。不要自己发明坐标，会破坏栅格。

## 什么时候要 ppt-master

`build_deck.py` 是**确定性排版**：位置准、可编辑、能过闸门，但视觉上限是"干净规整"。

要**模板级视觉**（复杂版式、动画、转场、字体嵌入、视频）时，用 `third_party/ppt-master`（MIT，见 `docs/dependencies.md`）：

```bash
git submodule update --init --recursive
python third_party/ppt-master/scripts/pptx_to_svg.py out/deck.pptx -o preview --roundtrip
python third_party/ppt-master/scripts/svg_to_pptx.py <编辑后的 svg 目录> -o out/deck-hq.pptx
```

它就是当初生成精美 PPT 的那套排版引擎；`build_deck.py` 负责"结构对、能过闸"，ppt-master 负责"更好看"。

## 交付前四问

1. 闸门和渲染都 exit 0 了吗？
2. `qa.md` 里写了「已看图 N/N」吗（N = 总页数）？
3. 报告里的 SHA1 和产物对得上吗？
4. 有没有「待定」的东西被写成了既成事实？
