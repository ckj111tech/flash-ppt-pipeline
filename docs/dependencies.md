# 外部依赖：装什么、为什么、什么许可

这个仓自己只含"编排 + 规格 + 闸门 + 生成器 + 适配层"。三件能力靠外部依赖，缺了功能会打折。

## 1. ppt-master（排版引擎，MIT）

- **来源**：https://github.com/hugohe3/ppt-master ｜作者 Hugo He ｜MIT License
- **本仓接法**：git submodule，指向 tag `v6.10.1`（commit `ecc52633e52b010b42cc74264500d5b8aadf170b`），**没有**把代码拷进主仓，只存一个 commit 指针。
- **拉取**：

  ```bash
  git submodule update --init --recursive
  ```

  首次会下载约 138 MB（上游仓体积），之后只按需更新。
- **升级**：改 tag 后重新 `git submodule update --remote third_party/ppt-master` 并提交指针变更。
- **许可义务**：MIT 要求保留版权与许可声明。它的 `LICENSE` 随 submodule 原样保留，不要删。本仓分发的是指针，不构成再分发它的代码，但仍请保留署名与来源链接。

## 2. LibreOffice（渲染检查用，MPL/LGPL）

`render_qa.py` 用它把 pptx 转成图，才能查对比度、溢出、缺字。

- Windows：装 LibreOffice，默认路径 `C:\Program Files\LibreOffice\program\soffice.exe`。
- Linux：`apt-get install -y libreoffice`（CI 里已用）。
- macOS：`brew install --cask libreoffice`。
- 可选：LibreOfficeKit（`DECKQA_KIT_CLI` 指向其 `cli.js`，`DECKQA_NODE` 指向 node），渲染更稳。
- **已知坑**：缺失 `types.rdb` 时进程直接退 `-1073741819`（Windows 上见过），重装该组件即可。

## 3. WPS Office（可选，原生 pptx 产线）

需要"WPS 原生可编辑对象"或公司模板时用 WPS COM 产线。非必需：`build_deck.py` 用 python-pptx 就够通用场景。

- Windows + WPS 安装后，用其 COM 接口。
- **已知坑**：`Presentations.Open` 在部分版本返回 `HRESULT -2147467259`，不可静默忽略，要回退到 python-pptx 路径。

## 4. Python 依赖

```
python-pptx>=1.0
pymupdf
pillow
```

`setup.ps1` / `setup.sh` 会自动装。

## 5. 字体

`deck_spec.meta.font` 要写一个**目标机器上真实存在**的字体，否则渲染回落、字宽会变。
中文建议 `Microsoft YaHei`（Windows）/ `Noto Sans CJK SC`（Linux）。做完在目标机器上渲一遍确认，别只在自己机器上看。

## 体检

```bash
python setup_check.py        # 或 setup.ps1 / setup.sh 最后打印的自检结果
```
