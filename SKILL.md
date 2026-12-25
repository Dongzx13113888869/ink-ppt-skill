---
name: ink-ppt-skill
description: 生成水墨国风商务演示文稿（PPTX）。当用户要做述职报告、工作汇报、年度总结等中文商务 PPT，或要求水墨/宣纸/国风/新中式风格、用 python-pptx 程序化生成 PPTX 并渲染校验时使用。内置 10 页完整版式代码、程序绘制的墨夜山封面与宣纸内页、朱砂印章、字体切换（微软雅黑商务体 / 启体 / 行书）和 LibreOffice 渲染校验流程。
---

# 水墨国风商务 PPT 生成

用 `python-pptx` 程序化生成 16:9 中文商务演示文稿：深墨蓝水墨夜山封面 + 宣纸内页 + 朱砂印章 + 古金/朱砂点缀。所有背景与印章由代码绘制，不依赖外部图片素材或图像生成额度。

## 适用场景

- 述职报告、年度总结、工作汇报、部门介绍、计划汇报
- 需要「新中式 / 水墨 / 宣纸 / 国风」但保持正式商务感的场合
- 需要可编辑 PPTX（原生文本框、表格、形状），而不是图片拼贴

## 快速开始

```bash
# 1) 安装依赖（建议虚拟环境）
python3 -m venv .venv && . .venv/bin/activate
pip install -r requirements.txt

# 2) 生成背景与印章（assets/ 已预生成，可跳过；改了印章文字再跑）
python scripts/make_bg_ink.py

# 3) 生成 PPTX（默认商务字体：微软雅黑 + Georgia 数字）
python scripts/make_deck.py
# 自定义输出路径
PPT_OUT=/path/to/述职报告.pptx python scripts/make_deck.py

# 4) 转 PDF、检查嵌入字体、逐页导出 PNG
bash scripts/render_check.sh out/述职报告_水墨商务版.pptx

# 5) 拼 10 页总览图
python scripts/make_preview.py out/render out/preview.png
```

依赖系统工具：LibreOffice（`soffice`）、poppler（`pdfinfo` / `pdffonts` / `pdftoppm`）。macOS 可用 `brew install --cask libreoffice` 和 `brew install poppler`。

## 字体模式

字体文件不随仓库分发，需自行安装到系统（macOS 放 `~/Library/Fonts` 后执行 `fc-cache -f`）。

| 模式 | 环境变量 | 效果 |
| --- | --- | --- |
| 商务字体（默认） | 不传 | 全部微软雅黑加粗标题；封面 82pt、目录 60pt、结束页 72pt、内页标题 28pt；数字 Georgia |
| 启体 | `PPT_DISPLAY_FONT="FZQiTi-S14S" PPT_TITLE_FONT="FZQiTi-S14S"` | 封面/目录/结束页/内页标题用方正启体 34pt 非加粗 |
| 行书 | `PPT_DISPLAY_FONT="FZOuYangZhongShiXingShu-Regular" PPT_TITLE_FONT="FZOuYangZhongShiXingShu-Regular"` | 标题用行书，正文仍微软雅黑 |
| 自定义 | `PPT_FONT` / `PPT_DISPLAY_FONT` / `PPT_TITLE_FONT` | 任意已安装字体名 |

> 注意：`PPT_DISPLAY_FONT` 与 `PPT_TITLE_FONT` 要同时传，否则内页标题会退回正文字体。

## 工作流程

1. **定内容与页数**：先列大纲（封面 / 目录 / 概述 / 数据速览 / 2–4 个重点章节 / 计划 / 结束页）。示例为 10 页结构（内容为虚构演示数据），见 `references/design-system.md` 的页面地图。
2. **改内容**：`scripts/make_deck.py` 中每页一个 `# S1 ... # S10` 区块，直接改字符串、数字、表格数组即可。长标题自动降字号（第 9 页 `len(t1) > 12` 时 16.5pt）。
3. **换素材**：`scripts/make_bg_ink.py` 生成 `assets/ink_cover.jpg`（默认无月；`PPT_WITH_MOON=1` 开启淡月）、`ink_content.jpg` 与四枚印章。印章文字在 `__main__` 里改 `make_seal("文字", "文件名.png")`，并同步 `make_deck.py` 的 `SEAL_*`。
4. **生成**：`python scripts/make_deck.py`。
5. **渲染校验（必做）**：`bash scripts/render_check.sh <pptx>`，然后逐页看 `out/render/p-*.png`。重点检查：
   - `pdffonts` 里只有预期字体，没有 `STYuanti` / `STXingkai` / `DejaVu` 等回退；
   - 标题不换行、不溢出、不压到右上角小字与朱印；
   - 表格列宽、卡片内文字行数、页脚页码正常；
   - 封面/结束页文字与背景对比度足够。
6. **交付**：PPTX + PDF + 预览图。覆盖已有交付物前先备份。

## 设计系统速查

- 画布：13.333 × 7.5 in（16:9）
- 深墨蓝：`#0A141E` / `#142A3A` / `#244458`；正文墨色 `#1B1F24`、`#2B2A28`
- 古金：`#B08A4A`、亮金 `#D8BA80`、暗金 `#856430`；暖纸 `#FDFBF6`、`#F5F0E5`、`#EEE1C6`
- 朱砂：`#A63A2B`；分隔线 `#DCD2BE`；水印数字 `#ECE4D4`
- 数字字体 Georgia；正文微软雅黑；标题按模式切换
- 页眉：左侧金条 + 金色小标签 + 标题；右上「二〇二六 · 年度述职」+ 0.37in「资管」朱印
- 页脚：细线 + 「综合管理处 · 二〇二六年度述职报告」+ `NN / 10`
- 卡片：圆角 0.05–0.08、暖白底、细边 `#DCD2BE`、柔和投影、左侧金色竖条
- 表格：深墨蓝表头 + 金色下边线；数据行暖白/暖纸交替；首列加粗

完整坐标、字号与组件说明见 `references/design-system.md`。

## 常见坑

- **字体回退**：LibreOffice 可能复用旧进程。转换前必须 `pkill -f soffice; sleep 1`，转换后必须用 `pdffonts` 验证。
- **字体名**：PPTX 里写中文名「微软雅黑」；LibreOffice 解析为 `MicrosoftYaHei`。macOS 需装微软雅黑（Office 自带）并刷新 fontconfig。
- **路径**：脚本用 `HERE` 定位 `assets/`，可在任意目录运行；输出用 `PPT_OUT` 或默认 `out/`。
- **长标题**：14 字以上标题用 16.5pt 单行；再长就改文案或拆行，不要硬压字号。
- **环境重启**：`pdftoppm` 可能被中断，PDF 已生成时只需重跑 `pdftoppm`。
- **版权**：不要提交字体文件；仓库 `.gitignore` 已排除 `*.ttf/*.ttc/*.otf`。

更多排错见 `references/troubleshooting.md`。

## 目录结构

```
ink-ppt-skill/
├── SKILL.md
├── README.md
├── requirements.txt
├── scripts/
│   ├── make_bg_ink.py     # 程序绘制封面/内页背景与朱砂印章
│   ├── make_deck.py       # 10 页 PPTX 生成（版式 + 示例内容）
│   ├── render_check.sh    # LibreOffice 转 PDF + 字体检查 + PNG
│   └── make_preview.py    # 拼总览图
├── assets/                # 预生成的背景与印章
├── references/
│   ├── design-system.md
│   ├── workflow.md
│   └── troubleshooting.md
└── preview.png            # 10 页总览
```
