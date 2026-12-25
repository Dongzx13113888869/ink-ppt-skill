# 水墨国风商务 PPT Skill

一个可复用的 AI 技能（OpenCode / Claude Code Skill）：用 `python-pptx` 程序化生成**水墨国风商务演示文稿**——深墨蓝水墨夜山封面、宣纸内页、朱砂印章、古金点缀，原生可编辑文本框与表格。

![10 页总览](preview.png)

## 特点

- **纯代码生成**：背景与印章由 `numpy + Pillow` 程序绘制，无需图片素材或图像生成额度
- **正式商务感**：默认微软雅黑 + Georgia 数字；可一键切换方正启体 / 行书标题
- **完整 10 页版式**：封面、目录、职责总览、数据速览、清查盘点、资产验收、日常管理、报表与出租、工作计划、结束页
- **可编辑**：所有文字、表格、卡片均为 PPTX 原生对象
- **可验证**：内置 LibreOffice 转 PDF、`pdffonts` 字体检查、逐页 PNG 与总览图脚本

## 安装为技能

```bash
# OpenCode
git clone git@github.com:Dongzx13113888869/ink-ppt-skill.git \
  ~/.config/opencode/skills/ink-ppt-skill

# Claude Code
git clone git@github.com:Dongzx13113888869/ink-ppt-skill.git \
  ~/.claude/skills/ink-ppt-skill
```

安装后对 AI 说「用水墨国风做一份述职报告 PPT」即可触发。

## 直接使用

```bash
python3 -m venv .venv && . .venv/bin/activate
pip install -r requirements.txt

# 可选：重新生成背景与印章（assets/ 已预生成）
python scripts/make_bg_ink.py

# 生成 PPTX（默认商务字体）
python scripts/make_deck.py

# 渲染校验：PDF + 字体 + 逐页 PNG
bash scripts/render_check.sh out/述职报告_水墨商务版.pptx

# 10 页总览图
python scripts/make_preview.py out/render out/preview.png
```

系统依赖：LibreOffice（`soffice`）、poppler（`pdfinfo` / `pdffonts` / `pdftoppm`）。

## 字体模式

| 模式 | 命令 |
| --- | --- |
| 商务字体（默认） | `python scripts/make_deck.py` |
| 方正启体 | `PPT_DISPLAY_FONT="FZQiTi-S14S" PPT_TITLE_FONT="FZQiTi-S14S" python scripts/make_deck.py` |
| 行书 | `PPT_DISPLAY_FONT="FZOuYangZhongShiXingShu-Regular" PPT_TITLE_FONT="FZOuYangZhongShiXingShu-Regular" python scripts/make_deck.py` |

字体文件**不包含**在本仓库中，请自行安装并确保授权（微软雅黑来自 Office；方正字体需自行取得授权）。

## 目录

```
├── SKILL.md                  # 技能主说明（AI 读取）
├── scripts/
│   ├── make_bg_ink.py        # 程序绘制墨夜山封面、宣纸内页、朱砂印章
│   ├── make_deck.py          # 10 页 PPTX 生成（版式 + 示例内容）
│   ├── render_check.sh       # 转 PDF + 字体检查 + PNG
│   └── make_preview.py       # 拼总览图
├── assets/                   # 预生成背景与印章
├── references/
│   ├── design-system.md      # 配色、字号、坐标、组件
│   ├── workflow.md           # 从内容到交付的完整流程
│   └── troubleshooting.md    # 字体回退等排错
└── preview.png
```

## 说明

- 示例内容为虚构演示数据（部门名、金额、数量均已脱敏），仅作版式演示；复用时请替换为你的内容。
- 代码采用 MIT 许可；字体不包含在本仓库中。
