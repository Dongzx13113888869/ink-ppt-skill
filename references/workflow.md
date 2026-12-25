# 工作流：从内容到交付

## 1. 准备环境

```bash
python3 -m venv .venv && . .venv/bin/activate
pip install -r requirements.txt
```

系统工具：
- LibreOffice：`soffice --version`
- poppler：`pdfinfo`、`pdffonts`、`pdftoppm`

字体（自行安装，仓库不含字体文件）：
- 微软雅黑：`msyh.ttc`、`msyhbd.ttc`、`msyhl.ttc` → `~/Library/Fonts`（macOS）
- 可选：`FZQiTi-S14S.ttf`（方正启体）、`FZOuYangZhongShiXingShu-Regular.ttf`（行书）
- 安装后刷新：`fc-cache -f`，用 `fc-list | grep -i yahei` 确认

## 2. 生成素材

```bash
python scripts/make_bg_ink.py
```

输出到 `assets/`：
- `ink_cover.jpg`：2560×1440 墨夜山封面（默认无月；`PPT_WITH_MOON=1` 加淡月）
- `ink_content.jpg`：宣纸纤维 + 右下淡墨远山内页底
- `seal_shuzhi.png`（述职）、`seal_jingcheng.png`（敬呈）、`seal_ziguan.png`（资管）、`seal_zichan.png`（资产管理）

改印章文字：编辑 `make_bg_ink.py` 末尾 `make_seal(...)`，文件名与 `make_deck.py` 顶部 `SEAL_*` 对应。

## 3. 改内容

`scripts/make_deck.py` 按 `# S1`–`# S10` 分块，常见修改点：

- **封面**：标签、主标题、副标题、汇报部门、日期
- **目录**：`toc` 列表（编号、标题、副标题）
- **职责总览**：`duties` 列表（8 项）与底部横幅文案
- **成效速览**：`cards` 列表（数字、单位、标题、说明）
- **清查盘点**：`info` 列表、总值、`data` 表格
- **资产验收**：横幅数字、`data` 表格、底部两张卡片
- **日常管理**：`rows` 列表（4 张卡片）
- **报表/出租**：`items` 列表、`steps` 列表
- **工作计划**：`plans` 列表（6 条）
- **结束页**：顶部小字、主标题、副标题、落款

改完后注意：
- 表格列宽 `col_w` 之和应等于表格总宽（如 7.47 或 12.1）
- 长标题检查是否换行；第 9 页 >12 字自动 16.5pt
- 数字位数变多时，检查卡片内是否溢出（`numsize` 已按长度 26/23/20 自适应）

## 4. 生成与渲染

```bash
# 商务字体（默认）
python scripts/make_deck.py

# 启体
PPT_DISPLAY_FONT="FZQiTi-S14S" PPT_TITLE_FONT="FZQiTi-S14S" \
  PPT_OUT="$PWD/out/启体版.pptx" python scripts/make_deck.py

# 行书
PPT_DISPLAY_FONT="FZOuYangZhongShiXingShu-Regular" \
PPT_TITLE_FONT="FZOuYangZhongShiXingShu-Regular" \
  PPT_OUT="$PWD/out/行书版.pptx" python scripts/make_deck.py

bash scripts/render_check.sh out/述职报告_水墨商务版.pptx
python scripts/make_preview.py out/render out/preview.png
```

## 5. 校验清单

- [ ] `pdfinfo` 页数正确（示例 10 页（虚构演示数据））
- [ ] `pdffonts` 只出现预期字体（商务：MicrosoftYaHei + Georgia；启体：FZQTJW--GB1-0 + MicrosoftYaHei + Georgia）
- [ ] 逐页查看 `p-01.png` … `p-10.png`
- [ ] 封面标题、朱印、金线、底部信息位置协调
- [ ] 内页标题单行、不压右上角小字/朱印
- [ ] 表格数字右对齐、列宽合理、无截断
- [ ] 卡片文字不溢出、行距舒适
- [ ] 第 9 页首条长标题单行
- [ ] 页脚与页码完整
- [ ] 交付前备份旧文件；PPTX、PDF、预览图同名同步

## 6. 作为 OpenCode / Claude 技能安装

```bash
# OpenCode
git clone git@github.com:Dongzx13113888869/ink-ppt-skill.git \
  ~/.config/opencode/skills/ink-ppt-skill

# Claude Code
git clone git@github.com:Dongzx13113888869/ink-ppt-skill.git \
  ~/.claude/skills/ink-ppt-skill
```

之后直接说「用水墨国风做一份述职报告 PPT」即可触发。
