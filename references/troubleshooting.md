# 排错手册

## 字体回退（最常见）

**现象**：`pdffonts` 出现 `STYuanti-TC`、`STXingkaiSC`、`DejaVuSans`、`LiberationSerif` 等非预期字体，或标题字形明显不对。

**原因**：LibreOffice 复用了之前运行的后台实例，或字体未安装/未刷新 fontconfig。

**处理**：
```bash
pkill -f soffice; sleep 1
FONTCONFIG_FILE=/opt/homebrew/etc/fonts/fonts.conf \
  soffice --headless --convert-to pdf deck.pptx
pdffonts deck.pdf
```
- macOS 确认字体在 `~/Library/Fonts` 或 `/Library/Fonts`
- 刷新缓存：`fc-cache -f`
- 检查：`fc-list | grep -iE "yahei|FZQi|OuYang"`
- 确认 `PPT_DISPLAY_FONT` 与 `PPT_TITLE_FONT` 同时传入

## 中文显示为方框/乱码

- 正文字体名必须是系统已安装的字体；PPTX 里写「微软雅黑」，不要写 `Microsoft YaHei` 以外的别名（LibreOffice 一般都能匹配，但中文名最稳）。
- 检查 `setfont()` 同时设置了 `a:latin` 与 `a:ea`（脚本已处理）。

## 转换后没有 PDF

- `soffice` 不在 PATH：macOS 通常在 `/Applications/LibreOffice.app/Contents/MacOS/soffice`，可加软链。
- 输出目录不可写或路径含特殊字符：用绝对路径。
- 已有同名 PDF 被占用：先删除旧 PDF。

## pdftoppm 中断 / PNG 不全

环境重启或后台进程被杀时，PDF 可能已生成但 PNG 只出了一部分。只需重跑：
```bash
pdftoppm -png -r 80 out/render/deck.pdf out/render/p
```

## 标题换行或溢出

- 商务模式内页标题 28pt，可用宽度约 10.8in；超过约 22 个汉字会换行。
- 启体/行书 34pt 更宽，标题尽量控制在 14 字以内。
- 第 9 页卡片标题：`tsize = 18 if len(t1) <= 12 else 16.5`；再长建议改文案。
- 不要通过无限缩小字号解决，优先精简文案或调整卡片宽度。

## 表格列宽不对

`make_table` 的 `col_w` 之和应等于传入的总宽 `w`，否则 PowerPoint 会按比例重算。示例：
- 第 5 页：`w=7.47`，`col_w=[2.95, 2.47, 2.05]`
- 第 6 页：`w=12.1`，`col_w=[2.2, 2.0, 2.6, 5.3]`

## 印章生成失败

- `make_seal` 需要中文字体：macOS 用 `Songti.ttc`，Linux 回退到 Noto Serif CJK / 文泉驿。
- 若都没有，安装 `fonts-noto-cjk` 后重跑 `make_bg_ink.py`。

## 背景图缺失

`make_deck.py` 从 `PPT_ASSETS_DIR`（默认 `../assets`）读取 `ink_cover.jpg`、`ink_content.jpg`、`seal_*.png`。缺失时会退回纯色渐变，不会报错，但效果会明显变差。先跑 `make_bg_ink.py` 或确认 `assets/` 完整。

## 字体版权

仓库不包含任何字体文件。微软雅黑来自 Office；方正启体、方正欧阳中石行书需自行取得授权。`.gitignore` 已排除 `*.ttf/*.ttc/*.otf`，避免误提交。
