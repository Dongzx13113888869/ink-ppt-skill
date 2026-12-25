#!/usr/bin/env bash
# 将 PPTX 用 LibreOffice 转 PDF，检查页数与嵌入字体，并逐页导出 PNG。
# 用法: bash scripts/render_check.sh <deck.pptx> [out_dir]
set -euo pipefail

if [ $# -lt 1 ]; then
  echo "用法: $0 <deck.pptx> [out_dir]" >&2
  exit 1
fi

PPTX="$(cd "$(dirname "$1")" && pwd)/$(basename "$1")"
OUT="${2:-$(dirname "$PPTX")/render}"
mkdir -p "$OUT"
OUT="$(cd "$OUT" && pwd)"
BASE="$(basename "${PPTX%.*}")"

# 关键：先结束旧 soffice 进程，否则可能复用旧实例导致字体回退
pkill -f soffice 2>/dev/null || true
sleep 1

# macOS Homebrew 的 fontconfig 配置；Linux 一般无需设置
for f in /opt/homebrew/etc/fonts/fonts.conf /usr/local/etc/fonts/fonts.conf; do
  if [ -f "$f" ]; then
    export FONTCONFIG_FILE="$f"
    break
  fi
done

( cd "$OUT" && soffice --headless --convert-to pdf "$PPTX" >/dev/null 2>&1 )

PDF="$OUT/$BASE.pdf"
if [ ! -f "$PDF" ]; then
  echo "转换失败：未生成 $PDF" >&2
  exit 1
fi

echo "== PDF =="
pdfinfo "$PDF" | grep -E "Pages|Page size" || true
echo "== Fonts =="
pdffonts "$PDF"
rm -f "$OUT"/p-*.png
pdftoppm -png -r 80 "$PDF" "$OUT/p"
echo "== PNG =="
ls "$OUT"/p-*.png | wc -l
echo "输出目录: $OUT"
