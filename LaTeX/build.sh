#!/usr/bin/env bash
# 一键编译国科大 ucasthesis LaTeX 工程（中间文件集中于 Build/，成品 PDF 输出至 ../PDF/）
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

mkdir -p Build ../PDF

xelatex -interaction=nonstopmode -halt-on-error -output-directory=Build main.tex
BIBINPUTS="$SCRIPT_DIR:" BSTINPUTS="$SCRIPT_DIR:" bibtex Build/main.aux
xelatex -interaction=nonstopmode -halt-on-error -output-directory=Build main.tex
xelatex -interaction=nonstopmode -halt-on-error -output-directory=Build main.tex

cp Build/main.pdf "../PDF/超导磁体复温过程相关的计算.pdf"
echo "Build complete -> $(cd ../PDF && pwd)/超导磁体复温过程相关的计算.pdf"
