#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"
python3 -m venv .venv
.venv/bin/pip install --upgrade pip
.venv/bin/pip install -r requirements.txt
mkdir -p tessdata
for l in tur eng; do
  [ -f "tessdata/$l.traineddata" ] || curl -L -o "tessdata/$l.traineddata" \
    "https://github.com/tesseract-ocr/tessdata_fast/raw/main/$l.traineddata"
done
command -v tesseract >/dev/null || echo "UYARI: Tesseract kurun (Ubuntu: sudo apt install tesseract-ocr python3-tk | macOS: brew install tesseract python-tk)"
echo "Kurulum tamam. Baslatmak icin: ./run.sh"
