#!/usr/bin/env bash
# Builds app/src/main/assets/www from web/ plus pinned open-source libraries from npm.
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
WORK="$(mktemp -d)"
OUT="$ROOT/app/src/main/assets/www"
cd "$WORK"
npm init -y >/dev/null
npm install --no-audit --no-fund \
  pdfjs-dist@3.11.174 @cantoo/pdf-lib@2.11.1 mammoth@1.13.0 xlsx@0.18.5 jszip@3.10.2 html2canvas@1.4.1 \
  tesseract.js@5.1.1 tesseract.js-core@5.1.1 @tesseract.js-data/hin@1.0.0 @tesseract.js-data/eng@1.0.0
N="$WORK/node_modules"
rm -rf "$OUT"; mkdir -p "$OUT/lib/tess"
cp -r "$ROOT/web/." "$OUT/"
cp "$N/pdfjs-dist/legacy/build/pdf.min.js" "$N/pdfjs-dist/legacy/build/pdf.worker.min.js" \
   "$N/@cantoo/pdf-lib/dist/pdf-lib.min.js" "$N/mammoth/mammoth.browser.min.js" "$N/xlsx/dist/xlsx.full.min.js" \
   "$N/jszip/dist/jszip.min.js" "$N/html2canvas/dist/html2canvas.min.js" "$OUT/lib/"
cp "$N/tesseract.js/dist/tesseract.min.js" "$N/tesseract.js/dist/worker.min.js" \
   "$N/tesseract.js-core/tesseract-core-lstm.wasm.js" "$N/tesseract.js-core/tesseract-core-simd-lstm.wasm.js" "$OUT/lib/tess/"
for L in hin eng; do
  node -e "const fs=require('fs');const b=fs.readFileSync(process.argv[1]).toString('base64');fs.writeFileSync(process.argv[2],'self.__TESS=self.__TESS||{};self.__TESS.'+process.argv[3]+'=\"'+b+'\";')" \
    "$N/@tesseract.js-data/$L/4.0.0_best_int/$L.traineddata.gz" "$OUT/lib/tess/lang-$L.js" "$L"
done
echo "Assets ready:"; du -sh "$OUT"
