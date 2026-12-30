#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "${BASH_SOURCE[0]}")/.."
name=blood-office-linux-x86_64
out=target/ci-samples
rm -rf "$out" target/linux-smoke
mkdir -p "$out" target/linux-smoke

tar -C target/linux-smoke -xzf "dist/$name.tar.gz"
app="target/linux-smoke/$name/bin/blood-office"
APPIMAGE_EXTRACT_AND_RUN=1 "dist/$name.AppImage" --version
desktop-file-validate "target/linux-smoke/$name/share/applications/blood-office.desktop"

"$app" --write-samples "$out"
"$app" --convert "$out/sample.docx" "$out/converted.pdf"
"$app" --convert "$out/sample.xlsx" "$out/converted.csv"
"$app" --convert "$out/sample.pptx" "$out/converted.bslides"
"$app" --convert "$out/converted.bslides" "$out/roundtrip.pptx"
"$app" --convert "$out/sample.bdoc" "$out/roundtrip.docx"

# JSON conversion must match the reader, including for files normally opened by Writer or Calc.
printf '<h1>Title</h1><p>Text &amp; more</p>\n' > "$out/sample.html"
cp "$out/sample.html" "$out/sample.htm"
cp "$out/sample.md" "$out/sample.markdown"
printf 'Plain text\n' > "$out/sample.txt"
printf 'name\tcount\nitem\t2\n' > "$out/sample.tsv"
for ext in docx html htm md markdown txt csv tsv pdf xlsx pptx; do
  "$app" --convert "$out/sample.$ext" "$out/$ext.json"
  "$app" read "$out/sample.$ext" --json > "$out/$ext.stdout"
  python3 -c 'import json, sys; assert json.load(open(sys.argv[1])) == json.load(open(sys.argv[2]))' "$out/$ext.json" "$out/$ext.stdout"
done

if "$app" --convert "$out/sample.bsheet" "$out/unsupported.json"; then
  echo 'unexpected JSON conversion of an unsupported reader format' >&2
  exit 1
fi
test ! -e "$out/unsupported.json"

for tab in writer calc slides; do
  "$app" --tab "$tab" --headless-render "target/linux-smoke/$tab.png" --frames 30
  file "target/linux-smoke/$tab.png" | grep "PNG image data"
done

python3 -m pip install --quiet --disable-pip-version-check python-docx openpyxl python-pptx pypdf
python3 scripts/validate_samples.py "$out"
