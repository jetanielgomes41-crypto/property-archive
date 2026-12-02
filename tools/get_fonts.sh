#!/usr/bin/env bash
# Downloads the free brand fonts (SIL Open Font License) into static/fonts.
set -e
cd "$(dirname "$0")/.."
mkdir -p static/fonts _fonts && cd _fonts
npm pack @fontsource/prosto-one @fontsource/catamaran @fontsource/carlito > /dev/null
for f in *.tgz; do mkdir -p "${f%.tgz}" && tar xzf "$f" -C "${f%.tgz}"; done
cp fontsource-prosto-one-*/package/files/prosto-one-latin-400-normal.woff2 ../static/fonts/ProstoOne-Regular.woff2
cp fontsource-catamaran-*/package/files/catamaran-latin-700-normal.woff2 ../static/fonts/Catamaran-Bold.woff2
cp fontsource-carlito-*/package/files/carlito-latin-400-normal.woff2 ../static/fonts/Carlito-Regular.woff2
cp fontsource-carlito-*/package/files/carlito-latin-700-normal.woff2 ../static/fonts/Carlito-Bold.woff2
cd .. && rm -rf _fonts && ls static/fonts
