#!/bin/bash
# Build the OnlyOffice user interface with grunt.
#   web-apps.sh <upstream folder> <output folder>
# Grunt changes its own source tree, so it works on a copy in <output>/src. It also
# copies images from ../../sdkjs, so the copy holds both source trees side by side.
# Writes <output>/web-apps and <output>/sdkjs.
set -euo pipefail

SRC="${1:?usage: web-apps.sh <upstream folder> <output folder>}"
OUT="${2:?usage: web-apps.sh <upstream folder> <output folder>}"

rm -rf "$OUT"
mkdir -p "$OUT/src"
tar -C "$SRC" --exclude .git -cf - sdkjs web-apps | tar -C "$OUT/src" -xf -

OUT="$(cd "$OUT" && pwd)"
cd "$OUT/src/web-apps/build"
echo "→ installing grunt and its plugins"
npm install --silent --no-audit --no-fund

# The editor targets do not build the shared files, so they come first.
for target in common documenteditor spreadsheeteditor presentationeditor; do
  echo "→ grunt deploy-$target-component"
  npx grunt "deploy-$target-component"
done

mv "$OUT/src/web-apps/deploy/web-apps" "$OUT/src/web-apps/deploy/sdkjs" "$OUT/"

# The editor targets create this icon file after `common` has copied the folder.
ICONS="apps/common/main/resources/img/doc-formats/formats@2.5x.svg"
cp "$OUT/src/web-apps/$ICONS" "$OUT/web-apps/$ICONS"

for file in api/documents/api.js {document,spreadsheet,presentation}editor/main/index.html; do
  [[ -f "$OUT/web-apps/apps/$file" ]] || { echo "ERROR: grunt did not create apps/$file" >&2; exit 1; }
done
rm -rf "$OUT/src"
echo "✓ web-apps ready"
