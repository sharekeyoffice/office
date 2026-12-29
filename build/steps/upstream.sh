#!/bin/bash
# Download the pinned OnlyOffice source and apply our patches.
#   upstream.sh <output folder>
# Writes <output>/sdkjs (patched) and <output>/web-apps (unchanged).
set -euo pipefail

OUT="${1:?usage: upstream.sh <output folder>}"
REPO="$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)"
cd "$REPO"

get_field() {
  node -e "const fs=require('fs'); const j=JSON.parse(fs.readFileSync(process.argv[1],'utf8')); console.log(j[process.argv[2]]||'')" "$1" "$2"
}

clone_pinned() {
  local name="$1" pin="upstream-pins/$1.json" dir="$OUT/$1"
  local remote ref
  remote=$(get_field "$pin" remote)
  ref=$(get_field "$pin" ref)
  echo "→ $name: $remote @ $ref"
  mkdir -p "$dir"
  git -C "$dir" init -q
  git -C "$dir" remote add origin "$remote"
  git -C "$dir" fetch --depth 1 --quiet origin "$ref"
  git -C "$dir" reset --hard --quiet FETCH_HEAD
}

rm -rf "$OUT"
mkdir -p "$OUT"
OUT="$(cd "$OUT" && pwd)"

clone_pinned sdkjs
clone_pinned web-apps

for patch in "$REPO"/patches/*.patch; do
  echo "→ patch $(basename "$patch")"
  git -C "$OUT/sdkjs" apply "$patch"
done

# OnlyOffice generates AllFonts.js in its own build, so a clean clone has none.
cp src/AllFonts.js "$OUT/sdkjs/common/AllFonts.js"

# Save this state, so that `git diff` shows only later edits. `task new-patch` uses it.
git -C "$OUT/sdkjs" add --all
git -C "$OUT/sdkjs" -c user.name=build -c user.email=build@localhost -c commit.gpgsign=false \
  commit --quiet --no-verify -m "our patches"
echo "✓ upstream ready"
