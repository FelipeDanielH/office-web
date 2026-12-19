#!/usr/bin/env bash
set -euo pipefail
root=$(cd -- "$(dirname -- "$0")/.." && pwd)
mkdir -p "$root/.runtime/electron" "$root/.runtime/rclone"
tmp=$(mktemp -d)
trap 'find "$tmp" -depth -delete' EXIT
fetch() {
  local base=$1 archive=$2 sums=$3
  curl -fsSL "$base/$archive" -o "$tmp/$archive"
  curl -fsSL "$base/$sums" -o "$tmp/$sums"
  (cd "$tmp" && awk -v f="$archive" '$2==f || $2=="*"f { print }' "$sums" | sha256sum --check --strict)
}
if [ ! -x "$root/.runtime/electron/electron" ]; then
  archive=electron-v45.8.2-linux-x64.zip
  fetch https://github.com/electron/electron/releases/download/v45.8.2 "$archive" SHASUMS256.txt
  unzip -oq "$tmp/$archive" -d "$root/.runtime/electron"
fi
if [ ! -x "$root/.runtime/rclone/rclone" ]; then
  archive=rclone-v1.76.1-linux-amd64.zip
  fetch https://downloads.rclone.org/v1.76.1 "$archive" SHA256SUMS
  unzip -p "$tmp/$archive" '*/rclone' > "$root/.runtime/rclone/rclone"
  chmod 755 "$root/.runtime/rclone/rclone"
fi
