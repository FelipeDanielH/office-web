#!/usr/bin/env bash
set -eu
root=$(cd -- "$(dirname -- "$0")" && pwd)
umask 077
if [ -f "$root/.packaged" ]; then
  export OFFICE_WEB_STATE_DIR="${OFFICE_WEB_STATE_DIR:-${XDG_DATA_HOME:-$HOME/.local/share}/office-web}"
fi
state="${OFFICE_WEB_STATE_DIR:-$root/.state}"
mkdir -p "$state"
exec >> "$state/launch.log" 2>&1
if [ -f "$root/.packaged" ] && [ -f /usr/share/applications/office-web-word.desktop ] && [ ! -e "$state/associations-registered" ]; then
  registered=true
  while IFS='|' read -r editor mime extension; do
    previous="$state/previous-default-$extension"
    if [ ! -e "$previous" ]; then
      xdg-mime query default "$mime" > "$previous" || true
    fi
    xdg-mime default "office-web-$editor.desktop" "$mime" || registered=false
  done <<'FORMATS'
word|application/vnd.openxmlformats-officedocument.wordprocessingml.document|docx
excel|application/vnd.openxmlformats-officedocument.spreadsheetml.sheet|xlsx
excel|text/csv|csv
excel|application/vnd.oasis.opendocument.spreadsheet|ods
powerpoint|application/vnd.openxmlformats-officedocument.presentationml.presentation|pptx
powerpoint|application/vnd.oasis.opendocument.presentation|odp
FORMATS
  if [ "$registered" = true ]; then touch "$state/associations-registered"; fi
fi
printf '\n[%s] Lanzando Office local POC\n' "$(date -Is)"
export NODE_NO_WARNINGS=1
exec "$root/.runtime/electron/electron" "$root" "$@"
