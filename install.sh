#!/usr/bin/env bash
set -eu
root=$(cd -- "$(dirname -- "$0")" && pwd)
# Ubuntu restringe los espacios de nombres sin privilegios. En este equipo,
# el helper SUID de Edge implementa la misma API de sandbox de Chromium.
sandbox="$root/.runtime/electron/chrome-sandbox"
edge_sandbox=/opt/microsoft/msedge/msedge-sandbox
if [ "$(cat /proc/sys/kernel/apparmor_restrict_unprivileged_userns 2>/dev/null || true)" = 1 ] &&
   [ "$(stat -Lc '%u:%a' "$sandbox")" != 0:4755 ] &&
   [ "$(stat -Lc '%u:%a' "$edge_sandbox" 2>/dev/null || true)" = 0:4755 ] &&
   [ "$("$sandbox" --get-api)" = "$("$edge_sandbox" --get-api)" ]; then
  mv "$sandbox" "$sandbox.original"
  ln -s "$edge_sandbox" "$sandbox"
fi
mkdir -p "$root/.state"
applications="${XDG_DATA_HOME:-$HOME/.local/share}/applications"
mkdir -p "$applications"
while IFS='|' read -r editor identifier mime icon category; do
  desktop="$root/.state/$identifier-local-poc.desktop"
  cat > "$desktop" <<DESKTOP
[Desktop Entry]
Type=Application
Name=$editor web (local POC)
Comment=Abre archivos locales con $editor web
Exec="$root/launch.sh" --service=$identifier %f
Icon=$icon
Terminal=false
MimeType=$mime;
Categories=Office;$category;
DESKTOP
  desktop-file-install --dir="$applications" "$desktop"
done <<'FORMATS'
Word|word|application/vnd.openxmlformats-officedocument.wordprocessingml.document|x-office-document|WordProcessor
Excel|excel|application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;text/csv;application/vnd.oasis.opendocument.spreadsheet|x-office-spreadsheet|Spreadsheet
PowerPoint|powerpoint|application/vnd.openxmlformats-officedocument.presentationml.presentation;application/vnd.oasis.opendocument.presentation|x-office-presentation|Presentation
FORMATS
desktop="$root/.state/onedrive-local-poc.desktop"
cat > "$desktop" <<DESKTOP
[Desktop Entry]
Type=Application
Name=OneDrive web
Comment=Organiza archivos de OneDrive
Exec="$root/launch.sh" --onedrive
Icon=folder-remote
Terminal=false
Categories=Office;Network;FileManager;
DESKTOP
desktop-file-install --dir="$applications" "$desktop"
desktop="$root/.state/office-home-local-poc.desktop"
cat > "$desktop" <<DESKTOP
[Desktop Entry]
Type=Application
Name=Office web
Comment=Inicio de Word, Excel, PowerPoint y OneDrive
Exec="$root/launch.sh" --home
Icon=applications-office
Terminal=false
Categories=Office;
DESKTOP
desktop-file-install --dir="$applications" "$desktop"
update-desktop-database "$applications"
while IFS='|' read -r identifier mime previous; do
  previous="$root/.state/$previous"
  if [ ! -e "$previous" ]; then
    xdg-mime query default "$mime" > "$previous" || true
  fi
  xdg-mime default "$identifier-local-poc.desktop" "$mime"
done <<'FORMATS'
word|application/vnd.openxmlformats-officedocument.wordprocessingml.document|previous-default
excel|application/vnd.openxmlformats-officedocument.spreadsheetml.sheet|previous-default-xlsx
excel|text/csv|previous-default-csv
excel|application/vnd.oasis.opendocument.spreadsheet|previous-default-ods
powerpoint|application/vnd.openxmlformats-officedocument.presentationml.presentation|previous-default-pptx
powerpoint|application/vnd.oasis.opendocument.presentation|previous-default-odp
FORMATS
