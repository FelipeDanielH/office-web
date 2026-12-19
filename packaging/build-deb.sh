#!/usr/bin/env bash
set -euo pipefail
root=$(cd -- "$(dirname -- "$0")/.." && pwd)
version=1.0.0
architecture=amd64
if [ "$(dpkg --print-architecture)" != "$architecture" ]; then
  echo "Se necesitan los binarios Electron y rclone para amd64." >&2
  exit 1
fi
stage=$(mktemp -d "$root/.package-build.XXXXXX")
trap 'test -n "$stage" && find "$stage" -depth -delete' EXIT
appdir="$stage/opt/office-web"
docdir="$stage/usr/share/doc/office-web"
applications="$stage/usr/share/applications"
mkdir -p "$appdir/.runtime/electron" "$appdir/.runtime/rclone" "$docdir" "$applications" "$stage/usr/bin" "$stage/DEBIAN" "$root/dist"

for file in package.json main.js mirror.js sync-service.js office-formats.js paths.js loading.js loading.html home.html launch.sh csv-workbook.py; do
  cp "$root/$file" "$appdir/"
done
chmod 755 "$appdir/launch.sh"
touch "$appdir/.packaged"
# Bundle the existing runtime releases and the original sandbox, never the
# development symlink that points at the system Edge sandbox.
cp -a "$root/.runtime/electron/." "$appdir/.runtime/electron/"
sandbox="$root/.runtime/electron/chrome-sandbox"
if [ -f "$sandbox.original" ]; then sandbox="$sandbox.original"; fi
if [ -L "$sandbox" ]; then echo "Falta el sandbox original de Electron" >&2; exit 1; fi
unlink "$appdir/.runtime/electron/chrome-sandbox"
if [ -f "$appdir/.runtime/electron/chrome-sandbox.original" ]; then
  unlink "$appdir/.runtime/electron/chrome-sandbox.original"
fi
install -m 4755 "$sandbox" "$appdir/.runtime/electron/chrome-sandbox"
install -m 755 "$root/.runtime/rclone/rclone" "$appdir/.runtime/rclone/rclone"
chmod -R go-w "$appdir"
chmod 4755 "$appdir/.runtime/electron/chrome-sandbox"
cp "$root/packaging/rclone-LICENSE" "$docdir/rclone-LICENSE"
cp "$root/README.md" "$docdir/README.md"

cat > "$stage/usr/bin/office-web" <<'WRAPPER'
#!/bin/sh
exec /opt/office-web/launch.sh "$@"
WRAPPER
chmod 755 "$stage/usr/bin/office-web"

while IFS='|' read -r name id args icon category mime; do
  cat > "$applications/office-web-$id.desktop" <<DESKTOP
[Desktop Entry]
Type=Application
Name=$name
Exec=/usr/bin/office-web $args
Icon=$icon
Terminal=false
Categories=$category;
DESKTOP
  if [ -n "$mime" ]; then printf 'MimeType=%s;\n' "$mime" >> "$applications/office-web-$id.desktop"; fi
done <<'ENTRIES'
Office web|home|--home|applications-office|Office|
Word web|word|--service=word %f|x-office-document|Office;WordProcessor|application/vnd.openxmlformats-officedocument.wordprocessingml.document
Excel web|excel|--service=excel %f|x-office-spreadsheet|Office;Spreadsheet|application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;text/csv;application/vnd.oasis.opendocument.spreadsheet
PowerPoint web|powerpoint|--service=powerpoint %f|x-office-presentation|Office;Presentation|application/vnd.openxmlformats-officedocument.presentationml.presentation;application/vnd.oasis.opendocument.presentation
OneDrive web|onedrive|--onedrive|folder-remote|Office|
ENTRIES

installed_size=$(du -sk "$stage/opt" "$stage/usr" | awk '{s+=$1} END{print s}')
cat > "$stage/DEBIAN/control" <<CONTROL
Package: office-web
Version: $version
Section: editors
Priority: optional
Architecture: $architecture
Maintainer: Office web <office-web@localhost>
Installed-Size: $installed_size
Depends: libc6 (>= 2.25), libgcc-s1, libstdc++6, libatomic1, libglib2.0-0t64 | libglib2.0-0, libnspr4, libnss3, libatk1.0-0t64 | libatk1.0-0, libatk-bridge2.0-0t64 | libatk-bridge2.0-0, libatspi2.0-0t64 | libatspi2.0-0, libcups2t64 | libcups2, libdbus-1-3, libcairo2, libgtk-3-0t64 | libgtk-3-0, libpango-1.0-0, libx11-6, libxcomposite1, libxdamage1, libxext6, libxfixes3, libxrandr2, libgbm1, libexpat1, libxcb1, libxkbcommon0, libudev1, libasound2t64 | libasound2, systemd, dbus-user-session, xdg-utils, desktop-file-utils, ca-certificates, python3-openpyxl
Description: Office web desktop suite with local file synchronization
 Central launcher for Word, Excel, PowerPoint and OneDrive web.
 Includes Electron and rclone, animated loading screens and background
 synchronization for DOCX, XLSX, PPTX, CSV, ODS and ODP. Requires a Microsoft account
 and an internet connection for the online services.
CONTROL
if command -v desktop-file-validate >/dev/null; then
  desktop-file-validate "$applications"/*.desktop
fi
output="$root/dist/office-web_${version}_${architecture}.deb"
dpkg-deb --root-owner-group -Zzstd -z9 --threads-max=2 --build "$stage" "$output"
(cd "$root/dist" && sha256sum "$(basename "$output")" > "$(basename "$output").sha256")
