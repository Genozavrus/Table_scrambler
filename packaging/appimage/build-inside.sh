#!/usr/bin/env bash
# Runs inside Ubuntu amd64 container: PyInstaller + appimagetool → dist/*.AppImage
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)"
OUT="${ROOT}/dist"
WORKDIR="${ROOT}/packaging/appimage/_build"
APPDIR="${WORKDIR}/AppDir"
VERSION="$(awk -F': ' '/^Version:/{print $2; exit}' "${ROOT}/packaging/debian/control")"
ARCH="$(uname -m)"
case "${ARCH}" in
  x86_64|amd64) AI_ARCH=x86_64 ;;
  aarch64|arm64) AI_ARCH=aarch64 ;;
  *) echo "Unsupported arch: ${ARCH}" >&2; exit 1 ;;
esac

export DEBIAN_FRONTEND=noninteractive
if [[ "${SKIP_APT:-0}" != "1" ]] && command -v apt-get >/dev/null; then
  if [[ "$(id -u)" -eq 0 ]]; then
    apt-get update -qq
    apt-get install -y -qq \
      python3 python3-pip python3-venv python3-dev \
      libgl1 libglib2.0-0 libxkbcommon0 libdbus-1-3 \
      libxcb-xinerama0 libxcb-cursor0 libfontconfig1 \
      wget file desktop-file-utils binutils fonts-dejavu-core \
      ca-certificates
  else
    echo "Not root: skip apt-get (set SKIP_APT=1 to silence). Need python3/venv/pip already installed."
  fi
fi

rm -rf "${WORKDIR}"
mkdir -p "${WORKDIR}" "${OUT}"
cd "${ROOT}"

python3 -m venv "${WORKDIR}/venv"
# shellcheck disable=SC1091
source "${WORKDIR}/venv/bin/activate"
pip install -q --upgrade pip wheel
pip install -q "openpyxl==3.1.5" "PyQt5==5.15.11" "pyinstaller==6.11.1"

# Build onedir bundle next to sources so hiddenimports resolve.
pyinstaller --noconfirm --clean \
  --paths "${ROOT}" \
  --distpath "${WORKDIR}/pyi-dist" \
  --workpath "${WORKDIR}/pyi-work" \
  "${ROOT}/packaging/appimage/table-scrambler.spec"

BUNDLE="${WORKDIR}/pyi-dist/table-scrambler"
test -x "${BUNDLE}/table-scrambler"

rm -rf "${APPDIR}"
mkdir -p "${APPDIR}/usr/bin" "${APPDIR}/usr/share/applications" "${APPDIR}/usr/share/icons/hicolor/256x256/apps"

# Copy the whole PyInstaller tree under usr/ so relative Qt libs stay intact.
cp -a "${BUNDLE}/." "${APPDIR}/usr/bin/"
# PyInstaller puts the binary as usr/bin/table-scrambler and _internal beside it
# when using recent layouts; older layout is flat. Normalize to expected AppRun path.
if [[ -d "${APPDIR}/usr/bin/_internal" ]]; then
  :
elif [[ -f "${APPDIR}/usr/bin/table-scrambler" ]]; then
  :
fi

install -m 0755 "${ROOT}/packaging/appimage/AppRun" "${APPDIR}/AppRun"
install -m 0644 "${ROOT}/packaging/appimage/table-scrambler.desktop" \
  "${APPDIR}/table-scrambler.desktop"
install -m 0644 "${ROOT}/packaging/appimage/table-scrambler.desktop" \
  "${APPDIR}/usr/share/applications/table-scrambler.desktop"

# Icon: blue "TS" tile (no extra image assets in the repo).
python3 - <<PY
from pathlib import Path
from PyQt5.QtGui import QImage, QPainter, QColor, QFont
from PyQt5.QtCore import Qt
img = QImage(256, 256, QImage.Format_ARGB32)
img.fill(QColor("#2f6fd6"))
p = QPainter(img)
p.setPen(QColor("white"))
p.setFont(QFont("DejaVu Sans", 96, QFont.Bold))
p.drawText(img.rect(), Qt.AlignCenter, "TS")
p.end()
path = Path("${APPDIR}/table-scrambler.png")
img.save(str(path), "PNG")
print("icon", path, path.stat().st_size)
PY
cp "${APPDIR}/table-scrambler.png" "${APPDIR}/usr/share/icons/hicolor/256x256/apps/table-scrambler.png"
cp "${APPDIR}/table-scrambler.png" "${APPDIR}/.DirIcon"

# desktop Exec must be AppRun companion name for type-2 runtime validation
sed -i 's/^Exec=.*/Exec=table-scrambler/' "${APPDIR}/table-scrambler.desktop"

# Fetch appimagetool (official continuous build for this arch)
TOOL="${WORKDIR}/appimagetool-${AI_ARCH}.AppImage"
if [[ ! -x "${TOOL}" ]]; then
  wget -q -O "${TOOL}" \
    "https://github.com/AppImage/appimagetool/releases/download/continuous/appimagetool-${AI_ARCH}.AppImage"
  chmod +x "${TOOL}"
fi

# appimagetool needs FUSE or --appimage-extract-and-run
export ARCH="${AI_ARCH}"
export VERSION="${VERSION}"
cd "${WORKDIR}"
APPIMAGE_EXTRACT_AND_RUN=1 "${TOOL}" --no-appstream AppDir \
  "${OUT}/Table_scrambler-${VERSION}-${AI_ARCH}.AppImage"

chmod +x "${OUT}/Table_scrambler-${VERSION}-${AI_ARCH}.AppImage"
ls -lh "${OUT}/Table_scrambler-${VERSION}-${AI_ARCH}.AppImage"
echo "Built AppImage for ${AI_ARCH}, version ${VERSION}"
