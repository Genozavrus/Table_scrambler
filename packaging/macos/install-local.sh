#!/usr/bin/env bash
# Express self-contained macOS app for THIS machine (arm64/x86_64 Mac).
# Builds in /tmp (ASCII path) because PyInstaller+PyQt5 break on Cyrillic project paths.
set -euo pipefail

SRC="$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)"
BUILD="${TMPDIR:-/tmp}/Table_scrambler_build"
APP_DEST="${HOME}/Applications/TableScrambler.app"

rm -rf "${BUILD}"
mkdir -p "${BUILD}"
cp "${SRC}/gui.py" "${SRC}/scrambler.py" "${SRC}/regions.py" "${BUILD}/"
cp -R "${SRC}/profiles" "${BUILD}/"

python3 -m venv "${BUILD}/venv"
# shellcheck disable=SC1091
source "${BUILD}/venv/bin/activate"
pip install -q --upgrade pip wheel
pip install -q "openpyxl==3.1.5" "PyQt5==5.15.11" "pyinstaller==6.22.3"

cat > "${BUILD}/table-scrambler-macos.spec" <<'EOF'
# -*- mode: python ; coding: utf-8 -*-
import os
_ROOT = os.path.abspath(SPECPATH)
a = Analysis(
    [os.path.join(_ROOT, 'gui.py')],
    pathex=[_ROOT],
    binaries=[],
    datas=[],
    hiddenimports=['openpyxl', 'regions', 'profiles.training_request', 'scrambler', 'PyQt5', 'PyQt5.sip'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, [], exclude_binaries=True, name='TableScrambler',
    debug=False, bootloader_ignore_signals=False, strip=False, upx=False, console=False,
)
coll = COLLECT(exe, a.binaries, a.zipfiles, a.datas, strip=False, upx=False, name='TableScrambler')
app = BUNDLE(
    coll, name='TableScrambler.app', icon=None, bundle_identifier='local.tablescrambler',
    info_plist={
        'CFBundleName': 'Table Scrambler',
        'CFBundleDisplayName': 'Объединение заявок',
        'NSHighResolutionCapable': True,
    },
)
EOF

cd "${BUILD}"
pyinstaller --noconfirm --clean --distpath "${BUILD}/dist" --workpath "${BUILD}/work" \
  table-scrambler-macos.spec

mkdir -p "${HOME}/Applications"
rm -rf "${APP_DEST}"
cp -R "${BUILD}/dist/TableScrambler.app" "${APP_DEST}"

mkdir -p "${SRC}/dist"
ditto -c -k --sequesterRsrc --keepParent "${APP_DEST}" \
  "${SRC}/dist/TableScrambler-macOS-$(uname -m).zip"

echo "Installed: ${APP_DEST}"
echo "Zip:       ${SRC}/dist/TableScrambler-macOS-$(uname -m).zip"
open "${APP_DEST}"
