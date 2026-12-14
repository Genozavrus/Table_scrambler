#!/usr/bin/env bash
# Prepare a USB stick (or any folder) with BOTH install methods:
#   usb-source/  — copy-and-run sources (INSTALL-USB)
#   one-click/   — .deb one-click package (INSTALL-DEB)
set -euo pipefail

root="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
target="${1:-}"

if [[ -z "${target}" ]]; then
    echo "Использование: $0 /путь/к/флешке" >&2
    echo "Пример:        $0 /Volumes/USB" >&2
    exit 1
fi

mkdir -p "${target}"
"${root}/packaging/build-deb.sh"

src="${target}/usb-source"
click="${target}/one-click"
rm -rf "${src}" "${click}"
mkdir -p "${src}" "${click}/deps"

cp "${root}/scrambler.py" "${root}/regions.py" "${root}/gui.py" \
   "${root}/install-desktop.sh" \
   "${root}/requirements.txt" "${root}/requirements-gui.txt" \
   "${src}/"
chmod +x "${src}/gui.py" "${src}/install-desktop.sh"
cp -R "${root}/docs" "${src}/docs"
# Do not copy SOURCE/ or other request spreadsheets — they may contain personal data.

cp "${root}/dist"/table-scrambler_*.deb "${click}/"
cp "${root}/packaging/install-offline.sh" "${click}/"
chmod +x "${click}/install-offline.sh"
cp "${root}/docs/INSTALL-DEB.md" "${click}/README.md"
cp "${root}/docs/INSTALL-USB.md" "${src}/README.md"

# Placeholder so the operator knows where to drop apt-get download results.
cat > "${click}/deps/README.txt" <<'EOF'
Сюда положите .deb зависимости для офлайн-установки на Astra:
  python3-openpyxl, python3-pyqt5 и то, что потребует apt-cache depends.

На эталонной Astra той же версии:
  cd deps
  apt-get download python3-openpyxl python3-pyqt5

Затем на целевой машине из каталога one-click:
  ./install-offline.sh
EOF

cat > "${target}/README.txt" <<'EOF'
Table Scrambler — два способа установки на Astra Linux
=====================================================

1) one-click/
   Дважды щёлкните table-scrambler_*.deb (нужен пароль и apt-репозиторий).
   Без интернета: заполните one-click/deps/ и запустите install-offline.sh
   Подробности: one-click/README.md

2) usb-source/
   Скопируйте папку на диск, затем:
     sudo apt install python3-openpyxl python3-pyqt5
     python3 gui.py
   Подробности: usb-source/README.md

Программа после установки сама в интернет не обращается.
EOF

echo "USB-комплект готов: ${target}"
echo "  ${src}"
echo "  ${click}"
ls -lh "${click}"/table-scrambler_*.deb
