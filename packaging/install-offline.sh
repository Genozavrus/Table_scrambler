#!/usr/bin/env bash
# Offline installer for the USB one-click kit on Astra Linux.
# Installs local dependency .deb files (if present), then table-scrambler.
set -euo pipefail

here="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
shopt -s nullglob

deps=( "${here}/deps"/*.deb )
app=( "${here}"/table-scrambler_*.deb )

if [[ ${#app[@]} -eq 0 ]]; then
    echo "Не найден table-scrambler_*.deb в ${here}" >&2
    exit 1
fi

echo "Будут установлены:"
[[ ${#deps[@]} -gt 0 ]] && printf '  %s\n' "${deps[@]}"
printf '  %s\n' "${app[@]}"
echo "Нужны права администратора (sudo)."

if [[ ${#deps[@]} -gt 0 ]]; then
    sudo dpkg -i "${deps[@]}"
fi
sudo dpkg -i "${app[@]}"
sudo apt-get install -f -y || true

echo "Готово. Запуск: table-scrambler   или пункт меню «Объединение заявок»."
