#!/usr/bin/env bash
# Add a "Table scrambler" launcher to the Fly start menu of the current user.
set -euo pipefail

app_dir="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
menu_dir="${HOME}/.fly/startmenu"
[[ -d "${menu_dir}" ]] || menu_dir="${HOME}/.local/share/applications"
mkdir -p "${menu_dir}"

python3 -c "import PyQt5, openpyxl" 2>/dev/null || {
    echo "Не найдены PyQt5/openpyxl. Установите: sudo apt install python3-pyqt5 python3-openpyxl" >&2
    exit 1
}

desktop="${menu_dir}/table-scrambler.desktop"
cat > "${desktop}" <<EOF
[Desktop Entry]
Type=Application
Name=Объединение заявок
Comment=Сборка заявок на обучение из нескольких Excel-файлов в одну таблицу
Exec=python3 "${app_dir}/gui.py" %F
Path=${app_dir}
Icon=x-office-spreadsheet
Terminal=false
Categories=Office;Spreadsheet;
MimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;
EOF
chmod +x "${desktop}"
echo "Ярлык создан: ${desktop}"
