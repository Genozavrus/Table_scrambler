# Установка с USB-флешки (исходники)

Этот способ **сохранён как основной для закрытого контура**: без GitHub и без сборки пакета.
Программа после копирования сама в интернет не ходит.

## Что положить на флешку

Обязательно:

- `scrambler.py`
- `regions.py`
- `gui.py`
- `install-desktop.sh`
- `requirements.txt`
- `requirements-gui.txt`

По желанию:

- `tools/` — генератор и сверка тестов

Не копировать: `venv/`, `__pycache__/`, `.DS_Store`, `~$*.xlsx`,
а также любые заявки с реальными ФИО/СНИЛС (`SOURCE/`, `Тест_02/` и т.п.) —
их нет в GitHub и на установочную флешку класть не нужно.


Папка `venv` с macOS/Windows на Astra **не подойдёт**.

Либо скопируйте готовый комплект:

```bash
./packaging/prepare-usb-kit.sh /Volumes/USB
```

На флешке появятся каталоги:

- `usb-source/` — этот способ (исходники)
- `one-click/` — `.deb` для установки «в один клик» (см. `docs/INSTALL-DEB.md`)

## На машине с Astra Linux

### 1. Скопировать с флешки на диск

Флешку не оставляйте рабочим каталогом (её могут вынуть; на FAT/exFAT часто ломаются права на скрипты).

```bash
set -euo pipefail
mkdir -p "$HOME/opt"
cp -a /media/$USER/*/usb-source "$HOME/opt/Table_scrambler"
# если структура флешки другая — подставьте путь к папке с .py
chmod +x "$HOME/opt/Table_scrambler/gui.py" \
         "$HOME/opt/Table_scrambler/install-desktop.sh"
```

### 2. Зависимости из репозитория Astra

```bash
sudo apt update
sudo apt install -y python3 python3-openpyxl python3-pyqt5
python3 -c "import openpyxl, PyQt5; print('OK')"
```

### 3. Проверка без окна

```bash
cd "$HOME/opt/Table_scrambler"
python3 scrambler.py /путь/к/папке/с/заявками -o /tmp/проверка.xlsx
```


### 4. Окно и ярлык

```bash
python3 gui.py
./install-desktop.sh
```

Флешку после копирования можно извлечь.

## Офлайн (нет apt)

На другой Astra той же версии:

```bash
mkdir -p debs && cd debs
apt-get download python3-openpyxl python3-pyqt5
# при необходимости скачайте и зависимости (см. apt-cache depends)
```

Скопируйте `.deb` на флешку и на целевой машине:

```bash
sudo dpkg -i /media/$USER/*/debs/*.deb
sudo apt-get install -f
```

## Когда выбирать этот способ

- Нет прав собирать/ставить `.deb`
- Нужно править код на месте
- Закрытый контур, привычный перенос файлов
