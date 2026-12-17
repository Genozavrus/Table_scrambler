# AppImage для Ubuntu (готовый пакет)

Один файл со всеми зависимостями (Python, PyQt5, openpyxl).  
Системный `apt install python3-pyqt5` **не нужен**.

## Установка на Ubuntu (x86_64)

```bash
cd ~/Downloads   # или куда скачали
chmod +x Table_scrambler-*-x86_64.AppImage
./Table_scrambler-*-x86_64.AppImage
```

Двойной щелчок в файловом менеджере тоже работает (после `chmod +x`).

Тестовые таблицы: папка `Tables_test` из репозитория (AppImage её не содержит — добавьте через «Добавить папку»).

## Скачать готовый файл

После сборки в GitHub Actions:

- Actions → workflow **Build AppImage** → Artifacts → `Table_scrambler-AppImage`
- или Releases → тег `appimage-v*` → файл `.AppImage`

## Сборка

### Вариант A — GitHub Actions (рекомендуется)

В репозитории: **Actions → Build AppImage → Run workflow**.

### Вариант B — Docker на Mac/PC

Нужен **рабочий** Docker Desktop (linux/amd64):

```bash
./packaging/build-appimage.sh
# → dist/Table_scrambler-<версия>-x86_64.AppImage
```

### Вариант C — прямо на Ubuntu

```bash
cd ~/projects/Table_scrambler
git pull
sudo bash packaging/appimage/build-inside.sh
ls -lh dist/Table_scrambler-*-x86_64.AppImage
```
