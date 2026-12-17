# Table Scrambler

Объединение заявок на обучение (Excel `.xlsx`) в одну таблицу с автоисправлением типичных ошибок, подсветкой и логом. GUI на PyQt5 для Astra Linux (Fly); есть CLI.

Программа **сама в интернет не ходит**. Сеть нужна только чтобы скачать код/пакет и поставить зависимости через `apt`.

## Удалённая установка на Astra Linux

### Вариант A — одним пакетом `.deb` (предпочтительно)

```bash
git clone https://github.com/Genozavrus/Table_scrambler.git
cd Table_scrambler
sudo apt update
sudo apt install -y ./dist/table-scrambler_1.0.2_all.deb
table-scrambler
```

Репозиторий приватный: на целевой машине нужен доступ (SSH-ключ или `gh auth login` / HTTPS-токен).
Если клона нет — скопируйте только `dist/table-scrambler_1.0.2_all.deb` и установите его так же через `apt install ./…`.
После установки: меню **«Объединение заявок»** или команда `table-scrambler`.

Подробности: [docs/INSTALL-DEB.md](docs/INSTALL-DEB.md).

### Вариант B — исходники (без `.deb`)

```bash
git clone https://github.com/Genozavrus/Table_scrambler.git
cd Table_scrambler
sudo apt install -y python3-openpyxl python3-pyqt5
python3 gui.py
./install-desktop.sh   # ярлык в меню
```

### Флешка (закрытый контур)

Оба способа на одну флешку (или в локальную папку `dist/usb-kit` для проверки):

```bash
./packaging/build-deb.sh
./packaging/prepare-usb-kit.sh /media/$USER/USB
# локально без флешки:
./packaging/prepare-usb-kit.sh ./dist/usb-kit
```

См. [docs/INSTALL-USB.md](docs/INSTALL-USB.md).

## Тестовые заявки

Папка [`Tables_test/`](Tables_test/) — 5 синтетических Excel-заявок для проверки (не реальные ПДн).

```bash
python3 scrambler.py Tables_test -o /tmp/test-result.xlsx
# или откройте table-scrambler и добавьте папку Tables_test
```

## CLI без окна

```bash
python3 scrambler.py /путь/к/заявкам -o результат.xlsx
```

## Сборка `.deb` заново

```bash
./packaging/build-deb.sh
# → dist/table-scrambler_1.0.2_all.deb
```

## Состав

| Путь | Назначение |
|---|---|
| `scrambler.py` | логика слияния |
| `gui.py` | окно PyQt5 |
| `dist/*.deb` | пакет для apt/двойного щелчка |
| `packaging/` | сборка пакета и USB-комплекта |
| `docs/` | инструкции USB и `.deb` |
