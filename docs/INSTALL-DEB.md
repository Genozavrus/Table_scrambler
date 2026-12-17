# Установка «в один клик» (.deb)

Вторая сборка: пакет `table-scrambler_*.deb`.  
На Astra Linux с рабочим столом Fly обычно достаточно **дважды щёлкнуть** по файлу `.deb` и подтвердить установку (нужен пароль администратора).

Зависимости (`python3-openpyxl`, `python3-pyqt5`) подтянет `apt`, если на машине настроен репозиторий Astra.

## Откуда взять .deb

1. Собрать у себя:

```bash
./packaging/build-deb.sh
# результат: dist/table-scrambler_1.0.2_all.deb
```

2. Или скопировать на флешку готовый комплект:

```bash
./packaging/prepare-usb-kit.sh /Volumes/USB
# на флешке: one-click/table-scrambler_1.0.2_all.deb
```

## Установка на Astra (есть интернет / apt)

### Способ 1 — двойной щелчок

1. Скопируйте `table-scrambler_*.deb` на диск (например на `~/Загрузки`).
2. Откройте файл двойным щелчком.
3. Нажмите «Установить» и введите пароль.

### Способ 2 — терминал

```bash
sudo apt update
sudo apt install -y ./table-scrambler_1.0.2_all.deb
```

`apt install ./файл.deb` лучше, чем голый `dpkg -i`: apt сам доставит зависимости.

После установки:

- меню «Пуск» → **Объединение заявок**
- или в терминале: `table-scrambler`

Файлы программы лежат в `/opt/table-scrambler/`, команда — `/usr/bin/table-scrambler`.

## Удаление

```bash
sudo apt remove table-scrambler
```

## Офлайн (нет интернета на целевой машине)

1. На **другой** Astra той же версии (1.7 / 1.8) с сетью:

```bash
mkdir -p ~/ts-debs && cd ~/ts-debs
apt-get download python3-openpyxl python3-pyqt5
# при ошибках зависимостей:
apt-cache depends python3-openpyxl python3-pyqt5
# скачайте недостающие пакеты той же командой apt-get download
```

2. Положите на флешку рядом с нашим `.deb`:

```text
one-click/
  table-scrambler_1.0.2_all.deb
  deps/*.deb          # openpyxl, pyqt5 и их зависимости
  install-offline.sh  # лежит в комплекте флешки
```

3. На целевой:

```bash
cd /media/$USER/*/one-click
./install-offline.sh
```

Скрипт ставит сначала зависимости, потом `table-scrambler`.

## Чем отличается от флешки с исходниками

| | USB (исходники) | .deb (один клик) |
|---|---|---|
| Куда ставится | `$HOME/opt/...` вручную | `/opt/table-scrambler` системой |
| Ярлык | `./install-desktop.sh` | сразу в меню |
| Обновление | заменить файлы | новый `.deb` + установить поверх |
| Нужен apt-репозиторий | да (зависимости) | да (зависимости), пакет свой — с флешки |

Вариант с исходниками на флешке **не удаляется** — см. `docs/INSTALL-USB.md`.
