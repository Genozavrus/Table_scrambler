#!/usr/bin/env python3
"""Desktop window for scrambler: pick request files, merge them, review fixes and problems."""
from __future__ import annotations

import datetime as dt
import logging
import os
import sys
import tempfile
import time
import traceback
from collections import Counter
from pathlib import Path

from PyQt5.QtCore import QPoint, QThread, Qt, QUrl, pyqtSignal
from PyQt5.QtGui import QColor, QDesktopServices, QFontDatabase, QPainter, QPolygon
from PyQt5.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QComboBox, QFileDialog, QFrame, QGroupBox,
    QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMainWindow, QMessageBox,
    QPlainTextEdit, QProgressBar, QPushButton, QSplitter, QStyledItemDelegate, QTableWidget,
    QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget,
)

import scrambler as core
from scrambler import CHECK, FIX, WARN

NOTE_ROLE = Qt.UserRole + 1
LEVEL_ORDER = {CHECK: 0, WARN: 1, FIX: 2}
ISSUE_HEAD = ["Уровень", "Файл", "Лист", "Строка", "Сотрудник", "Поле", "Было", "Стало", "Комментарий"]
SHORT_TITLES = {"qualification": "Квалификация", "diploma_surname": "Фамилия (диплом)",
                "diploma_series": "Серия", "diploma_number": "Номер", "branch": "Филиал"}
MAX_COLUMN_WIDTH = 260
BACKGROUND = {level: QColor("#" + fill.fgColor.rgb[-6:]) for level, fill in core.FILL.items()}
FOREGROUND = {level: QColor("#" + color) for level, color in core.FONT_COLOR.items()}
NO_NOTE = "Выберите цветную ячейку или ячейку с красным уголком, чтобы увидеть, что исправлено " \
          "или почему значение нужно проверить."

# Persistent logs survive both «Проверить» and crashes; merge report next to .xlsx is optional.
APP_LOG = logging.getLogger("table_scrambler")
LOG_DIR = None  # type: Path
ERROR_LOG = None  # type: Path
LAST_RUN_LOG = None  # type: Path


def _pick_log_dir():
    """Prefer XDG data dir; fall back to /tmp if home is not writable."""
    candidates = []
    xdg = os.environ.get("XDG_DATA_HOME")
    if xdg:
        candidates.append(Path(xdg) / "table-scrambler")
    candidates.append(Path.home() / ".local" / "share" / "table-scrambler")
    candidates.append(Path(tempfile.gettempdir()) / "table-scrambler-logs")
    for path in candidates:
        try:
            path.mkdir(parents=True, exist_ok=True)
            probe = path / ".write-test"
            probe.write_text("ok", encoding="utf-8")
            probe.unlink()
            return path
        except OSError:
            continue
    return candidates[-1]


def setup_logging():
    """Append GUI/runtime errors to errors.log under the chosen log directory."""
    global LOG_DIR, ERROR_LOG, LAST_RUN_LOG
    LOG_DIR = _pick_log_dir()
    ERROR_LOG = LOG_DIR / "errors.log"
    LAST_RUN_LOG = LOG_DIR / "last-run.log"
    if APP_LOG.handlers:
        return
    APP_LOG.setLevel(logging.DEBUG)
    APP_LOG.propagate = False
    fmt = logging.Formatter("%(asctime)s %(levelname)-7s %(message)s", "%Y-%m-%d %H:%M:%S")
    try:
        fh = logging.FileHandler(str(ERROR_LOG), encoding="utf-8")
        fh.setFormatter(fmt)
        APP_LOG.addHandler(fh)
    except OSError:
        pass
    sh = logging.StreamHandler(sys.stderr)
    sh.setLevel(logging.WARNING)
    sh.setFormatter(fmt)
    APP_LOG.addHandler(sh)


def log_exception(where, exc=None):
    if exc is None:
        APP_LOG.error("%s\n%s", where, traceback.format_exc())
    else:
        APP_LOG.error("%s: %s\n%s", where, exc, traceback.format_exc())


def install_excepthooks():
    """Write uncaught exceptions to errors.log (many UI failures never reach the merge log)."""
    def hook(etype, value, tb):
        APP_LOG.error("Unhandled exception\n%s", "".join(traceback.format_exception(etype, value, tb)))
        sys.__excepthook__(etype, value, tb)

    sys.excepthook = hook


class NoteDelegate(QStyledItemDelegate):
    """Draw a red corner on cells that carry a note, like comments in Excel."""

    def paint(self, painter, option, index):
        super().paint(painter, option, index)
        if index.data(NOTE_ROLE):
            r = option.rect
            painter.save()
            painter.setRenderHint(QPainter.Antialiasing)
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor("#d00000"))
            painter.drawPolygon(QPolygon([QPoint(r.right() - 6, r.top()), QPoint(r.right(), r.top()),
                                          QPoint(r.right(), r.top() + 6)]))
            painter.restore()


class MergeWorker(QThread):
    """Run the merge outside the GUI thread so the window keeps responding."""
    done = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(self, files, out_path, log_path):
        super().__init__()
        self.files, self.out_path, self.log_path = files, out_path, log_path

    def run(self):
        try:
            groups, issues = core.merge(self.files)
            if self.out_path:
                core.write_result(groups, issues, self.out_path)
            self.done.emit({"groups": groups, "issues": issues, "log": self.make_log(groups, issues)})
        except PermissionError as e:
            log_exception("Permission error while writing result", e)
            self.failed.emit("Не удалось записать файл %s: он открыт в другой программе или нет прав на запись. "
                             "Закройте файл и повторите.\n\nЛог ошибки: %s" % (e.filename or "", ERROR_LOG))
        except Exception as e:  # show any parser error to the user instead of crashing the window
            log_exception("Merge/check failed", e)
            self.failed.emit("Не удалось обработать заявки: %s\n\nЛог ошибки: %s" % (e, ERROR_LOG))

    def make_log(self, groups, issues):
        """Always keep last-run.log; also write next to the .xlsx when the user asked for it."""
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        core.write_log(LAST_RUN_LOG, self.files, groups, issues)
        if self.log_path is not None:
            core.write_log(self.log_path, self.files, groups, issues)
        return LAST_RUN_LOG.read_text(encoding="utf-8")


def table(headers):
    t = QTableWidget(0, len(headers))
    t.setHorizontalHeaderLabels(headers)
    t.setEditTriggers(QAbstractItemView.NoEditTriggers)
    t.setSelectionMode(QAbstractItemView.SingleSelection)
    t.setWordWrap(False)
    t.verticalHeader().setVisible(False)
    t.horizontalHeader().setStretchLastSection(True)
    return t


def button(text, slot, row=None):
    b = QPushButton(text)
    b.clicked.connect(lambda *_: slot())
    if row is not None:
        row.addWidget(b)
    return b


def open_path(path):
    """Open a local file or folder in the desktop environment. Never follows http(s)."""
    raw = str(path).strip()
    # Block remote schemes before Path rewrites the string.
    if "://" in raw and not raw.startswith("file:"):
        raise ValueError("Refusing to open remote URL: %s" % raw)
    local = Path(raw).expanduser().resolve()
    QDesktopServices.openUrl(QUrl.fromLocalFile(str(local)))


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Объединение заявок на обучение")
        self.resize(1200, 800)
        self.setAcceptDrops(True)
        self.worker = None
        self.last_dir = str(Path.home())
        self.groups, self.issues, self.paths = [], [], {}
        self.notes, self.places = {}, {}
        self.shown_rows, self.shown_issues = [], []
        self.saved = None

        central = QWidget()
        layout = QVBoxLayout(central)
        top = QHBoxLayout()
        top.addWidget(self.build_files_box(), 3)
        top.addWidget(self.build_output_box(), 2)
        layout.addLayout(top)
        layout.addLayout(self.build_stats())
        self.tabs = QTabWidget()
        self.tabs.addTab(self.build_table_tab(), "Итоговая таблица")
        self.tabs.addTab(self.build_issues_tab(), "Замечания")
        self.tabs.addTab(self.build_log_tab(), "Лог")
        layout.addWidget(self.tabs, 1)
        self.setCentralWidget(central)
        self.show_stats()
        self.statusBar().showMessage(
            "Добавьте заявки филиалов. Лог ошибок: %s" % ERROR_LOG)

    # ---------- layout ----------

    def build_files_box(self):
        box = QGroupBox("1. Заявки филиалов")
        lay = QVBoxLayout(box)
        self.file_list = QListWidget()
        self.file_list.setSelectionMode(QAbstractItemView.ExtendedSelection)
        lay.addWidget(self.file_list)
        hint = QLabel("Перетащите в окно файлы .xlsx или папку с ними")
        hint.setEnabled(False)
        lay.addWidget(hint)
        row = QHBoxLayout()
        button("Добавить файлы", self.add_files, row)
        button("Добавить папку", self.add_folder, row)
        button("Убрать", self.remove_files, row)
        button("Очистить", self.file_list.clear, row)
        row.addStretch()
        lay.addLayout(row)
        return box

    def build_output_box(self):
        box = QGroupBox("2. Результат")
        lay = QVBoxLayout(box)
        row = QHBoxLayout()
        self.out_edit = QLineEdit()
        self.out_edit.setPlaceholderText("/home/user/Заявки/Консолидированная заявка.xlsx")
        row.addWidget(self.out_edit)
        button("Обзор", self.choose_output, row)
        lay.addLayout(row)
        self.save_log = QCheckBox("Сохранить лог рядом с файлом")
        self.save_log.setChecked(True)
        self.open_after = QCheckBox("Открыть результат после сохранения")
        self.open_after.setChecked(True)
        lay.addWidget(self.save_log)
        lay.addWidget(self.open_after)
        row = QHBoxLayout()
        self.check_btn = button("Проверить", lambda: self.run(save=False), row)
        self.check_btn.setToolTip("Обработать заявки и показать результат, ничего не сохраняя")
        self.merge_btn = button("Объединить", lambda: self.run(save=True), row)
        self.merge_btn.setDefault(True)
        row.addStretch()
        lay.addLayout(row)
        self.progress = QProgressBar()
        self.progress.setRange(0, 1)
        self.progress.setTextVisible(False)
        lay.addWidget(self.progress)
        row = QHBoxLayout()
        self.open_btn = button("Открыть результат", lambda: open_path(self.saved), row)
        self.folder_btn = button("Открыть папку", lambda: open_path(self.saved.parent), row)
        row.addStretch()
        lay.addLayout(row)
        self.open_btn.setEnabled(False)
        self.folder_btn.setEnabled(False)
        lay.addStretch()
        return box

    def build_stats(self):
        row = QHBoxLayout()
        self.stat = {}
        for key in ("people", FIX, WARN, CHECK):
            label = QLabel()
            label.setFrameShape(QFrame.StyledPanel)
            label.setMargin(6)
            if key in BACKGROUND:
                label.setStyleSheet("background:%s; color:%s;" % (BACKGROUND[key].name(), FOREGROUND[key].name()))
            self.stat[key] = label
            row.addWidget(label, 1)
        return row

    def build_table_tab(self):
        page = QWidget()
        lay = QVBoxLayout(page)
        row = QHBoxLayout()
        row.addWidget(QLabel("Программа"))
        self.program = QComboBox()
        self.program.currentIndexChanged.connect(self.fill_table)
        row.addWidget(self.program, 1)
        self.only_marked = QCheckBox("Только строки с замечаниями")
        self.only_marked.toggled.connect(self.fill_table)
        row.addWidget(self.only_marked)
        lay.addLayout(row)
        split = QSplitter(Qt.Horizontal)
        self.table = table([SHORT_TITLES.get(key, core.TITLES[key]) for key, _, _ in core.COLUMNS])
        self.table.setItemDelegate(NoteDelegate(self.table))
        self.table.horizontalHeader().setStretchLastSection(False)
        for c, (key, _, width) in enumerate(core.COLUMNS):
            self.table.horizontalHeaderItem(c).setToolTip(core.TITLES[key])
            self.table.setColumnWidth(c, max(int(width * 7), self.table.horizontalHeader().sectionSizeHint(c)))
        self.table.currentCellChanged.connect(self.show_note)
        self.note = QPlainTextEdit()
        self.note.setReadOnly(True)
        self.note.setPlaceholderText(NO_NOTE)
        split.addWidget(self.table)
        split.addWidget(self.note)
        split.setStretchFactor(0, 1)
        split.setSizes([900, 280])
        lay.addWidget(split, 1)
        return page

    def build_issues_tab(self):
        page = QWidget()
        lay = QVBoxLayout(page)
        row = QHBoxLayout()
        row.addWidget(QLabel("Уровень"))
        self.level_filter = QComboBox()
        self.level_filter.addItems(["Все", CHECK, WARN, FIX])
        self.level_filter.currentIndexChanged.connect(self.fill_issues)
        row.addWidget(self.level_filter)
        row.addWidget(QLabel("Файл"))
        self.file_filter = QComboBox()
        self.file_filter.currentIndexChanged.connect(self.fill_issues)
        row.addWidget(self.file_filter, 1)
        lay.addLayout(row)
        self.issue_table = table(ISSUE_HEAD)
        self.issue_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.issue_table.doubleClicked.connect(lambda *_: self.goto_issue())
        lay.addWidget(self.issue_table, 1)
        row = QHBoxLayout()
        button("Перейти к ячейке", self.goto_issue, row)
        button("Открыть исходный файл", self.open_source, row)
        row.addStretch()
        lay.addLayout(row)
        return page

    def build_log_tab(self):
        page = QWidget()
        lay = QVBoxLayout(page)
        self.log_view = QPlainTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setLineWrapMode(QPlainTextEdit.NoWrap)
        self.log_view.setFont(QFontDatabase.systemFont(QFontDatabase.FixedFont))
        self.log_view.setPlaceholderText(
            "Здесь появится лог после «Проверить» или «Объединить». "
            "Ошибки работы программы пишутся в %s" % ERROR_LOG)
        lay.addWidget(self.log_view, 1)
        row = QHBoxLayout()
        button("Сохранить лог", self.save_log_as, row)
        button("Копировать", lambda: QApplication.clipboard().setText(self.log_view.toPlainText()), row)
        button("Открыть лог ошибок", lambda: open_path(ERROR_LOG if ERROR_LOG.is_file() else LOG_DIR), row)
        button("Открыть последний прогон",
               lambda: open_path(LAST_RUN_LOG if LAST_RUN_LOG.is_file() else LOG_DIR), row)
        row.addStretch()
        lay.addLayout(row)
        return page

    # ---------- input files ----------

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        self.add_paths([u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()])

    def add_paths(self, items):
        known = {self.file_list.item(i).data(Qt.UserRole) for i in range(self.file_list.count())}
        added = 0
        for path in core.collect_inputs([p for p in items if Path(p).exists()], Path()):
            path = path.resolve()
            if path.suffix.lower() != ".xlsx" or not path.is_file() or str(path) in known:
                continue
            item = QListWidgetItem(path.name)
            item.setData(Qt.UserRole, str(path))
            item.setToolTip(str(path))
            self.file_list.addItem(item)
            known.add(str(path))
            added += 1
            self.last_dir = str(path.parent)
            if not self.out_edit.text():
                name = "Консолидированная заявка %s.xlsx" % dt.datetime.now().strftime("%Y-%m-%d %H-%M")
                self.out_edit.setText(str(path.parent / name))
        self.statusBar().showMessage("Добавлено файлов: %d, всего в списке: %d" % (added, self.file_list.count()))

    def add_files(self):
        names, _ = QFileDialog.getOpenFileNames(self, "Выберите заявки", self.last_dir, "Excel (*.xlsx *.XLSX)")
        self.add_paths(names)

    def add_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "Выберите папку с заявками", self.last_dir)
        if folder:
            self.add_paths([folder])

    def remove_files(self):
        for item in self.file_list.selectedItems():
            self.file_list.takeItem(self.file_list.row(item))

    def choose_output(self):
        name, _ = QFileDialog.getSaveFileName(self, "Куда сохранить итоговый файл",
                                              self.out_edit.text() or self.last_dir, "Excel (*.xlsx)")
        if name:
            self.out_edit.setText(name)

    # ---------- run ----------

    def run(self, save):
        files = [Path(self.file_list.item(i).data(Qt.UserRole)) for i in range(self.file_list.count())]
        if not files:
            QMessageBox.warning(self, "Нет заявок", "Добавьте хотя бы одну заявку .xlsx: перетащите файлы в окно "
                                                    "или нажмите «Добавить файлы».")
            return
        out = log = None
        if save:
            text = self.out_edit.text().strip()
            if not text:
                QMessageBox.warning(self, "Не указан файл", "Укажите, куда сохранить итоговый файл: нажмите «Обзор».")
                return
            out = Path(text).expanduser()
            if out.suffix.lower() != ".xlsx":
                out = out.with_name(out.name + ".xlsx")
                self.out_edit.setText(str(out))
            if not out.parent.is_dir():
                QMessageBox.warning(self, "Нет папки", "Папка %s не существует. Выберите другую." % out.parent)
                return
            if out.exists() and QMessageBox.question(
                    self, "Файл существует", "Файл %s уже существует. Заменить его?" % out.name) != QMessageBox.Yes:
                return
            files = [f for f in files if f != out.resolve()]
            log = out.with_suffix(".log") if self.save_log.isChecked() else None
        self.set_busy(True)
        started = time.monotonic()
        self.worker = MergeWorker(files, out, log)
        self.worker.done.connect(lambda result: self.on_done(result, files, out, log, time.monotonic() - started))
        self.worker.failed.connect(self.on_failed)
        self.worker.start()

    def set_busy(self, busy):
        for w in (self.check_btn, self.merge_btn):
            w.setEnabled(not busy)
        self.progress.setRange(0, 0 if busy else 1)
        self.progress.setValue(0 if busy else 1)
        if busy:
            self.statusBar().showMessage("Обработка заявок…")

    def on_failed(self, message):
        self.set_busy(False)
        self.progress.setValue(0)
        self.statusBar().showMessage("Обработка прервана. Лог: %s" % ERROR_LOG)
        # Keep the failure visible on the log tab, not only in the dialog.
        stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        block = "%s ERROR\n%s\n---\nПодробности с traceback: %s\n" % (stamp, message, ERROR_LOG)
        prev = self.log_view.toPlainText().strip()
        self.log_view.setPlainText((prev + "\n\n" + block).strip() if prev else block)
        self.tabs.setCurrentIndex(2)
        QMessageBox.critical(self, "Ошибка", message)

    def on_done(self, result, files, out, log, seconds):
        self.set_busy(False)
        self.groups, self.issues = result["groups"], result["issues"]
        self.paths = {f.name: f for f in files}
        notes = {}
        for level, file, sheet, row_no, _, field, before, _, message in self.issues:
            notes.setdefault((file, sheet, row_no, field), []).append((level, before, message))
        self.notes = {key: core.cell_note(entries, key[:3]) for key, entries in notes.items()}
        self.places = {row["src"]: gi for gi, g in enumerate(self.groups) for row in g["rows"]}

        self.program.blockSignals(True)
        self.program.clear()
        self.program.addItems(["%s — %d чел." % (g["name"], len(g["rows"])) for g in self.groups])
        self.program.blockSignals(False)
        self.file_filter.blockSignals(True)
        self.file_filter.clear()
        self.file_filter.addItems(["Все файлы"] + [f.name for f in files])
        self.file_filter.blockSignals(False)
        self.fill_table()
        self.fill_issues()
        self.show_stats()
        self.log_view.setPlainText(result["log"])

        self.saved = out
        self.open_btn.setEnabled(out is not None)
        self.folder_btn.setEnabled(out is not None)
        if out is None:
            message = "Проверка завершена, файл не сохранялся; лог прогона: %s" % LAST_RUN_LOG
        else:
            message = "Готово: %s сохранён" % out.name
            if log:
                message += ", лог: %s" % log.name
            message += "; копия прогона: %s" % LAST_RUN_LOG
            if self.open_after.isChecked():
                open_path(out)
        self.statusBar().showMessage("%s. Время обработки %.1f с" % (message, seconds))

    # ---------- results ----------

    def show_stats(self):
        counts = Counter(issue[0] for issue in self.issues)
        people = sum(len(g["rows"]) for g in self.groups)
        captions = {"people": ("сотрудников, программ: %d" % len(self.groups), people),
                    FIX: ("исправлено автоматически", counts[FIX]),
                    WARN: ("внимание: формат верный, есть сомнение", counts[WARN]),
                    CHECK: ("не удалось привести к формату", counts[CHECK])}
        for key, label in self.stat.items():
            caption, value = captions[key]
            label.setText("<span style='font-size:16pt'>%s</span><br>%s" % (value if self.groups else "—", caption))

    def fill_table(self, *_):
        t = self.table
        t.setRowCount(0)
        self.note.clear()
        gi = self.program.currentIndex()
        if not 0 <= gi < len(self.groups):
            return
        shown = [(n, row) for n, row in enumerate(self.groups[gi]["rows"], start=1)
                 if row["marks"] or not self.only_marked.isChecked()]
        t.setRowCount(len(shown))
        for r, (n, row) in enumerate(shown):
            for c, (key, _, _) in enumerate(core.COLUMNS):
                if key == "num":
                    item = QTableWidgetItem(str(n))
                    level = CHECK if CHECK in row["marks"].values() else None
                    note = "В строке есть значения, которые не удалось привести к формату." if level else ""
                else:
                    item = QTableWidgetItem(row["values"][key])
                    level = row["marks"].get(key)
                    note = self.notes.get(row["src"] + (core.TITLES[key],), "") if level else ""
                if level in BACKGROUND:
                    item.setBackground(BACKGROUND[level])
                    item.setForeground(FOREGROUND[level])
                if note:
                    item.setData(NOTE_ROLE, note)
                    item.setToolTip(note)
                t.setItem(r, c, item)
        self.shown_rows = [row for _, row in shown]

    def show_note(self, r, c, *_):
        item = self.table.item(r, c)
        if item is None:
            self.note.clear()
            return
        source = "Источник: %s, лист «%s», строка %s" % self.shown_rows[r]["src"]
        self.note.setPlainText(item.data(NOTE_ROLE) or "Замечаний нет.\n" + source)

    def fill_issues(self, *_):
        level = self.level_filter.currentText()
        file = self.file_filter.currentText()
        shown = [i for i in self.issues
                 if level in ("Все", i[0]) and file in ("Все файлы", "", i[1])]
        shown.sort(key=lambda x: (LEVEL_ORDER[x[0]],) + core.issue_sort_key(x))
        t = self.issue_table
        t.setRowCount(len(shown))
        for r, issue in enumerate(shown):
            for c, value in enumerate(issue):
                item = QTableWidgetItem(str(value))
                item.setToolTip(str(value))
                if c == 0 and issue[0] in BACKGROUND:
                    item.setBackground(BACKGROUND[issue[0]])
                    item.setForeground(FOREGROUND[issue[0]])
                t.setItem(r, c, item)
        self.shown_issues = shown
        t.resizeColumnsToContents()
        for c in range(t.columnCount() - 1):
            t.setColumnWidth(c, min(t.columnWidth(c), MAX_COLUMN_WIDTH))

    def current_issue(self):
        r = self.issue_table.currentRow()
        return self.shown_issues[r] if 0 <= r < len(self.shown_issues) else None

    def goto_issue(self):
        issue = self.current_issue()
        if issue is None:
            return
        src = tuple(issue[1:4])
        if src not in self.places:
            self.statusBar().showMessage("Этой строки нет в итоговой таблице: она не включена (дубликат) "
                                         "или замечание относится ко всему листу")
            return
        self.program.setCurrentIndex(self.places[src])
        srcs = [row["src"] for row in self.shown_rows]
        if src not in srcs:
            self.only_marked.setChecked(False)
            srcs = [row["src"] for row in self.shown_rows]
        titles = [core.TITLES[k] for k, _, _ in core.COLUMNS]
        r, c = srcs.index(src), titles.index(issue[5]) if issue[5] in titles else 0
        self.tabs.setCurrentIndex(0)
        self.table.setCurrentCell(r, c)
        self.table.scrollToItem(self.table.item(r, c), QAbstractItemView.PositionAtCenter)

    def open_source(self):
        issue = self.current_issue()
        if issue is not None and issue[1] in self.paths:
            open_path(self.paths[issue[1]])

    def save_log_as(self):
        if not self.log_view.toPlainText():
            return
        start = str(self.saved.with_suffix(".log")) if self.saved else self.last_dir
        name, _ = QFileDialog.getSaveFileName(self, "Сохранить лог", start, "Лог (*.log *.txt)")
        if name:
            Path(name).write_text(self.log_view.toPlainText(), encoding="utf-8")
            self.statusBar().showMessage("Лог сохранён: %s" % name)

    def closeEvent(self, event):
        if self.worker is not None and self.worker.isRunning():
            self.worker.wait()
        super().closeEvent(event)


def main():
    setup_logging()
    install_excepthooks()
    APP_LOG.info("GUI started")
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling)
    app = QApplication(sys.argv)
    app.setApplicationName("Table scrambler")
    win = MainWindow()
    win.add_paths(sys.argv[1:])
    win.show()
    code = app.exec_()
    APP_LOG.info("GUI finished with code %s", code)
    return code


if __name__ == "__main__":
    sys.exit(main())
