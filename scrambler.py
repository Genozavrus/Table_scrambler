#!/usr/bin/env python3
"""Merge training request Excel files into one consolidated workbook."""
from __future__ import annotations

import argparse
import datetime as dt
import difflib
import logging
import re
import sys
from collections import Counter
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from regions import REGION_BY_CODE, REGIONS

COLUMNS = [
    ("num", "№", 3.66),
    ("qualification", "Квалификация, профессия, специальность (как в дипломе)", 30.88),
    ("diploma_surname", "Фамилия в дипломе", 19.61),
    ("diploma_series", "Серия диплома", 13.03),
    ("diploma_number", "Номер диплома", 11.39),
    ("surname", "Фамилия", 19.24),
    ("name", "Имя", 19.87),
    ("patronymic", "Отчество", 15.82),
    ("branch", "Филиал / Управление", 21.89),
    ("birth_date", "Дата рождения", 16.19),
    ("gender", "Пол", 12.27),
    ("snils", "СНИЛС", 14.94),
    ("email", "Электронная почта ", 33.54),
]
FIELDS = [key for key, _, _ in COLUMNS if key != "num"]
TITLES = {key: title.strip() for key, title, _ in COLUMNS}
HINTS = {
    "num": "Образец",
    "qualification": "если дипломов несколько, просьба указать один, например последний или профильный",
    "gender": "в формате Муж/Жен",
    "snils": "в формате \nххх-ххх-ххх хх",
    "email": "по электронной почте обучающая платформа идентифицирует работника, "
             "просьба указывать одну и не менять, если ранее уже обучались.",
}
REQUIRED = {"qualification", "diploma_surname", "diploma_number", "surname", "name",
            "branch", "birth_date", "gender", "snils", "email"}
KEY_FIELDS = ("surname", "name", "snils", "email", "birth_date")

# Header keyword -> field key; order matters ("фамилия в дипломе" before "фамилия").
HEADER_RULES = [
    ("квалифик", "qualification"), ("фамилия в дипл", "diploma_surname"),
    ("серия", "diploma_series"), ("номер", "diploma_number"), ("ф.и.о", "surname"),
    ("фио", "surname"), ("фамилия", "surname"), ("отчество", "patronymic"), ("имя", "name"),
    ("филиал", "branch"), ("управлен", "branch"), ("рожд", "birth_date"), ("снилс", "snils"),
    ("почт", "email"), ("mail", "email"), ("электрон", "email"),
]

# FIX   - value was reformatted automatically (yellow);
# WARN  - value has a valid format but looks suspicious (note only, yellow if also reformatted);
# CHECK - value cannot be brought to the required format (red).
FIX, WARN, CHECK = "Исправлено", "Внимание", "Проверить"
FILL = {
    FIX: PatternFill("solid", fgColor="FFEB9C"),
    CHECK: PatternFill("solid", fgColor="FFC7CE"),
}
FONT_COLOR = {FIX: "000000", WARN: "000000", CHECK: "9C0006"}
LOG_LEVEL = {FIX: logging.INFO, WARN: logging.WARNING, CHECK: logging.ERROR}
MARK_PRIORITY = {WARN: 0, FIX: 1, CHECK: 2}


class Suspicion(str):
    """Problem message for a value whose format is valid but whose content is doubtful."""

CYR = "[А-Яа-яЁё]"
LATIN_TO_CYR = str.maketrans("AaBCcEeHKMOoPpTXxy", "АаВСсЕеНКМОоРрТХху")
CYR_TO_LATIN = str.maketrans("аеорсухкАЕОРСУХК", "aeopcyxkaeopcyxk")
RU_LAYOUT = str.maketrans("йцукенгшщзхъфывапролджэячсмитьбю\"ё",
                          "qwertyuiop[]asdfghjkl;'zxcvbnm,.@`")
LETTER_O_TO_ZERO = str.maketrans("ОоOo", "0000")
EMAIL_RE = re.compile(r"^[a-z0-9._%+-]+@[a-z0-9-]+(\.[a-z0-9-]+)*\.[a-z]{2,}$")
EMAIL_TOKEN_RE = re.compile(r"(?<![^\s<>(),;:\"'])[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}(?![^\s<>(),;:\"'])")
KNOWN_DOMAINS = ("kadastr.ru", "mail.ru", "yandex.ru", "gmail.com", "bk.ru", "list.ru",
                 "inbox.ru", "rambler.ru")
# Regional mailboxes: <region code>.kadastr.ru, e.g. 78.kadastr.ru.
REGIONAL_DOMAIN_RE = re.compile(r"^(0[1-9]|[1-9]\d)\.(.+)$")
NAME_RE = re.compile(r"^[А-ЯЁ][а-яё]*(-[А-ЯЁ][а-яё]*)*$")
CYR_WORD_RE = re.compile(r"^[А-ЯЁа-яё]+(-[А-ЯЁа-яё]+)*$")
MONTHS = {"янв": 1, "фев": 2, "мар": 3, "апр": 4, "мая": 5, "май": 5, "июн": 6,
          "июл": 7, "авг": 8, "сен": 9, "окт": 10, "ноя": 11, "дек": 12}
SAME_AS_SURNAME = {"та же", "тоже", "то же", "такая же", "аналогично", "совпадает", "-", "—"}
BRANCH_PREFIX = "Филиал ППК «Роскадастр» по "


# ---------- helpers ----------

def clean(value) -> str:
    """Value -> single-line text without extra whitespace."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    if isinstance(value, (dt.datetime, dt.date)):
        return value.strftime("%d.%m.%Y")
    return re.sub(r"\s+", " ", str(value).replace("\xa0", " ")).strip()


def raw_text(value) -> str:
    """Value as the user typed it (used to detect whether we changed it)."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, (dt.datetime, dt.date)):
        return value.strftime("%d.%m.%Y")
    return str(value)


def norm_key(text) -> str:
    text = clean(text).lower().replace("ё", "е")
    return re.sub(r"[«»\"“”„']", "", text)


def fix_quotes(text: str) -> str:
    return re.sub(r"[\"“”„]([^\"“”„]+)[\"“”„]", r"«\1»", text)


def to_cyrillic_words(text: str) -> str:
    """Replace Latin look-alike letters inside words that are otherwise Cyrillic."""
    return " ".join(w.translate(LATIN_TO_CYR) if re.search(CYR, w) else w for w in text.split(" "))


def looks_like_patronymic(word: str) -> bool:
    return len(word) > 4 and word.lower().endswith(("вич", "вна", "ична", "оглы", "кызы"))


# ---------- field fixers: (value, row_so_far, raw_value) -> (result, problem, note) ----------

def fix_qualification(value, row, raw):
    text = clean(value)
    if norm_key(text) in ("-", "—", "нет", "не знаю"):
        return "", None, None
    if text.isupper() and len(text) > 4:
        text = text[0] + text[1:].lower()
    if text and text[0].islower():
        text = text[0].upper() + text[1:]
    return text, None, None


def fix_person_name(value, row, raw):
    words = []
    for word in to_cyrillic_words(clean(value)).split(" "):
        word = "-".join(p for p in word.strip(".,;:").split("-") if p)
        if word.lower() in ("оглы", "кызы"):
            word = word.lower()
        elif word and not NAME_RE.match(word):
            word = "-".join(p.capitalize() for p in word.split("-"))
        if word:
            words.append(word)
    text = " ".join(words)
    if text and not all(CYR_WORD_RE.match(w) for w in words):
        return text, "Недопустимые символы (латиница, цифры, знаки)", None
    if any(len(w) == 1 for w in words):
        return text, "Указан инициал вместо полного значения", None
    return text, None, None


def fix_series(value, row, raw):
    text = clean(value)
    if text in ("—", "–", "--"):
        return "-", None, None
    return (text.upper() if text.isalpha() else text), None, None


def fix_number(value, row, raw):
    text = clean(value).lstrip("№").strip()
    if re.fullmatch(r"[\dОоOo ]+", text):
        text = text.translate(LETTER_O_TO_ZERO).replace(" ", "")
    return text, None, None


def match_region(text: str):
    low = norm_key(text).strip(" .,")
    low = re.sub(r"\bобл\b\.?", "области", low)
    by_low = {r.lower().replace("ё", "е"): r for r in REGIONS}
    tail = re.search(r"\bпо\s+(.+)$", low)
    if tail:
        best = difflib.get_close_matches(tail.group(1), list(by_low), n=1, cutoff=0.85)
        if best:
            return by_low[best[0]]
    # No exact "по ..." part: look for a unique region stem, e.g. "Вологодская обл."
    hits = []
    for key, region in by_low.items():
        word = key.split(" ")[0]
        if len(word) > 5 and re.search(r"\b" + re.escape(word[:-3]), low):
            hits.append(region)
    return hits[0] if len(hits) == 1 else None


def fix_branch(value, row, raw):
    text = to_cyrillic_words(clean(value))
    low = text.lower()
    if "филиал" in low or "кадастр" in low or re.search(r"\bф-?л\b|\bфил\b", low):
        region = match_region(text)
        if region:
            return BRANCH_PREFIX + region, None, None
        return fix_quotes(text), "Не удалось распознать регион филиала", None
    return fix_quotes(text), None, None


def parse_date(value, swap=False):
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    if isinstance(value, (int, float)) and 1 < value < 80000:
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(value))
    text = clean(value).lower()
    text = re.sub(r"\s+\d{1,2}:\d{2}(:\d{2})?$", "", text).rstrip(" г.")
    for stem, month in MONTHS.items():
        text = re.sub(r"\s*" + stem + r"[а-я]*\s*", ".%02d." % month, text)
    text = re.sub(r"[\s/,\-]+", ".", text.translate(LETTER_O_TO_ZERO)).strip(".")
    text = re.sub(r"\.+", ".", text)
    if swap:
        parts = text.split(".")
        if len(parts) != 3:
            return None
        text = ".".join([parts[1], parts[0], parts[2]])
    for fmt in ("%d.%m.%Y", "%Y.%m.%d", "%d.%m.%y"):
        try:
            date = dt.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
        if date > dt.date.today():
            date = date.replace(year=date.year - 100)
        return date
    return None


def fix_birth_date(value, row, raw):
    if clean(value) == "":
        return "", None, None
    date, note = parse_date(value), None
    if date is None:
        date = parse_date(value, swap=True)
        note = "Переставлены день и месяц"
    if date is None:
        return clean(value), "Не удалось распознать дату", None
    age = (dt.date.today() - date).days // 365
    result = date.strftime("%d.%m.%Y")
    if not 16 <= age <= 80:
        return result, Suspicion("Неправдоподобный возраст: %d" % age), None
    return result, None, note


def gender_by_patronymic(patronymic: str):
    low = patronymic.lower()
    if low.endswith(("вич", "ьич", "оглы")):
        return "Муж"
    if low.endswith(("вна", "чна", "кызы")):
        return "Жен"
    return None


def fix_gender(value, row, raw):
    low = clean(value).lower()
    by_pat = gender_by_patronymic(row.get("patronymic", ""))
    gender = "Муж" if low[:1] in ("м", "m") else "Жен" if low[:1] in ("ж", "f") else None
    if not low:
        if by_pat:
            return by_pat, None, "Определён по отчеству"
        return "", None, None
    if gender is None:
        return clean(value), "Неизвестное значение (нужно Муж/Жен)", None
    if by_pat and by_pat != gender:
        return gender, Suspicion("Не совпадает с отчеством"), None
    return gender, None, None


def snils_checksum_ok(digits: str) -> bool:
    if int(digits[:9]) <= 1001998:
        return True
    total = sum(int(d) * (9 - i) for i, d in enumerate(digits[:9])) % 101
    return (0 if total == 100 else total) == int(digits[9:])


def fix_snils(value, row, raw):
    text = clean(value)
    if not text:
        return "", None, None
    stripped = re.sub(r"(?i)снилс|№|'|:", "", text).translate(LETTER_O_TO_ZERO)
    digits = re.sub(r"\D", "", stripped)
    note = None
    if len(digits) == 10 and isinstance(raw, (int, float)):
        digits = "0" + digits
        note = "Восстановлен ведущий ноль (СНИЛС был сохранён как число)"
    if len(digits) != 11 or re.search(r"[^\d\s\-.]", stripped):
        return text, "СНИЛС должен содержать 11 цифр", None
    result = "%s-%s-%s %s" % (digits[:3], digits[3:6], digits[6:9], digits[9:])
    if not snils_checksum_ok(digits):
        return result, "Неверная контрольная сумма СНИЛС", None
    return result, None, note


def fix_email(value, row, raw):
    original = clean(value)
    text = re.sub(r"mailto:", "", original.lower())
    if not text:
        return "", None, None
    if text.count("@") > 1 or ";" in text:
        return original, "Указано несколько адресов — нужен один", None
    notes = []
    text = re.sub(r"\.{2,}", ".", text.replace(",", "."))
    tokens = EMAIL_TOKEN_RE.findall(text)
    compact = text.replace(" ", "").strip(".")
    if not tokens:
        tokens = EMAIL_TOKEN_RE.findall(compact)
    if not tokens and re.search(CYR, compact):
        letters = [c for c in compact if c.isalpha()]
        cyr_count = sum(1 for c in letters if re.match(CYR, c))
        if cyr_count <= len(letters) * 0.3:
            compact = compact.translate(CYR_TO_LATIN)
            notes.append("заменены русские буквы, похожие на латинские")
        else:
            compact = compact.translate(RU_LAYOUT)
            notes.append("адрес был набран в русской раскладке")
        tokens = EMAIL_TOKEN_RE.findall(compact)
    if not tokens and "@" not in compact:
        for domain in KNOWN_DOMAINS:
            if compact.endswith(domain) and len(compact) > len(domain):
                tokens = [compact[:-len(domain)].rstrip(".") + "@" + domain]
                notes.append("добавлен пропущенный @")
                break
    if len(tokens) != 1:
        return original, "Некорректный адрес электронной почты", None
    local, domain = tokens[0].strip(".").split("@")
    regional = REGIONAL_DOMAIN_RE.match(domain)
    if (regional and regional.group(1) in REGION_BY_CODE
            and difflib.get_close_matches(regional.group(2), ["kadastr.ru"], n=1, cutoff=0.8)):
        if regional.group(2) != "kadastr.ru":
            notes.append("исправлена опечатка в домене")
        domain = regional.group(1) + ".kadastr.ru"
    elif domain not in KNOWN_DOMAINS:
        best = difflib.get_close_matches(domain, KNOWN_DOMAINS, n=1, cutoff=0.8)
        if best:
            domain = best[0]
            notes.append("исправлена опечатка в домене")
    result = local + "@" + domain
    if not EMAIL_RE.match(result):
        return original, "Некорректный адрес электронной почты", None
    return result, None, ("; ".join(notes).capitalize() if notes else None)


FIXERS = {
    "qualification": fix_qualification, "diploma_surname": fix_person_name,
    "diploma_series": fix_series, "diploma_number": fix_number,
    "surname": fix_person_name, "name": fix_person_name, "patronymic": fix_person_name,
    "branch": fix_branch, "birth_date": fix_birth_date, "gender": fix_gender,
    "snils": fix_snils, "email": fix_email,
}


# ---------- reading ----------

def header_key(value):
    text = norm_key(clean(value))
    if not text:
        return None
    if text.startswith("№") or text in ("n", "no", "п/п"):
        return "num"
    for needle, key in HEADER_RULES:
        if needle in text:
            return key
    if text == "пол" or text.startswith("пол "):
        return "gender"
    return None


HINT_KEYS = {norm_key(v) for k, v in HINTS.items() if k != "num"}


def is_hint(value) -> bool:
    """Text left over from the template's sample row."""
    text = norm_key(value)
    return bool(text) and (text in HINT_KEYS or "ххх" in text)


def find_header(ws):
    for r in range(1, min(ws.max_row, 40) + 1):
        colmap, texts = {}, {}
        for c in range(1, ws.max_column + 1):
            value = ws.cell(row=r, column=c).value
            key = header_key(value)
            if key and key not in colmap:
                colmap[key], texts[key] = c, norm_key(value)
        if {"surname", "snils"} <= set(colmap) and len(colmap) >= 5:
            return r, colmap, texts
    return None, None, None


def read_meta(ws, header_row):
    meta = {"title": "", "format": "", "start": ""}
    for r in range(1, header_row):
        cells = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        texts = [clean(v) for v in cells]
        for i, text in enumerate(texts):
            low = text.lower()
            following = [t for t in texts[i + 1:] if t]
            if "заявка на обучение" in low and not meta["title"]:
                meta["title"] = text
            elif low.startswith("формат") and following:
                meta["format"] = following[0]
            elif "дата старта" in low and following:
                date = parse_date(cells[i + 1 + texts[i + 1:].index(following[0])])
                meta["start"] = date.strftime("%d.%m.%Y") if date else following[0]
    return meta


def read_file(path: Path, issues: list):
    """Yield (sheet_name, meta, flags, [(source_row, raw_dict)])."""
    wb = openpyxl.load_workbook(str(path), data_only=True)
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        header_row, colmap, texts = find_header(ws)
        if header_row is None:
            issues.append((CHECK, path.name, ws.title, "", "", "", "", "",
                           "Лист пропущен: не найдена шапка таблицы"))
            continue
        flags = {
            "full_name": "фио" in texts["surname"].replace(".", "") or "имя" in texts["surname"],
            "combined": "номер" in texts.get("diploma_series", ""),
        }
        optional = set()
        if flags["full_name"]:
            optional |= {"name", "patronymic"}
        if flags["combined"]:
            optional.add("diploma_number")
        missing = [TITLES[k] for k in FIELDS if k not in colmap and k in REQUIRED and k not in optional]
        if missing:
            issues.append((CHECK, path.name, ws.title, header_row, "", "", "", "",
                           "Нет столбцов: " + ", ".join(missing)))
        meta = read_meta(ws, header_row)
        rows = []
        for r in range(header_row + 1, ws.max_row + 1):
            raw = {k: ws.cell(row=r, column=c).value for k, c in colmap.items()}
            is_sample = clean(raw.get("num")).lower().startswith("образец")
            for k in FIELDS:
                if is_hint(raw.get(k)):
                    raw[k] = None
            if is_sample and not clean(raw.get("surname")):
                continue
            filled = [clean(raw.get(k)) for k in FIELDS if clean(raw.get(k))]
            if not filled:
                continue
            if sum(1 for k in KEY_FIELDS if clean(raw.get(k))) < 2:
                issues.append((CHECK, path.name, clean(ws.title), r, "", "", " | ".join(filled), "",
                               "Строка пропущена: не похожа на данные сотрудника"))
                continue
            rows.append((r, raw))
        yield clean(ws.title), meta, flags, rows


# ---------- processing ----------

def prepare(raw: dict, flags: dict):
    """Fix mistakes that span several columns.

    Returns (raw, notes, origins). origins maps a field to the user-facing "before"
    text when the value was moved from another cell (so an empty target cell does
    not show up as «Было: (пусто)» after a split).
    """
    raw, notes, origins = dict(raw), {}, {}
    get = lambda k: clean(raw.get(k))  # noqa: E731

    if "@" in get("snils") and len(re.sub(r"\D", "", get("email"))) >= 9:
        raw["snils"], raw["email"] = raw.get("email"), raw.get("snils")
        notes["snils"] = notes["email"] = "СНИЛС и почта были перепутаны местами"

    parts = get("surname").split(" ")
    if 2 <= len(parts) <= 3 and not get("name") and not get("patronymic"):
        combined = get("surname")
        raw["surname"], raw["name"] = parts[0], parts[1]
        raw["patronymic"] = parts[2] if len(parts) == 3 else ""
        note = "ФИО было записано в одну ячейку — разделено"
        # Only annotate fields that actually received a value from the combined cell.
        notes["surname"] = notes["name"] = note
        origins["name"] = combined
        if len(parts) == 3:
            notes["patronymic"] = note
            origins["patronymic"] = combined

    name, patronymic = to_cyrillic_words(get("name")), to_cyrillic_words(get("patronymic"))
    if looks_like_patronymic(name) and patronymic and not looks_like_patronymic(patronymic):
        raw["name"], raw["patronymic"] = raw.get("patronymic"), raw.get("name")
        notes["name"] = notes["patronymic"] = "Имя и отчество были переставлены"

    if norm_key(get("diploma_surname")) in SAME_AS_SURNAME and get("surname"):
        notes["diploma_surname"] = "Вместо фамилии было «%s» — подставлена фамилия" % get("diploma_surname")
        raw["diploma_surname"] = raw.get("surname")

    series = get("diploma_series").lstrip("№").strip()
    if not get("diploma_number") and (flags.get("combined") or re.search(r"[\s№]", series)):
        m = re.match(r"^(?:(\S+?)(?:\s+|\s*№\s*))?(\d[\dОоOo ]{4,})$", series)
        if m:
            raw["diploma_series"], raw["diploma_number"] = m.group(1) or "", m.group(2)
            notes["diploma_series"] = notes["diploma_number"] = "Серия и номер диплома были в одной ячейке"
    return raw, notes, origins


def region_from_email(email: str):
    """Return the canonical region name if email uses a <code >.kadastr.ru subdomain."""
    if "@" not in email:
        return None
    domain = email.rsplit("@", 1)[1].lower()
    m = REGIONAL_DOMAIN_RE.match(domain)
    if m and m.group(2) == "kadastr.ru":
        return REGION_BY_CODE.get(m.group(1))
    return None


def set_mark(marks: dict, key: str, level: str):
    if MARK_PRIORITY[level] > MARK_PRIORITY.get(marks.get(key), -1):
        marks[key] = level


def process_row(raw: dict, src: tuple, flags: dict, issues: list):
    values, marks = {}, {}
    original = raw
    raw, notes, origins = prepare(raw, flags)
    row_issues = []
    for key in FIELDS:
        value, problem, note = FIXERS[key](raw.get(key), values, raw.get(key))
        if not value and key in REQUIRED:
            problem = "Не заполнено"
        values[key] = value
        # Prefer the cell the value was taken from (e.g. combined FIO) over an empty target.
        before = origins[key] if key in origins else raw_text(original.get(key))
        if problem and not isinstance(problem, Suspicion):
            marks[key] = CHECK
            row_issues.append((CHECK, key, before, value, problem))
            continue
        if value != before:
            set_mark(marks, key, FIX)
            row_issues.append((FIX, key, before, value,
                               notes.get(key) or note or "Приведено к стандартному виду"))
        if problem:
            set_mark(marks, key, WARN)
            row_issues.append((WARN, key, before, value, problem))

    # Cross-check or fill branch region using the regional email subdomain (e.g. 44.kadastr.ru).
    email_region = region_from_email(values.get("email", ""))
    if email_region:
        branch_before = origins["branch"] if "branch" in origins else raw_text(original.get("branch"))
        branch_val = values.get("branch", "")
        if not branch_val:
            values["branch"] = BRANCH_PREFIX + email_region
            marks["branch"] = FIX
            row_issues = [item for item in row_issues if item[1] != "branch"]
            row_issues.append((FIX, "branch", branch_before, values["branch"],
                               "Филиал определён по домену почты"))
        elif marks.get("branch") == CHECK:
            values["branch"] = BRANCH_PREFIX + email_region
            marks["branch"] = FIX
            row_issues = [item for item in row_issues if item[1] != "branch"]
            row_issues.append((FIX, "branch", branch_before, values["branch"],
                               "Регион филиала определён по домену почты"))
        elif branch_val.startswith(BRANCH_PREFIX):
            branch_region = branch_val[len(BRANCH_PREFIX):]
            if branch_region != email_region:
                set_mark(marks, "branch", WARN)
                row_issues.append((WARN, "branch", branch_before, branch_val,
                                   f"Регион филиала не совпадает с кодом в почте ({email_region})"))

    fio = " ".join(values[k] for k in ("surname", "name", "patronymic") if values[k])
    for level, key, before, value, message in row_issues:
        issues.append((level, src[0], src[1], src[2], fio, TITLES[key], before, value, message))
    return {"values": values, "marks": marks, "src": src, "fio": fio}


def program_key(title: str) -> str:
    m = re.search(r"[«\"“„](.+)$", clean(title))
    return norm_key(m.group(1) if m else title)


def find_group(groups, title_key, sheet_key):
    if title_key:
        for g in groups:
            if g["title_key"] and difflib.SequenceMatcher(None, title_key, g["title_key"]).ratio() >= 0.95:
                return g
    for g in groups:
        if sheet_key in g["sheet_keys"] and not (title_key and g["title_key"]):
            return g
    return None


def same_text(a, b) -> bool:
    return re.sub(r"\s", "", norm_key(a)) == re.sub(r"\s", "", norm_key(b))


def merge(paths, issues=None):
    """Return (groups, issues). groups: list of {name, meta, rows, ...}."""
    issues = [] if issues is None else issues
    groups = []
    for path in paths:
        path = Path(path)
        for sheet, meta, flags, rows in read_file(path, issues):
            title_key, sheet_key = program_key(meta["title"]) if meta["title"] else "", norm_key(sheet)
            group = find_group(groups, title_key, sheet_key)
            if group is None:
                group = {"title_key": title_key, "sheet_keys": set(), "names": Counter(),
                         "titles": Counter(), "meta": {"format": "", "start": ""}, "rows": []}
                groups.append(group)
            group["sheet_keys"].add(sheet_key)
            group["names"][sheet] += 1
            if meta["title"]:
                group["titles"][meta["title"]] += 1
                group["title_key"] = group["title_key"] or title_key
            for field, label in (("format", "Формат"), ("start", "Дата старта")):
                known = group["meta"][field]
                if meta[field] and known and not same_text(meta[field], known):
                    issues.append((WARN, path.name, sheet, "", "", label, meta[field], known,
                                   "Параметры программы расходятся с другим файлом"))
                group["meta"][field] = known or meta[field]
            for r, raw in rows:
                group["rows"].append(process_row(raw, (path.name, sheet, r), flags, issues))
    for group in groups:
        group["name"] = group["names"].most_common(1)[0][0]
        group["meta"]["title"] = group["titles"].most_common(1)[0][0] if group["titles"] else ""
    check_people(groups, issues)
    return groups, issues


def name_key(values):
    return "|".join(values[k].lower() for k in ("surname", "name", "patronymic"))


def fio_key(values):
    return name_key(values) + "|" + values["birth_date"]


def person_key(values):
    digits = re.sub(r"\D", "", values["snils"])
    return digits if len(digits) == 11 else fio_key(values)


def same_person(a, b) -> bool:
    va, vb = a["values"], b["values"]
    return name_key(va) == name_key(vb) and (va["snils"] == vb["snils"] or va["birth_date"] == vb["birth_date"])


def check_people(groups, issues):
    """Remove duplicates inside a program and flag conflicts between all rows."""
    for group in groups:
        seen, kept = {}, []
        for row in group["rows"]:
            key = person_key(row["values"])
            first = seen.get(key)
            if first is not None and same_person(first, row):
                issues.append((WARN, *row["src"], row["fio"], "", "", "",
                               "Дубликат: сотрудник уже есть в программе (%s, лист %s, строка %s) — "
                               "строка не включена" % first["src"]))
                continue
            seen.setdefault(key, row)
            kept.append(row)
        group["rows"] = kept

    rows = [row for group in groups for row in group["rows"]]
    person = cluster_people(rows)

    def flag(row, field, message):
        set_mark(row["marks"], field, WARN)
        value = row["values"][field]
        issues.append((WARN, *row["src"], row["fio"], TITLES[field], value, value, message))

    for field, label in (("snils", "СНИЛС"), ("email", "почта")):
        by_person, by_value = {}, {}
        for i, row in enumerate(rows):
            value = row["values"][field]
            if value:
                by_person.setdefault(person[i], set()).add(value)
                by_value.setdefault(value, {})[person[i]] = row["fio"]
        for i, row in enumerate(rows):
            value = row["values"][field]
            if not value:
                continue
            if len(by_person[person[i]]) > 1:
                flag(row, field, "У сотрудника в разных строках разные значения (%s): %s"
                     % (label, "; ".join(sorted(by_person[person[i]]))))
            if len(by_value[value]) > 1:
                flag(row, field, "Такое же значение (%s) у другого сотрудника: %s"
                     % (label, "; ".join(sorted(set(by_value[value].values()) - {row["fio"]}) or ["однофамилец"])))


def cluster_people(rows):
    """Group rows of the same employee: same surname and at least two of SNILS, e-mail, full name, birth date.

    The surname condition keeps apart rows copied from a colleague with only the name changed.
    """
    parent = list(range(len(rows)))
    surnames = [re.sub(r"[^а-яё]", "", row["values"]["surname"].lower()) for row in rows]

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def features(v):
        digits = re.sub(r"\D", "", v["snils"])
        return {("snils", digits) if len(digits) == 11 else None, ("email", v["email"]) if v["email"] else None,
                ("name", name_key(v)) if v["surname"] and v["name"] else None,
                ("birth", v["birth_date"]) if v["birth_date"] else None} - {None}

    index = {}
    for i, row in enumerate(rows):
        for feature in features(row["values"]):
            index.setdefault(feature, []).append(i)
    for i, row in enumerate(rows):
        mine = features(row["values"])
        candidates = Counter(j for f in mine for j in index[f] if j != i)
        for j, shared in candidates.items():
            if shared >= 2 and surnames[i] == surnames[j]:
                parent[find(i)] = find(j)
    return [find(i) for i in range(len(rows))]


# ---------- writing ----------

def cell_note(entries, src) -> str:
    lines = []
    for level, before, message in entries:
        before = "«%s»" % before if before != "" else "(пусто)"
        if level == CHECK:
            lines.append("ПРОВЕРИТЬ (не удалось привести к формату): %s\nБыло: %s" % (message, before))
        elif level == WARN:
            lines.append("Внимание: " + message)
        else:
            lines.append("Исправлено: %s\nБыло: %s" % (message, before))
    lines.append("Источник: %s, лист «%s», строка %s" % src)
    return "\n".join(lines)


def issue_sort_key(issue):
    return issue[1], issue[2], issue[3] if isinstance(issue[3], int) else 0


def write_log(log_path: Path, files, groups, issues):
    """Plain-text merge log: ERROR = cannot be formatted, WARNING = suspicious, INFO = auto-fixed."""
    logger = logging.getLogger("scrambler")
    logger.setLevel(logging.INFO)
    logger.propagate = False
    handler = logging.FileHandler(str(log_path), mode="w", encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)-5s %(message)s", "%Y-%m-%d %H:%M:%S"))
    logger.addHandler(handler)
    try:
        rows_per_file = Counter(row["src"][0] for group in groups for row in group["rows"])
        per_file = {}
        for issue in issues:
            per_file.setdefault(issue[1], Counter())[issue[0]] += 1
        logger.info("Слияние заявок: файлов %d", len(files))
        for path in files:
            stats = per_file.get(path.name, Counter())
            logger.info("  %s: сотрудников %d, исправлено %d, внимание %d, проверить %d",
                        path.name, rows_per_file[path.name], stats[FIX], stats[WARN], stats[CHECK])
        for group in groups:
            logger.info("Программа «%s»: %d чел.", group["name"], len(group["rows"]))
        for issue in sorted(issues, key=issue_sort_key):
            level, file, sheet, row_no, fio, field, before, after, message = issue
            place = " | ".join(str(x) for x in (file, sheet, "стр. %s" % row_no if row_no else "", fio) if x)
            if level == FIX:
                text = "[%s] %s: «%s» -> «%s» — %s" % (place, field, before, after, message)
            elif field:
                text = "[%s] %s: «%s» — %s" % (place, field, after or before, message)
            else:
                text = "[%s] %s%s" % (place, message, (": " + before) if before else "")
            logger.log(LOG_LEVEL[level], text)
        totals = Counter(i[0] for i in issues)
        logger.info("Итого: исправлено %d, внимание %d, не удалось привести к формату %d",
                    totals[FIX], totals[WARN], totals[CHECK])
    finally:
        logger.removeHandler(handler)
        handler.close()

def write_result(groups, issues, out_path: Path):
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    font = Font(name="Times New Roman", size=12)
    bold = Font(name="Times New Roman", size=12, bold=True)
    italic = Font(name="Times New Roman", size=12, italic=True)
    wrap = Alignment(horizontal="left", vertical="center", wrap_text=True)
    used_names = set()
    notes = {}
    for level, file, sheet, row_no, _, field, before, after, message in issues:
        notes.setdefault((file, sheet, row_no, field), []).append((level, before, message))

    for group in groups:
        name = (re.sub(r"[\[\]:*?/\\]", "_", group["name"]) or "Лист")[:31]
        base, n = name, 2
        while name.lower() in used_names:
            name = "%s (%d)" % (base[:26], n)
            n += 1
        used_names.add(name.lower())
        ws = default_sheet if default_sheet is not None else wb.create_sheet()
        ws.title, default_sheet = name, None
        meta = group["meta"]

        ws["L2"] = "Приложение"
        ws["L2"].font = italic
        ws.merge_cells("L2:M2")
        ws["B4"] = meta["title"]
        ws["B4"].font = Font(name="Times New Roman", size=14, bold=True)
        ws["B4"].alignment = Alignment(horizontal="center")
        ws.merge_cells("B4:M4")
        for r, label, value in ((5, "Формат:", meta["format"]),
                                (6, "Ориентировочная дата старта:", meta["start"])):
            ws.cell(row=r, column=2, value=label).font = italic
            ws.cell(row=r, column=2).alignment = Alignment(horizontal="right")
            ws.cell(row=r, column=3, value=value).font = font
            for c in (2, 3):
                ws.cell(row=r, column=c).border = border

        for c, (key, title, width) in enumerate(COLUMNS, start=1):
            ws.column_dimensions[get_column_letter(c)].width = width
            for r, value, f in ((8, title, bold), (9, HINTS.get(key), font)):
                cell = ws.cell(row=r, column=c, value=value)
                cell.font, cell.alignment, cell.border = f, wrap, border
        ws.row_dimensions[8].height = 26.85
        ws.row_dimensions[9].height = 64.9

        for i, row in enumerate(group["rows"], start=1):
            r = 9 + i
            ws.row_dimensions[r].height = 39.55
            for c, (key, _, _) in enumerate(COLUMNS, start=1):
                cell = ws.cell(row=r, column=c, value=str(i) if key == "num" else row["values"][key])
                cell.font, cell.alignment, cell.border = font, wrap, border
                cell.number_format = "@"
                level = row["marks"].get(key)
                if key == "num" and CHECK in row["marks"].values():
                    level = CHECK
                    cell.comment = Comment("В строке есть значения, которые не удалось привести к формату.\n"
                                           "Источник: %s, лист «%s», строка %s" % row["src"], "Table scrambler")
                if level in FILL:
                    cell.fill = FILL[level]
                    cell.font = Font(name="Times New Roman", size=12, color=FONT_COLOR[level])
                if key in row["marks"]:
                    cell.comment = Comment(cell_note(notes.get(row["src"] + (TITLES[key],), []), row["src"]),
                                           "Table scrambler")
        ws.freeze_panes = "A10"

    ws = default_sheet if default_sheet is not None else wb.create_sheet()
    ws.title = "Замечания"
    ws.append(["Легенда:", "красный — значение не удалось привести к формату; жёлтый — отформатировано "
                           "автоматически; без заливки, но с примечанием — формат верный, но значение "
                           "вызывает сомнение. Подробности — в примечании к ячейке"])
    ws["A1"].font = bold
    ws.append([])
    head = ["Уровень", "Файл", "Лист", "Строка", "Сотрудник", "Поле", "Было", "Стало", "Комментарий"]
    ws.append(head)
    for c in range(1, len(head) + 1):
        ws.cell(row=3, column=c).font = bold
        ws.cell(row=3, column=c).border = border
    order = {CHECK: 0, WARN: 1, FIX: 2}
    for issue in sorted(issues, key=lambda x: (order[x[0]],) + issue_sort_key(x)):
        ws.append(list(issue))
        if issue[0] in FILL:
            ws.cell(row=ws.max_row, column=1).fill = FILL[issue[0]]
        ws.cell(row=ws.max_row, column=1).font = Font(color=FONT_COLOR[issue[0]])
    for letter, width in zip("ABCDEFGHI", (12, 34, 24, 8, 32, 22, 34, 34, 60)):
        ws.column_dimensions[letter].width = width
    ws.auto_filter.ref = "A3:I%d" % ws.max_row
    ws.freeze_panes = "A4"
    wb.save(str(out_path))


# ---------- CLI ----------

def collect_inputs(items, out_path: Path):
    files = []
    for item in items:
        p = Path(item)
        found = sorted(f for f in p.iterdir() if f.suffix.lower() == ".xlsx") if p.is_dir() else [p]
        files += [f for f in found if not f.name.startswith("~$") and f.resolve() != out_path.resolve()]
    return files


def main(argv=None):
    parser = argparse.ArgumentParser(description="Объединение заявок на обучение (xlsx) в одну таблицу")
    parser.add_argument("inputs", nargs="+", help="файлы .xlsx или папки с ними")
    parser.add_argument("-o", "--output", help="итоговый файл .xlsx")
    parser.add_argument("--log", help="файл лога (по умолчанию — рядом с итоговым, расширение .log)")
    args = parser.parse_args(argv)

    out = Path(args.output or "Консолидированная заявка %s.xlsx" % dt.datetime.now().strftime("%Y-%m-%d %H-%M"))
    log_path = Path(args.log) if args.log else out.with_suffix(".log")
    files = collect_inputs(args.inputs, out)
    if not files:
        parser.error("не найдено ни одного .xlsx файла")

    groups, issues = merge(files)
    write_result(groups, issues, out)
    write_log(log_path, files, groups, issues)

    print("Обработано файлов: %d" % len(files))
    for group in groups:
        print("  %-28s %3d чел." % (group["name"], len(group["rows"])))
    totals = Counter(i[0] for i in issues)
    print("Исправлено автоматически:          %d" % totals[FIX])
    print("Внимание (формат верный, сомнение): %d" % totals[WARN])
    print("Не удалось привести к формату:     %d" % totals[CHECK])
    print("Результат: %s" % out)
    print("Лог:       %s" % log_path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
