"""Generate branch request workbooks full of human mistakes + expected.json with the truth.

Usage: python tools/generate_test_data.py OUT_DIR [--seed N] [--max]
"""
import argparse
import datetime as dt
import json
import random
import shutil
import sys
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from scrambler import BRANCH_PREFIX, COLUMNS, FIELDS, HINTS  # noqa: E402

PROGRAMS = [
    ("УПРАВЛЕНИЕ ПЕРСОНАЛОМ", 'Заявка на обучение по программе повышения квалификации "Управление человеческими ресурсами организации"', "Видео лекции ", "26.10.2026"),
    ("РИСКИ УГЛУБЛЕННЫЙ", 'Заявка на обучение по программе повышения квалификации "Внутренний контроль и управление рисками. Углубленный уровень"', "Видео лекции + Вебинары", "15.10.2026"),
    ("РИСКИ БАЗОВЫЙ", 'Заявка на обучение по программе повышения квалификации "Внутренний контроль и управление рисками. Базовый уровень"', "Видео лекции ", "26.10.2026"),
    ("УПРАВЛЕНИЕ ЗАКУПКАМИ", 'Заявка на обучение по программе повышения квалификации "Управление закупками в\xa0соответствии с требованиями № 44-ФЗ и № 223-ФЗ"', "Видео лекции ", "26.10.2026"),
    ("Р7-Офис 3-4 поток", 'Заявка на обучение по программе повышения квалификации "Эффективная офисная работа с Р7-Офис: от основ к профессиональным приемам"  (объединенные 3 и 4 потоки)', "Видео лекции + Вебинары", "15.10.2026"),
]
REGIONS = ["Архангельской области", "Костромской области", "Новгородской области",
           "Тверской области", "Ярославской области"]
SURNAMES = ["Иванов", "Смирнов", "Кузнецов", "Соколов", "Попов", "Лебедев", "Козлов", "Новиков",
            "Морозов", "Волков", "Васильев", "Зайцев", "Павлов", "Семенов", "Голубев",
            "Виноградов", "Богданов", "Федоров", "Михайлов", "Тарасов", "Петров-Водкин"]
INDECLINABLE = ["Черных", "Шевчук", "Батичелли", "Ким"]
MALE = ["Александр", "Дмитрий", "Сергей", "Андрей", "Алексей", "Максим", "Иван", "Михаил", "Кирилл", "Артем"]
FEMALE = ["Анна", "Мария", "Елена", "Ольга", "Наталья", "Татьяна", "Ирина", "Светлана", "Юлия", "Анжела"]
PATRONYMICS = [("Иванович", "Ивановна"), ("Петрович", "Петровна"), ("Сергеевич", "Сергеевна"),
               ("Александрович", "Александровна"), ("Николаевич", "Николаевна"),
               ("Андреевич", "Андреевна"), ("Владимирович", "Владимировна"), ("Михайлович", "Михайловна")]
QUALIFICATIONS = ["Экономист", "Инженер", "Юриспруденция", "Землеустройство и кадастры",
                  "Геодезия и дистанционное зондирование", "Бухгалтерский учет, анализ и аудит",
                  "Менеджмент организации", "Прикладная информатика",
                  "Государственное и муниципальное управление"]
TRANSLIT = dict(zip("абвгдеёжзийклмнопрстуфхцчшщъыьэюя",
                    ["a", "b", "v", "g", "d", "e", "e", "zh", "z", "i", "y", "k", "l", "m", "n", "o", "p",
                     "r", "s", "t", "u", "f", "h", "ts", "ch", "sh", "sch", "", "y", "", "e", "yu", "ya"]))
MONTHS = ["января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа",
          "сентября", "октября", "ноября", "декабря"]
EN_TO_RU_LAYOUT = str.maketrans("qwertyuiop[]asdfghjkl;'zxcvbnm,.@", "йцукенгшщзхъфывапролджэячсмитьбю\"")

rnd = random.Random(2026)


def translit(text):
    return "".join(TRANSLIT.get(ch, ch) for ch in text.lower() if ch.isalpha())


def make_snils():
    digits = [rnd.randint(1, 9)] + [rnd.randint(0, 9) for _ in range(8)]
    total = sum(d * (9 - i) for i, d in enumerate(digits)) % 101
    s = "".join(map(str, digits)) + "%02d" % (0 if total == 100 else total)
    return "%s-%s-%s %s" % (s[:3], s[3:6], s[6:9], s[9:])


def person(region):
    male = rnd.random() < 0.5
    base = rnd.choice(SURNAMES + INDECLINABLE)
    surname = base if base in INDECLINABLE or male else "-".join(p + "а" for p in base.split("-"))
    name = rnd.choice(MALE if male else FEMALE)
    patronymic = rnd.choice(PATRONYMICS)[0 if male else 1]
    birth = dt.date(1965, 1, 1) + dt.timedelta(days=rnd.randint(0, 14000))
    diploma_surname = surname
    if not male and rnd.random() < 0.3:
        diploma_surname = rnd.choice(SURNAMES) + "а"
    return {
        "qualification": rnd.choice(QUALIFICATIONS),
        "diploma_surname": diploma_surname,
        "diploma_series": rnd.choice(["ВСГ", "ВСБ", "ДВС", "107724", "-", ""]),
        "diploma_number": str(rnd.randint(1000000, 9999999)),
        "surname": surname, "name": name, "patronymic": patronymic,
        "branch": BRANCH_PREFIX + region,
        "birth_date": birth.strftime("%d.%m.%Y"),
        "gender": "Муж" if male else "Жен",
        "snils": make_snils(),
        "email": "%s%s%s@kadastr.ru" % (translit(surname), translit(name)[0], translit(patronymic)[0]),
    }


# ---------- mistakes ----------

def homoglyph(text):
    for cyr, lat in (("о", "o"), ("а", "a"), ("е", "e"), ("с", "c"), ("р", "p")):
        if cyr in text:
            return text.replace(cyr, lat, 1)
    return text


def region_of(t):
    return t["branch"][len(BRANCH_PREFIX):]


def branch_typo(t):
    region = region_of(t)
    i = rnd.randint(2, len(region.split(" ")[0]) - 3)
    return BRANCH_PREFIX + region[:i] + region[i + 1] + region[i] + region[i + 2:]


def d(t):
    return dt.datetime.strptime(t["birth_date"], "%d.%m.%Y")


def us_date(t):
    x = d(t)
    return "%02d/%02d/%d" % (x.month, x.day, x.year) if x.day > 12 else x.strftime("%d/%m/%Y")


def digits(t):
    return t["snils"].replace("-", "").replace(" ", "")


# Each mistake: (kind, fields, fixable, function(cells, truth, ctx) -> None)
def one(field, func):
    def apply(c, t, ctx):
        c[field] = func(t)
    return apply


FIXABLE = [
    ("branch_ppp", ["branch"], one("branch", lambda t: t["branch"].replace("ППК", "ППП"))),
    ("branch_quotes", ["branch"], one("branch", lambda t: t["branch"].replace("«", '"').replace("»", '"').replace("Филиал", "филиал"))),
    ("branch_no_quotes", ["branch"], one("branch", lambda t: t["branch"].replace("«", "").replace("»", ""))),
    ("branch_typo", ["branch"], one("branch", branch_typo)),
    ("branch_nominative", ["branch"], one("branch", lambda t: "Филиал Роскадастр, " + region_of(t).replace("ой области", "ая обл."))),
    ("branch_abbr", ["branch"], one("branch", lambda t: "ф-л ППК Роскадастр по " + region_of(t).replace("области", "обл"))),
    ("branch_caps", ["branch"], one("branch", lambda t: t["branch"].upper())),
    ("branch_latin", ["branch"], one("branch", lambda t: BRANCH_PREFIX + homoglyph(region_of(t)))),
    ("branch_no_oblast", ["branch"], one("branch", lambda t: t["branch"].replace(" области", ""))),
    ("gender_word", ["gender"], one("gender", lambda t: rnd.choice(
        {"Муж": ["мужской", "м", "МУЖ", "муж.", "Мужчина", "M"],
         "Жен": ["Женский", "жен", "Ж.", "женщина", "F", "ЖЕН"]}[t["gender"]]))),
    ("gender_empty", ["gender"], one("gender", lambda t: None)),
    ("snils_digits", ["snils"], one("snils", digits)),
    ("snils_number", ["snils"], one("snils", lambda t: int(digits(t)))),
    ("snils_spaces", ["snils"], one("snils", lambda t: t["snils"].replace("-", " "))),
    ("snils_dashes", ["snils"], one("snils", lambda t: t["snils"].replace(" ", "-"))),
    ("snils_prefix", ["snils"], one("snils", lambda t: "СНИЛС " + t["snils"])),
    ("snils_apostrophe", ["snils"], one("snils", lambda t: "'" + digits(t))),
    ("snils_letter_o", ["snils"], one("snils", lambda t: t["snils"].replace("0", "О") if "0" in t["snils"] else digits(t))),
    ("email_caps", ["email"], one("email", lambda t: t["email"].upper())),
    ("email_spaces", ["email"], one("email", lambda t: "  " + t["email"] + "   ")),
    ("email_comma", ["email"], one("email", lambda t: t["email"].replace(".ru", ",ru"))),
    ("email_mailto", ["email"], one("email", lambda t: "mailto:" + t["email"])),
    ("email_ru_layout", ["email"], one("email", lambda t: t["email"].translate(EN_TO_RU_LAYOUT))),
    ("email_homoglyph", ["email"], one("email", lambda t: t["email"].replace("kadastr", "kаdastr"))),
    ("email_domain_typo", ["email"], one("email", lambda t: t["email"].replace("kadastr.ru", rnd.choice(["kadastr.ry", "kadsatr.ru", "kadastr.rru", "kadastrr.ru"])))),
    ("email_no_at", ["email"], one("email", lambda t: t["email"].replace("@", ""))),
    ("email_signature", ["email"], one("email", lambda t: "%s <%s>" % (t["surname"], t["email"]))),
    ("email_comment", ["email"], one("email", lambda t: t["email"] + " (рабочая)")),
    ("email_label", ["email"], one("email", lambda t: "E-mail: " + t["email"])),
    ("email_double_dot", ["email"], one("email", lambda t: t["email"].replace(".ru", "..ru"))),
    ("email_trailing_dot", ["email"], one("email", lambda t: t["email"] + ".")),
    ("email_spaced_at", ["email"], one("email", lambda t: t["email"].replace("@", " @ "))),
    ("date_cell", ["birth_date"], one("birth_date", d)),
    ("date_short", ["birth_date"], one("birth_date", lambda t: "%d.%d.%d" % (d(t).day, d(t).month, d(t).year))),
    ("date_iso", ["birth_date"], one("birth_date", lambda t: d(t).strftime("%Y-%m-%d"))),
    ("date_slash", ["birth_date"], one("birth_date", lambda t: d(t).strftime("%d/%m/%Y"))),
    ("date_words", ["birth_date"], one("birth_date", lambda t: "%d %s %d г." % (d(t).day, MONTHS[d(t).month - 1], d(t).year))),
    ("date_with_time", ["birth_date"], one("birth_date", lambda t: t["birth_date"] + " 0:00:00")),
    ("date_commas", ["birth_date"], one("birth_date", lambda t: t["birth_date"].replace(".", ","))),
    ("date_spaces", ["birth_date"], one("birth_date", lambda t: t["birth_date"].replace(".", " "))),
    ("date_two_digit_year", ["birth_date"], one("birth_date", lambda t: d(t).strftime("%d.%m.%y"))),
    ("date_letter_o", ["birth_date"], one("birth_date", lambda t: t["birth_date"].replace("0", "О"))),
    ("date_us", ["birth_date"], one("birth_date", us_date)),
    ("date_year_suffix", ["birth_date"], one("birth_date", lambda t: t["birth_date"] + "г.")),
    ("surname_lower", ["surname"], one("surname", lambda t: t["surname"].lower())),
    ("surname_caps", ["surname"], one("surname", lambda t: t["surname"].upper())),
    ("surname_capslock", ["surname"], one("surname", lambda t: t["surname"].swapcase())),
    ("surname_latin", ["surname"], one("surname", lambda t: homoglyph(t["surname"]))),
    ("surname_dot", ["surname"], one("surname", lambda t: t["surname"] + ".")),
    ("name_spaces", ["name"], one("name", lambda t: " " + t["name"].lower() + "  ")),
    ("name_caps", ["name"], one("name", lambda t: t["name"].upper())),
    ("name_latin", ["name"], one("name", lambda t: homoglyph(t["name"]))),
    ("patronymic_latin", ["patronymic"], one("patronymic", lambda t: homoglyph(t["patronymic"]))),
    ("patronymic_lower", ["patronymic"], one("patronymic", lambda t: t["patronymic"].lower())),
    ("qualification_lower", ["qualification"], one("qualification", lambda t: t["qualification"].lower().replace(" ", "  "))),
    ("qualification_caps", ["qualification"], one("qualification", lambda t: t["qualification"].upper() + " ")),
    ("series_dash", ["diploma_series"], one("diploma_series", lambda t: "—" if t["diploma_series"] == "-" else t["diploma_series"].lower())),
    ("number_sign", ["diploma_number"], one("diploma_number", lambda t: "№ " + t["diploma_number"])),
    ("number_spaced", ["diploma_number"], one("diploma_number", lambda t: t["diploma_number"][:3] + " " + t["diploma_number"][3:])),
    ("number_letter_o", ["diploma_number"], one("diploma_number", lambda t: t["diploma_number"].replace("0", "О"))),
    ("number_int", ["diploma_number"], one("diploma_number", lambda t: int(t["diploma_number"]))),
]


def fio_one_cell(c, t, ctx):
    c["surname"] = " ".join(t[k] for k in ("surname", "name", "patronymic"))
    c["name"] = c["patronymic"] = None


def name_swap(c, t, ctx):
    c["name"], c["patronymic"] = t["patronymic"], t["name"]


def diploma_same(c, t, ctx):
    c["diploma_surname"] = rnd.choice(["та же", "тоже", "аналогично", "-"])


def series_number_cell(c, t, ctx):
    c["diploma_series"] = "%s %s%s" % (t["diploma_series"], rnd.choice(["", "№"]), t["diploma_number"])
    c["diploma_number"] = None


def snils_email_swap(c, t, ctx):
    c["snils"], c["email"] = t["email"], t["snils"]


FIXABLE += [
    ("fio_one_cell", ["surname", "name", "patronymic"], fio_one_cell),
    ("name_swap", ["name", "patronymic"], name_swap),
    ("diploma_same", ["diploma_surname"], diploma_same),
    ("series_number_cell", ["diploma_series", "diploma_number"], series_number_cell),
    ("snils_email_swap", ["snils", "email"], snils_email_swap),
]
CONDITIONS = {
    "diploma_same": lambda t, o: t["diploma_surname"] == t["surname"],
    "series_number_cell": lambda t, o: t["diploma_series"] not in ("", "-") and not o.get("combined"),
    "fio_one_cell": lambda t, o: not o.get("fio_column"),
}


def copy_from_colleague(field):
    def apply(c, t, ctx):
        c[field] = ctx["donor"][field]
    return apply


UNFIXABLE = [
    ("snils_checksum", ["snils"], one("snils", lambda t: t["snils"][:-2] + "%02d" % ((int(t["snils"][-2:]) + 7) % 100))),
    ("snils_short", ["snils"], one("snils", lambda t: t["snils"][:-1])),
    ("snils_copy", ["snils"], copy_from_colleague("snils")),
    ("snils_missing", ["snils"], one("snils", lambda t: None)),
    ("email_no_domain", ["email"], one("email", lambda t: t["email"].split("@")[0])),
    ("email_two", ["email"], one("email", lambda t: t["email"] + "; " + t["email"].split("@")[0] + "@mail.ru")),
    ("email_copy", ["email"], copy_from_colleague("email")),
    ("email_missing", ["email"], one("email", lambda t: rnd.choice([None, "нет"]))),
    ("number_missing", ["diploma_number"], one("diploma_number", lambda t: None)),
    ("qualification_missing", ["qualification"], one("qualification", lambda t: rnd.choice([None, "-"]))),
    ("birth_missing", ["birth_date"], one("birth_date", lambda t: None)),
    ("gender_conflict", ["gender"], one("gender", lambda t: "Жен" if t["gender"] == "Муж" else "Муж")),
    ("date_impossible", ["birth_date"], one("birth_date", lambda t: "31.02." + t["birth_date"][-4:])),
    ("date_child", ["birth_date"], one("birth_date", lambda t: "01.01.2019")),
    ("date_year_only", ["birth_date"], one("birth_date", lambda t: t["birth_date"][-4:])),
    ("name_digit", ["surname"], one("surname", lambda t: t["surname"] + "1")),
    ("name_initial", ["name"], one("name", lambda t: t["name"][0] + ".")),
]
CONDITIONS.update({
    "snils_copy": lambda t, o: True,
    "email_copy": lambda t, o: True,
    "number_missing": lambda t, o: not o.get("combined"),
})


def dirty_row(truth, opts, ctx, max_mode):
    cells, errors, used = dict(truth), [], set()
    count = rnd.randint(4, 7) if max_mode else (rnd.randint(1, 3) if rnd.random() < 0.6 else 0)
    for _ in range(count * 3):
        if len(errors) >= count:
            break
        pool = UNFIXABLE if rnd.random() < (0.22 if max_mode else 0.2) else FIXABLE
        kind, fields, func = rnd.choice(pool)
        if used & set(fields) or not CONDITIONS.get(kind, lambda t, o: True)(truth, opts):
            continue
        if kind.endswith("_copy"):
            donors = [p for p in ctx["clean"] if p["surname"] != truth["surname"] and p["snils"] != truth["snils"]]
            if not donors:
                continue
            ctx["donor"] = rnd.choice(donors)
        func(cells, truth, ctx)
        used |= set(fields)
        errors.append({"kind": kind, "fields": fields, "fixable": pool is FIXABLE})
    return cells, errors


# ---------- writing ----------

HEADER_VARIANTS = {"num": "№ п/п", "snils": "Снилс", "email": "E-mail", "birth_date": "Дата рожд.",
                   "gender": "Пол (М/Ж)", "diploma_series": "Серия и номер диплома",
                   "fio": "Ф.И.О.", "position": "Должность", "note": "Примечание"}


def write_sheet(ws, program, people, opts, sheet_index):
    sheet, title, fmt, start = program
    top = 2 + opts.get("shift", 0)
    ws.cell(row=top, column=12, value="Приложение")
    if opts.get("title_typo") and sheet_index == 0:
        title = title.replace("ресурсами", "ресурсамии").replace("рисками", "рискаими")
    if not opts.get("no_title"):
        ws.cell(row=top + 2, column=2, value=title)
    ws.cell(row=top + 3, column=2, value="Формат:")
    ws.cell(row=top + 3, column=3, value=fmt.replace("Видео лекции", "Видеолекции") if opts.get("format_variant") else fmt)
    ws.cell(row=top + 4, column=2, value="Ориентировочная дата старта:")
    start_value = dt.datetime.strptime(start, "%d.%m.%Y") if opts.get("start_as_date") else start
    ws.cell(row=top + 4, column=3, value=start_value)

    header = top + 6
    order = opts.get("order", ["num"] + FIELDS)
    titles = {k: t.strip() for k, t, _ in COLUMNS}
    if opts.get("header_variants"):
        titles.update(HEADER_VARIANTS)
    titles.update({"fio": HEADER_VARIANTS["fio"], "position": HEADER_VARIANTS["position"], "note": HEADER_VARIANTS["note"]})
    for c, key in enumerate(order, start=1):
        ws.cell(row=header, column=c, value=titles[key])
        if not opts.get("no_sample"):
            ws.cell(row=header + 1, column=c, value=HINTS.get(key))
    r = header + 1 if opts.get("no_sample") or opts.get("data_in_sample") else header + 2
    positions = []
    for i, cells in enumerate(people, start=1):
        if opts.get("gaps") and i % 3 == 0:
            r += 1
        row = dict(cells)
        if opts.get("fio_column"):
            row["fio"] = " ".join(str(row[k]).strip() for k in ("surname", "name", "patronymic") if row[k])
        if opts.get("combined") and row.get("diploma_number") is not None:
            row["diploma_series"] = ("%s %s" % (row["diploma_series"] or "", row["diploma_number"])).strip()
        row["position"] = rnd.choice(["специалист", "ведущий инженер", "начальник отдела"])
        row["note"] = rnd.choice(["", "", "уточнить", "в декрете с 2027"])
        for c, key in enumerate(order, start=1):
            value = i if key == "num" else row.get(key)
            if key == "num" and opts.get("data_in_sample") and i == 1:
                value = "Образец"
            if key == "birth_date" and opts.get("excel_dates") and isinstance(value, str) and value == cells.get("_truth_date"):
                value = dt.datetime.strptime(value, "%d.%m.%Y")
            if key == "snils" and opts.get("snils_numbers") and value == cells.get("_truth_snils"):
                value = int(value.replace("-", "").replace(" ", ""))
            cell = ws.cell(row=r, column=c, value=value)
            if isinstance(value, dt.datetime):
                cell.number_format = "DD.MM.YYYY"
        positions.append(r)
        r += 1
    if opts.get("footer"):
        ws.cell(row=r + 1, column=1, value="Итого: %d чел." % len(people))
        ws.cell(row=r + 2, column=2, value="Исполнитель: Смирнова А.А., тел. 8 (8182) 12-34-56")
    return positions


FIELDS_NO_NAME = [f for f in FIELDS if f not in ("surname", "name", "patronymic")]
FILE_OPTIONS = [
    {"shift": 3, "no_sample": True, "footer": True, "junk_sheet": True},
    {"order": ["num", "surname", "name", "patronymic", "position", "qualification", "diploma_surname",
               "diploma_series", "branch", "gender", "birth_date", "email", "snils", "note"],
     "header_variants": True, "combined": True},
    {"order": ["num", "qualification", "diploma_surname", "diploma_series", "diploma_number", "fio",
               "branch", "birth_date", "gender", "snils", "email"],
     "fio_column": True, "gaps": True, "sheet_case": True, "shuffle_sheets": True},
    {"data_in_sample": True, "title_typo": True, "format_variant": True, "start_as_date": True,
     "excel_dates": True},
    {"no_title": True, "snils_numbers": True, "hidden_sheet": True},
]


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("out")
    parser.add_argument("--seed", type=int, default=2026)
    parser.add_argument("--max", action="store_true", help="maximum number of mistakes per row")
    args = parser.parse_args()
    rnd.seed(args.seed)

    out = Path(args.out)
    inputs = out / "input"
    if inputs.exists():
        shutil.rmtree(inputs)
    inputs.mkdir(parents=True)
    expected = []
    for region, opts in zip(REGIONS, FILE_OPTIONS):
        staff = [person(region) for _ in range(rnd.randint(10, 14))]
        file_name = "Заявка %s.xlsx" % region.replace("ой области", "ая область")
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        ctx = {"clean": [], "seen": {}}
        programs = PROGRAMS[:]
        if opts.get("shuffle_sheets"):
            rnd.shuffle(programs)
        for index, program in enumerate(programs):
            rows = []
            for truth in rnd.sample(staff, rnd.randint(4, 7) if args.max else rnd.randint(2, 6)):
                truth = dict(truth)
                previous = ctx["seen"].get(truth["snils"])
                if previous is not None and rnd.random() < 0.3:
                    truth["email"] = truth["email"].replace("@", "2@")
                    cells = dict(truth)
                    errors = [{"kind": "email_conflict", "fields": ["email"], "fixable": False}]
                else:
                    cells, errors = dirty_row(truth, opts, ctx, args.max)
                cells["_truth_date"], cells["_truth_snils"] = truth["birth_date"], truth["snils"]
                if all(e["fixable"] for e in errors):
                    ctx["clean"].append(truth)
                    ctx["seen"].setdefault(truth["snils"], truth)
                rows.append((cells, truth, errors))
            first = rows[0]
            if rnd.random() < (0.6 if args.max else 0.4) and all(e["fixable"] for e in first[2]):
                dup = dict(first[1], snils=digits(first[1]), surname=first[1]["surname"].upper(),
                           _truth_date=None, _truth_snils=None)
                rows.append((dup, first[1], [{"kind": "duplicate", "fields": [], "fixable": False}]))
            sheet_name = program[0].lower().capitalize() + " " if opts.get("sheet_case") else program[0]
            positions = write_sheet(wb.create_sheet(sheet_name), program, [r[0] for r in rows], opts, index)
            for (_, truth, errors), r in zip(rows, positions):
                expected.append({"file": file_name, "sheet": sheet_name.strip(), "row": r,
                                 "truth": truth, "errors": errors})
        if opts.get("junk_sheet"):
            wb.create_sheet("Лист1")["A1"] = "черновик, не обрабатывать"
        if opts.get("hidden_sheet"):
            hidden = wb.create_sheet("old")
            hidden["A1"] = "старая заявка"
            hidden.sheet_state = "hidden"
        wb.save(str(inputs / file_name))
    (out / "expected.json").write_text(json.dumps(expected, ensure_ascii=False, indent=1), "utf-8")
    mistakes = sum(len(e["errors"]) for e in expected)
    print("files: %d, rows: %d, mistakes in values: %d, structural defects: %d" % (
        len(FILE_OPTIONS), len(expected), mistakes, sum(len(o) for o in FILE_OPTIONS)))


if __name__ == "__main__":
    main()
