"""Form profile for the consolidated training request (\"Консолидированная заявка\").

Describes the columns of one sheet. The processing engine in scrambler.py reads
these constants and does not depend on the concrete column set.
"""

# (field key, header title, column width)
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

# Hint shown under the header for each field (the "num" entry marks sample rows).
HINTS = {
    "num": "Образец",
    "qualification": "если дипломов несколько, просьба указать один, например последний или профильный",
    "gender": "в формате Муж/Жен",
    "snils": "в формате \nххх-ххх-ххх хх",
    "email": "по электронной почте обучающая платформа идентифицирует работника, "
             "просьба указывать одну и не менять, если ранее уже обучались.",
}

# Fields that must be filled in every row.
REQUIRED = {"qualification", "diploma_surname", "diploma_number", "surname", "name",
            "branch", "birth_date", "gender", "snils", "email"}

# Fields used to decide that a row describes a real employee.
KEY_FIELDS = ("surname", "name", "snils", "email", "birth_date")

# Header keyword -> field key. Order matters: "фамилия в дипл" must match before "фамилия".
HEADER_RULES = [
    ("квалифик", "qualification"), ("фамилия в дипл", "diploma_surname"),
    ("серия", "diploma_series"), ("номер", "diploma_number"), ("ф.и.о", "surname"),
    ("фио", "surname"), ("фамилия", "surname"), ("отчество", "patronymic"), ("имя", "name"),
    ("филиал", "branch"), ("управлен", "branch"), ("рожд", "birth_date"), ("снилс", "snils"),
    ("почт", "email"), ("mail", "email"), ("электрон", "email"),
]
