"""Compare program output for the test workbook with the reference (first sheet)."""
import sys
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import scrambler  # noqa: E402

SRC = Path("SOURCE")
groups, issues = scrambler.merge([SRC / "Консолидированная заявка на обучение тестовая.xlsx"])
out = Path("test_data/result_reference_check.xlsx")
out.parent.mkdir(exist_ok=True)
scrambler.write_result(groups, issues, out)

ref = openpyxl.load_workbook(SRC / "Консолидированная заявка на обучение корректная.xlsx").worksheets[0]
got = groups[0]["rows"]
fields = scrambler.FIELDS
stats = {"match": 0, "flagged": 0, "missed": 0}
for i, row in enumerate(got):
    for c, key in enumerate(fields, start=2):
        expected = scrambler.clean(ref.cell(row=10 + i, column=c).value)
        actual = row["values"][key]
        if expected == actual:
            stats["match"] += 1
            continue
        noted = any(i[0] in (scrambler.CHECK, scrambler.WARN) and i[1:4] == row["src"]
                    and i[5] == scrambler.TITLES[key] for i in issues)
        status = "flagged" if noted else "missed"
        stats[status] += 1
        print("%-8s row %d %-16s got=%r expected=%r" % (status, 10 + i, key, actual, expected))
print(stats)
