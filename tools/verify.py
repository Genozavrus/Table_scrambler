"""Run the merger on DIR/input and compare with DIR/expected.json.

Usage: python tools/verify.py DIR
"""
import json
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import scrambler  # noqa: E402

base = Path(sys.argv[1])
expected = json.loads((base / "expected.json").read_text("utf-8"))
groups, issues = scrambler.merge(sorted((base / "input").glob("*.xlsx")))

by_src = {row["src"]: row for group in groups for row in group["rows"]}
warned = {(i[1], i[2], i[3], i[5]) for i in issues if i[0] == scrambler.WARN}
# Valid format, doubtful content: must get a WARN note and must not be red.
SUSPICION_KINDS = {"snils_checksum", "snils_copy", "email_copy", "email_conflict", "gender_conflict", "date_child"}
stats, failures = Counter(), []
for exp in expected:
    src = (exp["file"], exp["sheet"], exp["row"])
    row = by_src.pop(src, None)
    kinds = [e["kind"] for e in exp["errors"]]
    if "duplicate" in kinds:
        stats["duplicate removed" if row is None else "duplicate KEPT"] += 1
        if row is not None:
            failures.append((src, "duplicate was not removed"))
        continue
    if row is None:
        failures.append((src, "row missing in output"))
        continue
    unfixable = {f: e["kind"] for e in exp["errors"] if not e["fixable"] for f in e["fields"]}
    if "diploma_same" in kinds and "surname" in unfixable:
        unfixable["diploma_surname"] = "copied from broken surname"
    for field in scrambler.FIELDS:
        truth, got = exp["truth"][field], row["values"][field]
        mark = row["marks"].get(field)
        if field in unfixable and unfixable[field] in SUSPICION_KINDS:
            ok = src + (scrambler.TITLES[field],) in warned and mark != scrambler.CHECK
            stats["suspicion warned (not red)" if ok else "suspicion WRONG"] += 1
            if not ok:
                failures.append((src, "%s [%s] mark=%s, warned=%s" % (
                    field, unfixable[field], mark, src + (scrambler.TITLES[field],) in warned)))
        elif field in unfixable:
            ok = mark == scrambler.CHECK
            stats["unformattable red"] += 1 if ok else 0
            stats["unformattable NOT red"] += 0 if ok else 1
            if not ok:
                failures.append((src, "%s [%s] not red: %r" % (field, unfixable[field], got)))
        elif mark == scrambler.CHECK:
            stats["fixable but RED"] += 1
            failures.append((src, "%s is red but should be fixable: %r" % (field, got)))
        elif got == truth:
            stats["value correct"] += 1
        else:
            stats["value WRONG"] += 1
            failures.append((src, "%s: got %r expected %r" % (field, got, truth)))
for src in by_src:
    failures.append((src, "unexpected row in output"))

for key in sorted(stats):
    print("%-24s %d" % (key, stats[key]))
for src, msg in failures:
    print("FAIL", src, msg)
print("RESULT:", "PASS" if not failures else "FAIL (%d)" % len(failures))
