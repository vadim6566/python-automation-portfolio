"""Compares output/invoices.json with samples/ground_truth.json and prints an accuracy report.

    python check_accuracy.py
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

HERE = Path(__file__).parent
FIELDS = ["vendor", "invoice_no", "invoice_date", "due_date", "client", "currency", "subtotal", "tax", "total"]


def by_file(records: list[dict], source: str, problems: list[str]) -> dict[str, dict]:
    result: dict[str, dict] = {}
    for r in records:
        if r["file"] in result:
            problems.append(f"{r['file']}: listed twice in {source}")
        result[r["file"]] = r
    return result


def main() -> int:
    problems: list[str] = []
    truth = by_file(json.loads((HERE / "samples" / "ground_truth.json").read_text(encoding="utf-8")),
                    "ground_truth.json", problems)
    got = by_file(json.loads((HERE / "output" / "invoices.json").read_text(encoding="utf-8")),
                  "invoices.json", problems)
    problems += [f"{name}: extracted but not in the ground truth" for name in sorted(got.keys() - truth.keys())]

    field_ok = field_total = line_ok = line_total = 0
    issues_hit = issues_expected = false_alarms = 0
    for name, t in sorted(truth.items()):
        g = got.get(name)
        if g is None:  # a missed file counts against every metric, including the planted issues it holds
            problems.append(f"{name}: not extracted")
            field_total += len(FIELDS)
            line_total += len(t["lines"])
            issues_expected += len(t["expected_issues"])
            continue
        for f in FIELDS:
            field_total += 1
            if str(g.get(f)) == str(t[f]):
                field_ok += 1
            else:
                problems.append(f"{name}: {f} expected {t[f]!r}, got {g.get(f)!r}")
        for n, line in enumerate(t["lines"]):
            line_total += 1
            if n < len(g["lines"]) and g["lines"][n] == line:
                line_ok += 1
            else:
                problems.append(f"{name}: line {n + 1} expected {line}, got {g['lines'][n] if n < len(g['lines']) else None}")
        if len(g["lines"]) > len(t["lines"]):
            problems.append(f"{name}: {len(g['lines']) - len(t['lines'])} extra line(s)")
        expected, found = set(t["expected_issues"]), set(g["issues"])
        issues_expected += len(expected)
        issues_hit += len(expected & found)
        false_alarms += len(found - expected)
        if expected != found:
            problems.append(f"{name}: issues expected {sorted(expected)}, got {sorted(found)}")

    report = [
        f"Invoices:        {len(got.keys() & truth.keys())}/{len(truth)} extracted",
        f"Header fields:   {field_ok}/{field_total} correct ({field_ok / field_total:.1%})",
        f"Line items:      {line_ok}/{line_total} correct ({line_ok / line_total:.1%})",
        f"Planted issues:  {issues_hit}/{issues_expected} caught, {false_alarms} false alarm(s)",
    ]
    text = "\n".join(report + ([""] + problems if problems else []))
    print(text)
    (HERE / "output" / "accuracy.txt").write_text(text + "\n", encoding="utf-8")
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
