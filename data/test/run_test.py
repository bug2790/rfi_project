"""Run rfi_processor on the generated test inputs and check the report.

Usage:  python data/test/run_test.py   (run generate_test_inputs.py first)
Report: data/test/output/processed_test.xlsx (git-ignored)
"""

import json
import sys
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[1]))          # repo root, where rfi_processor/ lives
from rfi_processor import process_files  # noqa: E402

INPUTS = HERE / "inputs"
OUTPUT = HERE / "output" / "processed_test.xlsx"


def main():
    OUTPUT.parent.mkdir(exist_ok=True)
    result = process_files(INPUTS / "airtrack_test.xlsx", INPUTS / "ascii_test.xlsx", OUTPUT)
    expected = json.loads((INPUTS / "expected_results.json").read_text())

    summary = pd.read_excel(OUTPUT, sheet_name="Summary").set_index("#")
    quality = pd.read_excel(OUTPUT, sheet_name="Data Quality", header=None, index_col=0)[1]
    failures = 0

    def check(ok, label):
        nonlocal failures
        failures += not ok
        print(f"[{'PASS' if ok else 'FAIL'}] {label}")

    for e in expected["rows"]:
        row = summary.loc[e["row"]]
        pings = int(row["Pings"])
        check(row["Status"] == e["expected_status"] and pings == e["expected_pings"],
              f"{e['scenario']:<44} status={row['Status']:<12} pings={pings:<3} "
              f"(expected {e['expected_status']}, {e['expected_pings']})")
        if isinstance(row["Sheet"], str):
            sheet = pd.read_excel(OUTPUT, sheet_name=row["Sheet"], header=None)
            check(len(sheet.dropna(how="all")) - 13 == pings, f"   sheet '{row['Sheet']}' holds {pings} pings")

    check(int(quality["Duplicate rows removed"]) == expected["duplicates"],
          f"duplicate rows removed = {expected['duplicates']}")
    want_sheets = sum(1 for e in expected["rows"] if e["expected_pings"])
    check(result.sheets == want_sheets, f"flight sheets written = {want_sheets}")

    print(f"\n{'All checks passed' if not failures else f'{failures} check(s) failed'} -> {OUTPUT}")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
