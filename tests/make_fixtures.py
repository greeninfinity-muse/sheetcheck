"""Generate the test fixtures for sheetcheck.

- ``tracker.xlsx``: a copy of the real Indie Game Budget & Sales Tracker
  (expected: PASS, 111 formulas, 0 errors).
- ``broken.xlsx``: a small workbook with deliberate formula errors
  (expected: FAIL, with a known set of error cells).

Run: ``python3 tests/make_fixtures.py``
"""

import shutil
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
FIXTURES = HERE / "fixtures"
TRACKER_SRC = Path(
    "~/workspace/goals/muse-self-funding-earn-own-subscription-money/files/"
    "indie-game-budget-sales-tracker-v1.xlsx"
).expanduser()


def make_broken(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = 10
    ws["B1"] = 0
    ws["C1"] = "=A1/B1"  # -> #DIV/0!
    ws["A2"] = "text"
    ws["B2"] = "=A2+1"  # -> #VALUE!
    ws["A3"] = "=NA()"  # -> #N/A
    ws["A4"] = "=1/0"  # -> #DIV/0!
    ws["A5"] = "=SUM(A1,B1)"  # fine: 10
    ws["A6"] = "=SUM(C1,A5)"  # -> #DIV/0! (error propagates through SUM)
    wb.save(path)


def main() -> None:
    FIXTURES.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(TRACKER_SRC, FIXTURES / "tracker.xlsx")
    make_broken(FIXTURES / "broken.xlsx")
    print(f"wrote {FIXTURES / 'tracker.xlsx'}")
    print(f"wrote {FIXTURES / 'broken.xlsx'}")


if __name__ == "__main__":
    main()
