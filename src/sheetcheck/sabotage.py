"""Sabotage mode: break the inputs and see if the formulas survive.

A good workbook degrades gracefully — a blank price, a zero denominator,
a missing actual — because its formulas guard with IFERROR and friends.
Sabotage copies the workbook, mutates *input* cells only (never formula
cells; deleting a formula is not a user error, it is vandalism), and
recalculates. Any error that appears means a formula is unguarded.

Two deterministic scenarios run by default:

* ``zero-inputs`` — every numeric input cell becomes 0.
* ``blank-inputs`` — every numeric input cell is cleared.
"""

from __future__ import annotations

import tempfile
from pathlib import Path

import openpyxl

from .audit import _collect_errors
from .recalc import recalculate

DEFAULT_SCENARIOS = ("zero-inputs", "blank-inputs")


def _input_cells(workbook):
    """Yield (sheet, cell) for numeric, non-formula cells."""
    for ws in workbook.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    continue
                if isinstance(cell.value, bool):
                    continue
                if isinstance(cell.value, (int, float)):
                    yield ws.title, cell


def _mutate(workbook, scenario: str) -> int:
    """Apply *scenario* to *workbook* in place; return cells changed."""
    changed = 0
    for _sheet, cell in _input_cells(workbook):
        if scenario == "zero-inputs":
            cell.value = 0
        elif scenario == "blank-inputs":
            cell.value = None
        else:
            raise ValueError(f"Unknown sabotage scenario: {scenario!r}")
        changed += 1
    return changed


def run_sabotage(
    path: Path,
    formula_wb,
    soffice: str = "soffice",
    timeout: int = 120,
    scenarios=None,
) -> list:
    """Run each sabotage scenario; return a list of SabotageResult."""
    from .audit import SabotageResult

    scenarios = scenarios or DEFAULT_SCENARIOS
    results = []
    for scenario in scenarios:
        with tempfile.TemporaryDirectory(prefix="sheetcheck-sabotage-") as tmp:
            tmpdir = Path(tmp)
            mutated_path = tmpdir / path.name
            wb = openpyxl.load_workbook(path, data_only=False)
            changed = _mutate(wb, scenario)
            wb.save(mutated_path)
            if changed == 0:
                results.append(
                    SabotageResult(scenario=scenario, mutated_cells=0)
                )
                continue
            recalculated = recalculate(
                mutated_path, tmpdir, soffice, timeout
            )
            value_wb = openpyxl.load_workbook(
                recalculated, data_only=True
            )
            _count, _by_sheet, errors = _collect_errors(wb, value_wb)
            results.append(
                SabotageResult(
                    scenario=scenario,
                    mutated_cells=changed,
                    errors=errors,
                )
            )
    return results
