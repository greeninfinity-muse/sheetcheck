"""Core audit: count formulas, find error cells, cross-check cached values."""

from __future__ import annotations

import math
import tempfile
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

from .errors import is_error_value
from .recalc import recalculate


@dataclass
class CellError:
    sheet: str
    address: str
    formula: str
    value: str

    def as_dict(self) -> dict:
        return {
            "sheet": self.sheet,
            "cell": self.address,
            "formula": self.formula,
            "value": self.value,
        }


@dataclass
class CrossCheckMismatch:
    sheet: str
    address: str
    formula: str
    cached: object
    recalculated: object

    def as_dict(self) -> dict:
        return {
            "sheet": self.sheet,
            "cell": self.address,
            "formula": self.formula,
            "cached": self.cached,
            "recalculated": self.recalculated,
        }


@dataclass
class SabotageResult:
    scenario: str
    mutated_cells: int
    errors: list = field(default_factory=list)

    def as_dict(self) -> dict:
        return {
            "scenario": self.scenario,
            "mutated_cells": self.mutated_cells,
            "errors": [e.as_dict() for e in self.errors],
        }


@dataclass
class AuditResult:
    path: Path
    formula_cells: int
    formulas_by_sheet: dict
    errors: list
    cross_check: dict | None = None
    sabotage: list = field(default_factory=list)

    @property
    def passed(self) -> bool:
        if self.errors:
            return False
        if self.cross_check and self.cross_check["mismatches"]:
            return False
        return all(not s.errors for s in self.sabotage)

    @property
    def verdict(self) -> str:
        return "PASS" if self.passed else "FAIL"

    def as_dict(self) -> dict:
        return {
            "file": str(self.path),
            "formula_cells": self.formula_cells,
            "formulas_by_sheet": self.formulas_by_sheet,
            "errors": [e.as_dict() for e in self.errors],
            "cross_check": self.cross_check,
            "sabotage": [s.as_dict() for s in self.sabotage],
            "verdict": self.verdict,
        }


def _iter_formula_cells(workbook):
    """Yield (sheet_name, cell) for every formula cell in *workbook*."""
    for ws in workbook.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    yield ws.title, cell


def _collect_errors(formula_wb, value_wb) -> tuple:
    """Return (formula count, per-sheet counts, error list).

    *formula_wb* is loaded with formulas visible, *value_wb* is the
    recalculated workbook loaded with ``data_only=True``.
    """
    formula_count = 0
    by_sheet: dict = {}
    errors: list = []
    for sheet, cell in _iter_formula_cells(formula_wb):
        formula_count += 1
        by_sheet[sheet] = by_sheet.get(sheet, 0) + 1
        value = value_wb[sheet][cell.coordinate].value
        if is_error_value(value):
            errors.append(
                CellError(
                    sheet=sheet,
                    address=cell.coordinate,
                    formula=str(cell.value),
                    value=str(value),
                )
            )
    return formula_count, by_sheet, errors


def _values_match(cached, recalculated) -> bool:
    if isinstance(cached, bool) or isinstance(recalculated, bool):
        return cached is recalculated
    if isinstance(cached, (int, float)) and isinstance(
        recalculated, (int, float)
    ):
        if math.isnan(cached) or math.isnan(recalculated):
            return False
        return math.isclose(
            cached, recalculated, rel_tol=1e-9, abs_tol=1e-9
        )
    return cached == recalculated


def _cross_check(formula_wb, cached_wb, value_wb) -> dict:
    """Compare cached values in the shipped file vs recalculated values.

    Cells with no cached value (e.g. files written by openpyxl, which
    stores no cached results) are counted as skipped, not mismatches.
    """
    mismatches: list = []
    compared = 0
    skipped = 0
    for sheet, cell in _iter_formula_cells(formula_wb):
        cached = cached_wb[sheet][cell.coordinate].value
        recalculated = value_wb[sheet][cell.coordinate].value
        if cached is None:
            skipped += 1
            continue
        compared += 1
        if is_error_value(cached) or is_error_value(recalculated):
            if str(cached) != str(recalculated):
                mismatches.append(
                    CrossCheckMismatch(
                        sheet, cell.coordinate, str(cell.value),
                        cached, recalculated,
                    )
                )
        elif not _values_match(cached, recalculated):
            mismatches.append(
                CrossCheckMismatch(
                    sheet, cell.coordinate, str(cell.value),
                    cached, recalculated,
                )
            )
    return {
        "compared": compared,
        "skipped_no_cached_value": skipped,
        "mismatches": [m.as_dict() for m in mismatches],
    }


def audit(
    path: str | Path,
    soffice: str = "soffice",
    timeout: int = 120,
    cross_check: bool = False,
    sabotage: bool = False,
    sabotage_scenarios=None,
) -> AuditResult:
    """Audit the workbook at *path* and return an AuditResult."""
    from .sabotage import run_sabotage

    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"No such file: {path}")
    formula_wb = openpyxl.load_workbook(path, data_only=False)
    cached_wb = openpyxl.load_workbook(path, data_only=True)

    with tempfile.TemporaryDirectory(prefix="sheetcheck-") as tmp:
        tmpdir = Path(tmp)
        recalculated_path = recalculate(path, tmpdir, soffice, timeout)
        value_wb = openpyxl.load_workbook(recalculated_path, data_only=True)
        formula_count, by_sheet, errors = _collect_errors(
            formula_wb, value_wb
        )
        cross = None
        if cross_check:
            cross = _cross_check(formula_wb, cached_wb, value_wb)

    sabotage_results: list = []
    if sabotage:
        sabotage_results = run_sabotage(
            path, formula_wb, soffice, timeout, sabotage_scenarios
        )

    return AuditResult(
        path=path,
        formula_cells=formula_count,
        formulas_by_sheet=by_sheet,
        errors=errors,
        cross_check=cross,
        sabotage=sabotage_results,
    )
