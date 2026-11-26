"""Human-readable and JSON reports for an AuditResult."""

from __future__ import annotations

import json

from . import __version__


def format_text(result, path: str) -> str:
    """Render the audit as a plain-text terminal report."""
    lines = [
        f"sheetcheck {__version__} — audit of {path}",
        f"Formulas: {result.formula_cells} across "
        f"{len(result.formulas_by_sheet)} sheet(s)",
    ]
    for sheet, count in sorted(result.formulas_by_sheet.items()):
        lines.append(f"  {sheet}: {count} formula(s)")
    lines.append(f"Errors: {len(result.errors)}")
    for err in result.errors:
        lines.append(
            f"  FAIL  {err.sheet}!{err.address}  {err.formula}  ->  {err.value}"
        )

    if result.cross_check is not None:
        cc = result.cross_check
        lines.append(
            f"Cross-check: {cc['compared']} compared, "
            f"{cc['skipped_no_cached_value']} skipped (no cached value), "
            f"{len(cc['mismatches'])} mismatch(es)"
        )
        for m in cc["mismatches"]:
            lines.append(
                f"  MISMATCH  {m['sheet']}!{m['cell']}  {m['formula']}  "
                f"cached={m['cached']!r} recalculated={m['recalculated']!r}"
            )

    for sab in result.sabotage:
        lines.append(
            f"Sabotage [{sab.scenario}]: {sab.mutated_cells} input cell(s) "
            f"mutated, {len(sab.errors)} error(s)"
        )
        for err in sab.errors:
            lines.append(
                f"  FAIL  {err.sheet}!{err.address}  {err.formula}  "
                f"->  {err.value}"
            )

    lines.append(f"Verdict: {result.verdict}")
    return "\n".join(lines) + "\n"


def format_json(result, path: str) -> str:
    """Render the audit as a JSON report."""
    data = result.as_dict()
    data["tool"] = "sheetcheck"
    data["version"] = __version__
    return json.dumps(data, indent=2) + "\n"
