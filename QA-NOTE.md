# QA note — sheetcheck 0.1.0

Verified 26 Nov 2026, on this machine (Python 3.12.3, openpyxl 3.1.2,
LibreOffice via `soffice`). No network used at runtime.

## Test suite

```
python3 -m unittest discover -s tests
Ran 13 tests in ~24s — OK
```

- Error detection: all known error strings (`#DIV/0!`, `#VALUE!`,
  `#REF!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`, `Err:502`, `Err:508`)
  detected; ordinary values (`10`, `3.14`, `"hello"`, `"#hashtag text"`)
  not flagged.
- Tracker fixture (copy of the real Indie Game Budget & Sales Tracker
  v1.0): PASS, 111 formulas, 0 errors; cross-check 0 compared / 111
  skipped (openpyxl stores no cached values) / 0 mismatches; sabotage
  zero-inputs and blank-inputs both 0 errors over 85 mutated input
  cells.
- Broken fixture: FAIL, 6 formulas, exactly 5 error cells —
  `Data!C1 #DIV/0!`, `Data!B2 #VALUE!`, `Data!A3 #N/A`,
  `Data!A4 #DIV/0!`, `Data!A6 #DIV/0!` (error propagated through SUM).
- Cross-check regression: a file whose cached `A5` (=SUM(A1,B1)) was
  left at 10 while the input `A1` was changed to 20 is flagged as a
  mismatch.
- CLI: tracker exits 0 with `Verdict: PASS`; broken exits 1 with
  `Verdict: FAIL`; `--json` output parses and reports 111 formulas /
  PASS; missing file exits 2.

## Real CLI runs (installed in a venv, `pip install -e .`)

- `sheetcheck tests/fixtures/tracker.xlsx` → PASS, 111 formulas, 0
  errors, exit 0.
- `sheetcheck --sabotage --cross-check tests/fixtures/tracker.xlsx` →
  PASS, sabotage 0 errors in both scenarios, exit 0.
- `sheetcheck tests/fixtures/broken.xlsx` → FAIL, 5 errors listed,
  exit 1.
- `sheetcheck` against the original tracker workbook in
  `../indie-game-budget-sales-tracker-v1.xlsx` → PASS, 111 formulas,
  0 errors, exit 0.

## Bugs found and fixed during verification

1. **LibreOffice trusted cached values.** The first recalculation
   implementation only set LibreOffice's "always recalculate" profile
   option, but the profile file was written to the wrong path (profile
   root instead of `<profile>/user/registrymodifications.xcu`), so the
   setting never applied — and a file carrying cached values came back
   with stale results. Fixed by correcting the profile path *and* by
   rewriting the input copy to drop `calcChain.xml` and set
   `fullCalcOnLoad="1"`. Covered by the stale-cache regression test.
2. **Sabotage must never touch formula cells.** The tracker's original
   hand-run sabotage once blanked a totals formula and produced a
   misleading 0% break-even; the automated version only mutates
   numeric non-formula cells.

## Known limitations

- Requires LibreOffice installed; without it the tool exits 2 with a
  clear message.
- openpyxl emits `ResourceWarning: unclosed file` noise on stderr
  during test runs (upstream file-handle handling); it does not affect
  results or CLI stdout.
- Recalculation speed is LibreOffice's speed: ~2s per run on the
  fixtures here; large workbooks take proportionally longer.
