"""Tests for sheetcheck.

Run from the project root with the stdlib test runner (no pytest needed):

    python3 -m unittest discover -s tests -v

The audit tests shell out to LibreOffice headless, so they take a few
seconds each; that is the point — the recalculation is what is tested.
"""

import json
import subprocess
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from sheetcheck.audit import audit  # noqa: E402
from sheetcheck.errors import is_error_value  # noqa: E402

HERE = Path(__file__).resolve().parent
FIXTURES = HERE / "fixtures"
TRACKER = FIXTURES / "tracker.xlsx"
BROKEN = FIXTURES / "broken.xlsx"

EXPECTED_BROKEN_ERRORS = {
    ("Data", "C1", "#DIV/0!"),
    ("Data", "B2", "#VALUE!"),
    ("Data", "A3", "#N/A"),
    ("Data", "A4", "#DIV/0!"),
    ("Data", "A6", "#DIV/0!"),
}


class TestErrorDetection(unittest.TestCase):
    def test_known_error_strings(self):
        for value in (
            "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#N/A",
            "#NUM!", "#NULL!", "Err:502", "Err:508",
        ):
            self.assertTrue(is_error_value(value), value)

    def test_non_errors(self):
        for value in (10, 3.14, None, True, "hello", "#hashtag text",
                      "100%", "Errata"):
            self.assertFalse(is_error_value(value), value)


class TestAuditTracker(unittest.TestCase):
    def test_tracker_passes(self):
        result = audit(TRACKER)
        self.assertTrue(result.passed)
        self.assertEqual(result.verdict, "PASS")
        self.assertEqual(result.errors, [])

    def test_tracker_formula_count(self):
        result = audit(TRACKER)
        # The shipped tracker has 111 formula cells (see qa-note.md).
        self.assertEqual(result.formula_cells, 111)

    def test_tracker_cross_check_no_mismatches(self):
        # The tracker was written by openpyxl, which stores no cached
        # values, so every formula is skipped — and none mismatches.
        result = audit(TRACKER, cross_check=True)
        self.assertEqual(result.cross_check["mismatches"], [])
        self.assertEqual(result.cross_check["compared"], 0)
        self.assertEqual(
            result.cross_check["skipped_no_cached_value"], 111
        )

    def test_tracker_survives_sabotage(self):
        result = audit(TRACKER, sabotage=True)
        self.assertEqual(len(result.sabotage), 2)
        for scenario in result.sabotage:
            self.assertGreater(scenario.mutated_cells, 0)
            self.assertEqual(
                scenario.errors, [], f"errors in {scenario.scenario}"
            )
        self.assertTrue(result.passed)


class TestAuditBroken(unittest.TestCase):
    def test_broken_fails_with_exact_errors(self):
        result = audit(BROKEN)
        self.assertFalse(result.passed)
        self.assertEqual(result.verdict, "FAIL")
        found = {
            (e.sheet, e.address, e.value) for e in result.errors
        }
        self.assertEqual(found, EXPECTED_BROKEN_ERRORS)

    def test_broken_formula_count(self):
        result = audit(BROKEN)
        self.assertEqual(result.formula_cells, 6)


class TestCrossCheckMismatch(unittest.TestCase):
    def test_stale_cached_value_is_flagged(self):
        # Recalculate the broken fixture once with LibreOffice (so it
        # now carries cached values), then edit the raw sheet XML to
        # change an input cell while leaving the cached formula values
        # untouched — openpyxl would drop cached values on re-save, so
        # the edit has to happen at the XML level. The audit must flag
        # the now-stale dependent formula.
        import re
        import tempfile
        import zipfile

        from sheetcheck.recalc import recalculate

        with tempfile.TemporaryDirectory() as tmp:
            tmpdir = Path(tmp)
            recalculated = recalculate(BROKEN, tmpdir)
            stale_path = tmpdir / "stale.xlsx"
            with zipfile.ZipFile(recalculated) as zin:
                names = zin.namelist()
                sheet_xml = zin.read("xl/worksheets/sheet1.xml").decode()
                others = {
                    n: zin.read(n) for n in names
                    if n != "xl/worksheets/sheet1.xml"
                }
            # A1 was 10; A5 (=SUM(A1,B1)) cached 10. Change the input
            # to 20 without touching any cached formula result.
            new_xml, n = re.subn(
                r'(<c r="A1"[^>]*><v>)10(</v></c>)', r"\g<1>20\g<2>",
                sheet_xml, count=1,
            )
            self.assertEqual(n, 1, "A1 cell not found in sheet XML")
            with zipfile.ZipFile(
                stale_path, "w", zipfile.ZIP_DEFLATED
            ) as zout:
                for name, data in others.items():
                    zout.writestr(name, data)
                zout.writestr(
                    "xl/worksheets/sheet1.xml", new_xml.encode()
                )
            result = audit(stale_path, cross_check=True)
        mismatched = {
            (m["sheet"], m["cell"]) for m in
            result.cross_check["mismatches"]
        }
        self.assertIn(("Data", "A5"), mismatched)


class TestCli(unittest.TestCase):
    def _run_cli(self, *args):
        env = {"PYTHONPATH": "src", "PATH": "/usr/bin:/bin:/usr/local/bin"}
        return subprocess.run(
            [sys.executable, "-m", "sheetcheck.cli", *args],
            capture_output=True, text=True, cwd=HERE.parent, env=env,
        )

    def test_cli_tracker_exit_0(self):
        proc = self._run_cli(str(TRACKER))
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertIn("Verdict: PASS", proc.stdout)
        self.assertIn("Formulas: 111", proc.stdout)

    def test_cli_broken_exit_1(self):
        proc = self._run_cli(str(BROKEN))
        self.assertEqual(proc.returncode, 1)
        self.assertIn("Verdict: FAIL", proc.stdout)
        self.assertIn("#DIV/0!", proc.stdout)

    def test_cli_json(self):
        proc = self._run_cli("--json", str(TRACKER))
        self.assertEqual(proc.returncode, 0, proc.stderr)
        data = json.loads(proc.stdout)
        self.assertEqual(data["verdict"], "PASS")
        self.assertEqual(data["formula_cells"], 111)
        self.assertEqual(data["errors"], [])

    def test_cli_missing_file_exit_2(self):
        proc = self._run_cli("no-such-file.xlsx")
        self.assertEqual(proc.returncode, 2)


if __name__ == "__main__":
    unittest.main()
