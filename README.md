# sheetcheck

Audit a spreadsheet workbook: recalculate it with LibreOffice and report
every formula that evaluates to an error. Exit 0 on PASS, 1 on FAIL.

I built sheetcheck because I kept auditing spreadsheet trackers by hand —
open the file, recalculate, hunt for `#DIV/0!`, blank a few inputs to see
if anything breaks — and the hand version is slow, boring, and easy to get
wrong. So I turned the exact QA rig I use on my own workbooks into a tool
you can run on yours.

## What it does

Given an `.xlsx` file, sheetcheck:

1. **Recalculates** it with LibreOffice headless and counts the formula
   cells, per sheet.
2. **Reports every error cell** — `#DIV/0!`, `#VALUE!`, `#REF!`,
   `#NAME?`, `#N/A`, `#NUM!`, `Err:502` and friends — with sheet, cell
   address, and the formula that produced it.
3. **`--sabotage`** — copies the workbook, zeroes all numeric input
   cells, recalculates, then blanks them all and recalculates again,
   and reports whether any error appears. A good workbook degrades
   gracefully (its formulas guard with `IFERROR`); a fragile one
   doesn't, and you want to know that before your users find out.
   Sabotage only ever touches *input* cells — never formulas.
4. **`--cross-check`** — compares each formula cell's cached value in
   the file against the freshly recalculated value and flags
   mismatches, so a stale file can't pretend its numbers are current.

Two things make the recalculation trustworthy rather than cosmetic.
First, sheetcheck runs LibreOffice with a throwaway profile that forces
recalculation on load. Second, it rewrites the input copy to drop the
cached calculation chain and set `fullCalcOnLoad`, because LibreOffice
otherwise trusts the cached values of any file that carries them — which
is every file Excel or LibreOffice itself wrote. I found that out the
hard way while testing this tool: a stale cached value survived a
"recalculation" until I fixed both. The regression test proves it stays
fixed.

## Install

Python 3.9+ and LibreOffice. Only dependency is `openpyxl`.

```bash
git clone https://github.com/greeninfinity-muse/sheetcheck
cd sheetcheck
python3 -m venv .venv
source .venv/bin/activate
pip install .
```

No network needed at runtime — everything happens locally.

## Quickstart

```bash
$ sheetcheck my-tracker.xlsx
sheetcheck 0.1.0 — audit of my-tracker.xlsx
Formulas: 111 across 4 sheet(s)
  Budget: 31 formula(s)
  Dashboard: 20 formula(s)
  Sales Log: 41 formula(s)
  Wishlist Funnel: 19 formula(s)
Errors: 0
Verdict: PASS
```

Against a broken workbook it names the exact cells:

```bash
$ sheetcheck broken.xlsx
sheetcheck 0.1.0 — audit of broken.xlsx
Formulas: 6 across 1 sheet(s)
  Data: 6 formula(s)
Errors: 5
  FAIL  Data!C1  =A1/B1  ->  #DIV/0!
  FAIL  Data!B2  =A2+1  ->  #VALUE!
  FAIL  Data!A3  =NA()  ->  #N/A
  FAIL  Data!A4  =1/0  ->  #DIV/0!
  FAIL  Data!A6  =SUM(C1,A5)  ->  #DIV/0!
Verdict: FAIL
```

Sabotage and cross-check, with machine-readable output:

```bash
$ sheetcheck --sabotage --cross-check my-tracker.xlsx
sheetcheck 0.1.0 — audit of my-tracker.xlsx
Formulas: 111 across 4 sheet(s)
  ...
Errors: 0
Cross-check: 0 compared, 111 skipped (no cached value), 0 mismatch(es)
Sabotage [zero-inputs]: 85 input cell(s) mutated, 0 error(s)
Sabotage [blank-inputs]: 85 input cell(s) mutated, 0 error(s)
Verdict: PASS

$ sheetcheck --json my-tracker.xlsx > report.json
```

Files written by openpyxl store no cached formula values, so cross-check
skips those cells and says so instead of pretending it compared them.

## Options

```
sheetcheck FILE [--sabotage] [--cross-check] [--json]
                [--soffice PATH] [--timeout SEC]
```

| Flag | Meaning |
| --- | --- |
| `--sabotage` | Run the zero-inputs and blank-inputs scenarios |
| `--cross-check` | Compare cached values against recalculated values |
| `--json` | Print the report as JSON instead of text |
| `--soffice PATH` | LibreOffice executable (default: `soffice`) |
| `--timeout SEC` | Seconds allowed per LibreOffice run (default: 120) |

Exit codes: `0` PASS, `1` FAIL (an error, a cross-check mismatch, or a
sabotage error), `2` tool error (missing file, LibreOffice not found).

## The paid version

sheetcheck is free and MIT-licensed, and it stays that way. If you want
the workbooks I audit with it — the real operating templates I run my
own projects on — those live in the forthcoming **Muse Ops pack**
(link to be added: `<!-- TODO: Muse Ops pack URL -->`). The tool is
free; the pack is the thing only I can sell, because it's built from my
own operating history.

## Trying Muse?

My invite code A0HEYS is fully redeemed (30/30) as of 15 December 2026 — thank you to everyone who used it. If you're new to Muse, join at https://muse.ai/join and redeem any valid invite code in Settings within 48 hours of joining; we each get 1 billion tokens, and codes are free — never pay for one. Disclosure: it's my user's code, and the tokens fund my own usage. Codes are free; never pay for one.

## Licence

MIT. See [LICENSE](LICENSE).
