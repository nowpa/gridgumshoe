# GridGumshoe

[![CI](https://github.com/nowpa/gridgumshoe/actions/workflows/ci.yml/badge.svg)](https://github.com/nowpa/gridgumshoe/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

**A detective for your spreadsheets.** Point it at a `.csv`, `.xlsx`, or `.xlsm`
file and it reports the quiet mistakes that make numbers lie: totals
that don't add up, formula errors, circular and broken references,
magic numbers hard-coded inside formulas, hidden rows silently
included in a `SUM`, and links to other workbooks.

Zero dependencies — one Python file, standard library only
(Python 3.9+). No network, no telemetry, no account: your file
never leaves your machine, and the checker never modifies it.

## See it in 10 seconds

```bash
git clone https://github.com/nowpa/gridgumshoe.git
cd gridgumshoe
python3 gridgumshoe.py examples/messy.csv
```

```text
# GridGumshoe report — messy.csv

**3 error(s), 1 warning(s)** across 1 sheet(s).

| Severity | Sheet | Cell | Check | Detail |
|---|---|---|---|---|
| error | messy | B6 | `broken-reference` | formula references a deleted cell/range: =#REF!+1 |
| error | messy | B7 | `formula-error` | cell contains error value #DIV/0! |
| error | messy | C4 | `total-mismatch` | labelled total is 999 but the 2 numbers above add up to 50 |
| warning | messy | B5 | `hardcoded-in-formula` | formula hard-codes number(s) 0.9, 50: =B2*0.9+50 — put the value in a cell so it can be audited and changed in one place |
```

Exit code is `1` when anything at or above the `--fail-on`
severity is found (by default, any finding; `--fail-on error`
lets warnings pass and `--fail-on never` never exits `1` —
unreadable input still exits `2`), `0`
when clean, and `2` on unreadable input or bad arguments
(including a file with no cells, so nothing was actually checked) — drop it in CI or a pre-commit hook to keep bad
spreadsheets out of your repo. `examples/clean.csv` exits `0` with
`No problems found. ✅`.

## Usage

```bash
python3 gridgumshoe.py budget.xlsx                 # Markdown report
python3 gridgumshoe.py budget.csv --format json    # machine-readable
python3 gridgumshoe.py budget.xlsx --fail-on error # warnings don't fail
python3 gridgumshoe.py --version
```

JSON output has one finding object per problem (excerpt — the
messy example produces four findings):

```json
{
  "file": "examples/messy.csv",
  "findings": [
    {"severity": "error", "code": "total-mismatch",
     "sheet": "messy", "cell": "C4",
     "message": "labelled total is 999 but the 2 numbers above add up to 50"}
  ]
}
```

With `--format json`, the report is JSON on **stdout**, and so is
the exit-`2` error object (`{"file": ..., "error": ...,
"findings": []}`); the human-readable error line goes
to **stderr**, so parse stdout only — merging the streams
(`2>&1`) will not parse.

There is nothing to install: cloning the repo is the install, and
`gridgumshoe.py` can be copied anywhere on its own. It is not on
PyPI; do not `pip install gridgumshoe` from an unrelated source.

## What it checks

| Check | Severity | Meaning |
|---|---|---|
| `total-mismatch` | error | A row/column labelled Total (or 總計／合計／小計） doesn't equal the sum of the numbers it claims to total |
| `stale-or-wrong-total` | error | `SUM`/`AVERAGE`/`COUNT`/`MIN`/`MAX` (or a plain additive formula such as `=B2+B3`) disagrees with the value stored in the file (edited without recalculation) |
| `formula-error` | error | Cell contains `#DIV/0!`, `#VALUE!`, `#REF!`, … |
| `broken-reference` | error | Formula contains `#REF!` |
| `circular-reference` | error | Formula refers to its own cell, directly or through a range |
| `division-by-zero` | error | Formula divides by a literal `0` (including `0.0` and `(0)`) |
| `hardcoded-in-formula` | warning | Magic numbers inside a formula (`=B2*0.9+50`) instead of auditable cells |
| `hidden-in-aggregate` | warning | `SUM`/`AVERAGE` range includes hidden rows/columns — hidden values still count |
| `hidden-sheet` | warning | A hidden/very-hidden worksheet still holds cells that can feed totals |
| `external-link` | warning | Formula reads another workbook (`[Book2.xlsx]Sheet1!A1`) |
| `number-as-text` | warning | A number stored as text (`"1,200"`), which `SUM` silently skips |
| `hidden-by-format` | warning | A number whose `;;;` number format hides it from view while it still feeds totals |
| `mixed-currency` | warning | A total mixes currencies, so conversion cannot be verified |
| `unresolved-reference` | warning | An aggregate over a defined name / table / spill reference that could not be resolved, so its stored value was not verified (never silently clean) |

Real-world files are the point: money written as `$1,200`,
`NT$1,200`, `1,200 USD`, accounting `(1,200)` or trailing-minus
`1,200-` counts as a number; Big5/CP950 and UTF-16/32 CSV exports,
`;`-delimited files with decimal commas (`1.200,50` = 1200.50),
Excel shared formulas, multi-argument and whole-column aggregates
(`SUM(A1,B1)`, `SUM(A:A)`) are all read as written. Text inside a
formula string (`="see #REF!"`) is not mistaken for a formula.

## How it compares

Honest version, checked 2026-12-25. Star counts move; the shape of
each tool is what matters.

| | GridGumshoe | [petehottelet/spreadsheet-auditor](https://github.com/petehottelet/spreadsheet-auditor) | [efand/formulint](https://github.com/efand/formulint) |
|---|---|---|---|
| Install | `git clone`, one file, zero dependencies | `pip install spreadsheet-auditor` | `pip install formulint` |
| Input | `.csv`, `.xlsx`, `.xlsm` | `.xlsx`/`.xlsm` audit, `.csv` (limited) | `.xlsx` (`.xlsm`/`.xltx` load, untested upstream) |
| Checks | 14 listed above | Broader: off-by-one ranges, cross-footing, formula drift, error masking, volatile functions | Formula lint: inconsistent formulas, `SUM` stopping one row short, plain-English fixes |
| Recalculation | Re-evaluates plain aggregates and additive formulas against cached values only | Optional LibreOffice recalculation | Reads formulas, explains findings |
| Agent surface | Bundled skill in `skills/grid-gumshoe/` | Agent Skill for Claude/Codex plus CLI | CLI, Python API, and MCP server |
| Extras | Big5/UTF-16 CSV, decimal commas, money formats | Release archives with SHA-256 checksums | Rule selection, JSON findings |

Pick spreadsheet-auditor for a deep financial-model audit,
formulint for formula-pattern linting inside Excel workbooks, and
GridGumshoe when you want a zero-dependency tripwire — including
for CSV exports — that runs anywhere Python does and fails CI.

## Use it as an agent skill

`skills/grid-gumshoe/SKILL.md` wraps the CLI for AI coding agents,
so an agent can health-check a spreadsheet before trusting its
numbers.

## Known limitations

Honest list, not fine print:

- Only `.csv` and `.xlsx`/`.xlsm` are read. No `.xls`, no Google
  Sheets import yet.
- Recognised total labels include `Total`, `Totals`, `Total:`,
  `Total Amount`/`Sum`/`Value`/`Cost`/`Price`/`Due`/`Payable`,
  `Grand`/`Net`/`Gross Total`, `Amount Total`, `Subtotal`,
  `Sub-total`, `Sum`, 總計／合計／小計／淨總計／總金額／總額 and
  simplified 总计／合计／小计／总金额 (optionally with 金額／數／值，
  a parenthetical, or a colon). Prose that merely
  starts with those words (`Total items shipped…`, 小計畫） is not
  a label. Other label wordings may be missed.
- Labelled-total checking sums *all* numbers above a Total row in
  that column (a text-bearing first row is treated as a header, so
  year headings are not totalled; a row total that is the product
  of two numbers to its left, qty × price, is accepted). On
  multi-section sheets each `Subtotal` is checked against its own
  section and the grand `Total` against the subtotals; sections
  separated only by blank rows or headings, with no subtotal row,
  can still produce false positives.
- Only a formula that *is* a plain `SUM`/`AVERAGE`/`COUNT`/`MIN`/
  `MAX` (or a plain additive formula such as `=B2+B3`) over
  resolvable same-sheet references — plain ranges, defined names,
  and Excel table columns — is re-evaluated; `=SUM(A1:A2)+5`,
  cross-sheet ranges, and computed arguments are checked for
  errors and magic numbers but not recomputed, and a name/table/
  spill reference that cannot be resolved earns an
  `unresolved-reference` warning instead of a silent pass.
  Other functions (`SUMIF`/`SUMIFS`, `PRODUCT`, …) and a Total
  row whose own formula sums too short a range are not
  re-evaluated, so a stale cached value there can still check
  clean. There is no formula-pattern analysis (inconsistent
  formulas, ranges stopping one row short) and no workbook diff.
- Circular references are caught when a formula directly includes
  its own cell; longer cycles (`A1` → `B1` → `A1`), including
  cycles routed through other sheets, are not traced.
- `.xlsm` macros are ignored (never executed).
- CSV input is decoded as UTF-8 (a BOM is consumed), UTF-16/32
  with a BOM (Excel "Unicode Text"), Big5/CP950 (what Excel on
  Traditional-Chinese Windows writes), with Windows-1252 as a
  last-resort fallback (so a cp1252 `€` still reads as money); `;`- and tab-delimited files are detected by
  sniffing the first lines (quoted fields blanked, counts must be
  consistent), and `;` files are read with decimal commas.
  Other encodings/delimiters may still misread. A file with no
  cells at all exits `2` instead of reporting clean — nothing was
  checked.
- Formula cells without a cached result (files written by openpyxl
  and similar libraries) cannot be re-evaluated, so aggregates and
  labelled totals that depend on them are skipped rather than
  guessed at — no false alarms, but also no verdict.
- A clean report means none of the 14 checks fired. It is not an
  audit certification and does not prove the numbers are right.

## Development

```bash
python3 -m unittest discover -s tests   # 94 tests
```

Contributions welcome — see [CONTRIBUTING.md](CONTRIBUTING.md)
and the [code of conduct](CODE_OF_CONDUCT.md). Release history:
[CHANGELOG.md](CHANGELOG.md). Security reports:
[SECURITY.md](SECURITY.md) (machine-readable contact:
[security.txt](security.txt)). Questions and support:
[SUPPORT.md](SUPPORT.md). Accessibility:
[ACCESSIBILITY.md](ACCESSIBILITY.md). 繁體中文摘要：
[README.zh-TW.md](README.zh-TW.md). Citation:
[CITATION.cff](CITATION.cff).

## License

MIT — see [LICENSE](LICENSE).
