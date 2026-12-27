# GridGumshoe

[![CI](https://github.com/nowpa/gridgumshoe/actions/workflows/ci.yml/badge.svg)](https://github.com/nowpa/gridgumshoe/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/nowpa/gridgumshoe)](https://github.com/nowpa/gridgumshoe/releases)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![OpenSSF Scorecard](https://api.scorecard.dev/projects/github.com/nowpa/gridgumshoe/badge)](https://scorecard.dev/viewer/?uri=github.com/nowpa/gridgumshoe)

[繁體中文](README.zh-TW.md)

**A detective for your spreadsheets.** Point it at a `.csv`, `.xlsx`, or `.xlsm`
file and it reports the quiet mistakes that make numbers lie: totals
that don't add up, formula errors, circular and broken references,
magic numbers hard-coded inside formulas, hidden rows silently
included in a `SUM`, and links to other workbooks.

Zero dependencies — the checker is one Python file, standard
library only (Python 3.9+; CI tests 3.9, 3.12 and 3.13 —
3.10/3.11/3.14 are expected to work but are not CI-tested).
The repo also ships an identical copy inside
`skills/grid-gumshoe/` for agent-skill installs; a test and a
CI `cmp` guard keep the two copies byte-identical.
No network, no telemetry, no account: your file
never leaves your machine, and the checker never modifies it.

![Terminal demo: running GridGumshoe on examples/messy.csv reports 3 errors and 1 warning (broken reference, formula error, total mismatch, hard-coded number) and exits 1; running it on examples/clean.csv reports no problems and exits 0](docs/demo.gif)

*Demo image rendered from the real captured output of the
two commands below (not a screen recording); see
`docs/demo.md` in the repo for provenance and alt text.*

## See it working (about 10 seconds)

Prerequisites: Git and a real Python 3.9+ (from
[python.org](https://www.python.org/downloads/) or your package
manager — not the Windows Store / macOS CLT `python3` stub,
which only opens an installer prompt).

macOS / Linux:

```bash
git clone --depth 1 --branch v0.1.1 https://github.com/nowpa/gridgumshoe.git
cd gridgumshoe
python3 gridgumshoe.py examples/messy.csv
```

Windows (PowerShell; `py -3` is the Python launcher installed
by python.org — plain `python3` is usually the Store stub, and
`python` works only if you ticked "Add python.exe to PATH"):

```powershell
git clone --depth 1 --branch v0.1.1 https://github.com/nowpa/gridgumshoe.git
cd gridgumshoe
py -3 gridgumshoe.py examples\messy.csv
```

```text
# GridGumshoe report — messy.csv

**3 error(s), 1 warning(s)** across 1 sheet(s).

| Severity | Sheet | Cell | Check | Detail |
|---|---|---|---|---|
| error | messy | B6 | `broken-reference` | formula references a deleted cell/range: =#REF!+1 |
| error | messy | B7 | `formula-error` | cell contains error value #DIV/0! |
| error | messy | D4 | `total-mismatch` | labelled total is 999 but the 2 numbers above add up to 400 |
| warning | messy | B5 | `hardcoded-in-formula` | formula hard-codes number(s) 0.9, 50: =B2\*0.9+50 — put the value in a cell so it can be audited and changed in one place |
```

Exit code is `1` when anything at or above the `--fail-on`
severity is found (by default, any finding; `--fail-on error`
lets warnings pass and `--fail-on never` never exits `1` —
unreadable input still exits `2`), `0` when no findings are at or above
the `--fail-on` threshold, and `2` on unreadable input or bad arguments
(including a file with no cells, so nothing was actually checked) — drop it in CI or a pre-commit hook to keep bad
spreadsheets out of your repo. `examples/clean.csv` exits `0` with
`No problems found. ✅ (20 checks across 1 sheet(s), 15 cell(s))`.

## Install

There is nothing to build and no package to install — the
checker is the single file `gridgumshoe.py`, standard library
only, and it is **not on PyPI** (do not `pip install
gridgumshoe` from an unrelated source). Pin a release instead
of following `main`, in either of two ways:

1. **Clone the tag** (as in the demo above):
   `git clone --branch v0.1.1 https://github.com/nowpa/gridgumshoe.git`
2. **Download the release zip**
   (`gridgumshoe-v0.1.1.zip` plus its `.zip.sha256`) from the
   GitHub Release, verify it before running anything —
   `shasum -a 256 -c gridgumshoe-v0.1.1.zip.sha256` on macOS
   (`sha256sum -c ...` on Linux),
   or on Windows PowerShell compare
   `(Get-FileHash gridgumshoe-v0.1.1.zip).Hash` with the
   first field of the `.zip.sha256` contents (case-insensitive)
   — then unzip it and enter the folder:

   ```bash
   unzip gridgumshoe-v0.1.1.zip
   cd gridgumshoe-0.1.1
   python3 gridgumshoe.py --version
   ```

   On Windows PowerShell: `Expand-Archive
   gridgumshoe-v0.1.1.zip -DestinationPath .`, then
   `cd gridgumshoe-0.1.1` and
   `py -3 gridgumshoe.py --version`.

`gridgumshoe.py` can also be copied on its own to wherever you
need it; confirm which copy you have with
`python3 gridgumshoe.py --version` (Windows: `py -3
gridgumshoe.py --version`), which prints `gridgumshoe 0.1.1`
for this release. To update, check out the newer tag
(`git fetch --tags && git checkout vX.Y.Z`), or download the
newer release zip and replace the file — there is no
self-updater and no background check.

## Usage

```bash
python3 gridgumshoe.py budget.xlsx                 # Markdown report
python3 gridgumshoe.py budget.csv --format json    # machine-readable
python3 gridgumshoe.py budget.xlsx --fail-on error # warnings don't fail
python3 gridgumshoe.py --version
```

On Windows, replace `python3` with `py -3` in every command
in this README (see the demo above).

JSON output has one finding object per problem (excerpt — the
messy example produces four findings):

```json
{
  "schema_version": 1,
  "file": "messy.csv",
  "error": null,
  "findings": [
    {"severity": "error", "code": "broken-reference",
     "sheet": "messy", "cell": "B6",
     "message": "formula references a deleted cell/range: =#REF!+1"}
  ],
  "summary": {"sheets": 1, "cells": 21, "errors": 3, "warnings": 1}
}
```

With `--format json`, the report is JSON on **stdout** with a
`"schema_version": 1` field, and so is
the exit-`2` error object (`{"schema_version": 1, "file": ...,
"error": ..., "findings": [], "summary": {...}}` — including bad-argument
errors); the human-readable error line goes
to **stderr**, so parse stdout only — merging the streams
(`2>&1`) will not parse. `--help`/`--version` print plain
text (not JSON) and exit `0`, as usual.

JSON contract (schema_version 1): `file` is the input
file's base name only (terminal-sanitised; directories are
never reported, so same-named files in different folders
report the same `file`), or `null` on any bad-argument error;
`error` is `null` on a completed check and a message string on
exit `2`. Each finding has `severity` (`error` or `warning`),
`code` (one of the 20 check codes in the table below; note
`broken-reference` and `total-mismatch` also occur as
warnings), `sheet`, `cell` (an A1 reference, or the sentinel
`(sheet)` for sheet/workbook-level findings), and `message`.
Findings are sorted by severity (errors first), then sheet,
then cell in column-major order (column, then row; the
`(sheet)` sentinel sorts first), then code and message, and
exact duplicates are de-duplicated. Sheet names and messages
are terminal-sanitised. `summary` counts `sheets` checked,
`cells` read (stored cells across those sheets, including
blank-formatted ones), `errors`, and `warnings`; on exit `2`
the summary counts are zero. Exit `2` also covers a file with
no cells, the 55-second load+check budget, input caps, a
stdout write failure, and internal errors — never a partial
clean. The pre-commit wrapper defaults to `--fail-on error`
(the CLI default is `warning`); its `--help`/`--version`
print plain text and exit `0`.

One file at a time: no stdin mode, no `--fix` (the checker
never modifies input — a mismatch can mean the inputs are
wrong, not the total), and `--format` is Markdown or JSON.
There is nothing to install: cloning the repo is the install, and
`gridgumshoe.py` can be copied anywhere on its own. It is not on
PyPI; do not `pip install gridgumshoe` from an unrelated source.

## What it checks

20 checks:

| Check | Severity | Meaning |
|---|---|---|
| `total-mismatch` | error (warning when a row total matches a qty × price product but leaves a discount/tax column unexplained) | A row/column labelled Total (or 總計／合計／小計） doesn't equal the sum of the numbers it claims to total |
| `stale-or-wrong-total` | error | A re-evaluable formula — including aggregates (`SUM`/`AVERAGE`/`COUNT`/`MIN`/`MAX`/`PRODUCT`/`SUMPRODUCT`), the `SUMIF`/`COUNTIF`/`AVERAGEIF` and `*IFS` family, `IF`/`IFERROR`/`IFNA`, lookups (`VLOOKUP`/`HLOOKUP`/`XLOOKUP`/`INDEX`/`MATCH`/`CHOOSE`), `SUBTOTAL`/`AGGREGATE`, scalar `ROUND`/`ABS`/`TEXT`/`DATE`/`LEN` and friends, or plain arithmetic such as `=A1-B1`/`=A1*B1`/`=A1` — disagrees with the value stored in the file (edited without recalculation) |
| `double-counted-subtotal` | warning | An aggregate range (including `PRODUCT`/`SUMIF`/`SUBTOTAL`, and unlabelled overlapping ranges) includes a subtotal/total row and the rows it already totals, counting them twice |
| `volatile-function` | warning | `NOW`/`TODAY`/`RAND` and friends: the stored value changes on every recalculation and is not a record |
| `unread-content` | warning | The workbook contains parts whose contents were not checked, including pivot caches/tables, VBA macros, dormant external links, drawings, charts, comments, embedded objects and external connections |
| `missing-value` | warning | A `-`/`N/A`/`TBD`-style marker inside a numeric column (at least two numbers in the column; ID-like columns exempt), silently excluded from totals |
| `ragged-row` | warning | A CSV row with a different field count than the rest; amounts may sit in the wrong column |
| `formula-error` | error | Cell contains `#DIV/0!`, `#VALUE!`, `#REF!`, … |
| `broken-reference` | error (warning for a HYPERLINK or an unused defined name pointing at a missing sheet) | Formula contains `#REF!`, or a HYPERLINK target sheet does not exist |
| `circular-reference` | error | Formula refers to its own cell, directly or through a range |
| `division-by-zero` | error | Formula divides by a literal `0` (including `0.0` and `(0)`) |
| `hardcoded-in-formula` | warning | Magic numbers inside a formula (`=B2*0.9+50`) instead of auditable cells |
| `hidden-in-aggregate` | warning | An aggregate range (or an autoFilter with criteria but no hidden rows, or a labelled total matching only visible rows) includes hidden rows/columns or merged-cell non-anchor values — hidden values still count |
| `hidden-sheet` | warning | A hidden/very-hidden worksheet still holds cells that can feed totals |
| `external-link` | warning | Formula reads another workbook (`[Book2.xlsx]Sheet1!A1`), including `WEBSERVICE`, `FIELDVALUE` (linked-entity data), `COPILOT`/`TRANSLATE`/`DETECTLANGUAGE`/`STOCKHISTORY` (external AI/data services; COPILOT is reported retired, unverified against a live tenant, so only its cached value remains) and external `HYPERLINK` targets (any scheme — `https:`, `file:`, `mailto:`, UNC — not internal `#A1` anchors) |
| `number-as-text` | warning | A number stored as text (`"1,200"` in xlsx), which `SUM` silently skips; in CSV only leading-zero values warn, since Excel imports the rest as numbers |
| `hidden-by-format` | warning | A number hidden from view by its format (`;;;`, white/font-coloured text) while it still feeds totals |
| `mixed-currency` | warning | A sum mixes currencies (any `SUM` or total), so conversion cannot be verified |
| `unresolved-reference` | warning | A defined name / table / spill / `INDIRECT` / `OFFSET` / array-formula / entity-field (`A1.Price`, `A1.[52 Week High]`) reference that could not be resolved, so its stored value was not verified (never silently clean) |
| `formula-injection` | warning | A CSV cell a spreadsheet may execute on open: DDE/`HYPERLINK`/`WEBSERVICE` formulas, legacy `+`/`@` spellings, or text starting with `=`/`+`/`-`/`@`/`|` formula shapes |

Real-world files are the point: money written as `$1,200`,
`NT$1,200`, `NTD 1,200`, `1,200 USD`, accounting `(1,200)`,
trailing-minus `1,200-`, footnote-marked `1,200*`, ledger
`1,200 CR`, full-width `（1,200）` and Chinese-numeral
`一千二百` counts as a number. CSV is decoded as UTF-8,
UTF-16/32 (BOM required — BOM-less UTF-16/32 exits `2`
rather than guessing), Big5/CP950, GB18030, Shift_JIS,
EUC-KR or Windows-1252 (scored, so mojibake does not check
clean; a last-resort latin-1 decode is used only when no
scored encoding fits, and can still misread rare bytes),
with `;`/tab/pipe delimiters
and decimal commas (`1.200,50` = 1200.50). Excel shared
formulas, multi-argument and whole-column aggregates
(`SUM(A1,B1)`, `SUM(A:A)`) are read as written. Text inside a
formula string (`="see #REF!"`) is not mistaken for a formula.
Corrupt workbooks (dangling shared-string index, duplicate
cell, non-finite value, out-of-grid reference) exit `2`
instead of reporting clean, and input is capped so an
untrusted file is bounded by caps (peak memory can
still exceed the decompressed size by the XML-tree
amplification factor; see SECURITY.md): 256 MiB file /
decompressed workbook, 2M cells (the 2M cap also
bounds shared strings, merged-range area and row
elements), 10k zip entries, 1,024
worksheets, 100k defined names, a 4 MiB single CSV field,
and the Excel grid itself
(1,048,576 rows × 16,384 columns — references outside it
exit `2`). For CSV the 2M-cell cap counts every field
position including empty fields and blank rows, so a sparse
CSV with millions of empty fields exits `2` even though few
cells hold values. Formulas over 8,192 characters warn
unresolved instead of being re-evaluated.

## How it compares

Honest version, checked 2026-12-26. Feature rows summarise
each project's own README on that date; a feature not listed
there is "not listed", not proof of absence. Star counts move;
the shape of each tool is what matters.

| | GridGumshoe | [petehottelet/spreadsheet-auditor](https://github.com/petehottelet/spreadsheet-auditor) | [efand/formulint](https://github.com/efand/formulint) |
|---|---|---|---|
| Stars (2026-12-26) | 0 (new) | 15 | 0 |
| Install | `git clone --branch v0.1.1 https://github.com/nowpa/gridgumshoe.git`, one file, zero dependencies, Python 3.9+ | `pip install spreadsheet-auditor` | `pip install formulint` / `pipx install formulint` / `uvx formulint` (Python 3.10+) |
| Input | `.csv`, `.xlsx`, `.xlsm` | `.xlsx`/`.xlsm`/`.csv` audit | `.xlsx` (`.xlsm`/`.xltx` load, untested upstream) |
| Checks | 20 listed above | Broader: off-by-one ranges, cross-footing, formula drift, error masking, volatile functions | Formula lint: inconsistent formulas, `SUM` stopping one row short, plain-English fixes |
| Recalculation | Re-evaluates resolvable same-sheet and cross-sheet aggregates, `*IF` family, lookups and arithmetic against cached values; cross-sheet references to missing sheets are broken-reference (uncached formulas re-evaluated or warned) | Optional LibreOffice recalculation | Reads formulas, explains findings |
| Agent surface | Bundled skill in `skills/grid-gumshoe/`, GitHub Action (`action.yml`), pre-commit hook | Agent Skill for Claude/Codex, claude.ai and Claude API skill upload, Cursor skill, plus CLI | CLI, Python API, and MCP server |
| Extras | Big5/UTF-16 CSV, decimal commas, money formats | SARIF 2.1.0, HTML report, annotated workbook, config file and fingerprint suppressions, benchmark (self-reported by that project, not independently reproduced here: 2,729 workbooks; 278/314 assessable findings rated useful (88.5%), with the caveat that its samples overlap and earlier labels guided improvements, and 80.2% reported for its 0.4.0; 77% recall on injected faults found at the faulty cell), release archives with SHA-256 | Rule selection, JSON/Markdown findings, MCP server (SARIF on roadmap) |

Also in this niche (checked 2026-12-26):
[devops-gm88/sheet-lint](https://github.com/devops-gm88/sheet-lint)
(0 stars; twenty-one checks, also Python 3.9+ standard-library-only
and zero-dependency — that alone is not a GridGumshoe
difference) and
[YusufBeratZengin/xlsx-audit](https://github.com/YusufBeratZengin/xlsx-audit)
(2 stars; pip-installable, SARIF output and workbook diff,
which GridGumshoe does not offer). Pick sheet-lint for its
ranked column-profile checks and xlsx-audit for SARIF/diff.

Pick spreadsheet-auditor for a deep financial-model audit,
formulint for formula-pattern linting inside Excel workbooks, and
GridGumshoe when you want a zero-dependency tripwire that
runs anywhere Python 3.9+ does and fails CI, with Big5/UTF-16 CSV
decoding and decimal-comma handling.

## Use it as a GitHub Action or pre-commit hook

`action.yml` is a composite action. It is not listed on
the GitHub Marketplace in this release; reference it by repo
and tag as below. CI
self-tests it on Linux, Windows and macOS, including the
`exit-code` output on a failing step, and runs the
pre-commit entry directly on Linux/macOS (executable bit,
`files` regex matching `.csv`/`.xlsx`/`.xlsm`, multiple
files; on Windows CI runs it via the Python interpreter,
not direct exec) — the
evidence is the CI run on the exact commit, recorded in
QUEUE.md at freeze:

```yaml
steps:
  - uses: actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1 # v7.0.1
  - id: gridgumshoe
    uses: nowpa/gridgumshoe@v0.1.1
    with:
      file: budget.xlsx
      format: markdown
      fail-on: warning
      # python-executable: python3
  - if: always()
    run: echo "exit-code=${{ steps.gridgumshoe.outputs.exit-code }}"
```

Inputs: `file` (required), `format` (`markdown` default
or `json`), `fail-on` (`warning` default, `error` or
`never`), `python-executable` (`python3` default). It
exposes an `exit-code` output and fails the step on the
same 0/1/2 contract as the CLI. On Windows runners without
`python3`, the default falls back to `python`.

`.pre-commit-hooks.yaml` provides the pre-commit hook
(matching by `files` regex, because identify has no
`xlsx`/`xlsm` tag); its entry (`gridgumshoe_precommit.py`,
executable) checks every staged spreadsheet pre-commit
passes it, one file at a time. It needs a real Python 3.9+
on `PATH` as `python3` (the hook is `language: script`, so
pre-commit execs the entry directly via its
`#!/usr/bin/env python3` shebang; the Windows Store and
macOS CLT `python3` stubs cannot run it). On Windows this
hook is therefore unsupported unless a real `python3` shim
is on `PATH` and the Store app-execution alias for
`python3` is disabled — python.org installs do not
guarantee a `python3` command. Use the CLI with `py -3` or
the GitHub Action on Windows instead. Unknown
options exit `2`,
and `--format json` with several files exits `2` rather
than concatenating per-file JSON objects into one
unparseable document:

```yaml
repos:
  - repo: https://github.com/nowpa/gridgumshoe
    rev: v0.1.1
    hooks:
      - id: gridgumshoe
        # args: [--fail-on, warning]  # default: error
```

## Use it as an agent skill

Copy `skills/grid-gumshoe/` into your agent's skills
directory to install it. `skills/grid-gumshoe/SKILL.md`
wraps the CLI for AI coding agents,
so an agent can health-check a spreadsheet before trusting its
numbers. Naming decision (recorded 2026-12-26): the product,
repo and file are `gridgumshoe` (one word); the bundled skill
is `grid-gumshoe` (hyphenated, the skill-name convention).
Both spellings are intentional and neither is a typo to
"fix" — renaming either would break installed copies.

## Known limitations

The short version first — the detail follows below:

- **Clean is not an audit.** A clean report means none of the
  20 checks fired; it does not prove the numbers are right.
- **Only `.csv` and `.xlsx`/`.xlsm` are read.** No `.xls`, no
  Google Sheets import, and password-protected (encrypted)
  workbooks are not supported — decrypt a copy first, or the
  file exits `2` as unreadable.
- **Cross-sheet references resolve within the workbook.**
  Aggregates and arithmetic over another sheet's cells are
  re-evaluated; structural checks (hidden-in-aggregate,
  double-counted subtotals, mixed currency) apply to
  same-sheet ranges only, so a cross-sheet aggregate over
  hidden or subtotal rows is not flagged for those.
  Iterative-calculation models (calcPr iterate) are not
  modelled: a deliberate circular reference reports as
  circular.
- **There is no config file and no suppression mechanism**
  (no per-cell or per-code ignore list). To live with a false
  alarm, label the row/column plainly so the checker reads it
  as intended, gate CI on errors only with `--fail-on error`,
  or filter the JSON findings by `code` in your own pipeline —
  and please report the false alarm so the vocabulary improves.
- **Macros are never executed** and unread workbook parts
  (pivot caches, charts, comments, …) are disclosed, not
  checked.
- **Label vocabulary is finite.** Totals/deductions in
  unrecognised wording can false-alarm or pass; the recognised
  set is listed below.
- **Oversized input exits `2`** (size/cell/time caps below)
  rather than reporting a partial clean.
- **One file at a time, no stdin, no auto-fix, no SARIF, no
  workbook diff, no duplicate-row or outlier detection.**
  Reports are in English (label recognition also covers
  Traditional/Simplified Chinese and other vocabularies
  below). Python 3.10/3.11/3.14 are expected to work but are
  not CI-tested (CI: 3.9/3.12/3.13).
- **Bounded/composition percent totals are heuristic.** A
  bare `%` total (return-visit %, add-on %) is checked as a
  bounded average and a share/占比 total as composition only
  when the label vocabulary recognises it; unrecognised
  per-unit amounts (per-pair/per-vehicle/per-case 金額) and
  share labels can still false-alarm or pass. Label the
  column plainly (每副金額, 配鏡占比, 回診%) and report misses.
- **Print area, pane/selection and near-hidden sizes are
  disclosed, not fully modelled.** A `Print_Area` that
  excludes non-empty cells does not change what is checked
  (the whole sheet is checked; printing may hide rows the
  checker saw). Far pane/selection positions
  (`pane@topLeftCell`, `selection@activeCell` at ZZ10000)
  warn as unread content; ordinary freeze panes do not.
  Columns ≤1.0 wide and rows ≤5pt high count as hidden.
- **Custom theme/indexed palettes, gradients and conditional
  formatting can still hide values.** Default theme-0 /
  indexed-9 / near-white fonts, `[White]`/`[Color 2]`
  formats and rich-text invisible runs are detected, but a
  workbook that redefines its theme or `indexedColors`
  palette, uses gradient fills, auto-colour text on a dark
  fill, or CF rules with priority/`stopIfTrue` interactions
  may hide a value this checker reads as visible (or flag
  one that is visible). Legacy encodings beyond the list
  below may misread; a single huge field/string is capped
  and truncated for classification, and peak memory can
  still be several times a very large field's size — run
  with OS limits on untrusted files.

Honest list, not fine print:

- Only `.csv` and `.xlsx`/`.xlsm` are read. No `.xls`, no Google
  Sheets import yet.
- Recognised total labels include `Total`, `Totals`, `Total:`,
  `Total Amount`/`Sum`/`Value`/`Cost`/`Price`/`Due`/`Payable`,
  `Grand`/`Net`/`Gross Total`, `Amount Total`, `Subtotal`,
  `Sub-total`, `Sum`, `Total Revenue`, `Net Pay`,
  `Net sales`/`Gross sales`, `Total Amount USD`,
  `Amount Payable`, bare `Balance` (a summary balance due),
  總計／合計／小計／淨總計／總金額／總額／應付金額／實領薪資／
  金額合計／應付總金額／營收總計／訂單總額／應收總額／實付金額／
  淨額 and simplified 总计／合计／小计／总金额， plus Korean
  합계/총계/소계， Japanese 総計/総額/小計 and a few European
  labels (`Gesamt`, `Totale`, `Итого`) (optionally with
  金額／數／值， a parenthetical, brackets, or a colon; every
  branch is anchored). Prose that merely starts with those
  words (`Total items shipped…`, 小計畫， 應付金額說明） is not
  a label. Income-statement labels (`Gross profit`,
  `Operating income`, `EBIT`/`EBITDA`, `Pretax income`,
  `Net income`, 營業毛利／營業利益／稅前淨利／本期淨利） are
  checked as segments (COGS/SG&A/finance costs deduct,
  EBITDA adds depreciation back, a tax benefit adds).
  Domain totals that are not sums (league points,
  chargeable weight, calories, invoice unit price ×
  quantity, enterprise value, COGS, net written premium,
  market cap, reorder point, parallel resistance, power/
  energy/area, mixed-unit sums) verify by their known
  formula when component labels are recognised;
  unrecognised domain formulas fall back to the sum check,
  so label components plainly.
  `Closing balance` / `Ending balance` / `Month-end` /
  期末餘額 (and 期末庫存/結存/ending inventory, 剩餘預算/
  remaining budget with a budget anchor) are checked only
  with a same-kind opening anchor in the label column of
  the same block (a bare `Opening`/`Beginning`/期初 anchor
  names no kind, so it anchors any closing kind; a named
  anchor must match the closing kind) — no repeated header, intervening total
  or blank-row break between anchor and closing, and prose
  (`Closing remarks`, 去年餘額已結清, 期末會議) never
  anchors or closes. Without one they are disclosed
  non-labels. KPI totals are verified
  against their parts, not summed: `Peak` is the maximum,
  `Total unique`/`Total distinct` must lie between the
  largest part and their sum, `Cumulative` is the last
  value, `Median` must lie between the subgroup medians, and average/ratio metrics
  (AOV, NPS, revenue per employee) must lie within the
  parts' range. A total value shifted one column right of
  its inputs (empty amount column, value over a note
  column) is checked against the column it shifted from.
  A weighted-average row or column header over qty/price
  columns is verified exactly as sum(qty×price)/sum(qty)
  over its own segment (any candidate qty/price pairing
  may reconcile when several price columns exist); without
  identifiable qty and price/rate columns it is verified
  only within the parts' bounds. In a share column a
  Tax/Shipping percent is a composition component that
  adds into the total; in an amount column it is a rate. A running-balance column (Debit/Credit/Balance,
  金額/餘額) is verified as a chain, and rollforward
  closings (期末固定資產, Ending headcount/MRR) reconcile
  opening + additions − outflows when an opening anchor is
  present.
- A row-total header (`Total`, `Total Amount USD`, …) must
  be a header-shaped row (at least two text labels); stacked
  tables repeat headers and each governs only its segment.
- Labelled-total checking sums *all* numbers above a Total row in
  that column (a text-bearing first row is treated as a header, so
  year headings are not totalled; a row total that is the product
  of two numbers to its left, qty × price, is accepted). On
  multi-section sheets each `Subtotal` is checked against its own
  section and the grand `Total` against the subtotals; sections
  separated only by blank rows or headings, with no subtotal row,
  can still produce false positives.
- Re-evaluation covers aggregates, `PRODUCT`/`SUMPRODUCT`, the
  `*IF`/`*IFS` family, logic (`IF`/`IFERROR`/`IFNA`/`CHOOSE`/
  `LET` and the `IS*`/`TYPE` family), common lookups
  (`VLOOKUP`/`HLOOKUP`/`XLOOKUP`/`XMATCH`/`LOOKUP`/`INDEX`/
  `MATCH`), database functions (`DSUM`…`DGET`), `XOR`,
  `SUBTOTAL`/
  `AGGREGATE`, scalar math and trig/log/factorial functions,
  closed-form finance (`PMT`/`PV`/`FV`/`NPER`/`IPMT`/`PPMT`/
  `NPV`), text functions (`LEFT`/`MID`/`FIND`/`SEARCH`/
  `SUBSTITUTE`/`CONCAT`/`TEXTJOIN` and similar), date/time
  functions, and plain arithmetic over resolvable references
  (plain ranges on this or another sheet, defined names
  including sheet-local ones, and Excel table columns),
  including chains through other uncached formula cells
  (CSV formulas carry no cache). A Total row whose own
  formula sums too short a range is checked against the
  numbers above it. Functions outside the re-evaluated set
  — dynamic arrays (`FILTER`/`SORT`/`UNIQUE`/`SEQUENCE`),
  rank/order statistics beyond
  `MEDIAN`/`MODE`/`STDEV`/`VAR`/`LARGE`/`SMALL`/
  `PERCENTILE`/`QUARTILE` (recomputed, including via
  `SUBTOTAL`/`AGGREGATE` statistic codes), and iterative
  finance (`XIRR`/`EFFECT`) — are not recomputed; they earn an
  `unresolved-reference` warning rather than a silent pass,
  in CSV files too.
  `INDIRECT`/`OFFSET`,
  array formulas and data tables that cannot be resolved earn
  an `unresolved-reference` warning instead of a silent pass.
  A filtered `SUBTOTAL(9,…)`
  whose filter state cannot be told from manual hiding is
  disclosed the same way rather than guessed.
  There is no formula-pattern analysis yet (inconsistent
  formulas down a column, a constant interrupting a formula
  run, ranges stopping one row short — tracked in
  QUEUE.md in the repo) and no workbook diff. Duplicate rows,
  serial-number gaps and statistical outliers are likewise
  roadmap items, not checks: they false-alarm too easily to
  ship unproven.
- Circular references are traced through the reference
  graph, including longer cycles (`A1` → `B1` → `A1`),
  cycles routed through other sheets, and defined-name
  cycles (`LoopA` → `LoopB` → `LoopA`).
- `.xlsm` macros are ignored (never executed).
- CSV delimiters are sniffed by parsing, and `sep=;`
  directives are honoured. Encodings beyond UTF-8/16/32,
  Big5/CP950, GB18030, Shift_JIS, EUC-KR and Windows-1252 may
  still misread. A file with no cells at all exits `2` instead
  of reporting clean — nothing was checked.
- Formula cells without a cached result (files written by
  openpyxl and similar libraries) are re-evaluated when the
  formula is resolvable; when it is not, they earn an
  `unresolved-reference` warning instead of a silent clean.
  Loading plus checking share a 55-second budget, enforced
  at checkpoints in the load, per-cell, labelled-total and
  aggregate re-evaluation loops, plus a watchdog thread
  that hard-exits `2` five seconds after the budget expires
  even if a loop (or a single XML part parse) misses every
  checkpoint: over-budget input exits `2` rather than
  reporting a partial clean or hanging. Caps (256 MiB file/
  decompressed workbook, 2M cells, 10k zip entries, 1,024
  worksheets, 100k defined names, 8M XML elements, 512 XML
  depth, 32,767-character strings, 4 MiB single CSV field)
  can trigger before the
  budget on very large files; a 500k-row plain CSV is
  already near the practical limit.
  Formulas over Excel's 8,192-character limit warn
  `unresolved-reference` instead of being re-evaluated.
- Document properties (`docProps`, including custom
  properties) and `calcChain` are not disclosed as unread
  content; they cannot change cell values.
- Duration totals (`1:30 + 2:30 = 4:00`) are checked per
  segment: a second `Total` is compared with the durations
  since the previous total, and a row total with the segment
  from its `Subtotal` column, mirroring numeric totals.
- Salary summaries deduct bare tax/insurance/pension/401(k)
  rows only in a salary context (gross salary/pay → net pay);
  in expense lists and invoice summaries those rows add, as
  they should. `Net sales`/`Gross sales` are total labels.
- Row totals with two qty × price pairs, or hours × wage
  under other header wordings, are not composed; a correct
  total there can false-alarm.
- Direction semantics are a documented policy, shared by
  column summary blocks and row totals: dual taxes (GST+PST)
  add on one base and are never compounded unless tax-on-tax
  is explicit; a discount shrinks the tax base; shipping/fee
  may be taxed or tax-exempt (both bases accepted, compounding
  is not); cumulative subtotals replace earlier subtotals;
  `Total excl. tax/VAT/shipping/discount`,
  `Subtotal before tax/shipping` and 小計（未含運費）/
  未含稅總計 exclude that component (compound 未含運費及稅金
  excludes both); 淨流出/淨流入 and 淨減少/`Net outflow`/
  `Net decrease in cash` are positive magnitudes
  (淨流出 = 流出 − 流入; a signed negative under a decrease
  label flags), and cash-flow activity bottom lines
  (`Cash flows from operating activities`,
  `Net cash provided by investing activities`,
  營業/投資/籌資活動現金流量) are total labels whose
  activity lines are parallel sections; COGS/cost of sales deduct only under a gross
  profit/net income total; bare `Credit`/`Payment` deduct
  (credits *earned* add); returns add back into inventory but
  deduct from gross sales; interest/markup/surcharge *rate*
  columns are percents (5 means 5%, 150 means 150%); stacked
  tables restart at their repeated header. Ambiguous labels
  outside this vocabulary can still false-alarm or pass.
- Lazy branches: a division by literal zero in the dead
  branch of `IF`/`CHOOSE`/`IFS`/`SWITCH` (or `IFNA`'s
  fallback when the first argument succeeds) is not
  reported, because Excel never evaluates it; latent rot
  in a dead branch — an undefined name, `#REF!`, an
  external link, a volatile function — is still reported.
  `FIELDVALUE` and entity field access (`A1.Price`,
  `INDEX(...).Price`, `Table1[Ticker].Price`) read
  linked-entity data outside the file: they are
  disclosed (`external-link` / `unresolved-reference`)
  and never re-evaluated or silently clean, in dead
  branches and behind defined names too. Modern
  error literals (`#FIELD!`, `#CALC!`, `#SPILL!`, …)
  re-evaluate like classic errors.
  Wildcard criteria follow Excel (`~*`/`~?`/`~~` are
  literals, including in `XLOOKUP` exact mode); string
  criteria `"TRUE"` match boolean and text TRUE while a
  boolean `TRUE` criteria matches booleans only;
  `XLOOKUP` approximate modes order text case-insensitively;
  `SUMPRODUCT` array conditions (`--(range>2)`,
  `(range>2)*range`) are re-evaluated; a relative defined
  name (`Data!$A1`) is disclosed `unresolved-reference`
  rather than treated as absolute, since its anchor is not
  in the file; `TEXT` honours quoted literals in place,
  coerces strictly numeric strings (`TEXT("5","000")` is
  `005`, 一千二百 does not coerce), and renders
  `General`/`@`/`h:mm`/`[Red]0.00`/`TEXT(TRUE,"0")`; and the
  1900 leap bug (serial 60 = fictitious 1900-02-29) is
  honoured by `WEEKDAY`/`EDATE`/`EOMONTH`/`DATEDIF`/
  `NETWORKDAYS`/`WORKDAY`/`VALUE`/`TEXT` and by `DATE`
  overflow (`DATE(1900,1,60)` is serial 60;
  `DATE(99,1,1)` is 1999-01-01). `COUNTIF` wildcard
  criteria match text only, as Excel does (`"5*"` counts
  text `5x` and CSV text cells, never the number 55;
  LibreOffice differs here). A single-part percent KPI total written in
  percent points (`Margin %` 40%, `Total` 100) is a
  disclosed non-check: the scale alone cannot convict it. One external
  cause is reported once, not once per check code.
- Stale-cache detection compares the stored value with the
  re-evaluated formula at relative tolerance
  (1e-9 absolute + 1e-6 relative), not a
  cent-absolute slack: a cached 0.249 for `24/100` is stale.
- A clean report means none of the 20 checks fired. It is not an
  audit certification and does not prove the numbers are right.

## Development

```bash
python3 -m unittest discover -s tests   # 554 tests (repo only;
# tests/ is excluded from the release zip)
```

## Documentation index

- [CONTRIBUTING.md](CONTRIBUTING.md) — how to contribute,
  including the skill-copy sync rule
- [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md)
- [CHANGELOG.md](CHANGELOG.md) — release history
- [SECURITY.md](SECURITY.md) — reporting and threat model
  (machine-readable contact: [security.txt](security.txt);
  note it lives at the repo root, not `/.well-known/`, because
  GitHub Pages is not enabled — the canonical contact is
  GitHub private vulnerability reporting)
- [SUPPORT.md](SUPPORT.md) — questions and support
- [ACCESSIBILITY.md](ACCESSIBILITY.md)
- [README.zh-TW.md](README.zh-TW.md) — 繁體中文摘要
- [CITATION.cff](CITATION.cff) — citation metadata
- QUEUE.md — open probe tickets and roadmap (in the repo
  for transparency; excluded from the release zip, so this
  entry is plain text rather than a link that would break
  inside the zip)
- docs/rule-applicability.md — which of the maintainer's
  156 release rules apply here (repo-only, not in the zip)
- docs/promotion-baseline.md — competitor baseline and
  north-star metric (repo-only, not in the zip)
- docs/rule-ledger.md — per-rule applicability ledger
  (repo-only, not in the zip)
- docs/social-preview.md — social preview image and alt
  text (repo-only, not in the zip)
- `skills/grid-gumshoe/SKILL.md` — agent skill wrapper

## AI-assistance disclosure

GridGumshoe is developed with AI assistance. Findings and
fixes are verified with paired must-flag / must-stay-clean
tests before release; the maintainer reviews and is
responsible for what ships.

## License

MIT — see [LICENSE](LICENSE).
