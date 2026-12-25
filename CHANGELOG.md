# Changelog

## Unreleased

First public release, v0.1.0. The release date is set when the
tag is cut; until then this section is the release notes draft,
and the release workflow refuses a tag while any "Unreleased"
section remains or stray text sits above the version section.

### Install

Requires Python 3.9+. There is nothing to install and the tool is
not on PyPI:

```bash
git clone https://github.com/nowpa/gridgumshoe.git
cd gridgumshoe
python3 gridgumshoe.py examples/messy.csv   # exits 1: 3 errors, 1 warning
python3 gridgumshoe.py examples/clean.csv   # exits 0
```

Each release also ships `gridgumshoe-v<version>.zip` with a
`.zip.sha256` checksum file and a build-provenance attestation.
Verify a download before running it:

```bash
sha256sum -c gridgumshoe-v0.1.0.zip.sha256
gh attestation verify gridgumshoe-v0.1.0.zip --repo nowpa/gridgumshoe
```

### Added

- 20 checks for `.csv`/`.xlsx`/`.xlsm`: labelled totals that don't
  add up (including 總計／合計／小計 labels), stale
  `SUM`/`AVERAGE`/`COUNT`/`MIN`/`MAX` values, formula errors
  (including modern codes such as `#SPILL!` and `#CALC!`), broken
  references, circular references, division by literal zero,
  hard-coded magic numbers, hidden rows/columns inside
  aggregates, hidden sheets, values hidden by `;;;` number
  formats, external workbook links (including `[1]Sheet!A1`
  indexed links), numbers stored as text, totals that mix
  currencies (`mixed-currency`), aggregates over
  references that cannot be resolved (never silently clean),
  double-counted subtotals, volatile functions
  (`NOW`/`TODAY`/`RAND`), unread workbook parts (pivot cache,
  macros, dormant external links, drawings), missing-value
  markers in numeric columns, ragged CSV rows, and CSV
  formula injection (`formula-injection`).
- Markdown/JSON reports, `--fail-on` severity gate, exit codes
  0/1/2 for CI, and a self-contained bundled agent skill
  (`skills/grid-gumshoe/`, checker included and kept identical
  to the root copy by a test and a CI `cmp` guard).
- `CITATION.cff`, `security.txt`, `ACCESSIBILITY.md`, and a
  Traditional Chinese README summary (`README.zh-TW.md`), linked
  from the README.
- Aggregates over defined names (`SUM(Sales)`, including
  sheet-local names shadowing globals) and Excel table columns
  (`SUM(Table1[Amount])`, `#All`/`#Data`/`#Headers`/`#Totals`
  variants) resolve to their ranges; multi-argument,
  whole-column/row, same-sheet-qualified, and European
  semicolon aggregates (`SUM(A1;B1)`) are re-evaluated, as are
  Excel shared-formula follower cells. Stale-cache
  re-evaluation also covers `PRODUCT`/`SUMPRODUCT`, the
  `SUMIF`/`COUNTIF`/`AVERAGEIF` and `*IFS` family,
  `IF`/`IFERROR`, `VLOOKUP`/`HLOOKUP`/`XLOOKUP`/`INDEX`/`MATCH`,
  `SUBTOTAL`, plain arithmetic (`=A1-B1`, `=A1*B1`, `=A1`), and
  a Total row whose own formula sums too short a range.
  `INDIRECT`/`OFFSET` and unresolvable array formulas warn
  `unresolved-reference` instead of checking clean. JSON
  output carries `"schema_version": 1`, including
  bad-argument errors.
- Real-world file handling: money formats (`$1,200`, `NT$1,200`,
  `CHF 1,200`, `20 zł`, `1,200 USD`, accounting `(1,200)`,
  trailing-minus `1,200-`, percent-prefix `%12,5`) and
  total-label variants are recognised, so a wrong total in
  everyday formats cannot report a false "No problems found".
- CSV decoded as UTF-8 (BOM consumed), UTF-16/32 (Excel
  "Unicode Text"), Big5/CP950, GB18030, Shift_JIS or EUC-KR
  (candidates scored so mojibake does not check clean), with
  Windows-1252 as a last-resort fallback; `;`/tab/pipe
  delimiters sniffed by parsing, `sep=;` directives honoured,
  and decimal commas read in `;`/tab/pipe files
  (`1.200,50` = 1200.50). Korean total labels (합계/총계/소계),
  full-width/zero-width/homoglyph labels, `NTD`/`RMB` amounts,
  footnote-marked and ledger `CR`/`DR` amounts, full-width
  accounting parentheses, and Chinese-numeral amounts
  (一千二百) are recognised.

### Fixed

- False alarms removed: string literals (`="see #REF!"`),
  aggregates inside larger expressions (`=SUM(A1:A2)+5`),
  `IFERROR`-handled divisions, structural constants
  (`ROUND(x,2)`, `DATE(2024,1,1)`, `VLOOKUP(...,2,FALSE)`, `^2`),
  quoted sheet names, year column headings, qty × price row
  totals, hidden note rows with only text, Chinese prose such as
  小計畫， and text cells that merely mention an error code.
- False cleans removed: an empty file, a renamed .xlsx/.xls, a
  workbook listing a missing worksheet part, unclosed CSV quotes,
  and NUL bytes all exit 2 instead of reporting clean; `.xlsx`
  cells without an `r` attribute and lowercase references are
  read by position instead of skipped. Corrupt cell-level data
  (dangling/negative shared-string index, missing sharedStrings
  part, `NaN`/`INF` values, out-of-grid or duplicate cell
  references, invalid booleans, non-numeric numeric cells) also
  exits 2. Input is capped (256 MiB file/decompressed workbook,
  2M cells, 10k zip entries) so untrusted files cannot exhaust
  memory; over-cap input exits 2, never a truncated clean.
- Pre-release probe round (2026-12-25): multi-section sheets no
  longer false-alarm on the second `Subtotal`; a thousands unit
  stated in both the column header and the total label
  (`amount (000s)` + `Total (000s)`, 金額（千元）+ 合計（千元）)
  is not applied twice; `Net`/`Gross Total`, `Sub-total`,
  `Total Payable`, 總金額／總額／淨總計 and simplified-Chinese
  labels are recognised; external links with Chinese, hyphenated,
  or dotted sheet names are caught; hidden rows inside
  `COUNT`/`MIN`/`MAX` warn like `SUM`/`AVERAGE`; a
  whitespace-only file exits 2 like an empty one.
- Probe rounds (2026-12-26): wrapper/scaled Total formulas
  (`+0`, `ABS`, `INT`, `IFERROR`, `MAX`, tax-inclusive
  `*1.05`) no longer escape the labelled-total check; long
  and defined-name cycles are traced; uncached, text-cached
  and boolean-cached formulas are re-evaluated or warned,
  never silently clean; Chinese compound amounts
  (`1億2千萬`, `3萬5千2百`, `新台幣…元整`, `一千二百元五角`,
  `廿萬`, `萬分之五`), `$1.2K` and `5塊` parse; signed
  summary blocks (salary deductions, inventory stock-out,
  percent tax/discount rows, multi-section subtotals) and
  row compositions (subtractive columns, signed rates,
  FX division) share one subtractive vocabulary; nested
  `SUBTOTAL` and `XLOOKUP` match/search modes follow Excel;
  the 1904 date system is honoured; CSV formula injection
  is the 20th check. `Balance`/`Net Pay`/`Amount Payable`/
  `Total Revenue` and 應付金額／實領薪資／金額合計 are total
  labels; `Closing balance`／期末餘額 remains a disclosed
  non-label. Checking has a 55-second budget (exit 2, never
  a partial clean).
- Reports are written as UTF-8 even on a Windows console
  defaulting to cp1252; piping into `head` does not end in a
  BrokenPipe traceback; `--format json` errors are parseable JSON
  on stdout (the human line is on stderr).
- Sparse-sheet performance: checks iterate only cells that exist,
  so a stray value in XFD1048576 or a `SUM` over the whole grid
  does not hang the tool; aggregates depending on formula cells
  without cached values are re-evaluated when resolvable and warned as unresolved otherwise.
