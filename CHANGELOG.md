# Changelog

## v0.1.1 — 2026-12-27

### Added

- OpenSSF Scorecard workflow (SHA-pinned, publishes
  results) and a README demo GIF rendered from real
  captured CLI output with alt text (`docs/demo.md`
  records the provenance; it is not a screen recording).

### Fixed

- Resource guards (554 tests): a watchdog thread
  hard-exits `2` five seconds after the 55s load+check
  budget expires, so an adversarial file that drives a
  loop with no deadline checkpoint (or one uninterruptible
  XML parse) can no longer hang the checker or produce a
  partial clean; `--format json` still emits the parseable
  error object. Individual performance tickets stay queued
  in QUEUE.md for v0.1.2. Probe boundary for this release
  (nowpa, 2026-12-27): only P0 / crash / timeout-without-
  exit-2 / core false-clean findings block v0.1.1; newly
  found formula-semantics and label-vocabulary P1s are
  queued for v0.1.2 and known P1s keep being fixed from
  the queue.

- Resource guards (552 tests): `_format_hides_value`
  rescanned a ~2,000-char formatCode for every styled
  cell (~0.5ms/cell, no cache), so wide styled rows
  dodged the load deadline; the parsed format (sections,
  conditions, zero-section white) is now cached per
  formatCode (bounded, 1024 entries), 20,000 calls drop
  from ~10.7s to ~0.01s with sign/condition/zero
  semantics unchanged.
- Labelled totals (551 tests): "Loss for the year" /
  "Loss for the period" added expense lines instead of
  deducting them (Revenue 1000 - Operating expenses
  1200 flagged the correct -200 as 2200 and passed the
  wrong 2200); the expense-direction vocabulary listed
  only "Profit for the ..." in two places.
- Resource guards (550 tests): the overlapping-terms
  double-count pair loop rebuilt the sum-like term set
  for every pair, making it O(T^3) in the number of
  terms (1024 cells of `SUM(B1)+...+SUM(B185)` timed out
  with no exit 2); it now reuses the precomputed set,
  and both double-count pair loops check the 55s
  deadline so over-budget input exits 2 instead of
  hanging.
- Formula semantics (548 tests): blank cells are 0
  under numeric `*IF`/`*IFS` criteria (`COUNTIF(range,0)`
  counts blanks, `"<=0"`/`"<1"` match them, `"<>0"` does
  not; scan, grouped fast path and whole-column sparse
  arithmetic agree, and a blank criteria reference now
  matches blanks too); text inside a `NETWORKDAYS`/
  `WORKDAY` (`.INTL`) holidays range is ignored instead
  of erroring (a lone scalar text holiday still errors).
- Formula semantics (546 tests): `DMAX`/`DMIN` return 0
  when no record matches (or the field holds no numbers)
  instead of erroring (`DAVERAGE`/`DVAR` still error);
  `XNPV` requires a positive rate (0/negative is #NUM!),
  blank/text/logical entries in values or dates are
  #VALUE! instead of being skipped and re-paired, date
  serials truncate to integers, and size mismatch /
  pre-first dates are #NUM!; `DATEVALUE` rejects
  impossible days (`2024-02-30` is #VALUE!, only
  `DATE()` rolls over; fictitious `1900-02-29` stays
  serial 60).
- Formula semantics (543 tests): Analysis ToolPak
  scalar arguments reject logicals instead of coercing
  TRUE to 1 (`EDATE`/`EOMONTH`/`WEEKNUM`/`MROUND`/
  `WORKDAY`/`YEARFRAC` basis/`QUOTIENT`/`SERIESSUM`/
  `XNPV` rate/`GCD`/`LCM` are #VALUE!; `.INTL` weekend,
  `DAYS360` method and native `CEILING` still coerce,
  logicals inside ranges are still ignored);
  `AGGREGATE` functions 1-13 require references
  (`AGGREGATE(9,4,1,2)` is #VALUE!, the 14-19 array
  form may still take values); `MROUND` decimal
  midpoints are disclosed unresolved instead of judged
  half-away (`MROUND(6.05,0.1)` is 6.0 in Excel while
  `MROUND(0.145,0.01)` is 0.15; exact midpoints like
  `MROUND(2.5,1)=3` still judge).
- Formula semantics (540 tests): `IPMT`/`PPMT` truncate
  the period (1.9 is period 1, 12.9 of 12 is period 12);
  `TEXT` scientific formats honour exponent digits, sign
  and case (`0.00E+0` is `1.23E+4`, `E-00` drops the
  plus, `e+00` stays lowercase) and engineering width
  (`##0.00E+00` is `12.35E+03`); `COMBIN`/`PERMUT`/
  `FACT` truncate before the domain check
  (`COMBIN(5,-0.5)` and `FACT(-0.5)` are 1,
  `FACTDOUBLE(-1)` is 1).
- Formula semantics (537 tests): `LARGE` rounds a
  fractional k up (2.1 is the 3rd largest, 0.5 the 1st;
  `AGGREGATE` 14 likewise, `SMALL` still truncates),
  `NETWORKDAYS.INTL` with the all-weekend mask
  `"1111111"` returns 0 instead of an error
  (`WORKDAY.INTL` still errors), and `AGGREGATE` COUNT
  (function 2) ignores range errors like `COUNT` itself
  whatever the option, instead of propagating them.
- Statement subtotal labels (534 tests): "Total equity
  and liabilities" (and shareholders' variant) is
  checked like the reverse order; simplified
  归属于母公司所有者/股东的净利润 (and 综合收益总额）
  is checked with the minority share deducting (于/综
  added to the simplified fold, 所有者 added to the
  attribution vocabulary); named cost/expense subtotals
  營業成本合計/銷售費用合計/管理費用合計 (simplified
  likewise) and "Total cost of sales" / "Total selling
  expenses" (incl. SG&A / administrative) are checked.
- Chinese balance-sheet labels (531 tests): zh `X淨額`
  detail rows （應收帳款淨額/存貨淨額/不動產、廠房及
  設備淨額， simplified likewise) compose into 資產總計
  instead of being misread as totals of the rows above
  (they stay checked totals when gross/contra components
  sit above, like English "X, net"); simplified
  所得税收益 (and 所得稅收益/稅務收益） adds to 净利润
  like 所得稅利益 instead of deducting; simplified
  流动/非流动资产/负债合计 subtotals are checked (动/厂/
  币/无/递 added to the simplified-character fold).
- `*IF`/`*IFS` criteria and `MOD` (528 tests): wildcard
  `"*"` counts a formula `""` again (`"?*"` is the
  at-least-one-character form), empty-operand criteria
  (`">"`/`"<"`/`">="`/`"<="`, e.g. `">"&blank-cell`) are
  text-only comparisons against `""` instead of matching
  every non-blank cell, and `MOD` honours Excel's
  `#NUM!` cap at quotient >= 1125900000000.
- Resource guards, round 2 (525 tests): a sparse huge `VLOOKUP`
  range grid is cached per sheet instead of rebuilt per
  formula (100 lookups over `A1:B500000` timed out with
  no exit 2), merge assignment is a sweep line instead
  of expanding merges x cell rows (8000 full-height
  merges), an unknown declared XML encoding exits 2
  instead of a `LookupError` traceback, and range refs
  with multi-letter columns parse correctly (`AB1` was
  read as `B1`, `XFD1048576` as `D1048576`, because the
  optional sheet prefix ate leading column letters).
- Resource guards: the plain numeric cell loop now
  checks the 55s budget every 512 rows (a 200k-cell
  sheet overshot instead of exiting 2), duplicate
  sheet rels to one table part parse it once instead
  of per rel (160k rels), and a corrupt LZMA-compressed
  zip entry exits 2 as unreadable instead of crashing
  with a traceback and exit 1.
- Rows squashed to 5pt or less without the hidden flag
  still count in `SUBTOTAL(101-111)`/`AGGREGATE`
  recomputation (only `hidden="1"` rows are excluded;
  squashed rows in a plain aggregate still warn as
  near-invisible), finance `type` arguments normalise
  any nonzero value (2, 0.5, -1) to beginning-of-period
  instead of extrapolating, and `*IF`/`*IFS` criteria or
  `MATCH`/`VLOOKUP`/`HLOOKUP` lookups over Excel's
  255-character limit are disclosed as unresolved
  instead of false-alarming (`XMATCH`/`XLOOKUP` exempt).
  Trailing-space criteria keep Excel semantics (ignored).
- Equity rollforwards anchor on `期初權益總額`/`期末權益總額`
  and `Opening total equity`/`Closing total equity`
  (comprehensive income between them is a component, a
  wrong closing figure now flags), `其他利益及損失淨額`
  is a signed non-operating detail line instead of a
  total of its sibling interest rows (so `稅前淨利`
  keeps `營業利益`), and Adjusted EBITDA add-backs
  (restructuring, severance, share-based compensation,
  impairment, write-downs) add in the bridge while plain
  operating expenses still deduct.
- `TIMEVALUE` overflow carries modulo a day (`24:00` is 0,
  `25:00` is 1:00, `1:60` is 2:00; `13:00 PM` stays
  `#VALUE!`), `HOUR`/`MINUTE` truncate fractional seconds
  instead of rounding (only `SECOND` rounds), and
  `DCOUNT`/`DCOUNTA` with an omitted field count matching
  records (`""` and `DSUM` omitted field stay errors).
- Numeric `*IF`/`*IFS` criteria now match text numbers
  (COUNTIF over text `5.0` and number 5 with criteria 5
  counts both), exact `MATCH`/`XMATCH`/`XLOOKUP`/
  `VLOOKUP` skip error keys instead of propagating them,
  and `NPV` ignores errors/logicals/text in a range and
  direct logicals while keeping each period.
- `Restructuring charges`/`Severance charges`/`Exit costs`/
  `Inventory write-down` now deduct from an income bottom
  line (they still add in a plain expense list),
  `Total sales`/`營業收入總額` anchors a `Net sales`/
  `營業收入淨額` derivation instead of being checked
  against the rows below / skipped as a segment boundary,
  and plural `Purchases of property (plant) and equipment`
  deducts from `Free cash flow` and investing-activity
  bottom lines.
- `Sales discounts`/`Purchase discounts` now deduct
  from `Net sales`/`Net purchases` (a purchase discount
  earned still adds to an income bottom line), simplified-
  Chinese bottom lines are checked （营业利润/利润总额/
  净利润/归母净利润/负债和所有者权益总计， with 营业外支出
  deducted and the minority share deducted from the
  parent share), and an impairment-loss reversal
  （資產減損迴轉利益） adds back to profit instead of
  deducting; a `before impairment` base line composes
  signed.
- Three performance holes from the 23:52 probe no longer
  hang past the 55s budget: the CSV field-cap pre-scan is
  a linear run scan (two just-under-cap fields backtracked
  the old regex), `<col>` styles resolve once into a
  per-column array (300k segments x 16,384 columns), and
  the merge-overlap sweep checks only column neighbours
  with heap expiry (out-of-grid merges no longer join it).
- Cash-flow outflows now deduct from activity and
  net-increase bottom lines (`Interest paid`, 支付利息,
  `Acquisition of subsidiary`, 購置不動產及設備,
  `Purchase of property and equipment` under
  `Net increase in cash`; expense/asset lists still add).
  Equity contra balances deduct from total equity
  (`Accumulated deficit`, `Accumulated other
  comprehensive loss`, 累計其他綜合損失， `Treasury
  shares`), and `Accumulated amortisation` /
  `Accumulated impairment losses` deduct like the
  z-spelling. More bottom lines are checked:
  `Profit from operations`, `Operating earnings`,
  `Adjusted EBITDA`, spelled-out EBITDA, `Net cash
  generated from operating activities`, `Cash generated
  from operations`, 息稅前利潤/息稅前盈利/經營利潤/
  營運溢利， 股東應佔溢利/本公司股東應佔溢利 (NCI share
  deducts), `Net assets`/`Total net assets`/淨資產/
  資產淨值 (liabilities deduct), 總收益/總開支/
  營業收入總計， `Total comprehensive income for the
  year`, and `Net current assets/liabilities`.
- More bottom-line spellings are recognised and checked:
  `Pre-tax`/`Pre tax income`, `Income/Profit before
  taxation`, 所得稅前淨利/除稅前溢利， after-tax lines
  (`Profit after tax`, `Net income after tax`, `Profit
  for the period`, 所得稅後淨利/除稅後溢利）,
  `Income (loss)/Profit from continuing operations`,
  `Continuing operations, net of tax`, 持續經營業務淨利，
  and `Comprehensive income, net of tax` / attributable
  to shareholders. A `X, net of allowance` detail row no
  longer deducts from the list total below it (with
  gross/contra rows above it stays a checked total), and
  停業單位損益淨額 composes signed into 本期淨利 instead
  of false-alarming as a total.
- `LN(positive)` no longer crashes the whole check
  (exit 2, `math` has no `ln`); it recomputes like
  `LOG10`. An explicit range whose blank tail sits past
  the used range keeps its shape: `INDEX(B3:B4,2)` reads
  the blank as 0, `COUNTIF(B3:B4,"=")` counts it,
  `SUMIF`/`SUMPRODUCT`/`TEXTJOIN` keep the trailing
  blank instead of false-alarming stale.
- Income-statement bottom lines: pretax variants
  (`Income before income tax expense`, `Income before
  provision for income taxes`, `Income (loss) before
  income taxes`, `Earnings/Profit before income tax(es)`)
  and continuing-operations lines (`Income from
  continuing operations`, `, net of tax`, 繼續營業單位本期
  淨利/稅後淨利） are recognised and compose net income
  with discontinued operations instead of false-alarming
  or passing unchecked. A `X, net` detail row inside a
  list (`Accounts receivable, net` between Cash and
  Inventories) is no longer treated as a total that
  resets the segment; with gross/contra rows above it
  stays a checked contra-asset total.
- `MODE.MULT` is an array again: `SUM(MODE.MULT(...))`
  sums every mode instead of truncating to the first
  (AVERAGE/COUNT/COUNTA/MAX/MIN likewise); a scalar
  context discloses unresolved instead of guessing.
- `DAYS360` US method February end: a start on the last
  day of February becomes the 30th before the end-31st
  rule (2024-02-29 → 2024-03-31 is 30), and the end
  date's February last day is not adjusted (2024-02-29
  → 2025-02-28 is 358, unlike YEARFRAC basis 0's 1).
- Shift_JIS `総計`/`総額` total labels (no kana in the
  sheet) now decode as Shift_JIS instead of GB18030
  mojibake that checked clean.
- A labelled total whose formula evaluates to text
  (`Total,="abc"`, `=""`, `="1"&"2"`, an XLSX `t="str"`
  cache) or is a thousands-deep `=1+1+...` chain now
  reports an `unresolved-reference` warning instead of
  crashing the whole check (exit 2, all findings lost);
  the row-total header shape likewise.
- Missing-value marker scan no longer recomputes the
  last numeric row per marker (quadratic: 32k
  alternating value/marker pairs took >45s, now ~7s)
  and checkpoints the 55s budget while scanning.
- English COGS inventory composition: `Closing inventory`
  deducts like `Ending inventory`, `Opening inventory`
  anchors the segment, and COGS above a closing-inventory
  row is a rollforward outflow instead of false-alarming
  against the rows above it (zh 銷貨成本/期末存貨 likewise).
- Summary cash rollforward: `Net increase/decrease in
  cash` (現金淨增加/淨減少) between opening and closing
  cash with no activity lines above is a component of the
  closing figure, not a total of the opening balance;
  a net decrease deducts from closing cash.
- Summary income statements: a bottom line with a single
  shown component (Revenue → Gross profit → Operating
  income, deduction lines omitted) no longer false-alarms
  as a total of that one component; two or more shown
  components still compose.
- Bare `Working capital` / 營運資金 is a checked total
  (current assets − current liabilities), like
  `Net working capital` / 營運資金淨額 already was.

- Cash flow: `Net cash used in ... activities` accepts the
  signed negative figure as well as the positive magnitude;
  the exchange-rate effect on cash （匯率變動對現金之影響）
  composes `Net increase in cash`. Attribution bottom lines
  (`Net income attributable to common shareholders`,
  `歸屬於母公司業主淨利`) and contra-asset net lines
  (`Accounts receivable, net`, `不動產、廠房及設備淨額`)
  are checked.
- A UTF-8 BOM followed by invalid UTF-8 bytes exits 2
  instead of guessing a legacy encoding into mojibake; a
  dangling shared-string index exits 2 as documented
  (a warning let `--fail-on error` pass an unread total);
  a lone `sep=;` directive with no data exits 2.
- SUMPRODUCT/XLOOKUP array shapes compare the explicit
  range, not the grid clamped to the used area: a range
  one row past the CSV end is Excel `#VALUE!`, not a
  silent trim. Blank exact MATCH/VLOOKUP/HLOOKUP lookup
  is `#N/A`, not a match on a blank key.
- Balance sheet: `Total liabilities` after `Total assets`
  composes only current + non-current liabilities.
  Cash flow: activity lines under a leading `Net income`
  are checked again, `Net increase in cash` composes the
  activity lines, and `Cash at end/beginning of period`
  (期末/期初現金及約當現金） reconcile. `Net loss` /
  `本期淨損` bottom lines are checked like net income.
- Windows-1252 `Välisumma` / `Å betale` labels decode as
  cp1252 instead of Big5/Shift_JIS mojibake; a `;;;`-only
  empty export exits 2; closed stdout exits 2 without a
  traceback.

- A header row wider or narrower than every data row now
  reports `ragged-row` instead of silently dropping a
  column; one-field title rows stay exempt.
- Sheets with thousands of Total rows no longer scan the
  whole sheet per Total row (quadratic, past the 55s
  budget with no output); the budget exit-2 contract now
  holds on those inputs.

- Chinese equity composition: `股東權益總計` plus
  `非控制權益` now composes `權益總計`/`權益合計` instead of
  summing the noncontrolling interest alone.
- Indirect cash flow: `Increase in accounts receivable`,
  `Decrease in accounts payable` (and the suffix forms)
  deduct from net income like the bare
  receivables/payables spellings.
- `Comprehensive income` / `Total comprehensive income` are
  recognised bottom lines and are checked against net income
  plus other comprehensive income.

- *IF/*IFS criteria in CSV now see imported types:
  numeric-operator criteria (`">15"`), plain numeric,
  boolean and date criteria match numeric/TRUE/date
  cells instead of silently returning zero; criteria
  comparison ignores trailing spaces like Excel.
- WORKDAY/NETWORKDAYS holidays may reference ordinary
  (CSV date/number) cells and ranges, not only DATE()
  formulas.
- Chinese cash-flow closing (`期末現金`) composes opening
  cash plus the activity bottom lines; activity detail
  rows are no longer counted twice.
- Common-size (all-percent) income statements subtract
  percent rows additively instead of treating operating
  expenses as a rate on gross profit.
- `Total shareholders'/stockholders' equity`,
  `Total liabilities and shareholders' equity`,
  `股東權益總計` and `負債及股東權益總計` are recognised
  balance-sheet totals.

- SUMIF/SUMIFS/COUNTIFS group index now keys on the
  equality/operator pattern per criteria pair, so switching
  a pair between equality and operator criteria on the same
  ranges no longer returns the wrong (often zero) result.
- A third segment subtotal that coincidentally equals the
  sum of the first two is no longer misjudged as a
  cumulative subtotal (grand total 120 over 30/30/60).
- Income statements: `Total operating expenses` /
  `營業費用總計` is an expense subtotal segment, so its
  detail lines are no longer deducted twice under
  operating income (en and zh-TW, with or without a
  gross-profit anchor).
- Exact lookup (MATCH/XMATCH/XLOOKUP/VLOOKUP) no longer
  matches text `"20"` against a CSV numeric cell; AND/OR/XOR
  accept numeric references; CSV `TRUE`/`FALSE` and ISO
  dates import as logicals/date serials like Excel.
- Balance-sheet `資產總額`-style labels are totals;
  retained-earnings rollforward variants
  (`Retained earnings at beginning/end of period`) anchor
  correctly; `Income before income taxes` no longer
  deducts from net income.

521 tests.

## v0.1.0 — 2026-12-26

First public release.

### Install

Requires Python 3.9+. There is nothing to install and the tool is
not on PyPI:

```bash
git clone --branch v0.1.0 https://github.com/nowpa/gridgumshoe.git
cd gridgumshoe
python3 gridgumshoe.py examples/messy.csv   # exits 1: 3 errors, 1 warning
python3 gridgumshoe.py examples/clean.csv   # exits 0
```

Each release also ships `gridgumshoe-v<version>.zip` with a
`.zip.sha256` checksum file and a build-provenance attestation.
Verify a download before running it, then unzip it and enter
the `gridgumshoe-0.1.0` folder (`unzip
gridgumshoe-v0.1.0.zip && cd gridgumshoe-0.1.0`, or
`Expand-Archive` on Windows PowerShell):

```bash
shasum -a 256 -c gridgumshoe-v0.1.0.zip.sha256  # macOS; sha256sum -c on Linux
gh attestation verify gridgumshoe-v0.1.0.zip --repo nowpa/gridgumshoe
```

On Windows (PowerShell): `Get-FileHash
gridgumshoe-v0.1.0.zip -Algorithm SHA256` and run with
`py -3 gridgumshoe.py ...`. A clean result is not an audit;
read the known limitations first:
https://github.com/nowpa/gridgumshoe#known-limitations

### Added

- Structured references use one parser everywhere (cell,
  conditional-format, data-validation, defined-name and
  table calculated-column/totals formulas): missing table,
  column or item specifier (`#Bogus`) is reported instead of
  checking clean, correct nested forms
  (`Table1[[#Data],[Qty]:[Amount]]`), bare `Table1`,
  unqualified `[@Qty]`, escaped column names and cross-sheet
  table references re-evaluate against the owning sheet.
  Non-sum table totals (`average`/`min`/`max`/`count`/
  `stdDev`/`var`/`custom`) are judged by their declared
  function, not as labelled sums, and summing table data
  plus its totals cell double-counts with or without a
  Total label.
- Freeze rounds 6-7 (2026-12-26): uncached formula chains
  re-evaluate through other formula cells (CSV included)
  and genuinely unresolvable CSV formulas disclose instead
  of passing silently; error-absorbing guards
  (`ISNA`/`TYPE`/`ERROR.TYPE`/`ISREF` and friends),
  `INDEX`/`CHOOSE` blank-reference semantics, `TYPE`/
  `ERROR.TYPE`/`ISREF`/`N`, text functions
  (`LEFT`/`MID`/`FIND`/`SEARCH`/`SUBSTITUTE`/`CONCAT`/
  `TEXTJOIN`…), `HOUR`/`MINUTE`/`SECOND`/`WEEKNUM`/
  `YEARFRAC`, negative-fraction date serials, wildcard
  criteria over empty/space text, blank criteria via
  references, and caps on `FACT`/`COMBIN`-style big-integer
  blowups and criteria-pair grids. Nonprofit, agriculture,
  education, energy, transport, medical-operations,
  manufacturing (parenthesised units, fraction-scale
  tolerance, unit-cost components), retail, hotel and
  insurance KPI shapes reconcile in English and Chinese.
  Hidden-column intervals no longer expand per column.
  Statistics (`MEDIAN`/`MODE`/`STDEV`/`VAR`/`LARGE`/`SMALL`/
  `PERCENTILE`/`QUARTILE`, `SUBTOTAL`/`AGGREGATE` codes
  7-19), AGGREGATE COUNTA error exclusion, AGGREGATE
  double-count/hidden-option evaluation, telecom
  per-subscriber/availability KPIs, and labelled-total
  rounding tolerance by places. Bank/securities KPIs,
  `XMATCH`/`LOOKUP`, rounding family and `XOR` included.
  Database functions (`DSUM`…`DGET`), CSV numeric exact/
  approximate lookups, HR/procurement/ads bounded KPIs,
  string-amplification and zip-streaming caps, interval/
  merge/array linearisation, and collapsed-warning counts.
  Professional/property/fitness bounded KPIs, text-function
  recognition, UPPER/LOWER full-mapping disclosure,
  INTL/DAYS360/ISOWEEKNUM/DATEVALUE/TIMEVALUE re-evaluation.
  ISFORMULA/ISNONTEXT/T, IF-over-blank, XMATCH tie-breaks,
  uncached-formula lookup keys, CF/DV guarded divisions,
  text-comparison criteria over numbers, legacy
  CEILING/FLOOR negative directions, LOG10/QUOTIENT/SUMSQ/
  SERIESSUM/MULTINOMIAL, and auto/retail/F&B bounded KPIs.
  Game/streaming, travel, delivery, SaaS and medical
  bounded KPIs, composition-vs-weighted share totals,
  identifier-sum totals, and visible-only labelled totals
  (warning, no crash). Parking/cleaning/security bounded
  rates, total labels and ID headers; FIELDVALUE and
  entity field access (`A1.Price`) disclose as external/
  unresolved instead of undefined-name false alarms;
  modern error literals (`#FIELD!`/`#CALC!`) re-evaluate;
  GROUPBY/PIVOTBY eta names, enum/arity validation and
  structural arguments; trim references (`A1.:.B10`) and
  TRIMRANGE validation; COPILOT/TRANSLATE/
  DETECTLANGUAGE/STOCKHISTORY external disclosure,
  including dead branches and labelled totals; PERCENTOF
  arity and lambda-helper eta names; ISOMITTED and LAMBDA
  optional parameters re-evaluate (omitted/empty-slot/
  supplied), illegal lambda shapes are errors;
  moving/warehouse/photo bounded rates, total labels and
  ID headers. 438 tests.

- Freeze rounds 4-5 (2026-12-26): approximate lookups treat
  a blank lookup/key as 0 and disclose unsorted binary
  searches; 2-D MATCH/XLOOKUP ranges are errors, not
  first-column reads. TEXT `#` placeholders, locale VALUE
  dates, DATEDIF MD/YD, holiday text cells, DATE year
  overflow, MOD/INT/TRUNC 15-digit snap, ROUND places
  beyond -60, CHAR/CODE locale charset and CODE(blank)
  follow Excel or disclose. Payroll subtotals, zero-rate
  sales, health-insurance premium bases, cumulative
  category columns, remaining-budget columns, dual contra
  accounts, credit-card/bank statements, inventory/WIP,
  engineering billing/retention/EAC, GPA credit weighting,
  medical claims (patient share, remaining benefit, OOP
  cap, claim matrix), SaaS NRR/GRR, net-new MRR, seats and
  trial rollforwards, and freight COD/weight/minimum-charge
  shapes reconcile in English and Chinese, with paired
  clean/cheat probes.

- Freeze round 3 (2026-12-26): real Excel files with
  docProps/thumbnail no longer flag as embedded packages;
  cross-sheet formulas re-evaluate against the other sheet
  (blank/count/criteria/lookup paths included); plain
  header/footer text passes; criteria blanks read as 0,
  SUMPRODUCT bare logicals count 0, AGGREGATE ignores
  nested AGGREGATE; row-wise small tax/discount amounts,
  rate+amount column pairs, KPI rows above a total and
  per-currency subtotal segments reconcile; semicolon
  dot-decimal CSVs, metadata/comment rows and stacked
  rates pass; M/B, Japanese △/▲ negatives and
  ‰/bps/ppm/pct scales parse; Markdown output escapes
  backslash and emphasis characters.

- Freeze round (A/B/C, 2026-12-26): repeated-subtotal and
  per-formula scans are indexed (24k-row subtotal sheet and
  20k formula chains run in seconds, not past the budget);
  CF/DV ranges iterate actual cells only; deep formulas are
  disclosed, not a crash. OOXML package validation
  ([Content_Types].xml + officeDocument relationship, decoy
  workbook parts, duplicate worksheet parts/relationship
  ids), mc:Fallback skipped, tableParts/cache/drawing/OLE/
  media/diagram/cell-image parts disclosed, column/row/named
  style inheritance and dxf format conflicts resolved,
  hidden defined names, workbook-view/calcPr/header-footer/
  sheet-view/page-setup concealment disclosed, DV
  date/custom/range-list/name-threshold rules evaluated or
  disclosed. Total/discount/subtotal vocabulary extended
  across ~60 additional languages and local variants
  (Greek, Romanian, Bulgarian, Ukrainian, Serbian, Croatian,
  Slovak, Lithuanian, Latvian, Estonian, Slovenian, Turkish,
  Persian, Urdu, six Indian languages, Swahili, Hausa,
  Yoruba, Igbo, Amharic, Nepali, Burmese, Khmer, Sinhala,
  Lao, Central Asian, Belarusian, Georgian, Armenian,
  Azerbaijani, Catalan, Basque, Welsh, Irish, Maltese,
  Luxembourgish, Albanian, Icelandic, Macedonian, Swiss,
  Bosnian/Montenegrin, Moldovan, and tax/deduction variants
  NHIL/GETFund/WHT/TDS/TCS/GST family), each with paired
  clean/flag tests.
- Freeze probe round 36 (A/B/C, 2026-12-26): a 100k-char
  label no longer hangs the checker (label regexes are
  length-capped), overflow numbers (1e999, 400-digit
  integers) exit 2 instead of silently dropping out of
  sums, emoji-decorated total labels (Total 🧮, 總計✅)
  are recognised, 勝率 is not counted as wins, identifier
  headers share one vocabulary across row totals,
  number-as-text and missing-value (房號/班級/卡號/號碼/
  Order Number/统一编号 and kin), 壓力/血壓/酸鹼值 are
  bounded metrics, two percent rows over an amount
  (Discount+Tax, GST+PST, two tax rates + 稅額) compose
  instead of reading as a share column, 天/週/秒 and
  百分點/pp convert, km/h/mph and °C/°F suffixes are
  checked (temperature affinely), --help documents exit
  codes and examples, the release workflow asserts the
  exact 11 CI job names and verifies an already-published
  release (asset set, title, sha256, attestation) instead
  of re-attesting a rebuild, and needs-info is a real
  label. Conduct reports are locked, recorded and
  deleted (GitHub cannot hide an issue). Japanese/Korean
  deductions (割引/クーポン/할인/쿠폰) deduct, simplified
  labels fold to traditional (优惠券/总计/金额合计), CI
  demo guard runs under bash with UTF-8 on Windows,
  CHECK_CODES is the single source for the checks table,
  and the zip guard verifies exact namelist, modes and
  per-file hashes. French/German/Spanish/Portuguese/
  Italian/Dutch deductions, subtotals and tax-excluded
  totals (Remise/Rabatt/Descuento/Desconto/Sconto/
  Korting, Sous-total/Zwischensumme/Subtotale/
  Subtotaal, hors TVA/ohne MwSt/sin IVA/exclusief BTW)
  compose, and the GitHub Action probes for a usable
  Python instead of trusting a python3 stub, normalising
  any non-0/1/2 exit to 2. Russian/Thai/Vietnamese/
  Indonesian/Malay/Filipino deductions and totals
  (Скидка/ส่วนลด/Giảm giá/Diskon/Diskaun/Diskwento)
  compose without breaking homoglyph folding, and the
  pre-commit entry accepts dash-leading spreadsheet
  filenames, rejects ambiguous option abbreviations,
  and requires Python 3.9+ explicitly.
  Arabic/Hebrew/Hindi/Bengali/Tamil/Polish/Czech/
  Hungarian deductions and totals
  (خصم/تخفيض/المجموع/الإجمالي/المبلغ المستحق,
  הנחה/סך הכל/סה"כ/סכום לתשלום, छूट/कुल योग/कुल राशि,
  ছাড়/সর্বমোট/মোট/উপমোট, தள்ளுபடி/மொத்தம்/மொத்த தொகை/
  துணை மொத்தம்) deduct in amount and percent shapes, and
  the README leads with Windows (`py -3`) commands and
  prerequisites, a pinned Install section (tag clone or
  verified release zip, `--version` check, update path), and
  a limitations summary up front (clean ≠ audit, encrypted
  workbooks unsupported, cross-sheet stale values, no
  config/suppression). Polish/Czech/Hungarian totals
  (Razem/Do zapłaty, Celkem/K úhradě/Mezisoučet,
  Összesen/Végösszeg/Fizetendő/Részösszeg plus unaccented
  spellings) and discounts (Rabat/Upust/Zniżka, Sleva,
  Kedvezmény) compose in amount and percent shapes.
  Finnish/Danish/Norwegian/Swedish totals and discounts
  (Alennus/Yhteensä/Välisumma/Maksettavaa, Delsum/I alt/
  At betale, Totalt/Å betale, Delsumma/Summa/Att betala)
  compose, including tax-excluded totals (ilman ALV,
  ekskl. moms/mva, exkl. moms).
  The promotion baseline no longer asks for competitor
  traffic (the traffic API needs push access; competitors
  are stars/forks/watchers only, views/clones are
  GridGumshoe-only) and snapshots weekly (+7/+14/+21/+30)
  inside the 14-day retention window; the competitor
  benchmark summary now matches upstream (samples overlap,
  earlier labels guided improvements, 77% recall found at
  the faulty cell).
- Freeze probe rounds continued (A/B/C, 2026-12-26): rate +
  amount pairs (tax/discount/interest) no longer double-count,
  ID/coordinate columns (統編/緯度) are non-amount, Chinese
  payroll/budget direction words (扣薪/勞退自提/已執行/剩餘/
  折扣後金額) compose, bare Issued deducts only under a
  closing inventory, kg/lb, ft/in, km/mi, L/gal and 坪/m² convert across systems,
  single-character Chinese money (壹元/拾元) parses, parallel
  currency columns (USD beside TWD) are not double-counted,
  a formula returning "" above a Total no longer crashes,
  renamed drawing/slicer/customXml parts are disclosed via
  relationship/content types, recursive LAMBDA is not a
  circular reference, demo stdout is exact-guarded in CI,
  and rule-ledger/applicability classifications agree.
- Freeze probe rounds (A/B, 2026-12-26): IFNA no longer
  swallows a VLOOKUP/HLOOKUP index past the table (#REF!),
  SUBTOTAL/AGGREGATE COUNTA counts a formula returning "",
  formula text coercion is strict Excel ("一千"/"$5K"/
  "1,200*"/"1200CR" are #VALUE!, not CSV money amounts),
  INDEX with an omitted column on a 2-D range returns the
  whole row, date serial 0 is 1900-01-00 and negative
  serials are #NUM!, TIME arguments over 32767 are #NUM!,
  ROUND with large places and flat 1000-term formulas no
  longer crash, COUNT ignores direct text, AND/OR ranges
  propagate error cells, KPI series columns (Cumulative/
  Median/Peak/Unique/Subtotal) and bare KPI headers
  (Conversion Rate, Margin, Change %, Unit Price and
  camelCase/Chinese variants) verify as bounded/running
  metrics instead of row sums, a tax row whose label
  carries the rate ("Tax 5%,15") is the computed amount,
  and `&` concatenation keeps Excel's 15-significant-digit
  General text. Later freeze rounds: domain totals that are
  not sums verify by their formula (league points 3W+D/2W+D,
  chargeable weight max(actual, volumetric), calories
  4/4/9/7, invoice unit price × quantity, enterprise value,
  COGS, net written premium), ESG totals (Total emissions/
  waste/energy/water) and bounded KPIs (OEE, PPM, TRIR,
  CPI/SPI, Total defect rate) verify against their parts,
  and COUNTIF over a whole-grid blank range is counted
  arithmetically instead of materialising billions of cells.
  Further freeze rounds: bounded-KPI vocabulary batches
  (ratio/per-unit/index/statistics/log/latency/finance/
  clinical/physical metrics, with additive count/amount
  exceptions), constant or defined-name totals are checked
  against the numbers above, conditional blank number
  formats and near-white fonts count as hidden, large
  tables check within budget via cached parsing, and
  Markdown reports escape the cell column. Final freeze
  rounds: percent-point scale for growth/reliability,
  compound-currency M/B suffixes, label scale (000s/萬元/
  百萬元/billions) in both orientations, mixed-unit header
  fallback, total-at-left rows, prefix-sum aggregates for
  running totals, SUBTOTAL/AGGREGATE filtered-row handling,
  same-colour theme/indexed hiding, merge-overlap sweep,
  and noun-phrase headers (Growth hormone, Coupon book
  sales) no longer misread as metrics or deductions.
  Latest freeze rounds: row-stub and part-label scales
  offset/inherit correctly (including triple-scale and
  plain-Total shared scale), denomination/tier/audience
  phrases (千元門票收入, Billions club, Millions of
  customers, $M&A, negation/history/threshold wording)
  are not scales while bracket/currency/tens-of-thousands
  declarations are, additive noun suffixes (Promo/Gift
  card revenue, Payment processing fees, 所得稅退稅) add
  while bare deductions still deduct, withheld deducts,
  total-at-top/net-at-left compose signed scaled parts,
  Mean/Min/Max/Overall/Combined/Year to date/Total
  payment are recognised, h/min/KB/dozen unit families
  convert, generic percent parts add instead of
  compounding, PRODUCT/AGGREGATE materialisation honours
  text/hidden filters, mixed currency is warned inside
  aggregate formulas, double-qualified same-sheet ranges
  evaluate, stale-cache tolerance is relative,
  and repeated-subtotal sheets check in linear time via
  segment slices and prefix context flags. Further
  rounds: CF dataBar/iconSet showValue=0 and DV current
  values violating literal rules are disclosed, local
  defined names are judged per sheet, non-amount headers
  （序號/排名/電話/學號） are excluded, clock in/out pairs
  compose as elapsed time, and share rounding tolerance
  scales with row count.

- Sixth probe round (A/B): 淨流出/淨流入/淨減少 and
  `Net outflow`/`Net decrease in cash` are positive
  magnitudes (inflow deducts inside a net-outflow total;
  a signed negative under a decrease label flags), in both
  column and row orientations; excluded components
  generalise (小計（未含運費）, 未含稅總計, compound
  未含運費及稅金, `Subtotal before tax`,
  `Total before shipping`); cash-flow activity labels
  (operating/investing/financing × word order × plural ×
  from/provided by/used in, 營業/投資/籌資活動現金流量)
  and `Subtotal before tax`/淨營業收入/總運費/學費總計/
  總產量/總用電量/自付總額 are anchored total labels with
  prose guards; string criteria `"TRUE"` match boolean
  and text TRUE (boolean criteria match booleans only);
  `TEXT` quoted literals keep their place, strictly
  numeric strings coerce, `General`/`@`/`h:mm`/
  `[Red]0.00`/`TEXT(TRUE,"0")` render; `XLOOKUP`
  approximate modes order text; relative defined names
  disclose instead of judging as absolute; `SUMPRODUCT`
  array conditions re-evaluate. Criteria ranges must
  share a shape, datetime/time criteria parse, `TEXT`
  serial 0 is `1900-01-00`, KPI bounded labels
  (`Total NPS`, 總轉換率） are verified against their
  parts, 支出 drains a generic 期末餘額， and
  `Gross margin`/`Net debt`/淨負債 are total labels.

- Composite GitHub Action (`action.yml`, inputs
  file/format/fail-on/python-executable, `exit-code`
  output, Marketplace-length description, Windows
  `python` fallback) and pre-commit hook
  (`.pre-commit-hooks.yaml`, `language: script`, entry
  `gridgumshoe_precommit.py` checks every staged file);
  Not listed on the Marketplace in v0.1.0 (reference by
  repo and tag).
  Both interfaces are self-tested in CI (action on Linux,
  Windows and macOS; pre-commit entry executed directly with
  multiple files, its `files` regex and executable bit
  asserted) — evidence is the CI run on the exact release
  commit, recorded in QUEUE.md at freeze. The
  release zip includes `action.yml`,
  `.pre-commit-hooks.yaml` and `gridgumshoe_precommit.py`
  (verified against the `git archive` listing at freeze).
- Fifth probe round: `LEN`/`CODE` count UTF-16 code units; unrecognised `TEXT` formats (fractions, scaling commas, locale brackets, date+time) disclose instead of erroring; `SUMIF`/`SUMIFS`/`SUMPRODUCT`/`SUBTOTAL(9)`/`PRODUCT` double-counted subtotals are flagged (excluding criteria and nested `SUBTOTAL` stay clean); unused defined-name chain rot and CF/DV volatile/hyperlink via defined names are reported; sheet-qualified local names resolve; hidden rows inside `MEDIAN`/`STDEV`/`AGGREGATE`/`COUNTIF`/`COUNTA` and peers warn; Paid/Deposit deduct only against invoice bottom lines; `Overall total`, score totals, `Total count/weight/hours`, underscore labels (`total_amount`, `closing_balance`) and `Period-end`/期末員工 closings are recognised.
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

- Probe round 2026-12-26 15:22 (5 P1 + 2 P2): year/quarter
  and percentile headers (`item,2023,2024,Total`,
  `item,Q1,Q2,Q3,Q4`, `P50/P90/P99`) are no longer treated
  as total rows/columns, while row-direction statistic
  summaries (a `P90` row) and real `Total` rows/columns are
  still checked; coordinate-only self-references
  (`ROW(A1)`, `COLUMN(A1)`, `FORMULATEXT(A1)`,
  `CELL("address",A1)`) are not circular, while
  `CELL("contents",A1)` and value cycles still are;
  per-row `SUMIF` helper columns no longer rescan the
  whole range per row (exact memo + group index +
  double-count cache: 2,000 rows ~47s → ~6s, distinct
  categories included); legacy-encoding detection scans
  the full text for total labels, so a GB18030/Big5/
  Shift_JIS/EUC-KR label after long ASCII filler is not
  decoded as mojibake and reported clean; a single CSV
  field over 4 MiB exits `2` instead of amplifying memory
  (~12x), and delimiter sniffing honours the same cap so
  semicolon files with long notes still parse; a closed
  stdout pipe exits `2` per the documented contract
  instead of 141 (SIGPIPE).
- Fourth probe rounds A/B/C (2026-12-26): `DATE` overflow
  in Excel's calendar (`DATE(1900,1,60)` = serial 60,
  `DATE(1900,2,30)` = 61, `DATE(1900,3,0)` = 60,
  `DATE(99,1,1)` = 1999-01-01); `COUNTIF` wildcard
  criteria (`"5*"`, `"*5"`) match text only (Excel
  semantics; CSV text cells count, the number 55 does
  not) and are never parsed as numbers; labelled-subtotal double
  counting across additive terms (`SUM(B1:B2)+SUM(B3)`,
  `SUM(B1:B2)+B3`, nested `SUM`, subtotal above/left of
  its inputs) while subtractions and next-segment sums
  stay clean; external references without an extension
  (`[Book]Sheet1!A1`, `[Book.ods]…`) warn `external-link`
  once, with no duplicate undefined-name noise; lazy
  string selectors (`IF("TRUE",…)`, `CHOOSE("1",…)`,
  `IFS("TRUE",…)`) select their branch and `SWITCH`
  string probes are not coerced; `LET` bindings are
  evaluated and are not magic numbers; defined-name
  chains resolve iteratively with memoisation (no depth
  cap, no quadratic CF/DV rot recomputation); closing
  rollforward outflows include Left/Done/Completed/
  Resignations/Terminations/Resolved/Closed/取消/完成，
  and `Closing balance USD`, 期末會員數/訂單/現金餘額
  close like their bare forms. The pre-commit wrapper
  canonicalises option spellings (`--format JSON`,
  `--form json`) so multi-file JSON always exits 2, CI
  self-tests the action on Linux/Windows/macOS including
  unreadable (exit 2) and `fail-on: never`, and both CI
  and the release workflow assert the exact 20-file zip
  allowlist and the wrapper's executable mode.
- Third probe rounds A/B/C (2026-12-26): wildcard escapes
  (`~*`/`~?` literals, values containing `*`/`?`, XLOOKUP
  `~` escaping); non-bare defined-name chains of any length
  without warning floods or quadratic time; lazy-branch
  selectors (`CHOOSE(1.9,…)`, `SWITCH("a",…)`, `IFNA`
  fallback) with latent rot in dead branches still
  reported; serial-60 (fictitious 1900-02-29) across
  WEEKDAY/EDATE/EOMONTH/DATEDIF/NETWORKDAYS/WORKDAY/VALUE/
  TEXT month and weekday names; one external cause reported
  once; `SUM(A1:A3)+A2` double counting; closing anchors
  limited to the same segment, label column and figure kind
  (prose such as Closing remarks/去年餘額已結清/期末會議
  never anchors or closes; 月初/季初 anchors added;
  期末庫存/結存/ending inventory and remaining budget gated
  consistently); weighted averages verified exactly over
  their own segment with any candidate qty/price pairing,
  bounds-only otherwise, single-part KPI/bounds checked;
  share-column Tax/Shipping percents add as composition
  components. The pre-commit hook matches by `files` regex
  (identify has no xlsx/xlsm tag), its entry is executable
  and self-tested directly in CI, and the wrapper rejects
  unknown options and multi-file `--format json` with
  exit 2 instead of breaking its contract.
- Second probe rounds (2026-12-26): percent-column
  classification (Tax % rows, KPI margin/growth columns,
  row share tables, parenthesised percents, share
  tolerance by written scale), balance-sheet/quarter/
  inventory/salary labels and directions, 3D references,
  sign-specific hidden formats, exact-lookup type
  strictness, AND/OR text handling, empty-cell
  comparisons, date criteria, text-result formulas,
  EDATE 1900, error propagation (COUNT vs SUMPRODUCT/
  SUMIF), VALUE/LEN strictness, CF/DV unknown-function
  and external-book rot, out-of-grid references,
  LET/LAMBDA bound names, and CSV delimiter sampling.
- Closing probe round (2026-12-26): a Total value shifted
  one column right (single and stacked tables, row totals)
  is checked against its own column; full income
  statements (Revenue/COGS/Gross profit/SG&A/Operating
  income/EBIT/EBITDA/Pretax/Net income, 營業收入…本期淨利）
  compose by segment in both orientations; share-percent
  columns add instead of compounding; KPI totals (Peak,
  Total unique/distinct, Cumulative, Median, average/ratio
  metrics) verify against their parts; Closing/Ending/
  Month-end balances reconcile with an opening anchor;
  `headerRowCount=0` tables, duplicate defined names/
  sheets/tables, CF/DV broken formulas (including x14
  extLst, quoted sheet names, invalid dxfId/operator),
  IFNA error-kind and true lookup misses, deeply nested
  formulas, WEEKDAY return types, WORKDAY/NETWORKDAYS
  holidays, DATE overflow and the 1900 leap bug, TIME
  wrap, CSV title-row delimiter sniffing, invalid 0xFF
  bytes, REGISTER.ID/RTD/EXEC/GOOGLEFINANCE injection,
  cross-sheet table references, and empty-row resource
  caps are handled as documented in README limitations.

- Direction model unified across column and row totals:
  dual taxes add on one base (never compounded), discount
  shrinks the tax base, cumulative subtotals replace rather
  than add, stacked tables restart at their header,
  `excl. tax/VAT/shipping/discount` excludes the component,
  and one shared vocabulary signs amount/percent/rate shapes
  (credits, markdown, shrinkage, retention, COGS under gross
  profit, returns into inventory vs out of gross sales,
  positive allowances, payment/gift-card deductions).
- Rate cells: qualified rate columns (interest/markup/
  surcharge/fee/tax rate, Chinese 折讓率/優惠率/退款率) are
  percents at any magnitude and never multipliers; bare
  fractional tax is a rate.
- `IFERROR` no longer downgrades broken references, external
  links, circular/volatile/indirect faults or broken defined
  names; Chinese sheet qualifiers and undefined names in dead
  branches are reported; conditional-format formula
  thresholds, data-validation missing sheets/names, table
  autoFilters, broken hyperlinks and multi-argument
  double-counted subtotals are no longer silently clean.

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
  2M cells, 10k zip entries, 1,024 worksheets, 100k defined
  names; formulas over 8,192 characters warn unresolved) so
  untrusted files are bounded (peak memory can still exceed
  the decompressed cap by XML-tree amplification; see
  SECURITY.md); over-cap input
  exits 2, never a truncated clean.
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
  labels; `Closing balance`／期末餘額 reconciles only with a
  same-kind opening anchor in the same block and is a
  disclosed non-label without one. Loading plus checking share a 55-second budget
  (exit 2, never a partial clean).
- Probe rounds A/B/C (2026-12-26): English salary summaries
  (gross salary/pay, bare tax, labor/health insurance,
  pension, 401(k) → net pay) and `Net sales`/`Gross sales`
  labels check correctly in both orientations, while expense
  and invoice tax/insurance rows still add; defined-name
  cycles through expressions, `SUM(...)` and sheet-qualified
  names are `circular-reference` errors (a diamond through a
  cell reference is not a cycle); a bare `-` in a numeric
  column warns `missing-value` while accounting `$-` stays
  zero; cross-sheet whole-column/row references to a missing
  sheet (`Missing!A:A`, `Missing!1:1`) are broken references;
  a shared-formula follower with no master, an empty `<f/>`
  and an error cell with no value exit `2` as corrupt;
  `HYPERLINK` targets of any scheme (`file:`, `mailto:`, UNC)
  warn `external-link` (internal `#A1` anchors do not);
  hidden formula/text-number cells count for
  `hidden-in-aggregate`; horizontal `SUM` over a subtotal
  column warns `double-counted-subtotal`; duration totals
  are segmented like numeric totals; a total-at-the-top
  message says "below"; the 55-second budget covers loading
  plus checking (including the cycle graph), formulas over
  8,192 characters warn `unresolved-reference`, and sheet /
  defined-name counts are capped; `--format json` bad-argument
  errors honour the argv passed to `main()`, `--form`
  abbreviations and a case-typo'd `JSON`. The row-total
  `total-mismatch` warning variant is documented in the
  README severity table, and AI assistance is disclosed in
  the README and CONTRIBUTING.
- Further probe fixes (2026-12-26): multi-subtotal signed
  summaries compose every subtotal (not just the last)
  before discount/tax; a bare `0.5` tax/discount row is an
  amount, not 50% (only `%`/percent-format/rate labels are
  rates, and xlsx percent formats are now read); dual taxes
  (GST+PST) apply to the subtotal without compounding while
  tax after a discount applies to the discounted base;
  commission/rebate percent rows compose; inventory returns
  add back to stock and damaged/spoilage deduct; row totals
  apply their formula's scale/offset and
  qty × price − discount + tax amounts; `Total Amount USD`
  is a row-total header. `SUBTOTAL(101-111)` ignores hidden
  rows only (hidden columns still count, in evaluation and
  in `hidden-in-aggregate`); `SUM` over a nested `SUBTOTAL`
  plus its inputs warns `double-counted-subtotal`;
  defined-name chains to a broken/external target report
  the break, and unused broken/external names warn once;
  native external hyperlink relationships warn as unread
  content; CSV `CALL`/`IMPORT*`/`IMAGE` formulas warn
  `formula-injection`; workbook XML with DOCTYPE/ENTITY
  declarations and duplicate zip parts exit `2`.
- More probe fixes (2026-12-26): filtered-out rows are
  excluded by `SUBTOTAL` under every code, and nested
  subtotals reached through a defined name or parentheses
  are skipped like direct ones; a number hidden inside a
  merged range (not the anchor) warns, and a vertically
  merged Total label checks the total on its last row;
  Chinese defined names participate in name-cycle
  detection; conditional-format rules that can hide values
  but cannot be evaluated (non-`cellIs` types) warn as
  unread content, whole-column/row `sqref`s are honoured,
  and indexed-white fonts hide like RGB white; data-
  validation formulas with broken/external/indirect targets
  warn as unread content; computed or concatenated
  `HYPERLINK` targets warn `external-link` (literal internal
  anchors stay clean); an overlong formula still surfaces
  `#REF!`/injection findings alongside the unresolved
  warning.
- Percent/row probe fixes (2026-12-26): `100%`/`150%` row
  rates are not divided by 100 again; row multi-subtotal
  summaries compose every subtotal; qty × price − discount
  amount + tax% composes; salary tax% deducts from gross
  pay before amount deductions, Medicare/Social Security/
  FICA deduct in a gross→net context while salary-expense
  lists still add; HST/QST/delivery/handling/cashback
  percent rows compose in both orientations; inventory
  usage/write-offs/transfers-out deduct and ending
  inventory is a total label; `Gross pay`/`Gross profit`
  (COGS deducts), `Total amount due` and
  `Total incl. tax`/`Subtotal excl. tax` are labels;
  percent-formatted xlsx cells are row rates even without
  a `%` header, and a quoted `"%"` format is not a percent
  format.
- Filtered/manual hidden rows are indistinguishable in the
  file, so `SUBTOTAL` over them warns `unresolved-reference`
  instead of guessing; UTF-16 DOCTYPE/ENTITY workbook XML
  and workbook relationships are refused like UTF-8;
  data-validation `formula2`, conditional-format expression
  rules, and rich-data/metadata/custom-UI/web-extension
  parts warn as unread content; an outer `SUBTOTAL` over a
  labelled subtotal no longer warns double-counted, and a
  computed `SUBTOTAL` code (`100+9`) is honoured for the
  hidden-row warning.
- Reports are written as UTF-8 even on a Windows console
  defaulting to cp1252; piping into `head` does not end in a
  BrokenPipe traceback; `--format json` errors are parseable JSON
  on stdout (the human line is on stderr).
- Sparse-sheet performance: checks iterate only cells that exist,
  so a stray value in XFD1048576 or a `SUM` over the whole grid
  does not hang the tool; aggregates depending on formula cells
  without cached values are re-evaluated when resolvable and warned as unresolved otherwise.
