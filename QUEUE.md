# Queue

Open tickets from the read-only A/B/C probe rounds and the
publish-day checklist. Fixed items move to CHANGELOG.md.

Decision (2026-12-25): this file stays in the public repo
for transparency — it contains no secrets or personal data —
but is excluded from the release zip via `export-ignore`
in `.gitattributes`, along with `tests/`, `.github/` and
`docs/`. The zip is the user-facing surface only.

## Current freeze definition (2026-12-27, supersedes below)

Freeze = 1 clean probe round inside the probe boundary
below plus A-level findings cleared (邊界內 1 輪乾淨 +
A 級清零). "Clean" means 0 new A-level findings in that
round; B/C findings go to the queue, keep being fixed,
and do not reset the freeze. All older "freeze reset",
"two consecutive clean rounds", and historical test-count
notes below are historical records only, not the current
gate (QUEUE historical numbers never block a release).

## Probe round 2026-12-26 15:22 — resolved

All 5 P1 + 2 P2 fixed with regression tests
(ProbeRound20261226_1522); details in CHANGELOG.md
"Fixed". Not frozen yet (historical note: the
2-consecutive-rounds freeze definition here is superseded
by the current definition at the top of this file), plus
the billing-blocked private CI decision (nowpa).

## Probe boundary (nowpa, 2026-12-27 10:08, v0.1.1 freeze)

Known P1s keep being fixed from this queue (none deleted).
v0.1.1 is blocked only by A-level findings: P0, crash
(traceback / wrong exit code), timeout without exit 2, or
core false-clean. The timeout class is capped by the
watchdog hard exit 2 (55s budget + 5s grace);
individual performance P1s below remain queued
optimisations for v0.1.2. Newly found formula-semantics
and label-vocabulary P1s go to the v0.1.2 queue and do not
reset the v0.1.1 freeze. Freeze = 1 clean probe round
inside this boundary (0 new A-level findings) plus
A-level findings cleared (A-line clean 08:22/08:52/09:22
rounds; B/C findings in those rounds are
vocabulary/performance queue items).

## Open (roadmap, not release blockers)

- [ ] P2 (2026-12-26 freeze probe): division-composed
  ratio bottom lines (Current ratio = current assets /
  current liabilities, EPS, debt-to-equity, zh 流動比率/
  每股盈餘) are not verified; a wrong ratio passes. They
  are bounded-KPI vocabulary today, not composed totals.
  Needs false-positive evidence before shipping.
  餘項（2026-12-27 銷帳審計）：除法組成比率（Current ratio/EPS/流動比率等）未驗證，需 false-positive 證據；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。

- [x] 156-rule + 24-item queue: per-item ledger built at
      docs/rule-ledger.md (R001-R156 + Q01-Q24, applies /
      deferred / enterprise-off with reasons), reviewed
      2026-12-26. docs/rule-applicability.md remains the
      grouped summary only.

- [ ] Formula-pattern analysis: inconsistent formulas down a
  column, a constant interrupting a formula run, `SUM`
  stopping one row short. Needs false-positive evidence
  before shipping (README limitations disclose the gap).
  餘項（2026-12-27 銷帳審計）：公式不一致/常數中斷/SUM 少一列未實作，需 false-positive 證據；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Duplicate invoice rows, blank gaps, serial-number
  gaps, statistical outliers. Same false-positive bar.
  餘項（2026-12-27 銷帳審計）：重複發票/空白間隔/序號間隔/離群值未實作；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Data-validation and sheet-protection presence notes;
  print settings and freeze panes are out of scope.
  餘項（2026-12-27 銷帳審計）：DV/工作表保護提示未實作；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Thin packaging evaluation (PEP 723 inline metadata /
  pyproject / PyPI / uvx) against the one-file promise,
  consistent with the other Python projects. Post-v0.1.0.
  餘項（2026-12-27 銷帳審計）：PEP 723/pyproject/PyPI/uvx 評估未做（C級分發，不擋發布）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [x] OpenSSF Scorecard: workflow added 2026-12-26
  (SHA-pinned ossf/scorecard-action, publish_results,
  SARIF upload; same pins as sibling repos). First runs
  startup_failed: the repo selected-actions allowlist
  lacked ossf/scorecard-action@* (added 2026-12-26,
  github_owned_allowed preserved). First published
  score verified 2026-12-26: 5.3 (api.scorecard.dev,
  commit e0efff0); badge added to README.
- [x] Freeze probe 2026-12-26 night: round 1 found 3 P1
  (COGS closing/opening, summary cash rollforward, bare
  working capital) and round 3 found 1 P1 (summary
  income-statement bottom lines); all fixed with
  regression tests (477 tests). Two consecutive clean
  rounds (no new P0/P1) after the last fix; ratio/EPS
  division composition recorded as P2 above.
- [x] Freeze probe 2026-12-26 21:22 found 9 new P1
  (freeze reset; the two-clean-rounds note above is
  superseded). C-line 3 fixed 2026-12-26 night
  (Shift_JIS 総計/総額 decode, labelled-total text/deep
  formula crash, missing-value quadratic scan; 481
  tests). A-line 3 resolved 2026-12-26 night (COUNTIF
  "<>x" blank already correct at HEAD, regression guard
  added; MODE.MULT array in aggregates; DAYS360 US
  Feb-end; 484 tests). B-line 3 resolved 2026-12-26
  night (", net" detail row needs gross/contra context
  to be a total; pretax label variants; continuing-
  operations bottom line en+zh incl. discontinued
  composition; 487 tests). All 9 P1 from the 21:22
  probe are fixed.
  銷帳（2026-12-27）：內文明示 All 9 P1 fixed，無餘項。
- [ ] Freeze probe 2026-12-26 22:52 found 1 P0 + 8 P1
  (freeze reset). A-line P0+P1 fixed same night
  (LN crash; explicit-range blank tail clamped;
  489 tests). B-line 3 fixed 2026-12-26 night
  (", net of ..." detail rows; Pre-tax/before-taxation/
  after-tax bottom lines en+zh; continuing/comprehensive
  variants and 停業單位損益淨額 composition; 492 tests).
  Remaining for next mainline writers,
  each needs a regression test: A3 downstream formulas
  evaluate from cached (not recomputed) upstream
  values, so a wrong-kind cached error / wrong cached
  number chain-false-alarms correct downstream caches;
  C1 wide sheet with
  >65,536 distinct text cells collapses (lru_cache
  eviction; 4000x60 breaks the 55s budget without
  exit 2, missing deadline checkpoints); C2 many
  labelled Totals are quadratic (4,000 Totals 44s);
  C3 invisible format chars U+061C/U+180E/tag chars/
  U+E0100-E01EF not stripped in normalize_label
  (false clean). v0.1.1 needs these fixed plus
  2 consecutive clean probe rounds and exact-commit
  CI green; publish queue 2026-12-27 one only.
  餘項（2026-12-27 銷帳審計）：A3 下游用 cached 值、C1 寬表 lru_cache 崩、C2 多 Totals 二次方、C3 不可見格式字元未剝除；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [x] Probe 2026-12-26 23:22 B-line 3 P1 fixed
  2026-12-26 night (cash-flow outflows deduct with
  context; equity contra deducts; bottom lines checked
  incl. liability/NCI deduction semantics; 496 tests).
  Same round fixed B-line static tickets verified by
  mainline: Treasury shares, Accumulated
  amortisation/impairment losses, Total comprehensive
  income for the year, Net current assets/liabilities.
- [ ] Probe 2026-12-26 23:52 A-line found 3 new P1
  (static trace, mainline-verified with cached-value
  xlsx; freeze stays reset): A1 IRR ignores guess and
  bracket [-0.999999,10] false-alarms multi-root
  (-100/230/-132 cached 0.1) and IRR 99 (-1/100);
  A2 SUMPRODUCT array comparison loses blank semantics
  (--(A1:A2="") with A1 blank cached 1 recomputes 0;
  blank=FALSE likewise); A3 AVERAGEA family direct
  text/bool args coerced to 0 (AVERAGEA(A1,"5",TRUE)
  cached 5.333 recomputes 3.667; "abc" should be
  #VALUE!; STDEVA/STDEVPA/VARA/VARPA same branch).
  餘項（2026-12-27 銷帳審計）：IRR guess/括號、SUMPRODUCT 空白語意、AVERAGEA 家族直接參數強制轉換；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 01:22 found 9 new P1 (freeze
  stays reset; B 00:52 fixed 50b9b69, CI green). A-line
  3 fixed 2026-12-27 night (numeric criteria match text
  numbers incl. grouped "5.0" key; exact MATCH/XMATCH/
  XLOOKUP/VLOOKUP skip error keys; NPV ignores range
  errors/logicals/text and direct logicals, periods
  kept; 508 tests). B/C tickets below remain.
  B: contra rows under "X, net" do not deduct (Current
  portion/maturities of long-term debt, Unamortized debt
  issuance costs, Inventory obsolescence reserve);
  liability rollforward signs wrong (Income tax expense
  deducts under Closing tax payable; Lease payments add
  under Closing lease liability); Royalty income deducts
  under Pretax income, 發放現金股利 adds under
  籌資活動之淨現金流入.
  C (perf, timeout 70, no exit 2): DV list full-grid
  rectangle enumeration (1.3KB, A1:XFD1048576); CF sqref
  refs x cfRule cross revalidation (1.8KB, 20k x 20k);
  TEXT() format-literal restore quadratic, uncached
  (1.4KB, 400x LEN(TEXT(1,$A$1))).
  餘項（2026-12-27 銷帳審計）：B contra/rollforward 符號與 Royalty/股利方向；C DV/CF/TEXT 效能（A已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 09:22 found 6 new P1 (freeze
  stays reset; 08:52 B x1 Loss for the year/period
  fixed this round, 551 tests; CI on 01a95be red only
  on the QUEUE freeze-round test count, stale at 548,
  fixed to 551 this round; CodeQL/Scorecard success).
  A clean round (~2,600 formula cases incl. LibreOffice
  oracle fuzz, both directions). B x3: HK cash-flow
  bottom lines 經營/投資/融資活動所得/所用現金淨額
  add outflows (correct 650/-300/200 flag 950/500/600,
  wrong values pass; en/TW variants fine); HK 虧損
  detail rows add under 除稅前溢利 （應佔聯營/合營
  公司虧損、預期信貸虧損撥備、出售物業廠房設備
  虧損、匯兌虧損、投資物業公允價值虧損； correct
  400 flags 600, wrong 600 passes; 溢利/撥回 and
  en/TW loss rows fine); insurance net premium plural
  and 收入-suffix variants unchecked (Net written/
  earned premiums, 自留保費收入， 淨保費收入 wrong
  9999 passes; singular Net written premium and bare
  自留保費 checked). C x3 (perf, timeout 70, no
  exit 2): WORKDAY.INTL day loop, no deadline/cache
  (4,850B, 600 cells x 3x WORKDAY.INTL(45000,36500,
  "1111110"), ~255k iterations/call; NETWORKDAYS.INTL
  same family); NPV over sparse million-row grid
  rebuilt per call (2,533B, 200 cells x 2x
  NPV(0,A1:A1000000), ~0.2s/call, no deadline/cache;
  XNPV same family); _format_hides_value rescans a
  ~2,004-char formatCode per cell (10,263B, 10 rows x
  16,384 styled cells, ~0.5ms/cell, no style cache,
  wide rows dodge the load deadline).
  餘項（2026-12-27 銷帳審計）：B HK 現金流底線/HK虧損明細/保險淨保費複數與收入後綴；C WORKDAY.INTL/NPV 稀疏/C formatCode 效能；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 08:52 found 6 new P1 (freeze
  stays reset; 08:22 C x1 fixed this round, 550 tests;
  CI/CodeQL/Scorecard on 4543a94 all success). A clean
  round (~2,300 formula cases, both directions). B x3:
  HK 貿易及其他應收款項總額 deducts receivables
  (correct 280 flags -220, wrong -220 passes; 合計
  variant and 應付款項總額 fine; en Total trade and
  other receivables/payables unchecked); Loss for the
  year/period fixed 09:22 round (551 tests; expense
  vocabulary listed only "Profit for the ..." in two
  places, correct -200 now passes, wrong 2200 flags); HK 總值 totals unchecked
  （資產總值/負債總值/權益總值/流動資產總值/負債及
  權益總值 and 简中 资产总值， wrong 9999 passes;
  總額 variants checked). C x3 (perf, timeout 70, no
  exit 2): DV value check iterates every sqref column
  per rule (20k rules x A1:XFD1, 9.9KB; deadline only
  checked on valued cells); _refs_in words x qualified
  spans quadratic with no deadline (900 unused defined
  names x Data!A1+...+Data!A800, 57.7KB; cell-formula
  variant also slow); defined name containing ROW()
  bypasses memoisation, recomputing a 100k SUMPRODUCT
  grid per cell (500 cells =Big, 7.8KB).
  餘項（2026-12-27 銷帳審計）：B HK 應收款項總額扣減、HK總值未查（Loss已修）；C DV sqref/_refs_in/defined name ROW() 效能；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 08:22 found 4 new P1 (freeze
  stays reset; 07:52 A x2 fixed this round, 548 tests;
  CI on b5cfe19 red only on the README/CHANGELOG/QUEUE
  test-count check, QUEUE count stale at 543, fixed to
  548 this round). A clean round (~900 probes, no new
  P0/P1). B x3: Cash and cash equivalents composition
  unchecked in en/zh-Hant/zh-Hans/HK (overdraft must
  deduct; wrong 1200/9999 pass); Net finance costs/
  income unchecked en, HK 融資成本淨額 adds finance
  income (correct 300 flags 700, wrong 700 passes),
  TW 財務成本淨額 / 简中 财务费用净额 unchecked;
  Total borrowings / Total debt / Total lease
  liabilities and Equity attributable to owners /
  Shareholders' funds / 股東資金 unchecked en/HK
  (9999 passes; zh 借款總額 already checked).
  C x1 fixed 08:52 round (550 tests): double-count
  overlapping-terms pair loop was O(T^3) -- each pair
  rebuilt _sumlike_ids() instead of reusing _sumlike;
  now reuses the set and both pair loops check the
  deadline (1024 cells x SUM(B1)+...+SUM(B185) now
  ~41s, was timeout 70 with no exit 2).
  餘項（2026-12-27 銷帳審計）：B 現金及約當現金組成、Net finance costs、Total borrowings/debt/lease 與股東權益標籤（C已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 07:52 found 8 new P1 (freeze
  stays reset; A x2 fixed 08:22 round, 548 tests, B/C remain). A x2: *IF/*IFS criteria 0 does
  not match blanks (COUNTIF(A1:A3,0) with blank+0 cached
  2 flags, wrong 1 passes; SUMIF 500 flags 300; "<=0"/
  "<1" likewise); NETWORKDAYS/WORKDAY(.INTL) holidays
  range containing text errors instead of ignoring it
  (correct 4 / 45299 flag). B x3: EBIT/息税前利润 adds
  finance income and deducts finance costs (correct 450
  flags 350, wrong 350 passes; simplified likewise);
  simplified cash-flow 流出小计 negated (correct 900
  flags -900, -900 passes) and indirect-method working-
  capital signs all add in en/HK (Increase in receivables
  / Decrease in payables must deduct; correct 600 flags
  1000); inter-segment revenue does not deduct in
  en/zh-Hant/zh-Hans/HK (correct 1000 flags 1200, wrong
  1200 passes; bare Eliminations already deducts).
  C x3 (perf, timeout 70, no exit 2): LAMBDA exponential
  recursion has depth cap only, no call budget/deadline,
  target re-parsed per call (Fib(22), 1.5KB); COUNTIFS
  100 pairs x whole-column sparse path bypasses the
  pairs x area cap (100k values, 502KB); weighted-average
  qty x price pairing uncapped, no deadline (750+750
  cols x 100 rows, 362KB).
  餘項（2026-12-27 銷帳審計）：B EBIT、简中流出小計/營運資金符號、inter-segment 收入；C LAMBDA/COUNTIFS/加權平均效能（A已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 07:22 A-line 3 new P1
  (mainline-verified; A x3 fixed 07:52 round, 546
  tests, B x3 remain; freeze stays reset): DMAX/DMIN
  with no numeric match error instead of 0 (correct
  cached 0 flags); XNPV rate <= 0 computes instead of
  #NUM! (XNPV(0,...) cached 10 passes), blank/text
  value-date pairs are skipped and paired up instead
  of #VALUE!, and fractional date serials are not
  truncated to integers as Excel specifies;
  DATEVALUE invalid days roll over instead of #VALUE!
  (DATEVALUE("2024-02-30") cached 45352 passes;
  1900-02-29 fictitious day must stay valid).
  B x3: Net operating income adds real-estate/property
  taxes instead of deducting (correct 600 flags 760,
  wrong 760 passes); nonprofit Total revenues and
  support unchecked and Change in net assets does not
  deduct Total expenses (correct 250 flags 550, wrong
  9999/1350 pass); Total finance costs/財務成本合計/
  财务费用合计 and Total income tax expense/所得稅
  費用合計 add interest income / deferred tax benefit
  instead of deducting (wrong 140 passes, correct 100;
  HK 即期稅項/遞延稅項抵免/所得稅開支總額 correct
  100 flags 140).
  餘項（2026-12-27 銷帳審計）：B Net operating income 稅額、非營利總收入/淨資產變動、財務成本/所得稅合計（A已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 06:52 found 9 new P1 (freeze
  stays reset; A x3 fixed 07:22 round, 543 tests,
  B/C remain). A x3: Analysis
  ToolPak logical scalar args coerced to 1 instead of
  #VALUE! (EDATE/WEEKNUM/MROUND/EOMONTH/WORKDAY/
  YEARFRAC basis/QUOTIENT/SERIESSUM/XNPV rate/GCD/LCM;
  .INTL weekend and DAYS360 method exempt);
  AGGREGATE fn 1-13 accepts non-reference args
  (AGGREGATE(9,4,1,2) cached 3 passes, Excel #VALUE!;
  array form 14-19 may take values); MROUND decimal
  midpoint direction (MROUND(6.05,0.1) Excel 6.0
  flagged 6.1, wrong 6.1 passes; accept either side
  or unresolved, keep MROUND(0.145,0.01)=0.15).
  B x3: HK 總資產減流動負債 deducts and is unchecked
  (correct 資產淨值 700 flags -1300, wrong -1300
  passes; subtotal 999 passes); HK 營業溢利/年內溢利/
  期內溢利/本公司擁有人應佔溢利/權益 unchecked
  (999 passes); insurance claims do not deduct and
  underwriting/保險服務結果/保险服务业绩 unchecked
  (correct pretax 200 flags 1600, wrong 1600 passes).
  C x3 (perf/memory): TEXTJOIN/CONCAT materialise all
  range args before the 32767 cap, no deadline
  (1.3KB, 400x A1:A1000000, timeout 70 no exit 2;
  300 args 53.9s RSS 2.45GB); CF _cf_index by-cell
  expansion uncapped (160k rules x 1024 cells, 941KB,
  66.5s exit 2 overshoot, RSS 1.6GB); array-formula
  ref marking rescans all cell rows per array
  (16k x ref A1:XFD1048576, 90KB, 55.6s exit 2).
  Next mainline theme suggestion: B batch (HK/insurance
  labels) or A batch (logical args, small).
  餘項（2026-12-27 銷帳審計）：B HK總資產減流動負債/HK溢利標籤/保險理賠與承保結果；C TEXTJOIN/CF/array-formula 效能記憶體（A已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 06:22 found 9 new P1 (freeze
  stays reset; 05:52 A x3 fixed 06:22 round, 537
  tests; A x3 below fixed 06:52 round, 540 tests,
  B/C remain). A x3: IPMT/PPMT per
  not truncated (per 1.9 interpolates, 12.9 errors;
  Excel truncates to 1/12); TEXT scientific format
  ignores exponent digits/sign/case and engineering
  width (0.00E+0 -> 1.23E+4, E+000 -> E+004, E-00,
  e+00, ##0.00E+00 all false-flag); COMBIN/PERMUT/
  FACT negative fractions domain-checked before
  truncation (COMBIN(5,-0.5)/PERMUT(5,-0.5)/FACT(-0.5)
  cache 1 flagged error). B x3: HK 開支/銷售成本/
  員工成本 do not deduct (營業額1000/銷售成本600/
  毛利400 flags, wrong 1600 passes; 行政開支/分銷及
  銷售開支/研究及開發開支/財務開支 same); bank net
  interest/fee subtotals unchecked and double-counted
  (Net interest income/淨利息收入/利息净收入/
  Net fee and commission income/手续费及佣金净收入
  999 passes; correct bank statement flags 390 vs
  820); simplified 营业总收入/营业总成本 (trad
  營業總收入/成本） unchecked and double-counted
  (999 passes; correct full statement flags 营业利润
  250 vs 2000). C x3 (perf/memory): cycle-graph edge
  set materialisation quadratic (7000 INDEX over
  7000 formulas, 59KB, 57.9s exit 2, RSS 3.6GB);
  exact MATCH linear scan per formula, no key index
  or deadline (2900 MATCH over A1:A100000, 17KB,
  64.5s exit 2; VLOOKUP/XLOOKUP/XMATCH same);
  MEDIAN etc re-sort per formula, no sorted cache
  (1500x MEDIAN over 50k, 438KB, 55.7s exit 2;
  STDEV/VAR sort needlessly). Next mainline theme
  suggestion: B batch (label vocabulary) or A batch
  (truncation, small).
  餘項（2026-12-27 銷帳審計）：B HK開支扣減、銀行淨利息/手續費小計、简中营业总收入/成本；C cycle-graph/MATCH/MEDIAN 效能（A已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 05:52 found 9 new P1 (freeze
  stays reset; 05:22 B x3 fixed this round, 534 tests;
  A x3 fixed 06:22 round, 537 tests;
  56d5c64 CI cancelled, not a pass). A x3: LARGE
  fractional k must ceil (2.1 -> 3rd, 0.5 -> 1st;
  AGGREGATE 14 same branch; SMALL truncates, already
  ok); NETWORKDAYS.INTL weekend "1111111" returns 0,
  not an error; AGGREGATE COUNT (fn 2) must not
  propagate range errors when options omit ignore-
  errors (COUNT itself ignores them). B x3
  (mainline-verified): 期初/期末現金及約當現金餘額
  餘額 suffix breaks the opening anchor (correct
  100+500=600 flags, closing 999 unchecked); Total
  revenues / Total operating revenue(s) / Total net
  revenue unchecked (Total revenue ok); OCI subtotal
  其他綜合損益合計 / 其他综合收益合计 / Total other
  comprehensive income unchecked. C x3 (perf, no
  deadline): _header_like_rows quadratic (list scan +
  full upward rescan per candidate, called twice;
  8000 blocks timeout 70); D-family rows x criteria
  rows quadratic (DSUM n=4000 timeout 70); MODE/
  MODE.MULT modes list membership quadratic (120k
  values timeout 70). Next mainline theme suggestion:
  B batch (label vocabulary) or A batch (small).
  餘項（2026-12-27 銷帳審計）：B 期初/期末現金餘額後綴、Total revenues 變體、OCI 小計；C _header_like_rows/D-family/MODE 二次方（A已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 05:22 found 8 new P1 (freeze
  stays reset; 04:52 B x3 fixed 05:22 round, 531 tests,
  pushed 7e138b4; 05:22 B x3 fixed 05:52 round, 534
  tests; CI 10/11 green, macos-26-intel py3.12
  red only on test_chain_performance wall-clock budget
  11.55s vs 10s, calibrated to 30s with measurements).
  A x2 (mainline-verified): NPV treats blank/text/bool/
  error entries inside a range as a 0 period instead of
  skipping them (100/blank/100 at 10% cached 173.554
  flagged 166.041; direct NPV(0.1,TRUE,100) and error/
  text args likewise); RATE solver bracket capped at
  10 (1000%/period), correct cached 19 for
  RATE(1,-20000,1000) flagged as error, guess unused.
  B x3 (mainline-verified): "Total equity and
  liabilities" unchecked (reverse order ok); simplified
  归属于母公司所有者/股东的净利润 unchecked (TW ok,
  少数股东损益 deducts); named cost/expense subtotals
  營業成本合計/銷售費用合計/"Total cost of sales"/
  "Total selling expenses" unchecked （營業費用合計 ok).
  C x3: defined names quadratic (_entity_field_spans
  rebuilds the name set per call; 8000 names 22KB
  32.8s, 20000 exit 2); labelled "total" rows quadratic
  despite the CHANGELOG claim (2000 item/total pairs
  30KB 10.0s, 6000 pairs exit 2; subtotal shape fast);
  Excel tables cubic (_sheet_tables overlap dedup scans
  tables x _seen_entries; 1000 tables 12.0s, 2000
  exit 2). Next mainline theme suggestion: B batch
  (label vocabulary) or C defined-names cache (small).
  餘項（2026-12-27 銷帳審計）：A NPV 空白/文字/布林/錯誤期間、RATE 括號上限；C defined names/標籤 total/Excel tables 二次方（B已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 04:52 found 9 new P1 (freeze
  stays reset; 04:22 A x3 fixed 04:52 round, 528 tests,
  pushed f435c9c; 04:52 B x3 fixed 05:22 round, 531
  tests). A x3: DSUM/DCOUNT computed criteria
  (criteria header not a database field + formula
  =B2>15, cache 50/2) flagged as error instead of
  per-record evaluation or unresolved; calcPr
  fullPrecision=0 (precision as displayed) correct
  cache 2.5 flagged stale 2.468 despite unread-content
  warning admitting it is unchecked; FACTDOUBLE(-1)
  and FACTDOUBLE(-0.5) cache 1 flagged error (truncate
  first, -1 is the documented exception).
  B x3 (mainline-verified): zh X淨額 detail rows
  (應收帳款淨額/存貨淨額/不動產、廠房及設備淨額/
  应收账款净额) misread as totals, correct balance
  sheets flag (en ", net" already fixed); simplified
  所得税收益 deducts instead of adding under 净利润
  (230+20 cache 250 flags, wrong 210 passes; 所得稅利益/
  所得税利益 ok); simplified 流动/非流动资产/负债合计
  subtotals unchecked (流动负债合计 999 passes; TW ok).
  C x3: mixed-currency loop rescans range per formula
  with no deadline/bounds cache (8000 SUM over
  A1:A10000, 131KB, 23.6s; ~40k formulas >70s no
  exit 2); hyperlink named-location x sheets_meta
  linear scan (1024 sheets, 240k hyperlinks, 310KB,
  25.3s; ~700k >70s no exit 2); legacy-encoding CSV
  decode scoring full-file x15 candidates, no deadline
  inside score (20MB 20.3s RSS 320MB; 40MB timeout 30
  RSS 564MB).
  餘項（2026-12-27 銷帳審計）：A DSUM 計算條件、fullPrecision=0、FACTDOUBLE 負數；C 混合幣別/hyperlink/legacy CSV 效能（B已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 04:22 found 9 new P1 (freeze
  stays reset; 03:52 C x3 fixed this round, 525 tests,
  pushed 23a4ffb; A x3 fixed 04:52 round, 528 tests).
  A x3: *IF/*IFS wildcard "*" does not
  count formula "" cells (COUNTIF cache 2 flagged 1,
  wrong cache 1 passes; COUNTIFS/SUMIF/AVERAGEIF/
  SUMIFS/"=*"/"<>*" same branch, MINIFS/MAXIFS and
  wildcard lookups ok); criteria with empty operand
  (">"/"<"/">="/" <=") match every non-blank cell
  instead of text-only vs "" (COUNTIF ">" over
  0/5/"x"/-3 cache 1 flagged 4; triggered by
  ">"&blank-cell); MOD lacks Excel #NUM! cap at
  n >= d*1125900000000 (MOD(1125900000000,1) cache 0
  passes, Excel is #NUM!).
  B x3: Total equity after Total debt misread as a
  total of the debt row (capitalization bridge
  1000/800/1800 flags B3; other Total->Total
  adjacencies clean); zh-TW investing outflows
  取得不動產、廠房及設備/取得採用權益法之投資/
  取得無形資產/購買無形資產 add instead of deduct
  under 投資活動之淨現金流入（流出） (購買 PP&E and
  取得子公司股權 already deduct); simplified-Chinese
  库存股 does not deduct under 所有者权益合计/
  股东权益合计 (TW 庫藏股 ok; 归属于母公司所有者
  权益合计 unchecked) and zh 遞延所得稅資產淨額/
  递延所得税资产净额 deducts its gross row too
  (500/100/400 recomputes -600; EN net form ok).
  C x3: SUMPRODUCT array & has no 32767 cap (4KB file,
  500 shared 32767-char cells, 22.5s/RSS 192MB exit 0;
  20000 rows >30s RSS 1.1GB; Excel #VALUE!); XML
  attribute count uncapped (2M attrs on one element,
  4.5MB zip, 12.1s RSS 646MB exit 0; element/depth caps
  and deadline never fire inside one element; junk
  element tree scans also lack deadline); COUNTIF
  wildcard over long text rebuilds tokens per cell
  with no deadline in the matching loop (2.5KB, 200
  shared 32767-char cells, 4.6s; ~4000 cells >70s
  without exit 2).
  餘項（2026-12-27 銷帳審計）：B Total equity 誤讀、zh-TW 投資流出、简中库存股/遞延所得稅資產淨額；C SUMPRODUCT/XML 屬性/COUNTIF wildcard 效能（A已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 03:52 found 9 new P1 (freeze
  stays reset; 03:22 C x3 fixed that round, 521 tests,
  CI on 381fc6e; 03:52 C x3 fixed 04:22 round, 525
  tests, plus RANGE_REF multi-letter column truncation
  found while reproducing). A/B x3 below remain. A x3 false alarms: SUBTOTAL does not
  ignore nested AGGREGATE (skip_aggregate only on the
  AGGREGATE path; cached 30 flagged 40); annuity
  functions reject rate <= -1 wholesale (FV(-1,2,-100)
  cached 100; PMT/IPMT/PPMT/NPER/NPV same branch, only
  true division-by-zero should error); fractional-
  second time text not coercible (VALUE("12:30:45.5")
  / arithmetic / HOUR error, TIMEVALUE already ok).
  B x3: rollforward anchors miss Beginning/Ending MRR
  and Opening/Closing allowance for credit losses
  (wrong ending passes); simplified-Chinese 坏账准备/
  存货跌价准备/固定资产减值准备 do not deduct and
  税金及附加 adds under 营业利润 (correct values flag);
  excise/collected sales tax and 銷項稅額 add under
  Net revenue/營業收入淨額 (correct 920 flags 1080).
  C x3: sparse huge VLOOKUP range rebuilds range_grid
  per cell, no cache/deadline (100 cells A1:B500000
  4.1KB timeout 30 no exit 2); merge assignment
  expands merges x rows (8000 merges 84KB 14.6s
  RSS 595MB, memory before deadline); unknown XML
  encoding crashes traceback exit 1 (LookupError not
  caught in _xml_fromstring/main; must exit 2).
  餘項（2026-12-27 銷帳審計）：A SUBTOTAL 巢狀 AGGREGATE、年金 rate<=-1、毫秒時間文字；B rollforward 錨點、简中準備扣減、銷項稅額（C已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 03:22 found new P1 (freeze stays
  reset; 02:22 A ht-hidden + 02:52 A finance-type/255
  fixed this round, 518 tests; 02:52 A trailing-space
  criteria are Excel semantics -- Excel ignores trailing
  spaces, Calc does not -- kept, regression-guarded).
  A x2: MIN/MAX/AGGREGATE prefix-segment recompute only
  reads c.number, missing resolved uncached-formula
  values and CSV imported date serials (MIN over
  uncached 5 + 7 cached 5 false-alarms 7, cached 7
  false-cleans; CSV MIN/MAX over dates error);
  AVERAGEA/STDEVA/VARA range branch likewise skips
  uncached formula upstreams (cached 6/1.41421/2
  false-alarm).
  B x3: rollforward deductions add (Unused amounts
  reversed under Closing provision; 收現/收回应收账款
  under 期末應收帳款/期末应收账款; 固定资产处置 under
  期末固定资产）; standard bottom lines unchecked
  (retained-earnings rollforward with Net loss/淨損/
  净亏损 en+zh+简中； 简中 cash-flow 经营/投资/筹资活动
  产生的现金流量净额 + 现金及现金等价物净增加额/期初/
  期末余额； Gross margin/毛利润）; Beginning/Ending
  cash balance not rollforward anchors (Net increase in
  cash misread as a total of the opening row).
  C x3 fixed 2026-12-27 03:52 round (numeric row loop
  deadline every 512 rows + check_sheet index loop;
  duplicate table rel targets deduped + deadline;
  corrupt ZIP_LZMA exits 2; 521 tests).
  餘項（2026-12-27 銷帳審計）：A MIN/MAX/AGGREGATE 與 AVERAGEA 家族漏未快取公式值；B rollforward 扣減/底線未查/cash balance 錨點（C已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 02:52 found new P1 (freeze stays
  reset; 02:22 B-line fixed 9c08d9f, 514 tests; CI red
  only on QUEUE test-count claim, fixed with this entry).
  A x3 (LO oracle): *IF/*IFS criteria strip trailing
  spaces (COUNTIF "apple" over "apple " cached 0
  recomputes 1; wildcard and reverse too); 255-char
  limit unmodelled (COUNTIF/SUMIF criteria >255 cached
  0 recompute count; MATCH/VLOOKUP >255 should be
  #VALUE!/unknown, XMATCH exempt); financial type
  non-0/1 extrapolated (PMT/FV type=2 or 0.5 must
  normalise to 1; PV/NPER/RATE/IPMT/PPMT same branch).
  A watch: MATCH match_type 0.5/-0.5 sign semantics;
  VALUE/DATEVALUE yearless date unresolved.
  B x3: rollforward additions deduct (Opening
  provision/Charge for the year, Opening allowance/
  Bad debt expense, 期初禮券負債/本期售出禮券）;
  rollforward movement signs (Shares issued deducts
  under Closing shares, Revenue recognized adds under
  Closing backlog, 處分資產轉出累計折舊 adds under
  期末累計折舊）; standard closings unchecked wrong
  passes (contract/warranty liability en+zh, 期末商譽，
  自由現金流量）.
  C blocked by execution-risk check; static candidates:
  DV list linear membership x deadline interval (mainline
  scaled check: 100k list x 500 cells 4.6KB 1.25s, so
  4M x 1024 cells overshoots 70s before deadline check;
  set() + shorter interval); nested conditionalFormatting
  subtree rescan; CF global ranges x cells full scan in
  cell loop without deadline.
  餘項（2026-12-27 銷帳審計）：B rollforward 新增/移動符號、標準結尾未查；C DV/CF 靜態候選；A watch 兩項（255/財務 type 已修、尾空格為 Excel 語意保留）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-27 02:22 found 6 new P1 (freeze
  stays reset; B-line 3 fixed 02:52 round, 514 tests;
  A/C below remain). A: small row height
  (ht<=5pt, no hidden attr) treated as hidden in
  SUBTOTAL(109)/AGGREGATE recompute (cached 60
  false-alarms 40, cached 40 false-cleans; separate
  warning heuristic from recompute hidden set).
  B (fixed 02:52): zh/en equity rollforward total
  labels anchor; 其他利益及損失淨額 signed detail;
  Adjusted EBITDA add-backs add.
  C (perf, timeout 70, no exit 2): table overlap
  check cubic (2,400 tables, 540KB; list dedupe
  O(T^3), no deadline); sharedStrings rich-text
  nested r/rPr subtree rescan (4.9KB, 170 layers x
  900k leaves; color/sz direct children only).
  C watch: formula-cycle DFS path.index quadratic,
  50k chain exit 2 overshoots budget ~13s.
  餘項（2026-12-27 銷帳審計）：C 表格重疊三次方、sharedStrings 巢狀重掃；C watch cycle DFS（A/B已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [x] Probe 2026-12-27 01:52 A-line 3 P1 fixed
  2026-12-27 night (TIMEVALUE overflow carries mod a
  day, 13:00 PM stays #VALUE!; HOUR/MINUTE truncate
  fractional seconds, only SECOND rounds;
  DCOUNT/DCOUNTA omitted field counts matching
  records; 511 tests). B/C lines were blocked by
  execution risk check that round, re-probed 02:22.
  C watch (static only, unverified): CF/DV formula
  _fault_scan nested-IF rescan; rels ContentType
  re.split per needle; nested headerFooter/sheetView
  subtree rescan.
- [x] Probe 2026-12-27 00:52 B-line 3 P1 fixed
  2026-12-27 night (charges/costs/write-down deduct from
  income; Total sales/營業收入總額 anchors Net sales/
  營業收入淨額； plural Purchases of property deducts
  from FCF/investing; 505 tests). A/C tickets below remain.
- [ ] Probe 2026-12-27 00:52 A/C tickets (freeze
  stays reset).
  A: *IF/*IFS "<>" criteria excludes error cells
  (COUNTIF "<>" over #DIV/0!/5/blank/x cached 3
  recomputes 2; SUMIF/AVERAGEIF/COUNTIFS/SUMIFS and
  "<>5" likewise, MINIFS/MAXIFS already include);
  IPMT/PPMT type=1 wrong from period 2 (IPMT(0.01,2,12,
  -1200,0,1) cached 10.9444 recomputes 12.1094);
  YEARFRAC basis 1 denominator wrong for <=1y crossing
  a year boundary (2023-01-01 to 2024-01-01 cached 1
  recomputes 0.998632; denominator 365/366, average
  only over >1y).
  C (perf, timeout 70, no exit 2): SEARCH wildcard regex
  exponential backtracking (119B CSV, 8x *a+b over 80 a's;
  use the linear wildcard matcher); mc:Fallback
  parent.remove() quadratic (500k Fallback, 12KB xlsx;
  filter children once per parent); nested extLst/
  sparkline subtree rescan (240 layers x 900k nodes,
  7.9KB xlsx; outermost only / deadline check).
  餘項（2026-12-27 銷帳審計）：A *IF <> 排除錯誤格、IPMT/PPMT type=1、YEARFRAC basis1 分母；C SEARCH regex/Fallback/extLst 效能；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [x] Probe 2026-12-27 00:22 B-line 3 P1 fixed
  2026-12-27 night (sales/purchase discounts deduct,
  purchase discount earned still adds to income;
  simplified-Chinese bottom lines checked incl.
  归母净利润/负债和所有者权益总计； impairment reversal
  adds back, before-impairment base composes signed;
  502 tests). A/C tickets below remain.
- [ ] Probe 2026-12-27 00:22 found 9 new P1 (freeze
  stays reset). A: timestamp text coercion (=A1+0 /
  TIMEVALUE / HOUR on "2024-02-29 12:00" error instead
  of 45351.5/0.5); D-family bare text criteria are
  begins-with, not exact (DSUM "ap" cached 30 recomputes
  0; "???" likewise); text comparison uses codepoint
  order, not Excel locale collation ("é"<"f" cached TRUE
  recomputes 0; COUNTIF/MATCH likewise; downgrade to
  unresolved if locale unknown). B: Sales/Purchase
  discounts do not deduct (Net sales 950 false-alarms
  1050; Net purchases likewise); simplified-Chinese
  bottom lines unrecognised (营业利润/净利润/归母净利润/
  负债和所有者权益总计 missed, 营业外支出 not deducted;
  normalize 净->淨 kills the 净利润 pattern; README.zh-TW
  claims simplified support); impairment-loss reversal
  deducts instead of adding (en + 資產減損迴轉利益).
  C (perf, timeout 70, no exit 2): styles xf loop x long
  formatCode uncached/no deadline (2KB); nested
  <drawing> subtree rescan quadratic (14KB); nested
  <dataValidation> subtree rescan quadratic (21KB).
  Watch: package .rels 1M relationships 65s, no deadline.
  餘項（2026-12-27 銷帳審計）：A 時間戳文字、D-family 前綴條件、文字 locale 排序；C styles/drawing/dataValidation 巢狀重掃 + watch .rels（B已修）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [x] Probe 2026-12-26 23:52 C-line 3 P1 fixed
  2026-12-27 night (linear CSV run scan; <col> styles
  resolved once per column; merge overlap neighbour
  sweep + out-of-grid merges excluded; 499 tests).
  Original finding: C-line found 3 new P1
  (all perf, timeout 70 killed, no output; freeze stays
  reset): C1 CSV field-cap pre-scan regex quadratic —
  two 3.9M-char fields (7.8MB) hang past the 55s budget,
  deadline cannot interrupt the regex (linear run scan
  instead); C2 <col> style segments uncapped x per-column
  linear scan — 300k <col> segs + 16,384 cells (69KB)
  ~4.9B iterations, no deadline check (cap/dedupe or
  resolve once into a 16384-column array); C3 mergeCell
  overlap scan quadratic — 16,384 column merges + 80k
  out-of-range merges (459KB) ~2.6B iterations, no
  deadline check (merge count cap + interval index).
  Watch: 200k CF rules 22s linear, no deadline in loop.
- [ ] Probe 2026-12-26 23:22 A-line: no new P0/P1
  (3,722-case fuzz vs LibreOffice oracle clean apart from
  known Excel/LO differences). P2 coverage gaps, correct
  caches only warn unresolved-reference: array constants
  {0.5;0.5} not parsed (SUMPRODUCT/VLOOKUP); scalar
  functions not recomputed (COUNTBLANK, ROW, COLUMN,
  ROWS, EXACT, REPT, TEXTBEFORE, RANK, DATEDIF "YD");
  RATE(360,-1000,200000) unresolved (bracket overflow
  at r=10 swallowed as unknown).
  餘項（2026-12-27 銷帳審計）：P2 覆蓋缺口：array constants、scalar functions 未重算、RATE 括號溢位未解；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Probe 2026-12-26 23:22 C-line found 2 new P1 + 1
  P2 (freeze stays reset): C1 defined-names quadratic —
  10,000 unused defined names + 100 refs (28KB) exceeds
  the 55s budget without exit 2 (unused-name loop
  rebuilds the casefold name set per name, no deadline
  checkpoint; _formula_rot_parts same pattern); C2
  nested SUMPRODUCT array grids have no cumulative
  cell-op budget (20 nested 200k-row comparisons 44.6s
  exit 1, 40 nested 59.6s exit 2 — budget overshoot,
  no deadline check inside grid loops); P2 findings
  output uncapped (600k error rows -> 52MB report;
  aggregate by code, list first N).
  餘項（2026-12-27 銷帳審計）：C1 defined-names 二次方、C2 巢狀 SUMPRODUCT 無累計預算、P2 findings 輸出無上限；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Profile pin: after publication, remind nowpa to pin
      GridGumshoe as the 5th profile pin manually (the API
      cannot pin), then verify via GraphQL; do not push
      profile changes without nowpa's go-ahead.
  餘項（2026-12-27 銷帳審計）：待 nowpa 手動釘選第5個 profile pin 後驗證（需拍板）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Profile README/badges: prepare the GridGumshoe entry
  text after publication; do not push profile changes
  without nowpa's go-ahead.
  餘項（2026-12-27 銷帳審計）：待準備條目文字且推送需 nowpa 拍板；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [x] Weighted-average and closing labels, current truth
  (matches README/CHANGELOG/skill): a 加權平均/
  weighted-average row or column header is verified
  exactly as sum(qty*price)/sum(qty) over its own segment
  when qty/price columns are identifiable (any candidate
  pairing may reconcile), otherwise bounded-range only,
  single part included. `Closing balance` / 期末餘額
  (and 期末庫存/結存/ending inventory, remaining budget
  with a budget anchor) reconcile only with a same-kind
  opening anchor in the label column of the same block;
  prose never anchors or closes; without one they are
  disclosed non-labels. `Total days`/總天數 is a recognised
  total label (fifth probe round).
- [x] Dash naming decision (2026-12-26): product/repo/
  file `gridgumshoe` (one word), bundled skill
  `grid-gumshoe` (hyphenated skill-name convention).
  Both intentional; do not rename either.
- [x] GitHub Action Marketplace: not listed in v0.1.0
      (decision 2026-12-26; reference by repo and tag).
      Listing deferred to a later version. Marketplace
      prerequisites (unverified): the name GridGumshoe
      must not conflict with an existing action, user or
      category; listing requires drafting a release with
      Publish to Marketplace checked, a category, and
      accepting the Marketplace terms. OpenSSF Scorecard: run/badge only after
      going public (private run would not publish a score);
      SHA-pinned actions align; the release workflow
      holds write permissions at job level and branch
      protection is a publish-day plan, so the score is
      verified only after going public.
      Marketplace prep (2026-12-26, ready for a later
      release): action.yml name/branding icon+color set,
      description within the 125-char cap (CI-asserted),
      composite action self-tested in CI on Linux/Windows
      incl. no-setup-python legs. Remaining owner steps at
      listing time: draft the release, tick Publish to
      Marketplace, pick a category (suggested: Code
      quality), accept Marketplace terms, confirm the
      name GridGumshoe is unclaimed there.
- [x] Real screenshot/GIF for the README: docs/demo.gif
  + demo.png rendered 2026-12-26 from real captured CLI
  output (messy exit 1 / clean exit 0) with alt text;
  docs/demo.md records that it is a rendering of captured
  output, not a screen recording. Social preview PNG
  with alt text also exists.
- [ ] Friend feedback #11 (2026-12-26, GridGumshoe v0.1.0)
  truly-new items, deduped against the tickets above
  (duplicate keys / serial gaps / outliers, PyPI/uvx,
  Marketplace, Scorecard and GIF were already queued and
  are not repeated): R1C1 formula-pattern drift;
  cross-sheet structural audit; dependency graph
  (mermaid) / explain-cell; multi-file batch + parallel;
  `--format agent`; MCP server; public benchmark; SARIF
  output; `--select`/`--ignore`/config/baseline (evaluate
  against the README no-config/no-suppression stance and
  agent self-exemption risk before adopting); dev
  modularization with single-file bundle; conditional-
  aggregate prefix-sum performance (group index done in
  Unreleased); Python 3.10/3.11 CI matrix. Unverified
  research numbers from that feedback are not cited.
  餘項（2026-12-27 銷帳審計）：R1C1 漂移/跨表稽核/相依圖/多檔批次/agent 格式/MCP/benchmark/SARIF/config/模組化/3.10-3.11 CI 等皆未做；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Friend feedback #12 (2026-12-26, ~80% overlap with
  #11; amalgamation/PyPI/SARIF/config/baseline/multi-file/
  GIF/Scorecard/Marketplace already queued above, not
  repeated). Deduped new items, none jump the 3-P1 /
  v0.1.1 queue: XML DOCTYPE/ENTITY pre-check is already
  implemented (`_xml_fromstring`, incl. UTF-16 spellings,
  all parts) — only a regression test is missing;
  formula-injection full-width (`＝＋－＠｜`) and control-
  character coverage audit (verify Excel/Sheets actually
  execute those spellings before flagging, false-positive
  bar); `gridgumshoe diff` semantic workbook comparison;
  fuzz/property tests; offline HTML report; declarative
  custom rules (evaluate with the #11 config ticket,
  data-only, no code execution, no agent self-exemption);
  `.ods` support and accepting `.tsv`/`.txt` suffixes
  directly (tab content already sniffs under a `.csv`
  name); `--include-structure` topology summary.
  餘項（2026-12-27 銷帳審計）：DOCTYPE 回歸測試、全形公式注入稽核、diff、fuzz、HTML 報告、宣告式規則、.ods/.tsv、--include-structure 未做；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Friend feedback #14 (2026-12-26, ~80% overlap with
  #13; CI/PyPI/Marketplace/Homebrew/benchmark already
  queued, not repeated). Deduped new items, roadmap only,
  none jump the release queue: invariant rules
  (不變量規則; evaluate together with the #12 declarative
  custom-rules ticket — data-only, no code execution, no
  agent self-exemption, false-positive bar applies);
  Pyodide offline browser version (Pyodide 離線瀏覽器版,
  evaluate only: no-upload/privacy story, bundle size and
  startup cost, and the one-file/zero-dependency promise
  must be weighed before adopting; not approved).
  餘項（2026-12-27 銷帳審計）：不變量規則與 Pyodide 離線版皆僅評估、未核准未做；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。

## Publish-day checklist (2026-12-26)

GridGumshoe publishes on 2026-12-26 (Asia/Taipei), its
assigned day in the five-project queue (one project per
day), after every gate below passes on the exact release
commit. The public repository exposes the full commit
history (40+ commits) from that moment. Order matters: settings that need a public
repo are applied immediately after going public, Dependabot
PRs are merged before the final freeze, and the tagged
commit is the verified commit — never verify one commit and
tag another.

### Before going public (while private)

Executable evidence, in order (run from a fresh clone of
the exact release commit; record outputs, not intentions):

```bash
git status --porcelain            # must print nothing
git log --format='%ae %ce' | sort -u   # noreply only
python3 -m unittest discover -s tests  # all pass
python3 gridgumshoe.py examples/messy.csv; echo $?  # 1
python3 gridgumshoe.py examples/clean.csv; echo $?  # 0
cmp gridgumshoe.py skills/grid-gumshoe/gridgumshoe.py
git archive --format=zip --prefix=gridgumshoe-0.1.0/ HEAD --output=/tmp/gg.zip && unzip -l /tmp/gg.zip  # allowlist below, not just denylist
# Zip allowlist (exact user-facing surface; anything else
# in the listing fails the gate): gridgumshoe.py,
# gridgumshoe_precommit.py (100755), action.yml,
# .pre-commit-hooks.yaml, README.md, README.zh-TW.md,
# CHANGELOG.md, LICENSE, CITATION.cff, SECURITY.md,
# SUPPORT.md, CODE_OF_CONDUCT.md, CONTRIBUTING.md,
# ACCESSIBILITY.md, security.txt, examples/clean.csv,
# examples/messy.csv, skills/grid-gumshoe/SKILL.md,
# skills/grid-gumshoe/gridgumshoe.py,
# skills/grid-gumshoe/LICENSE
git ls-files -s gridgumshoe_precommit.py  # must be 100755
gh label list --repo nowpa/gridgumshoe --limit 50  # 18 labels
gh run list --repo nowpa/gridgumshoe --workflow CI --branch main --commit $(git rev-parse HEAD)  # exact SHA, CI 11/11
```

Dry-run ledger (each entry covers only its named commit
and does NOT cover any later commit; the freeze commit
needs its own entry): each pre-tag rehearsal records
date (Asia/Taipei), commit SHA, CI run URL, fresh-clone
result, zip allowlist and gitleaks version/command here.
- 2026-12-26 (Asia/Taipei), commit d71ae21: CI run
  https://github.com/nowpa/gridgumshoe/actions/runs/51879954263
  on exact commit d71ae21582d1742d58c4c9b00d78667ed2801779:
  completed success, 9/9. Fresh clone: 232 tests OK,
  demo messy exit 1 / clean exit 0, skill-copy cmp
  identical, release zip exactly the 20-file allowlist,
  precommit mode 100755, identities noreply-only
  (Dependabot bot exemption). Gitleaks 8.30.1
  `gitleaks git --redact --log-opts="--all" .` on
  2026-12-26 (52 commits): no leaks found. Freeze docs:
  CHANGELOG v0.1.0 — 2026-12-26, CITATION date-released
  2026-12-26, staging wording cleared, competitor/name
  checks refreshed 2026-12-26 (spreadsheet-auditor 15
  stars, formulint 0 stars; PyPI/npm gridgumshoe and
  grid-gumshoe 404; GitHub search only nowpa/gridgumshoe).
  This ledger entry itself is a docs-only commit on top;
  the tagged commit must have its own exact CI 11/11.
- 2026-12-26 (Asia/Taipei), commit b9a2f67: CI run
  https://github.com/nowpa/gridgumshoe/actions/runs/51853066656
  on exact commit b9a2f67af768bedb2f56ff23c4a07ebef6f2bff8:
  completed success, 9/9. Fresh clone: skill-copy cmp
  identical (sha256 c57b9597268118576a76185a6f9740b1b85d8a00bab664b8aa5f0ff2f89e5e21),
  demo messy exit 1 / clean exit 0 (20 checks), release
  zip exactly the 20-file allowlist, precommit mode
  100755, identities noreply-only (Dependabot bot
  exemption as below). Local suite 200 tests OK
  (103.6s). Gitleaks NOT re-run for this commit (binary
  unavailable in this session; last full-history scan
  8.30.1 on 5f11c66) — freeze commit must re-run it.
  Covers b9a2f67 only. (ef40dd7 CI 51851580415 and
  b7a6a8e CI 51852608467 each completed success 9/9 on
  their exact commits; fresh-clone cmp/demo/zip-20
  verified on b7a6a8e.) No publish date assigned:
  still private, no tag/Release.
- 2026-12-26 (Asia/Taipei), commit 5f11c66: CI run
  https://github.com/nowpa/gridgumshoe/actions/runs/51846533480
  on exact commit 5f11c664555b4e1197d30d15b82f8521912064c9:
  completed success, 9/9. Fresh local clone: skill-copy cmp
  identical, demo messy exit 1 / clean exit 0 (20 checks),
  release zip listing is exactly the 20-file allowlist with
  gridgumshoe_precommit.py mode 100755. Local suite 193
  tests OK. Gitleaks 8.30.1 (`gitleaks git --redact`) full
  history scan on 2026-12-26 (34 commits): no leaks found.
  Covers 5f11c66 only; the freeze commit needs its own
  exact entry. (Intermediate commits 18174a6/45d6811/
  24c0b22 each had exact-commit CI success 9/9: runs
  51838803665/51840232289/51844905093.)
- 2026-12-26 (Asia/Taipei), commit d9c843b: CI run
  https://github.com/nowpa/gridgumshoe/actions/runs/51838447400
  on exact commit d9c843b59e222e611c765273d15d7188c08d554b:
  completed success, 9/9. Fresh local clone of that commit:
  skill-copy cmp identical, demo messy exit 1 / clean exit 0
  (20 checks), release zip listing is exactly the 20-file
  allowlist above with gridgumshoe_precommit.py mode
  100755. Local suite 191 tests OK. Gitleaks 8.30.1 (`gitleaks git --redact`) full
  history scan on 2026-12-26 (30 commits): no leaks found. Covers
  d9c843b only; any later commit needs its own exact CI +
  fresh-clone entry before tagging. Commit identities are
  noreply-only, with one recorded exemption: Dependabot
  bot commits carry its noreply identity
  (dependabot[bot] / noreply@github.com), which is not a
  personal address.
- 2026-12-26 (Asia/Taipei), commit e85eea6: CI run
  https://github.com/nowpa/gridgumshoe/actions/runs/51823491691
  on exact commit e85eea6262a5fd95befa183963694071f3776e99:
  completed success, 9/9. Fresh local clone of that commit:
  skill-copy cmp identical, demo messy exit 1 / clean exit 0
  (20 checks), release zip listing (git archive --format=zip
  --prefix=gridgumshoe-0.1.0/) contains no QUEUE.md/tests/
  .github/docs. Local suite 151 tests OK. Covers e85eea6
  only; the freeze commit needs its own exact CI + fresh
  clone before tagging.
- 2026-12-26 (Asia/Taipei), commit 904c106: CI run
  https://github.com/nowpa/gridgumshoe/actions/runs/51818922973
  on exact commit 904c1063c2140b072b2d6536333b533c9e3d4c55:
  success, 9/9. Fresh local clone of that commit: skill-copy
  `cmp` identical, demo messy exit 1 / clean exit 0,
  `git archive` listing contains no QUEUE.md/tests/.github/
  docs. Covers 904c106 only; later commits need their own.
- 2026-12-26 (Asia/Taipei), commit a0af22b: CI run
  https://github.com/nowpa/gridgumshoe/actions/runs/51817031132
  on exact HEAD a0af22bfb61f849bee52ca4697c890a10fd9ceec:
  success, 9/9 (verified via `gh run view`, jobs listed).
  `git archive HEAD` listing verified locally: no
  QUEUE.md/tests/.github/docs (directory `export-ignore`
  patterns do apply in the archive). This covers a0af22b
  only; any later commit needs its own exact-commit CI and
  fresh-clone rehearsal before freeze — never carry this
  evidence forward.
- 2026-12-26 (Asia/Taipei), commit 75e4ed7: fresh clone,
  demo messy exit 1 / clean exit 0 (20 checks), skill-copy
  cmp identical, `git archive` listing contains no
  QUEUE.md/tests/.github/docs. CI run
  https://github.com/nowpa/gridgumshoe/actions/runs/51814495524
  on that commit: success, 9/9. This is
  a pre-freeze rehearsal, not the release dry-run.

- Freeze status 2026-12-26: NOT frozen. The latest ledger
  entry above covers d71ae21 only (232 tests); freeze-probe
  rounds since (554 tests at the current freeze-round
  commit) have local evidence only, no exact-commit CI
  evidence (Billing, below). CI runs through d7a7af8
  (51885409794) failed at job start with 0 steps: GitHub
  account billing / spending-limit annotation, not a test
  failure; last green exact CI is 118d72a run 51881046761
  9/9 (old 9-job shape; does not cover fresh-clone,
  zip or gitleaks for any later commit). CI now has 11 jobs (9 test matrix + 2
  action-no-setup); the release guard asserts that exact
  name set. nowpa must fix Billing, then re-run exact CI,
  fresh-clone, gitleaks and zip allowlist on the final
  freeze commit and add its ledger entry before any
  public/tag step. The four boxes below stay unchecked
  until that evidence exists.
- [x] Confirm queue position: 2026-12-26 (Asia/Taipei) is
      GridGumshoe's assigned day, the day's one publication;
      no other project publishes that day. Security-patch
      exception: an urgent security patch may break the
      one-per-day queue, recorded here with the reason.
- [x] Dependabot: PR #1 (actions/checkout 4.4.0 → 7.0.1)
      merged 2026-12-26 after rebasing onto current main
      and a green 9/9 matrix (dependency-review failing
      only with the private-staging Forbidden). PR #2
      (actions/setup-python 5.6.0 → 7.1.0) merged
      2026-12-26 likewise (9/9 matrix green;
      dependency-review private-staging Forbidden only).
      Both Dependabot majors are now disposed of.
      First-release exemption recorded 2026-12-26: if the
      first release ships before a post-public pull request
      exists, dependency-review's private-staging `Forbidden`
      is exempted for that release only, for the reason above;
      the first post-public PR run URL must be recorded here
      by the earlier of that first post-public PR or 7 days
      after going public. That is the single rule everywhere
      (here, CONTRIBUTING.md and the tag checklist below):
      first release exempt, first post-public PR run URL
      recorded by the earlier of that PR or 7 days after
      going public. Never claim a green that was not run.
      Pending: that post-public URL (repo still private).
- [x] Freeze: CHANGELOG `## v0.1.0 — <assigned date>`
      and CITATION.cff version 0.1.0 / `date-released`
      all carry the actual tag date (Asia/Taipei); on a
      slip/re-freeze bump all three before tagging. Refresh the competitor
      table and promotion baseline on the assigned date
      before freezing; star counts are dated evidence.
      Grep out staging wording that expires on publication
      (`private staging`, `prepared but`, `still private`,
      `while private`, `waived pre-publication`,
      `no private conduct-report inbox yet`,
      `## Unreleased` heading in CHANGELOG.md only
      (CONTRIBUTING's instruction to create one for
      future changes and rule-applicability's staging
      history are permanent text, not hits),
      `private until`)
      from README.md, README.zh-TW.md, SECURITY.md,
      CONTRIBUTING.md, CODE_OF_CONDUCT.md, SUPPORT.md,
      CHANGELOG.md, CITATION.cff, docs/, skills/ and
      .github/ISSUE_TEMPLATE/ (QUEUE.md itself is
      export-ignored and exempt), and verify PyPI/npm name
      availability, recording the evidence (pre-check
      2026-12-26 Asia/Taipei: PyPI gridgumshoe and
      grid-gumshoe both 404, npm gridgumshoe and
      grid-gumshoe both 404; re-verify on the freeze date,
      names can be taken meanwhile). Confirm the
      release zip listing includes action.yml,
      .pre-commit-hooks.yaml and gridgumshoe_precommit.py
      (executable bit set) and excludes QUEUE.md/tests/
      .github/docs, and assert the zip listing equals the
      allowlist above exactly (denylist alone is not
      evidence); confirm CI action self-test (Linux +
      Windows + macOS, exit-code 0/1) and pre-commit direct-entry
      self-test (files regex, executable bit, .xlsx) ran
      on the freeze commit. Order: Dependabot merges →
      freeze edits → push freeze commit → exact-commit CI
      11/11 while private → fresh-clone + gitleaks + zip
      allowlist on that commit → only then go public.
  銷帳（2026-12-27）：v0.1.0 已發布之歷史清單，無餘項（後續版本另走發布流程）。
- [x] Push the freeze commit; CI green 11/11 (9 test
      matrix + 2 action-no-setup; branch protection
      required checks stay the 9 test checks) on that exact
      commit while still private (cancelled/queued does not
      count); dependency-review is the only expected
      private-staging failure.
  銷帳（2026-12-27）：v0.1.0 已發布之歷史清單，無餘項。
- [x] Fresh-clone verification of the exact release commit:
      full test suite, demo messy exit 1 (3 errors,
      1 warning) and clean exit 0 verbatim from README,
      skill-copy `cmp`, release-zip listing contains no
      QUEUE.md/tests/.github/docs.
  銷帳（2026-12-27）：v0.1.0 已發布之歷史清單，無餘項。
- [x] History scan: `gitleaks git --redact --log-opts="--all" .`
      (the one canonical command; ledger entries record it
      verbatim)
      (record tool version, command, date Asia/Taipei and
      result here; no findings expected) plus
      `git log --format='%ae %ce' | sort -u` noreply-only.
      No secrets/personal data in history.
  銷帳（2026-12-27）：v0.1.0 已發布之歷史清單，無餘項。
- [x] Labels synced from `.github/labels.yml` (18 labels:
      bug, enhancement, question, documentation,
      accessibility, security, conduct, needs-triage, needs-info,
      false-positive, false-negative, good first issue,
      help wanted, duplicate, invalid, wontfix,
      dependencies, github-actions) — verified against the
      remote with `gh label list` 2026-12-26 (18 labels);
      re-verify at publish time.
- [x] Description set to the live value, recorded in
      full against drift (214 chars, verified 2026-12-26):
      "A detective for your CSV/XLSX/XLSM spreadsheets:
      catches totals that don't add up, formula errors,
      circular/broken references, magic numbers, and
      hidden rows in SUMs. One Python file, zero
      dependencies, no network.", topics set to the live 19 (agent-skill,
      agent-skills, ci, cli, csv, data-quality,
      data-validation, developer-tools, excel,
      github-actions, lint, linter, open-source, pre-commit,
      python, spreadsheet, xlsx, xlsm, zero-dependencies;
      verified 2026-12-26), homepage is
      https://github.com/nowpa/gridgumshoe/releases
      (accept the brief empty window before the first
      release exists; verify it resolves after tagging).
      Re-verify against live values; do not re-apply older
      values from this file.
- [x] Social preview PNG ready: `docs/social-preview.png`
      (1280×640) with alt text in `docs/social-preview.md`.
- [x] Discussions decision recorded: leave Discussions,
      Wiki and Projects off (no empty surfaces); revisit
      when users arrive. No FUNDING file.
- [x] Exit-code/JSON contract re-checked against README:
      0 clean, 1 findings at/above `--fail-on`, 2 unreadable
      or bad arguments; JSON carries `schema_version: 1`
      with symmetric `error`/`findings`/`summary` keys.

### Time gates (Asia/Taipei, 2026-12-26)

- 17:00 content freeze.
- 18:00 freeze push deadline: the freeze commit must be
  pushed and exact CI started by then; if not (Billing),
  warn nowpa and do not public/tag. The CodeQL first-run
  poll (up to 30 min) is budgeted inside the 20:00 target.
- 20:00 publication target; thresholds all pass or it
  slips — never force-publish. Exact CI 11/11 is a hard
  gate at every time point.

  Reverse timeline: 17:00 Billing canary (push a trivial
  commit to a throwaway branch and open a PR, or re-run
  the latest CI run: jobs starting proves Billing; never
  push main for the canary, that would move the freeze
  HEAD. If jobs do not start, warn nowpa at once);
  18:00 final freeze push; 18:20 exact CI 11/11 plus
  local evidence complete; 18:45 go public, PVR and
  settings, start CodeQL; 19:15 CodeQL first run done
  with no open high/critical (30 min budget); 19:35 tag
  and Release; 15 min verification; 20:00 done. Going
  public after 18:45 can only guarantee public, not the
  Release, by 20:00.

  Slip decision (single rule): if exact CI 11/11 is not
  green by 18:20, do not go public at all; the whole
  release slips to the next day's slot and 2026-12-26
  publishes nothing. CodeQL can only run after going
  public (18:45), so if it is not clean by 19:15 the
  repo is already public: that public step consumes the
  2026-12-26 slot, the tag/Release slips to the
  2026-12-27 slot (displacing the sixth-project decision
  that day), and the repo is NOT made private again.
  Fix the alerts first. Any tag on a later date is a
  re-freeze, code fix or not: CHANGELOG / CITATION.cff
  dates bumped to the actual tag date (never ship a
  stale 2026-12-26 date), new FINAL_SHA, exact CI 11/11
  and freeze-check rerun on the new SHA. The slipped
  day reuses the same gates shifted: 17:00 content
  freeze, 18:00 freeze push, 18:20 exact CI, 18:45
  settings/CodeQL (already public), 19:15 CodeQL clean,
  19:35 tag. The go-public script asserts the clock:
  tagging after 19:35 Asia/Taipei on the assigned date
  aborts instead of silently overrunning. Warn nowpa at
  the missed gate, not at 20:00.

  Billing canary, executable form: push one trivial
  docs-only commit to branch `canary/billing-<date>`,
  open a PR, capture the CI run id for that branch
  (`gh run list --branch canary/billing-<date>
  --workflow CI --json databaseId -q '.[0].databaseId'`),
  wait at most 10 minutes; Billing is proven only when
  that run has jobs with steps > 0 / startedAt set.
  Then close the PR and delete the branch. Never re-run
  a main CI run as the canary: that pollutes exact-CI
  evidence for the freeze commit.

  Blocking list (publication blockers; the Go-public /
  Tag checklists below are the executable form of these
  same blockers, not additional ones, and every other
  unchecked box in this file is roadmap): exact CI 11/11
  on the freeze commit (Billing), freeze-check.sh PASS
  incl. gitleaks + fresh-clone + zip allowlist, the four
  evidence boxes above, and the manual
  social-preview/PVR steps after going public.

  Freeze evidence is external, never committed into the
  tagged tree (writing evidence would move the commit):
  run `~/workspace/github-first-project/freeze-check.sh
  <FINAL_SHA>` (it resolves its own paths); it writes manifest/logs/CI JSON/zip SHA256SUMS
  to `../gridgumshoe-freeze-evidence/<FINAL_SHA>/` and
  exits nonzero on any FAIL. PASS requires
  manifest.final = HEAD = origin/main = CI headSha =
  archive commit = tag commit. QUEUE keeps only a
  summary; the evidence entry is backfilled into QUEUE
  by a post-release PR.

### Go public, then immediately apply settings

- [x] Make the repo public.
  銷帳（2026-12-27）：repo 已公開（v0.1.0/v0.1.1 已發布），歷史清單無餘項。
- [x] Private vulnerability reporting on FIRST after going
      public (SECURITY.md/security.txt link to it; while
      private the link 404s — do not announce before PVR is
      live), then unauthenticated clone + link scan of
      README/SECURITY/security.txt/homepage.
  銷帳（2026-12-27）：v0.1.0 已發布之歷史清單，無餘項。
- [x] Branch protection on `main`: require pull requests,
      required status checks (strict, up-to-date branches)
      with exactly these names — `test (ubuntu-24.04, 3.9)`,
      `test (ubuntu-24.04, 3.12)`, `test (ubuntu-24.04, 3.13)`,
      `test (windows-latest, 3.9)`,
      `test (windows-latest, 3.12)`,
      `test (windows-latest, 3.13)`,
      `test (macos-26-intel, 3.9)`, `test (macos-26-intel, 3.12)`,
      `test (macos-26-intel, 3.13)` — exactly these 9 required
      checks (coordinator spec). `dependency-review` is NOT
      a required check: it only runs on pull requests and
      cannot go green while private, so requiring it would
      stall the first post-public PR; its green evidence is
      recorded from that PR run instead. Require linear
      history, require conversation
      resolution, block force-pushes and deletions. Do not
      require code-owner review approval while CODEOWNERS is
      solely `@nowpa` (self-approval deadlock); require PRs
      without mandatory approval: the protection payload
      must explicitly set
      `required_pull_request_reviews.required_approving_review_count: 0`
      (omitting it defaults to 1 and self-approval
      deadlocks; do not copy a sibling's null). Admin
      enforcement stays
      OFF deliberately (memory PDF): enforcing it would
      block the maintainer's direct push/release path for
      a one-person repo; record, do not enable.
  銷帳（2026-12-27）：v0.1.0 發布歷史清單；現行設定以不卡點條款為準（required 只留 Ubuntu 核心、strict=false），舊規格不再執行。
- [x] Tag ruleset for `v*` (sibling RepoFresco/GitGauntlet
      shape): include `refs/tags/v*`, rules exactly
      [deletion, update, non_fast_forward], bypass_actors
      []. Do NOT add a creation rule: creation + no bypass
      would block the maintainer's own v0.1.0 tag. Tagging
      is a manual gate: every box above checked first.
  銷帳（2026-12-27）：v0.1.0 發布歷史清單；現行 tag ruleset 含 admin bypass（不卡點條款），舊規格不再執行。
- [x] Contingency: if a post-public fix is needed before
      tagging, land it by PR, re-run exact-commit CI 11/11,
      re-freeze CHANGELOG/CITATION, and restart this list;
      if the empty window exceeds one sitting or a setting
      cannot be applied, stop, record why, and ask nowpa
      before announcing (returning to private is a nowpa
      decision; it forfeits stars/watchers).
  銷帳（2026-12-27）：發布窗口已結束（v0.1.0/v0.1.1 已發布），歷史應變條款無餘項。
- [x] Secret scanning + push protection on. Validity
      checks and non-provider patterns stay OFF: they are
      paid features not enabled for this account (memory
      PDF); record the reason, do not claim them.
  銷帳（2026-12-27）：v0.1.0 已發布之歷史清單，安全設定保留，無餘項。
- [x] CodeQL default setup on (or record why deferred);
      the first CodeQL run is asynchronous — wait for it to
      complete before tagging, and a high/critical alert
      blocks tagging until fixed or dismissed with reason.
      Secret scanning does not replace the gitleaks history
      scan above.
  銷帳（2026-12-27）：v0.1.0 已發布之歷史清單，無餘項。
- [x] Dependabot alerts and security updates: already on
      (verified live 2026-12-26, including automated
      security fixes) — verify only after going public.
  銷帳（2026-12-27）：內文明示 already on 且已驗證，歷史清單無餘項。
- [x] Actions permissions: default workflow permissions
      read-only and SHA pinning required are already on
      (verified live 2026-12-26) — verify only. Fork PR
      approval cannot be verified while private (the
      endpoint returns 422); accept the public default
      `first_time_contributors` approval policy, matching
      the sibling projects, and verify it by reading the
      setting immediately after going public. Stricter
      `all_external_contributors` would need a post-public
      PUT and nowpa's decision. Interaction limits return
      405 while private and are not preset; enable them
      only as an abuse response after going public.
  銷帳（2026-12-27）：內文明示 read-only/SHA pinning already on，歷史清單無餘項。
- [x] Immutable releases: already on (verified live
      2026-12-26) — verify before tagging, so the first
      release is immutable from birth (the workflow is
      draft-first and idempotent for re-runs).
  銷帳（2026-12-27）：內文明示 already on 且已驗證，歷史清單無餘項。
- [ ] Upload social preview PNG manually in the web UI
      in the same sitting (no API exists for social
      preview; `docs/social-preview.png` is ready at
      1280x640), then verify unauthenticated that the repo
      page's og:image resolves to the uploaded preview.
      Confirm Discussions/Wiki/Projects remain off.
  餘項（2026-12-27 銷帳審計）：內文未明示已上傳/og:image 已驗證，待實查確認後再勾；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Profile pin (ask nowpa first): after the Release is
      verified, remind nowpa to pin GridGumshoe as the 5th
      profile pin manually (API cannot pin), then verify
      via GraphQL; never push profile changes without
      nowpa's go-ahead.
  餘項（2026-12-27 銷帳審計）：與上方 Profile pin 同一餘項：待 nowpa 手動釘選（需拍板），保留不刪以免遺漏；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [x] Empty-window handling: between going public and
      tagging, the repo has no release and the homepage
      link is empty. Keep the window short (same sitting),
      apply settings in the order above (PVR first), and verify each
      with its settings page or `gh api` before tagging.
  銷帳（2026-12-27）：發布窗口已結束，歷史清單無餘項。

### Tag and verify

- [x] CI green 11/11 (9 test + 2 action-no-setup) on
      the exact commit to be tagged
      (cancelled/queued does not count). Dependency-review
      ships under the first-release exemption recorded
      above; its first post-public PR run URL is recorded
      there by the earlier of that PR or 7 days after
      going public.
  銷帳（2026-12-27）：v0.1.0 已發布之歷史清單，無餘項。
- [x] Pre-tag dry-run: run the release workflow's build
      steps locally on the frozen commit (zip, `.sha256`,
      listing) and record it in the dry-run ledger above;
      undo path is fixing the cause and re-running the
      workflow, never deleting the draft first;
      deleting/moving the tag itself requires
      an admin to first disable/delete the tag ruleset
      (deletion rule, bypass_actors []) — otherwise cut a
      patch version instead. After publication, immutable releases
      mean a broken release is superseded by a new patch
      version, never yanked or rewritten.
  銷帳（2026-12-27）：v0.1.0 已發布之歷史清單，無餘項。
- [x] Tag `v0.1.0`; release workflow builds the zip,
      `.sha256` and attestation, draft-first.
  銷帳（2026-12-27）：v0.1.0 已發布，歷史清單無餘項。
- [x] Verify the published Release (commands below):
      zip contents (no QUEUE/tests/.github/docs),
      checksum, attestation, homepage link resolves.
  銷帳（2026-12-27）：v0.1.0 已發布之歷史清單，無餘項。
- [x] Send only the repo URL to nowpa (immediately after
      verification, before any long-term items).
  銷帳（2026-12-27）：v0.1.0 已發布之歷史清單，無餘項。
- [ ] Announcement (only after PVR and the Release are
      live): disclose authorship, cite only numbers
      measured in docs/promotion-baseline.md, and link the
      known limitations; no announcement before then.
  餘項（2026-12-27 銷帳審計）：公告未明示已發；推廣需 nowpa 拍板選專案與帳號（C級）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Re-record promotion baseline (stars/forks/watchers/
      views/clones, competitor stars via GitHub API) in
      `docs/promotion-baseline.md` via a post-release PR
      (branch protection requires PRs).
  餘項（2026-12-27 銷帳審計）：推廣基準重錄未明示完成（C級）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Long-term: promotion snapshots at
      publish+7/+14/+21/+30 days (fill actual dates once
      publish day is fixed; traffic data is kept only 14
      days, a missed snapshot is unrecoverable) and the
      +90-day keep/retire decision, per
      docs/promotion-baseline.md.
  餘項（2026-12-27 銷帳審計）：publish+7/14/21/30 快照與 +90 天決策未到期/未完成（C級）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。

### Billing canary commands (17:00, deadline-gated)

```bash
set -euo pipefail
R=nowpa/gridgumshoe
# Deadline: canary must prove Billing by 17:00 Asia/Taipei
# on the assigned date; after that, slip, do not rush.
test "$(TZ=Asia/Taipei date +%H%M)" -le 1700
CANARY="canary/billing-$(TZ=Asia/Taipei date +%F)"
git checkout -b "$CANARY"
git commit --allow-empty -m "Billing canary"
git push -u origin "$CANARY"
gh pr create --repo $R --head "$CANARY" --base main \
  --title "Billing canary" --body "CI billing probe"
sleep 30
RUN_ID=$(gh run list --repo $R --branch "$CANARY" \
  --json databaseId --jq -e '.[0].databaseId')
for i in $(seq 1 20); do
  test "$(TZ=Asia/Taipei date +%H%M)" -le 1700
  if gh run view --repo $R "$RUN_ID" --json jobs \
      --jq -e 'any(.jobs[]; (.steps | length) > 0 and
        .startedAt != null)' >/dev/null; then
    echo "canary PASS: jobs started"; break
  fi
  sleep 30
done
gh run view --repo $R "$RUN_ID" --json jobs --jq -e '
  any(.jobs[]; (.steps | length) > 0)'
gh pr close --repo $R "$CANARY" --delete-branch
git checkout main
```

### Executable publish commands (dry-run verified shape)

Run in order; verify each with the GET shown. `R=nowpa/gridgumshoe`.

```bash
set -euo pipefail
R=nowpa/gridgumshoe
# FREEZE is the full SHA recorded in the ledger at
# content freeze, pasted here by hand -- never derived
# from HEAD, or the tag assertion below is vacuous.
FREEZE=''  # paste full freeze SHA from ledger
ASSIGNED_DATE=''  # paste assigned publish date YYYY-MM-DD
# Hard date gate: a slip past midnight must first bump
# CHANGELOG + CITATION dates and re-freeze (see above);
# this script never tags on a different date than assigned.
test "$(TZ=Asia/Taipei date +%F)" = "$ASSIGNED_DATE"
grep -qx "date-released: $ASSIGNED_DATE" CITATION.cff
grep -q "^## v0.1.0 — $ASSIGNED_DATE" CHANGELOG.md
# 0. Pre-public assertions: nothing below may run until
# every one passes. The placeholder above fails the hex
# check, so an unedited script can never go public.
case "$FREEZE" in *[!0-9a-f]*|"") echo "FREEZE not set"; exit 1;; esac
test "${#FREEZE}" -eq 40
# Clock gate: tagging after 19:35 Asia/Taipei on the
# assigned date aborts (slip rule), never overruns.
test "$(TZ=Asia/Taipei date +%H%M)" -le 1935
test "$(git rev-parse HEAD)" = "$FREEZE"
test -z "$(git status --porcelain)"
git fetch origin main
test "$(git rev-parse HEAD)" = "$(git rev-parse origin/main)"
# Exact-commit CI 11/11 while still private (same lock as
# the tag step; re-checked there after CodeQL).
RUN_ID=$(gh run list --repo $R --workflow CI --branch main \
  --commit "$FREEZE" --json databaseId,event,headSha \
  --jq -e ".[0] | select(.event==\"push\" and
    .headSha==\"$FREEZE\") | .databaseId")
gh run view --repo $R "$RUN_ID" --json conclusion,jobs \
  --jq -e '.conclusion == "success" and
    ([.jobs[] | select(.conclusion=="success")] | length) == 11'
# Freeze evidence PASS (external, see Time gates):
../freeze-check.sh "$FREEZE"
# 1. Make public, then PVR first
gh api -X PATCH repos/$R -f visibility=public
gh api repos/$R --jq -e '.visibility == "public"' 
gh api -X PUT repos/$R/private-vulnerability-reporting
gh api repos/$R/private-vulnerability-reporting \
  --jq -e '.enabled == true'
# Unauthenticated clone + dead-link check right after PVR:
rm -rf /tmp/gg-pub
GIT_TERMINAL_PROMPT=0 git -c credential.helper= clone \
  --depth 1 https://github.com/$R.git /tmp/gg-pub
test "$(git -C /tmp/gg-pub rev-parse HEAD)" = "$FREEZE"
# 2. Branch protection (9 required checks, strict)
gh api -X PUT repos/$R/branches/main/protection --input - <<'JSON'
{"required_status_checks":{"strict":true,"contexts":[
 "test (ubuntu-24.04, 3.9)","test (ubuntu-24.04, 3.12)",
 "test (ubuntu-24.04, 3.13)","test (windows-latest, 3.9)",
 "test (windows-latest, 3.12)","test (windows-latest, 3.13)",
 "test (macos-26-intel, 3.9)","test (macos-26-intel, 3.12)",
 "test (macos-26-intel, 3.13)"]},
 "enforce_admins":false,
 "required_pull_request_reviews":
  {"required_approving_review_count":0},
 "restrictions":null,
 "required_linear_history":true,
 "required_conversation_resolution":true,
 "allow_force_pushes":false,"allow_deletions":false}
JSON
gh api repos/$R/branches/main/protection --jq -e '
  (.required_status_checks.contexts | sort) == ([
    "test (macos-26-intel, 3.12)","test (macos-26-intel, 3.13)",
    "test (macos-26-intel, 3.9)","test (ubuntu-24.04, 3.12)",
    "test (ubuntu-24.04, 3.13)","test (ubuntu-24.04, 3.9)",
    "test (windows-latest, 3.12)",
    "test (windows-latest, 3.13)",
    "test (windows-latest, 3.9)"] | sort) and
  .required_status_checks.strict == true and
  .required_pull_request_reviews
    .required_approving_review_count == 0 and
  .required_linear_history.enabled == true and
  .required_conversation_resolution.enabled == true and
  .allow_force_pushes.enabled == false and
  .allow_deletions.enabled == false and
  .enforce_admins.enabled == false'
# 3. Tag ruleset (no creation rule). POST is not
#    idempotent: skip it if the ruleset already exists.
if gh api repos/$R/rulesets --jq '.[].name' \
     | grep -qx 'protect release tags'; then
  echo 'ruleset exists, skipping POST'
else
gh api -X POST repos/$R/rulesets --input - <<'JSON'
{"name":"protect release tags","target":"tag",
 "enforcement":"active","bypass_actors":[],
 "conditions":{"ref_name":{"include":["refs/tags/v*"],
  "exclude":[]}},
 "rules":[{"type":"deletion"},{"type":"update"},
  {"type":"non_fast_forward"}]}
JSON
fi
RULESET_ID=$(gh api repos/$R/rulesets --jq -e '
  .[] | select(.name == "protect release tags") | .id')
gh api "repos/$R/rulesets/$RULESET_ID" --jq -e '
  .target == "tag" and .enforcement == "active" and
  .bypass_actors == [] and
  .conditions.ref_name.include == ["refs/tags/v*"] and
  .conditions.ref_name.exclude == [] and
  ([.rules[].type] | sort) ==
    ["deletion","non_fast_forward","update"]'
# 4. Secret scanning + push protection
gh api -X PATCH repos/$R --input - <<'JSON'
{"security_and_analysis":{
 "secret_scanning":{"status":"enabled"},
 "secret_scanning_push_protection":{"status":"enabled"}}}
JSON
gh api repos/$R --jq -e '
  .security_and_analysis.secret_scanning.status
    == "enabled" and
  .security_and_analysis
    .secret_scanning_push_protection.status
    == "enabled"'
gh api repos/$R/vulnerability-alerts -i | head -1 \
  | grep -q '204'
gh api repos/$R/actions/permissions --jq -e '
  .default_workflow_permissions == "read"'
gh api repos/$R/actions/permissions/fork-pr-contributor-approval \
  --jq -e '.approval_policy == "first_time_contributors"'
# 5. CodeQL default setup; poll first run up to 30 min,
#    timeout or high/critical alert blocks tagging
gh api -X PATCH repos/$R/code-scanning/default-setup \
  -f state=configured -f query_suite=default \
  -F 'languages[]=python' -F 'languages[]=actions'
gh api repos/$R/code-scanning/default-setup \
  --jq -e '.state == "configured"'
# Poll the first CodeQL run (up to 30 min, budgeted in
# the 20:00 target); timeout or an open high/critical
# alert blocks tagging.
found=0
for i in $(seq 1 60); do
  # Deadline, not just duration: 19:15 Asia/Taipei.
  test "$(TZ=Asia/Taipei date +%H%M)" -le 1915
  # Both languages (python + actions) must analyse FREEZE.
  n=$(gh api "repos/$R/code-scanning/analyses?per_page=100" \
    --jq "[.[] | select(.commit_sha==\"$FREEZE\")] | length")
  if [ "$n" -ge 2 ]; then found=1; break; fi
  sleep 30
done
test "$found" = 1   # timeout blocks tagging, never passes
gh api "repos/$R/code-scanning/alerts?state=open&per_page=100" \
  --jq '[.[] | select(
    .rule.security_severity_level=="high" or
    .rule.security_severity_level=="critical")] | length' \
  | grep -qx 0
# 6. Immutable releases verify
gh api repos/$R/immutable-releases --jq -e '.enabled == true'
# 7. Tag exactly the freeze commit (assert before push).
# Re-verify date/clock at tag time, not only at start:
test "$(TZ=Asia/Taipei date +%F)" = "$ASSIGNED_DATE"
test "$(TZ=Asia/Taipei date +%H%M)" -le 1935
grep -qx "date-released: $ASSIGNED_DATE" CITATION.cff
# Social preview is manual (no API): hard gate, set only
# after upload + unauthenticated og:image check.
test "${SOCIAL_PREVIEW_DONE:-}" = 1
test "$(git rev-parse HEAD)" = "$FREEZE"
test -z "$(git status --porcelain)"
git fetch origin main
test "$(git rev-parse HEAD)" = "$(git rev-parse origin/main)"
# Exact-commit CI must be 11/11 before tagging. Lock the
# workflow/branch so a post-public CodeQL run cannot race
# into [0]; capture the run id once and assert its shape.
RUN_ID=$(gh run list --repo $R --workflow CI --branch main \
  --commit "$FREEZE" --json databaseId,event,headSha \
  --jq -e ".[0] | select(.event==\"push\" and
    .headSha==\"$FREEZE\") | .databaseId")
gh run view --repo $R "$RUN_ID" --json conclusion,jobs \
  --jq -e '.conclusion == "success" and
    ([.jobs[] | select(.conclusion=="success")] | length)
      == 11 and
    ([.jobs[].name] | sort) == ([
      "action-no-setup (macos-26-intel)",
      "action-no-setup (windows-latest)",
      "test (macos-26-intel, 3.12)",
      "test (macos-26-intel, 3.13)",
      "test (macos-26-intel, 3.9)",
      "test (ubuntu-24.04, 3.12)",
      "test (ubuntu-24.04, 3.13)",
      "test (ubuntu-24.04, 3.9)",
      "test (windows-latest, 3.12)",
      "test (windows-latest, 3.13)",
      "test (windows-latest, 3.9)"] | sort)'
if git rev-parse v0.1.0 >/dev/null 2>&1; then
  test "$(git rev-parse v0.1.0^{commit})" = "$FREEZE"
else
  git tag -a v0.1.0 "$FREEZE" -m "GridGumshoe v0.1.0"
  test "$(git rev-parse v0.1.0^{commit})" = "$FREEZE"
fi
# Push even if the tag already existed locally (a failed
# push on a previous run must be completable by re-running):
git push origin v0.1.0
test "$(git ls-remote origin refs/tags/v0.1.0^{commit} |
  cut -f1)" = "$FREEZE"
# Undo: do NOT delete the draft first; fix the cause and
# `gh run rerun <run-id>`. Deleting draft/tag is the last
# resort and requires deleting the tag ruleset first.
# 8. Verify the Release (poll: the release workflow is
#    asynchronous; download into a temp dir so the repo
#    stays clean for re-runs)
REL=$(mktemp -d)
for i in $(seq 1 40); do
  test "$(TZ=Asia/Taipei date +%H%M)" -le 2000
  if gh release download v0.1.0 --repo $R \
       --pattern 'gridgumshoe-v0.1.0.zip*' \
       --dir "$REL" 2>/dev/null; then break; fi
  sleep 30
done
test -f "$REL/gridgumshoe-v0.1.0.zip"
(cd "$REL" && shasum -a 256 -c \
  gridgumshoe-v0.1.0.zip.sha256)
gh attestation verify "$REL/gridgumshoe-v0.1.0.zip" --repo $R
gh release view v0.1.0 --repo $R \
  --json isDraft,isPrerelease,tagName --jq -e '
  .isDraft == false and .isPrerelease == false and
  .tagName == "v0.1.0"'
# Unauthenticated release visibility:
curl -fsSL -o /dev/null \
  "https://github.com/$R/releases/tag/v0.1.0"
test "$(unzip -Z1 "$REL/gridgumshoe-v0.1.0.zip" | \
  grep -vc '/$')" = 20
unzip -Z1 "$REL/gridgumshoe-v0.1.0.zip" | grep -v '/$' \
  | sort > "$REL/namelist.txt"
cat > "$REL/expected.txt" <<'EOF'
.pre-commit-hooks.yaml
ACCESSIBILITY.md
CHANGELOG.md
CODE_OF_CONDUCT.md
CONTRIBUTING.md
LICENSE
README.md
README.zh-TW.md
SECURITY.md
SUPPORT.md
action.yml
examples/clean.csv
examples/messy.csv
gridgumshoe.py
gridgumshoe_precommit.py
security.txt
skills/grid-gumshoe/LICENSE
skills/grid-gumshoe/SKILL.md
skills/grid-gumshoe/gridgumshoe.py
CITATION.cff
EOF
sort "$REL/expected.txt" > "$REL/expected-sorted.txt"
diff "$REL/expected-sorted.txt" "$REL/namelist.txt"
# Manual steps not in this script (tick them in the
# prose checklist above): social preview upload +
# og:image check, Discussions/Wiki/Projects off,
# Dependabot/Actions/fork-PR verification, profile pin
# (ask nowpa first), then send only the repo URL to nowpa.
```

- Promotion/social accounts: handle consistency pending
  nowpa decision (linked to Q19 promotion baseline);
  no promotion account is opened before that decision.

## Friend feedback #19 (2026-12-26, deduped)

- [ ] Shared formulas expansion; `_xlfn` / dynamic-array
  functions; structured references; 1904 date system.
  餘項（2026-12-27 銷帳審計）：shared formulas/_xlfn/structured refs/1904 日期未做；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] New checks: `uncached-formula`, `vba-macro-present`.
  餘項（2026-12-27 銷帳審計）：uncached-formula、vba-macro-present 新檢查未做；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] Config: `allow_constants` / tolerance (merge with
  #11 config/baseline evaluation, no duplicate ticket).
  餘項（2026-12-27 銷帳審計）：allow_constants/tolerance 設定評估未做（併 #11）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] `--path-mode`; finding `hint` / `related_cells`
  (merge with #11 explain-cell evaluation).
  餘項（2026-12-27 銷帳審計）：--path-mode、hint/related_cells 未做（併 #11）；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- [ ] AI torture suite (adversarial generated-workbook
  corpus with paired must-flag/must-stay-clean cases).
  餘項（2026-12-27 銷帳審計）：對抗式產生工作簿語料未做；保留未勾、不刪票（B/C級照修/排下一版，不擋已發布版本）。
- Pyodide web version already queued (#14), not duplicated.
