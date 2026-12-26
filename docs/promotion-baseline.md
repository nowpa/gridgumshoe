# Promotion baseline

Recorded 2026-12-25, refreshed 2026-12-26, before publication, so promotion results
can be measured against a fixed starting point. Only verified
numbers are recorded; anything unverified is left out rather
than estimated.

## Baseline (2026-12-26, pre-publication; re-record at publish)

- GridGumshoe: 0 stars, 0 forks, 0 watchers, 0 views,
  0 clones (pre-publication values; re-record on publish day).
- Competitors (verified via the GitHub API on 2026-12-26):
  - petehottelet/spreadsheet-auditor: 15 stars, 2 forks,
    pushed 2026-12-16. SARIF/HTML/annotated outputs and a
    published seeded-defect benchmark.
  - efand/formulint: 0 stars, 2 forks, pushed 2026-12-14.
    CLI/MCP, SARIF on roadmap.
  - devops-gm88/sheet-lint: twenty-one checks, Python 3.9+
    standard-library-only, zero dependencies (star count
    not recorded here; re-verify at publish).
  - YusufBeratZengin/xlsx-audit: pip install, SARIF and
    workbook diff (star count not recorded here;
    re-verify at publish).
- This niche's visible ceiling is low (tens of stars);
  promotion targets are set accordingly and re-checked on
  the publish date, since star counts move.

## North-star metric

Unique cloners measured at the points below (publish day,
+7, +14, +21 and +30 days; GitHub traffic only retains
14 days, so snapshots are taken weekly while they exist —
a missed snapshot's clone/view numbers are unrecoverable)
who run the checker in CI or as an
agent skill — proxied, until better instrumentation exists
without telemetry (the tool itself collects none), by
GitHub traffic (clones/views), stars, and genuine issues
(false positives and missed checks reported by strangers).
A false-positive report from a real spreadsheet is worth
more than a star: it is the product working as intended.

## Measurement points

- Publish day: re-record stars/forks/watchers for
  GridGumshoe and both competitors, plus views/clones for
  GridGumshoe only. Competitor views/clones are not
  measurable: the GitHub traffic API requires push access
  to the repository and returns 403 for competitors, so no
  promotion claim may cite competitor traffic.
- +7, +14, +21 and +30 days: same snapshot (weekly, inside
  GitHub's 14-day traffic retention, so no clone/view
  window is lost between +7 and +30), plus issue count by
  label (false-positive vs false-negative).
- No promotion claim may cite a number that was not
  measured at one of these points.
- How to measure: `gh api repos/nowpa/gridgumshoe` fields
  `stargazers_count`, `forks_count`, `subscribers_count`
  (true watchers; `watchers_count` is a stars alias, do
  not use it); traffic via
  `gh api repos/nowpa/gridgumshoe/traffic/clones` and
  `.../traffic/views` (`count`/`uniques` per day).
  Competitors: stars/forks only, same repo endpoint.
- Weekly unique cloners proxy: the maximum daily
  `uniques` in that week (daily uniques cannot be summed
  into a weekly unique); 5+ means that maximum is 5+.
  Every snapshot stores the raw per-day traffic rows
  (UTC date, clones/views `count` and `uniques`) exactly
  as the API returned them, not just the 14-day rolling
  totals: daily rows expire and cannot be recovered, and
  the +90 weekly-unique criterion is auditable only from
  the raw rows. A measured week is publish day through
  publish+6 (UTC dates), then +7..+13, +14..+20 and
  +21..+27; the proxy is the maximum daily clone
  `uniques` inside that window.
- Snapshots stop at +30; traffic between +30 and the +90
  decision is not retained and will not be reconstructed.
  The +90 decision uses the first-30-day snapshots plus
  stars/issues at +90.

## Elimination / continuation criteria

Decide at +90 days after publication (record the date
here when published): continue active development if any
of — 10+ stars, 5+ weekly unique cloners (proxy above)
in any measured week, or a weighted external-issue
score of 3+ (external = opened by someone other than
nowpa; false-positive/false-negative reports weight 2,
other genuine issues weight 1). Below all three, move to
maintenance-only (security/correctness fixes, Dependabot)
and re-decide at +180 days; archiving is a nowpa decision,
never automatic.
