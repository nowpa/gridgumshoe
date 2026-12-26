# Promotion baseline

Recorded 2026-12-25, refreshed 2026-12-26, before publication, so promotion results
can be measured against a fixed starting point. Only verified
numbers are recorded; anything unverified is left out rather
than estimated.

## Baseline (2026-12-26, at first publication)

- GridGumshoe: 0 stars, 0 forks, 0 watchers, 0 views,
  0 clones (recorded immediately before first publication).
- Competitors (verified via the GitHub API on 2026-12-26):
  - petehottelet/spreadsheet-auditor: 15 stars, 2 forks,
    pushed 2026-12-16. SARIF/HTML/annotated outputs and a
    published seeded-defect benchmark.
  - efand/formulint: 0 stars, 2 forks, pushed 2026-12-14.
    CLI/MCP, SARIF on roadmap.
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

## Elimination / continuation criteria

Decide at +90 days after publication (record the date
here when published): continue active development if any
of — 10+ stars, 5+ weekly unique cloners in any measured
week, or 3+ genuine external issues (false positive/
negative reports count double). Below all three, move to
maintenance-only (security/correctness fixes, Dependabot)
and re-decide at +180 days; archiving is a nowpa decision,
never automatic.
