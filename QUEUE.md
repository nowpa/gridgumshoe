# Queue

Open tickets from the read-only A/B/C probe rounds. Fixed items
move to CHANGELOG.md; this file only holds what is still open.

## Open (2026-12-25 evening A/B round)

- [ ] P1 (A1): a Total row whose own formula sums too short a
  range (`Total` + `=SUM(B2:B2)` over B2:B3) checks clean —
  labelled-total checking skips formula cells and aggregate
  re-evaluation only verifies the formula's own range. Check a
  Total-row formula's cached value against the numbers above.
- [ ] P1 (A3): stale cached values from `SUMIF`/`SUMIFS`,
  `PRODUCT`, `=A1-B1`, `=A1*B1` check silently clean. Either
  re-evaluate the common ones or warn `unresolved-reference`
  instead of a silent pass (README already discloses this).
- [ ] P2 (B3): row total `qty,price,discount%,Total`
  (2×50×(1−10%)=90) and the `tax%` variant false-alarm; the
  discount-amount and tax-amount variants are clean.
- [ ] P2 (A5): a column with `width="0"` but no `hidden`
  attribute inside a `SUM` does not warn `hidden-in-aggregate`.
- [ ] P3 (B5): `=B2*100` (decimal→percent) and `=B2/12`
  (year→month) warn `hardcoded-in-formula`; consider exempting
  unit-conversion constants like the existing structural ones.
- [ ] Demo image / social preview PNG (text demo only so far);
  upload via repo Settings → Social preview at publish time.

## Publish-day checklist (2026-12-26, gates must all pass first)

- [ ] CHANGELOG `## Unreleased` → `## v0.1.0 — 2026-12-26`
      (release workflow refuses a tag while Unreleased remains).
- [ ] Full test suite + fresh-clone demo/install pass on the
      exact release commit; CI green (not queued/cancelled).
- [ ] Make the repo public, then immediately apply the settings
      that were unavailable while private: branch protection
      (required checks = full CI matrix + strict + linear +
      conversation resolution), tag ruleset, secret scanning +
      push protection, private vulnerability reporting, CodeQL,
      immutable releases.
- [ ] Dependabot PR #2 (actions/setup-python 7.1.0): its
      dependency-review check failed with `Forbidden` while the
      repo was private; re-run/merge after going public.
- [ ] Tag `v0.1.0`, verify the Release zip + `.sha256` +
      attestation, then send only the repo URL to nowpa.
