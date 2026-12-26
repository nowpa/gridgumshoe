# Release-rule applicability matrix

The maintainer's release rulebook has 156 rules. This file
records, for GridGumshoe, which apply now, which apply later,
and which do not apply — with reasons, so nothing is silently
skipped or faked with empty documents. Reviewed 2026-12-25, counting updated 2026-12-26.
The 156 rules compose as: base rulebook 51, then additions
of 40, 30, 8, 12 and 15 (51+40+30+8+12+15 = 156), plus a
24-item implementation queue. This matrix groups them by
applicability; it is not a per-rule numbered ledger, and
no rule is claimed satisfied by grouping alone. The
auditable per-item ledger is docs/rule-ledger.md
(R001-R156 + Q01-Q24); publish-day evidence lives in QUEUE.md (publish-day
checklist, dry-run ledger, open tickets) and the release
gates in the workflows; items not yet triggered are
recorded below with reasons, not silently skipped.

## Applies now (release gate)

- Completion before publication; every gate item must pass.
- Name/trademark collision check before building on a name
  (done for GridGumshoe; rename immediately on collision).
- Original code only; copyright-doubtful material replaced.
- LICENSE attribution: nowpa (MIT).
- No secrets or personal data in repo or history; public
  commits use the GitHub noreply address only.
- README demo and install path verified from a fresh clone;
  tests pass; CHANGELOG, tag, Release and SHA-256 agree.
- No empty Wiki/Projects/Discussions/FUNDING surfaces.
- Publish queue ledger: one project per day (Asia/Taipei),
  in completion order, on a coordinator-assigned date.
- Private staging checklist before going public (see QUEUE.md).
- CI cancelled/queued does not count as passing; the exact
  release commit must be green.
- Dependabot SLA: major PRs reviewed within 7 days against
  the upstream changelog, security updates within 48 hours;
  never merge a major bump on a stale base.
- Flaky tests fixed at the root cause, never retried away.
- Rename synchronisation across code, docs and artifacts.
- Documentation staleness sweep each release (check-count
  guard derives from CHECK_CODES in gridgumshoe.py, the
  single source; the README table is compared against it).
- Performance/resource caps: 256 MiB input/decompressed,
  2M cells, 10k zip entries, 1,024 worksheets, 100k defined
  names; over-cap input and the 55s budget exit 2. A
  formula over 8,192 chars is not re-evaluated and warns
  `unresolved-reference` instead (not exit 2).
- Path safety, atomic/deterministic output, exit-code
  contract (0/1/2), JSON `schema_version`.
- Accessibility statement, encoding/locale handling,
  examples exercised in CI, promotion baseline recorded
  before promotion (docs/promotion-baseline.md).
- Token least privilege in workflows (`contents: read` for
  CI; write only in the release job), CODEOWNERS file (review approval not required while
  sole owner, to avoid self-approval deadlock),
  PR/commit conventions, stale-issue and moderation basics
  via issue templates and the code of conduct.
- AI-assistance disclosure: this project is developed with
  AI assistance; findings and fixes are test-verified.
- Telemetry: none, opt-in or otherwise. No network at all.
- User-problem evidence, competitor ceiling, north-star
  metric, 10-second demo,
  first-run experience, empty-state and error-recovery
  behaviour, environment variables: none required.
- Date/timezone, number/currency formats, Unicode
  normalisation (labels), large-file behaviour (caps above).
- Threat model (SECURITY.md), data classification (the tool
  reads local files and stores nothing except Python
  __pycache__ bytecode), package-name
  namespace check (not on PyPI; README warns against
  unrelated installs), pronounceable/spellable name,
  screenshot alt text (docs/social-preview.md), CITATION.cff,
  succession/archive plan (single-file MIT; forkable as-is).
- Support matrix/EOL: latest 0.1.x supported
  (SECURITY.md); Python 3.9/3.12/3.13 CI-tested.
- Dependency age: no runtime dependencies; GitHub Actions
  SHA-pinned and Dependabot-managed. Automatic licence
  scan deferred until dependencies arrive.
- security.txt at repo root (not `/.well-known/`; GitHub
  Pages is off, so no RFC 9116 compliance is claimed),
  accessibility statement, social-handle consistency
  (nowpa everywhere).

## Applies when triggered (recorded, not faked)

- Fuzz/property tests, mutation threshold, critical-path
  coverage: add when the checker surface stabilises
  post-v0.1.0; probe-round regression tests cover the
  known failure families meanwhile.
- SBOM/provenance verification: release zip carries a
  build-provenance attestation and SHA-256; a full SBOM is
  disproportionate for zero dependencies.
- Reproducible zip: deferred — no byte-for-byte claim in
  v0.1.0; `git archive` zip + SHA-256 + attestation only.
  Trigger: first user request for reproducible builds.
- Yank/rollback: deferred — published releases are
  immutable; a broken release is superseded by a new patch
  version, never deleted, yanked or rewritten.
- ADR/postmortem: start when the first architectural
  reversal or incident happens. Current decision anchors:
  QUEUE.md dated decisions, CONTRIBUTING.md ground rules,
  README known limitations. A reversal means e.g. adding a
  dependency, a config/suppression mechanism, a
  schema_version bump, or changing caps/exit-code
  semantics; the first ADR records number/status/date/
  supersedes and backfills these anchors.
- Export/import, API quota alerts, feature flags/canary,
  A/B tests, user-research consent, status page: no
  service, no accounts, no users yet; revisit if a hosted
  version ever exists.
- Translation glossary: trigger is a full translation
  beyond the zh-TW summary, or an external translator
  (the zh-TW summary alone does not trigger it). Formal
  multi-maintainer governance (R141): trigger is a second
  maintainer; single-maintainer governance already operates
  (CODEOWNERS @nowpa, code-of-conduct maintainer
  enforcement, CONTRIBUTING succession plan, QUEUE
  branch-protection decision). (R135/R141 are recorded in
  the ledger with the same triggers.)
- Discussions/docs site/Sponsor/FUNDING/web scanner/paid
  tier: only with users and an explicit decision; not
  opened empty.
- One-command install: deferred — README install is
  clone/cd/run of a single file; trigger: PyPI/uvx packaging.
- PyPI/uvx, Homebrew/Docker, MCP, VS Code extension,
  thin packaging (PEP 723 / pyproject): evaluate after
  v0.1.0 against the one-file promise; not release blockers.
- Formula-pattern (drift) analysis, duplicate-row and
  outlier checks: roadmap in QUEUE.md, ship only with
  false-positive evidence.

## Enterprise rules (15) — not activated

SOC 2/ISO 27001, GDPR/CCPA programme, penetration testing,
bug-bounty safe harbour, SLA/SLO/error budget, on-call,
disaster recovery RTO/RPO, multi-region backup/failover,
supplier risk, procurement/legal review, background checks
and offboarding revocation, data residency, HSM key
rotation, audit-log retention, insurance/liability caps.

Reason, recorded per rule group: GridGumshoe has no paying
or enterprise customers, no hosted service, no accounts and
no stored user data. These activate only if that changes;
claiming them now would be fiction.

## Recorded not-applicable / deferred (2026-12-26 review)

- Config precedence, log levels/redaction, network backoff,
  concurrency locks, cache invalidation, browser/mobile/
  print matrices, SEO/analytics: no config file, no logs
  beyond the report, no network, no persistent/cross-run
  cache (in-process lru_cache only), no web surface.
  The CLI reads one local file and writes one report.
- Dry-run/undo: the tool never modifies its input, so there
  is nothing to undo; the release dry-run is in QUEUE.md.
- Enterprise rules (SOC 2, GDPR/CCPA as a processor,
  penetration testing, SLA/on-call, disaster recovery):
  not applicable until there are paying/enterprise users;
  recorded here rather than faked.

- Deferred, recorded here so the summary is complete
  (ledger docs/rule-ledger.md is authoritative):
  real screenshot/GIF (R041/Q05, trigger: publish-day
  capture), backup restore drill (R090, trigger: first
  backup), quarterly rule review (R091, trigger: first
  quarter after release), incident severity/status page
  (R139, trigger: first incident), false-positive
  benchmark (Q12, trigger: CapOrClean-style corpus),
  promotion baseline refresh (Q19, trigger: publish day).
- Coordinator-owned items (R050/R051 publish cadence,
  Q08-Q11 cross-project queue, Q20 header fix list) are
  tracked by the coordinator, not this repo.
- Applies-now items also covered by the ledger:
  R030/R067, R053, R094/Q18, R103, R119, R120, R121, R124
  (see ledger rows for evidence pointers).
