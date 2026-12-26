# Release-rule ledger (156 + 24, per item)

Per-item applicability for GridGumshoe, reviewed 2026-12-26.
Status: `applies` (gate, evidence in repo/QUEUE/workflows),
`deferred` (trigger recorded, not faked), `enterprise-off`
(no paying/enterprise users; activates only if that changes),
`not-applicable` (no such surface in a one-file offline CLI;
reason in docs/rule-applicability.md), `coordinator`
(other-project/queue item, not this repo's gate).
Each applies item names its concrete anchor (file,
workflow step or QUEUE gate); publish-day evidence
(exact-commit CI, fresh clone, gitleaks, zip allowlist)
is recorded in QUEUE.md when run, never claimed early. The
grouped matrix in docs/rule-applicability.md explains the
reasons; where the two disagreed, this ledger was corrected
2026-12-26 to match it (R013, R075, R080, R099-R102,
R107, R112-R118, R127, Q13, Q20).

## Base rulebook (51)

- R001 completion before publication: applies — QUEUE.md publish-day checklist (all gates before public/tag).
- R002 name/trademark collision check: applies — 2026-12-26 checks recorded in QUEUE.md: GitHub search finds only nowpa/gridgumshoe, PyPI and npm gridgumshoe/grid-gumshoe both 404; no trademark registry search claimed.
- R003 original code only: applies — gridgumshoe.py original single file; no third-party code (zero dependencies).
- R004 LICENSE attribution nowpa: applies — LICENSE (MIT, nowpa).
- R005 no secrets or personal data: applies — gitleaks history scan recorded in QUEUE.md dry-run ledger (8.30.1, 2026-12-26, no leaks; re-run at freeze); noreply-only identity checked there (Dependabot bot exemption recorded).
- R006 noreply commit identity: applies — `git log --format='%ae %ce' | sort -u` noreply-only, publish-day gate in QUEUE.md.
- R007 README demo verified: applies — README demo block + examples/messy.csv exit 1 / clean.csv exit 0, CI demo step in ci.yml.
- R008 install path verified: applies — README Install (git clone, one file); fresh-clone gate in QUEUE.md.
- R009 tests pass: applies — tests/test_gridgumshoe.py, CI 11 jobs (9 test matrix + 2 action-no-setup) in .github/workflows/ci.yml; exact-commit run recorded (pending re-run at freeze) in QUEUE.md dry-run ledger.
- R010 CHANGELOG/tag/Release/SHA-256 agree (pending at freeze): applies — CHANGELOG.md v0.1.0 — 2026-12-26 freeze + release.yml zip/.sha256/attestation.
- R011 no empty Wiki: applies — Discussions/Wiki/Projects off, QUEUE.md recorded decision.
- R012 no empty Projects: applies — Discussions/Wiki/Projects off, QUEUE.md recorded decision.
- R013 no empty Discussions: applies — Discussions/Wiki/Projects/FUNDING off (decision recorded in QUEUE.md; confirm via GitHub API at publish); revisit with users.
- R014 no empty FUNDING: applies — no FUNDING file; QUEUE.md recorded decision.
- R015 one release per day queue: applies — QUEUE.md publish-day checklist (coordinator-assigned date, one per day).
- R016 staging checklist: applies — QUEUE.md publish-day checklist (completed at freeze).
- R017 exact-commit CI green: applies — exact-commit CI 11/11 gate in QUEUE.md; cancelled/queued does not count.
- R018 cancelled CI not passing: applies — QUEUE.md exact-commit CI item (cancelled/queued does not count).
- R019 Dependabot SLA: applies — QUEUE.md Dependabot item (PR #1/#2 disposed 2026-12-26) + .github/dependabot.yml.
- R020 flaky root-cause fix: applies — tests/test_gridgumshoe.py paired regression tests; no retry-masking in ci.yml.
- R021 rename synchronisation: applies — dash naming decision in README/QUEUE.md (gridgumshoe vs grid-gumshoe).
- R022 documentation staleness sweep: applies — README/CHANGELOG/QUEUE/skill truth sync; freeze grep list in QUEUE.md.
- R023 performance budget: applies — caps in gridgumshoe.py (256 MiB, 2M cells/fields, 10k zip entries, 1,024 sheets, 100k names, 8M XML elements / 512 XML depth, 32,767-char string cap, streaming zip reads, 55s budget; formulas over 8,192 chars warn unresolved, not exit 2).
- R024 resource caps: applies — same caps as R023; over-cap input and the 55s budget exit 2, never truncated clean; over-long formulas warn unresolved.
- R025 path safety: applies — read-only input, no writes; zip/XML guards in load_xlsx (DOCTYPE/ENTITY refused).
- R026 atomic output: applies — checker never writes input; report to stdout only (README Usage).
- R027 deterministic output: applies — deterministic sorted findings in check(); JSON schema_version 1.
- R028 exit-code contract: applies — exit 0/1/2 contract in README and main(); JSON schema_version 1.
- R029 JSON schema version: applies — JSON schema_version 1 in main() + README exit-code contract.
- R030 backward-compatibility window: applies — CHANGELOG.md versioning; v0.1.0 first release, compat from there.
- R031 accessibility gate: applies — ACCESSIBILITY.md + plain-text/JSON report, no colour-only meaning.
- R032 encoding/locale handling: applies — CSV encodings/delimiters/decimal commas in load_csv + README limitations.
- R033 examples in CI: applies — examples/ in CI demo step (ci.yml) and README.
- R034 promotion baseline: applies — docs/promotion-baseline.md (dated competitor stars, refresh at freeze).
- R035 competitor check: applies — README How it compares (owner-qualified competitors, dated).
- R036 social preview: applies — docs/social-preview.png 1280x640 + alt text in docs/social-preview.md.
- R037 CITATION.cff: applies — CITATION.cff (version 0.1.0; date-released 2026-12-26).
- R038 security.txt: applies — security.txt at repo root; no /.well-known/ serving without a website, SECURITY.md is the canonical contact.
- R039 accessibility statement: applies — ACCESSIBILITY.md statement.
- R040 zh-TW README: applies — README.zh-TW.md linked from README.
- R041 real screenshot or recorded deferral: deferred — no real screenshot/GIF in v0.1.0 (social-preview alt text only, docs/social-preview.md); trigger: post-release promotion.
- R042 AI-assistance disclosure: applies — AI-assistance disclosure in CONTRIBUTING.md.
- R043 telemetry opt-in (none): applies — no telemetry anywhere in gridgumshoe.py; SECURITY.md threat model.
- R044 token least privilege: applies — workflow permissions contents:read in ci.yml; write only in the release workflow; SHA-pinned actions (confirm sha_pinning_required at publish).
- R045 CODEOWNER review policy: applies — .github/CODEOWNERS (@nowpa; sensitive surfaces listed).
- R046 PR/commit conventions: applies — .github/pull_request_template.md + CONTRIBUTING.md.
- R047 stale issue policy: applies — SUPPORT.md stale-issue policy (needs-info reminder/closure, no stale-bot).
- R048 moderation basics: applies — CODE_OF_CONDUCT.md + conduct issue template.
- R049 succession/archive plan: applies — succession/archive note in CONTRIBUTING.md; archived marking if unmaintained.
- R050 hot/trending domain selection: coordinator — five-project queue selection, not this repo's gate.
- R051 coordinator approval for new projects: coordinator — approval for the next project is recorded outside this repo; QUEUE.md tracks only this project's queue position.

## Addition 40 (40)

- R052 publish queue ledger: applies — QUEUE.md publish-day checklist.
- R053 security patch exception: applies — QUEUE.md publish-day checklist (security patch may break the one-per-day queue, recorded there) + SECURITY.md reporting path.
- R054 public checklist: applies — QUEUE.md publish-day checklist.
- R055 CI cancelled not pass: applies — QUEUE.md exact-commit CI item (cancelled does not count).
- R056 Dependabot SLA detail: applies — .github/dependabot.yml + QUEUE.md Dependabot item.
- R057 flaky test root cause: applies — paired regression tests in tests/test_gridgumshoe.py.
- R058 rename global sync: applies — dash naming decision in README/QUEUE.md; grep at freeze.
- R059 docs expiry scan: applies — README/CHANGELOG/QUEUE/skill sync; freeze grep in QUEUE.md.
- R060 performance budget detail: applies — caps in gridgumshoe.py (256 MiB, 2M cells, 55s budget).
- R061 resource limits: applies — caps in gridgumshoe.py (256 MiB, 2M cells, 55s budget).
- R062 path safety detail: applies — read-only input; zip/XML guards in load_xlsx.
- R063 atomic output detail: applies — checker writes nothing; stdout report only.
- R064 deterministic output detail: applies — sorted findings in check(); stable JSON keys.
- R065 exit code contract detail: applies — exit 0/1/2 in main() + README contract + CI demo step.
- R066 JSON schema version detail: applies — schema_version 1 in main() JSON output.
- R067 backward compat deadline: applies — CHANGELOG.md; compat window from v0.1.0.
- R068 accessibility threshold: applies — ACCESSIBILITY.md.
- R069 encoding/locale detail: applies — load_csv encodings/delimiters; normalize_label in gridgumshoe.py.
- R070 examples in CI detail: applies — examples/ demo step in ci.yml.
- R071 promotion baseline data: applies — docs/promotion-baseline.md.
- R072 fuzz/property tests: deferred — trigger/reason in docs/rule-applicability.md (post-v0.1.0 stabilisation).
- R073 mutation threshold: deferred — trigger/reason in docs/rule-applicability.md (post-v0.1.0 stabilisation).
- R074 critical-path coverage: deferred — trigger/reason in docs/rule-applicability.md (post-v0.1.0 stabilisation).
- R075 SBOM/provenance verification: deferred — SBOM deferred (zero dependencies); release attestation + SHA-256 apply via .github/workflows/release.yml.
- R076 reproducible zip: deferred — no byte-for-byte reproducibility claim in v0.1.0; release.yml draft-first `git archive` zip + .sha256 + attestation only. Trigger: first user request for reproducible builds.
- R077 yank/rollback: deferred — published releases immutable; broken release superseded by new patch, never yanked/rewritten (docs/rule-applicability.md).
- R078 support matrix/EOL: applies — SECURITY.md Supported versions + README CI matrix (Python 3.9/3.12/3.13).
- R079 dependency age: applies — zero runtime dependencies; GitHub Actions SHA-pinned in .github/workflows/ + Dependabot (.github/dependabot.yml) with QUEUE.md SLA item.
- R080 automatic license scan: deferred — no automatic licence scan workflow; zero runtime dependencies, LICENSE MIT nowpa; add scan if dependencies arrive.
- R081 token least privilege detail: applies — workflow permissions contents:read in ci.yml; SHA-pinned actions.
- R082 CODEOWNER review detail: applies — .github/CODEOWNERS.
- R083 PR/commit norms: applies — .github/pull_request_template.md + CONTRIBUTING.md.
- R084 ADR: deferred — trigger/reason in docs/rule-applicability.md (first architectural reversal).
- R085 postmortem: deferred — trigger/reason in docs/rule-applicability.md (first incident).
- R086 stale issue detail: applies — SUPPORT.md stale-issue policy (no stale-bot closing without maintainer review).
- R087 moderation detail: applies — CODE_OF_CONDUCT.md + .github/ISSUE_TEMPLATE/code_of_conduct.md reporting path.
- R088 AI disclosure detail: applies — CONTRIBUTING.md AI-assistance disclosure section.
- R089 telemetry opt-in detail: applies — no telemetry anywhere in gridgumshoe.py (nothing to opt into); SECURITY.md threat model.
- R090 backup restore drill: deferred — no hosted data to restore; git history is the backup; trigger: any hosted service.
- R091 quarterly rule review: deferred — quarterly rule review starts after first release; this ledger reviewed 2026-12-26.

## Addition 30 (30)

- R092 user problem evidence: applies — README What it checks + issue templates (false-positive/missed-check).
- R093 competitor star ceiling: applies — README How it compares + docs/promotion-baseline.md.
- R094 elimination criteria: applies — docs/promotion-baseline.md elimination criteria (+90d).
- R095 north-star metric: applies — docs/promotion-baseline.md north-star metric.
- R096 10-second demo: applies — README first-screen demo + examples/ CI step.
- R097 one-command install: deferred — README Install is clone/cd/run (three commands) of a single file; not on PyPI/uvx yet (Q13 deferred), stated plainly so no fake pip install. Trigger: PyPI/uvx packaging.
- R098 first-run experience: applies — README demo; empty file exits 2 (never clean).
- R099 dry-run/undo: not-applicable — checker never modifies input (nothing to undo); release dry-run is in QUEUE.md.
- R100 config precedence: not-applicable — no config file; CLI flags only (README Usage).
- R101 log redaction: not-applicable — no logs beyond the report; findings quote cell contents (SECURITY.md warns before pasting).
- R102 network backoff: not-applicable — no network at all.
- R103 release announcement checklist: applies — QUEUE.md publish-day checklist.
- R104 empty state: applies — README demo; empty file exits 2 (never clean).
- R105 error recovery: applies — exit 2 with plain-language error; JSON error object.
- R106 env vars documented: applies — gridgumshoe.py reads no environment variables; CLI flags only (README Usage).
- R107 log levels: not-applicable — no log levels; report + exit codes only.
- R108 date/timezone: applies — serial-60/date handling in gridgumshoe.py; Asia/Taipei dates in QUEUE.md.
- R109 number/currency formats: applies — parse_number money formats + README real-world files.
- R110 Unicode normalization: applies — load_csv encodings/delimiters; normalize_label in gridgumshoe.py.
- R111 large-file streaming: applies — zip parts are read streaming against the 256 MiB decompressed budget and CSV is read under the cell cap; over-cap exits 2, never a truncated clean.
- R112 concurrency locks: not-applicable — single-file, single-run; no shared state to lock.
- R113 cache invalidation: not-applicable — no persistent/cross-run cache; in-process lru_cache only, nothing to invalidate.
- R114 browser matrix: not-applicable — no web surface; CI matrix is OS/Python (.github/workflows/ci.yml).
- R115 mobile viewport: not-applicable — no web/mobile surface.
- R116 print/PDF: not-applicable — Markdown/JSON report only.
- R117 SEO/social metadata: not-applicable — no website; social preview PNG + alt text in docs/social-preview.md.
- R118 analytics privacy: not-applicable — no analytics/telemetry.
- R119 community reply templates: applies — SUPPORT.md reply templates + issue templates.
- R120 docs index: applies — README Documentation index.
- R121 rule cost review: applies — this ledger reviewed 2026-12-26; quarterly review deferred item.

## Addition 8 (8)

- R122 threat model: applies — SECURITY.md Threat model.
- R123 data classification and deletion: applies — SECURITY.md (no collection, no upload, synthetic data only).
- R124 cost budget: applies — zero-dependency, no hosted service; caps in gridgumshoe.py.
- R125 package namespace check: applies — README not-on-PyPI warning; PyPI/npm check at freeze (QUEUE.md).
- R126 name pronounceable/spellable: applies — GridGumshoe name + dash decision in README.
- R127 screenshot alt text/video captions: applies — social preview alt text in docs/social-preview.md; real screenshot/GIF deferred post-release (QUEUE.md).
- R128 CITATION.cff detail: applies — CITATION.cff (version 0.1.0; date-released 2026-12-26, release.yml asserts it matches CHANGELOG).
- R129 succession and archive plan: applies — CONTRIBUTING.md succession/archive note.

## Addition 12 (12)

- R130 export/import: deferred — trigger/reason in docs/rule-applicability.md (hosted version).
- R131 API quota alerts: deferred — trigger/reason in docs/rule-applicability.md (hosted version).
- R132 feature flag/canary: deferred — trigger/reason in docs/rule-applicability.md (hosted version).
- R133 A/B test ethics: deferred — trigger/reason in docs/rule-applicability.md (hosted version).
- R134 user research consent anonymisation: deferred — trigger/reason in docs/rule-applicability.md (hosted version).
- R135 translation glossary: deferred — trigger: a second translated README or an external translator appears.
- R136 social handle consistency: applies — nowpa handle; promotion accounts pending nowpa (QUEUE.md).
- R137 accessibility statement detail: applies — ACCESSIBILITY.md.
- R138 security.txt detail: applies — security.txt at repo root; not served from /.well-known/ (no website/Pages), canonical contact also in SECURITY.md.
- R139 incident severity: deferred — incident severity process starts with first public incident/users; SECURITY.md reporting path exists.
- R140 status page: deferred — trigger/reason in docs/rule-applicability.md (hosted version).
- R141 governance: deferred — trigger: a second maintainer joins.

## Enterprise 15 (15)

- R142 SOC 2/ISO 27001: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R143 GDPR/CCPA: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R144 penetration testing: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R145 bug bounty safe harbour: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R146 SLA/SLO/error budget: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R147 on-call: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R148 disaster recovery RTO/RPO: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R149 multi-region backup failover: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R150 supplier risk: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R151 procurement/legal: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R152 background checks and offboarding: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R153 data residency cross-border: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R154 encryption key rotation HSM: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R155 audit log retention: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.
- R156 insurance and liability cap: enterprise-off — no paying/enterprise customers, no hosted service, no stored user data.

## Implementation queue (24)

Numbering matches the memory PDF 24-item queue exactly
(2026-12-25 23:10).

- Q01 GridGumshoe public wrap-up: applies — QUEUE.md publish-day checklist; assigned 2026-12-26; publish-day evidence pending in QUEUE.md.
- Q02 five-project CITATION.cff: applies — CITATION.cff in this repo (date-released at freeze); other projects coordinator.
- Q03 security.txt/accessibility statement: applies — security.txt + ACCESSIBILITY.md.
- Q04 social preview original artwork: applies — docs/social-preview.png + alt text; upload at publish.
- Q05 real screenshot/GIF + alt text: deferred — post-v0.1.0 (QUEUE.md), not faked.
- Q06 zh-TW README evaluation: applies — README.zh-TW.md.
- Q07 promotion baseline + announcement checklist: applies — docs/promotion-baseline.md; refresh on publish date.
- Q08 memory PDF update: coordinator — outside this repo.
- Q09 CapOrClean SARIF: coordinator/other-project.
- Q10 CapOrClean permission-isolated waivers: coordinator/other-project.
- Q11 CapOrClean PR sticky comment: coordinator/other-project.
- Q12 false-positive benchmark: deferred — trigger: first batch of external false-positive reports or a competitor comparison run; paired must-flag/clean tests meanwhile.
- Q13 PyPI/uvx: deferred — post-v0.1.0 thin-packaging evaluation (QUEUE.md).
- Q14 Homebrew/Docker: deferred — post-v0.1.0 (docs/rule-applicability.md roadmap).
- Q15 MCP wrapper: deferred — post-v0.1.0 (docs/rule-applicability.md roadmap).
- Q16 VS Code extension evaluation: deferred — post-v0.1.0 (docs/rule-applicability.md roadmap).
- Q17 examples CI: applies — demo step in ci.yml (messy exit 1, clean exit 0).
- Q18 roadmap/elimination criteria: applies — QUEUE.md roadmap + docs/promotion-baseline.md elimination criteria.
- Q19 promotion: deferred — after public release; nowpa timing/accounts pending.
- Q20 sixth project: coordinator — shortlist to nowpa for decision.
- Q21 Discussions with users: deferred — off until users arrive (QUEUE.md).
- Q22 docs site: deferred — README + docs/ until users arrive.
- Q23 Sponsor/FUNDING: deferred — no FUNDING file until nowpa decides.
- Q24 web scanner/paid/enterprise SLA: deferred — no hosted/paid surface; enterprise rules off above with reasons.
