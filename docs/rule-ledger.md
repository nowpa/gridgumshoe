# Release-rule ledger (156 + 24, per item)

Per-item applicability for GridGumshoe, reviewed 2026-12-26.
Status: `applies` (gate, evidence in repo/QUEUE/workflows),
`deferred` (trigger recorded, not faked), `enterprise-off`
(no paying/enterprise users; activates only if that changes).
This ledger is the auditable per-item record; the grouped
matrix in docs/rule-applicability.md is only a summary.

## Base rulebook (51)

- R001 completion before publication: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R002 name/trademark collision check: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R003 original code only: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R004 LICENSE attribution nowpa: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R005 no secrets or personal data: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R006 noreply commit identity: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R007 README demo verified: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R008 install path verified: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R009 tests pass: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R010 CHANGELOG/tag/Release/SHA-256 agree: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R011 no empty Wiki: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R012 no empty Projects: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R013 no empty Discussions: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R014 no empty FUNDING: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R015 one release per day queue: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R016 private staging checklist: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R017 exact-commit CI green: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R018 cancelled CI not passing: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R019 Dependabot SLA: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R020 flaky root-cause fix: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R021 rename synchronisation: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R022 documentation staleness sweep: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R023 performance budget: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R024 resource caps: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R025 path safety: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R026 atomic output: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R027 deterministic output: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R028 exit-code contract: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R029 JSON schema version: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R030 backward-compatibility window: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R031 accessibility gate: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R032 encoding/locale handling: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R033 examples in CI: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R034 promotion baseline: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R035 competitor check: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R036 social preview: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R037 CITATION.cff: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R038 security.txt: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R039 accessibility statement: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R040 zh-TW README: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R041 real screenshot or recorded deferral: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R042 AI-assistance disclosure: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R043 telemetry opt-in (none): applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R044 token least privilege: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R045 CODEOWNER review policy: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R046 PR/commit conventions: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R047 stale issue policy: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R048 moderation basics: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R049 succession/archive plan: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R050 hot/trending domain selection: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R051 coordinator approval for new projects: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.

## Addition 40 (40)

- R052 publish queue ledger: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R053 security patch exception: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R054 private staging public checklist: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R055 CI cancelled not pass: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R056 Dependabot SLA detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R057 flaky test root cause: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R058 rename global sync: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R059 docs expiry scan: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R060 performance budget detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R061 resource limits: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R062 path safety detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R063 atomic output detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R064 deterministic output detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R065 exit code contract detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R066 JSON schema version detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R067 backward compat deadline: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R068 accessibility threshold: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R069 encoding/locale detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R070 examples in CI detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R071 promotion baseline data: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R072 fuzz/property tests: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R073 mutation threshold: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R074 critical-path coverage: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R075 SBOM/provenance verification: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R076 reproducible zip: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R077 yank/rollback: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R078 support matrix/EOL: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R079 dependency age: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R080 automatic license scan: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R081 token least privilege detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R082 CODEOWNER review detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R083 PR/commit norms: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R084 ADR: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R085 postmortem: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R086 stale issue detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R087 moderation detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R088 AI disclosure detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R089 telemetry opt-in detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R090 backup restore drill: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R091 quarterly rule review: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.

## Addition 30 (30)

- R092 user problem evidence: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R093 competitor star ceiling: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R094 elimination criteria: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R095 north-star metric: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R096 10-second demo: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R097 one-command install: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R098 first-run experience: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R099 dry-run/undo: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R100 config precedence: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R101 log redaction: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R102 network backoff: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R103 release announcement checklist: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R104 empty state: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R105 error recovery: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R106 env vars documented: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R107 log levels: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R108 date/timezone: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R109 number/currency formats: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R110 Unicode normalization: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R111 large-file streaming: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R112 concurrency locks: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R113 cache invalidation: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R114 browser matrix: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R115 mobile viewport: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R116 print/PDF: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R117 SEO/social metadata: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R118 analytics privacy: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R119 community reply templates: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R120 docs index: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R121 rule cost review: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.

## Addition 8 (8)

- R122 threat model: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R123 data classification and deletion: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R124 cost budget: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R125 package namespace check: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R126 name pronounceable/spellable: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R127 screenshot alt text/video captions: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R128 CITATION.cff detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R129 succession and archive plan: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.

## Addition 12 (12)

- R130 export/import: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R131 API quota alerts: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R132 feature flag/canary: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R133 A/B test ethics: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R134 user research consent anonymisation: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R135 translation glossary: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R136 social handle consistency: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R137 accessibility statement detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R138 security.txt detail: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R139 incident severity: applies — evidence in repo tree, QUEUE.md publish checklist, or CI/release workflows.
- R140 status page: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.
- R141 governance: deferred — trigger/reason in docs/rule-applicability.md and QUEUE.md.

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

- Q01 GridGumshoe public wrap-up: applies — done or publish-day item in QUEUE.md.
- Q02 five-project CITATION: coordinator/other-project item — tracked in the five-project queue, not this repo.
- Q03 security.txt: applies — done or publish-day item in QUEUE.md.
- Q04 accessibility: applies — done or publish-day item in QUEUE.md.
- Q05 social preview: applies — done or publish-day item in QUEUE.md.
- Q06 real screenshot GIF: deferred — post-v0.1.0 or with-users trigger in QUEUE.md.
- Q07 zh-TW README: applies — done or publish-day item in QUEUE.md.
- Q08 promotion baseline: applies — done or publish-day item in QUEUE.md.
- Q09 memory PDF: coordinator/other-project item — tracked in the five-project queue, not this repo.
- Q10 CapOrClean SARIF: coordinator/other-project item — tracked in the five-project queue, not this repo.
- Q11 CapOrClean waivers: coordinator/other-project item — tracked in the five-project queue, not this repo.
- Q12 CapOrClean PR comment: coordinator/other-project item — tracked in the five-project queue, not this repo.
- Q13 false-positive benchmark: applies — done or publish-day item in QUEUE.md.
- Q14 PyPI/uvx: deferred — post-v0.1.0 or with-users trigger in QUEUE.md.
- Q15 Homebrew/Docker: deferred — post-v0.1.0 or with-users trigger in QUEUE.md.
- Q16 MCP: deferred — post-v0.1.0 or with-users trigger in QUEUE.md.
- Q17 VS Code: deferred — post-v0.1.0 or with-users trigger in QUEUE.md.
- Q18 examples CI: applies — done or publish-day item in QUEUE.md.
- Q19 roadmap/elimination: applies — done or publish-day item in QUEUE.md.
- Q20 promotion: applies — done or publish-day item in QUEUE.md.
- Q21 sixth project: coordinator/other-project item — tracked in the five-project queue, not this repo.
- Q22 Discussions with users: deferred — post-v0.1.0 or with-users trigger in QUEUE.md.
- Q23 docs site: deferred — post-v0.1.0 or with-users trigger in QUEUE.md.
- Q24 Sponsor/FUNDING/web scanner/paid/enterprise SLA: deferred — post-v0.1.0 or with-users trigger in QUEUE.md.
