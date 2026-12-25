# Queue

Open tickets from the read-only A/B/C probe rounds and the
publish-day checklist. Fixed items move to CHANGELOG.md.

Decision (2026-12-25): this file stays in the public repo
for transparency — it contains no secrets or personal data —
but is excluded from the release zip via `export-ignore`
in `.gitattributes`, along with `tests/`, `.github/` and
`docs/`. The zip is the user-facing surface only.

## Open (roadmap, not release blockers)

- [x] 156-rule + 24-item queue: per-item ledger built at
      docs/rule-ledger.md (R001-R156 + Q01-Q24, applies /
      deferred / enterprise-off with reasons), reviewed
      2026-12-26. docs/rule-applicability.md remains the
      grouped summary only.

- [ ] Formula-pattern analysis: inconsistent formulas down a
  column, a constant interrupting a formula run, `SUM`
  stopping one row short. Needs false-positive evidence
  before shipping (README limitations disclose the gap).
- [ ] Duplicate invoice rows, blank gaps, serial-number
  gaps, statistical outliers. Same false-positive bar.
- [ ] Data-validation and sheet-protection presence notes;
  print settings and freeze panes are out of scope.
- [ ] Thin packaging evaluation (PEP 723 inline metadata /
  pyproject / PyPI / uvx) against the one-file promise,
  consistent with the other Python projects. Post-v0.1.0.
- [ ] OpenSSF Scorecard: prepare (pinned actions, branch
  protection, security policy already align); run and badge
  only after going public, with the score verified then.
- [ ] Profile pin: after publication, ask nowpa whether to
      pin GridGumshoe on the profile; do not pin or push
      profile changes without that decision.
- [ ] Profile README/badges: prepare the GridGumshoe entry
  text after publication; do not push profile changes
  without nowpa's go-ahead.
- [ ] Weighted-average rate rows and `Closing balance` /
  期末餘額 / `Total days` labels: disclosed as not verified
  in README limitations; revisit with real-world samples.
  (Bare `Balance` is a total label; closing balance is not,
  because it needs an opening balance.)
- [ ] Real screenshot/GIF for the README: deferred until
  after first release (social preview PNG exists with alt
  text); record the deferral, do not fake a screenshot.

## Publish-day checklist (date assigned by coordinator)

No date is assumed here. GridGumshoe publishes only on its
assigned day in the five-project queue (one project per day,
Asia/Taipei), after every gate below passes on the exact
release commit. Order matters: settings that need a public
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
git archive --format=zip --prefix=gridgumshoe-0.1.0/ HEAD --output=/tmp/gg.zip && unzip -l /tmp/gg.zip  # no QUEUE/tests/.github/docs
gh label list --repo nowpa/gridgumshoe --limit 50  # 17 labels
gh run list --repo nowpa/gridgumshoe --workflow CI --branch main --commit $(git rev-parse HEAD)  # exact SHA, CI 9/9
```

Dry-run ledger: each pre-tag rehearsal records date
(Asia/Taipei), commit SHA, CI run URL and fresh-clone
result here.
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

- [ ] Confirm queue position: coordinator assigns the date;
      no other project publishes that day.
- [ ] Dependabot: PR #1 (actions/checkout 4.4.0 → 7.0.1)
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
      when it exists. Dependency-review cannot go green while
      private (`Forbidden` staging issue), so its green
      evidence is the first post-public pull request run
      against the same tree; if the first release must ship
      before that PR exists, record an explicit first-release
      exemption here with the reason, and record the run URL
      when it exists. Never claim a green that was not run.
- [ ] Freeze: CHANGELOG `## Unreleased` →
      `## v0.1.0 — <assigned date>`; CITATION.cff version
      0.1.0 and `date-released` set to the same date
      (Asia/Taipei calendar date). Refresh the competitor
      table and promotion baseline on the assigned date
      before freezing; star counts are dated evidence.
- [ ] Push the freeze commit; CI green 9/9 on that exact
      commit while still private (cancelled/queued does not
      count); dependency-review is the only expected
      private-staging failure.
- [ ] Fresh-clone verification of the exact release commit:
      full test suite, demo messy exit 1 (3 errors,
      1 warning) and clean exit 0 verbatim from README,
      skill-copy `cmp`, release-zip listing contains no
      QUEUE.md/tests/.github/docs.
- [ ] History scan: `gitleaks git --log-opts="--all" .`
      (record tool version, command, date Asia/Taipei and
      result here; no findings expected) plus
      `git log --format='%ae %ce' | sort -u` noreply-only.
      No secrets/personal data in history.
- [ ] Labels synced from `.github/labels.yml` (17 labels:
      bug, enhancement, question, documentation,
      accessibility, security, conduct, needs-triage,
      false-positive, false-negative, good first issue,
      help wanted, duplicate, invalid, wontfix,
      dependencies, github-actions) — verify against the
      remote with `gh label list` at publish time.
- [ ] Description set ("A detective for your spreadsheets:
      catches totals that don't add up, formula errors,
      circular/broken references, magic numbers, and hidden
      rows in SUMs. One Python file, zero dependencies, no
      network."), topics set (agent-skill, ci, cli, csv,
      data-quality, data-validation, developer-tools, excel,
      lint, open-source, python, spreadsheet, xlsx,
      zero-dependencies), homepage is https://github.com/nowpa/gridgumshoe/releases (accept the brief empty window before the first
      release exists; verify it resolves after tagging).
- [ ] Social preview PNG ready: `docs/social-preview.png`
      (1280×640) with alt text in `docs/social-preview.md`.
- [ ] Discussions decision recorded: leave Discussions,
      Wiki and Projects off (no empty surfaces); revisit
      when users arrive. No FUNDING file.
- [ ] Exit-code/JSON contract re-checked against README:
      0 clean, 1 findings at/above `--fail-on`, 2 unreadable
      or bad arguments; JSON carries `schema_version: 1`
      with symmetric `error`/`findings`/`summary` keys.

### Go public, then immediately apply settings

- [ ] Make the repo public.
- [ ] Branch protection on `main`: require pull requests,
      required status checks (strict, up-to-date branches)
      with exactly these names — `test (ubuntu-24.04, 3.9)`,
      `test (ubuntu-24.04, 3.12)`, `test (ubuntu-24.04, 3.13)`,
      `test (windows-latest, 3.9)`,
      `test (windows-latest, 3.12)`,
      `test (windows-latest, 3.13)`,
      `test (macos-latest, 3.9)`, `test (macos-latest, 3.12)`,
      `test (macos-latest, 3.13)` — exactly these 9 required
      checks (coordinator spec). `dependency-review` is NOT
      a required check: it only runs on pull requests and
      cannot go green while private, so requiring it would
      stall the first post-public PR; its green evidence is
      recorded from that PR run instead. Require linear
      history, require conversation
      resolution, block force-pushes and deletions. Do not
      require code-owner review approval while CODEOWNERS is
      solely `@nowpa` (self-approval deadlock); require PRs
      without mandatory approval, admin enforcement on.
- [ ] Tag ruleset for `v*`: restrict creation to the
      maintainer, no bypass actors.
- [ ] Secret scanning + push protection on, including
      validity checks and non-provider patterns where
      available.
- [ ] Private vulnerability reporting on FIRST after going
      public (SECURITY.md/security.txt link to it; while
      private the link 404s — do not announce before PVR is
      live), then unauthenticated clone + link scan of
      README/SECURITY/security.txt/homepage.
- [ ] CodeQL default setup on (or record why deferred).
- [ ] Dependabot alerts and security updates: already on
      (verified live 2026-12-26, including automated
      security fixes) — verify only after going public.
- [ ] Actions permissions: default workflow permissions
      read-only and SHA pinning required are already on
      (verified live 2026-12-26) — verify only; fork PR
      workflows require approval.
- [ ] Immutable releases: already on (verified live
      2026-12-26) — verify before tagging, so the first
      release is immutable from birth (the workflow is
      draft-first and idempotent for re-runs).
- [ ] Upload social preview PNG; confirm Discussions/Wiki/
      Projects remain off.
- [ ] Empty-window handling: between going public and
      tagging, the repo has no release and the homepage
      link is empty. Keep the window short (same sitting),
      apply settings in the order above, and verify each
      with its settings page or `gh api` before tagging.

### Tag and verify

- [ ] CI green 9/9 on the exact commit to be tagged
      (cancelled/queued does not count). Dependency-review
      only runs on pull requests, so its green evidence is
      the Dependabot/freeze PR run against the same tree;
      record that run URL here at publish time.
- [ ] Pre-tag dry-run: run the release workflow's build
      steps locally on the frozen commit (zip, `.sha256`,
      listing) and record it in the dry-run ledger above;
      undo path is deleting the draft release/tag before
      publication — after publication, immutable releases
      mean a broken release is superseded by a new patch
      version, never yanked or rewritten.
- [ ] Tag `v0.1.0`; release workflow builds the zip,
      `.sha256` and attestation, draft-first.
- [ ] Verify the published Release: zip contents (no
      QUEUE/tests/.github/docs), `sha256sum -c`,
      `gh attestation verify`, homepage link resolves.
- [ ] Re-record promotion baseline (stars/forks/watchers/
      views/clones, competitor stars via GitHub API) in
      `docs/promotion-baseline.md` via a post-release PR
      (branch protection requires PRs).
- [ ] Send only the repo URL to nowpa.
