# Contributing to GridGumshoe

Thanks for helping catch lying spreadsheets. Small, sharp changes
are the house style. Participation is governed by the
[code of conduct](CODE_OF_CONDUCT.md); for help rather than a
change, see [SUPPORT.md](SUPPORT.md).

## Ground rules

- **Zero dependencies.** The checker is one Python file using
  only the standard library (Python 3.9+; CI tests 3.9, 3.12
  and 3.13). A change that adds a dependency needs a very good
  reason and a license check first.
- **Skill copy stays in sync.** `skills/grid-gumshoe/gridgumshoe.py`
  is a byte-identical copy of the root checker for agent-skill
  installs. After editing `gridgumshoe.py`, copy it over
  (`cp gridgumshoe.py skills/grid-gumshoe/gridgumshoe.py`); a
  test and a CI `cmp` guard fail otherwise.
- **No network, no telemetry, never modify the input file.** The
  checker reads a spreadsheet and reports; it must stay safe to
  point at an untrusted file.
- **False positives are bugs.** A finding on a correct sheet is as
  serious as a missed error. Every check change should come with
  both sides: a case that must fire and a legal case that must not.
- **AI assistance.** This project is developed with AI
  assistance; disclose AI-assisted contributions in the pull
  request and verify them with paired tests like any other
  change.
- **Honest docs.** If a change alters behaviour, update the README
  checks table / known limitations and `CHANGELOG.md` (create the `## Unreleased` heading
  if absent) in the same
  pull request. Claims must match what the code actually does.
- **Sync checklist.** Before opening a PR, check every
  surface that repeats a fact: test count (README,
  CHANGELOG, QUEUE — all three, same commit), version
  (`__version__`, CITATION.cff, CHANGELOG heading, skill
  version), check count/codes (README table, SKILL.md,
  `CHECK_CODES`), known limitations, resource caps
  (README + SECURITY.md), competitor table/baseline, and
  the GitHub Action + pre-commit interfaces
  (`action.yml`, `.pre-commit-hooks.yaml`, README
  examples). A stale number in any one of them is a
  release-blocking bug, not a typo.

## Development

Fork the repository on GitHub first, then:

```bash
git clone https://github.com/<your-username>/gridgumshoe.git
cd gridgumshoe
git remote add upstream https://github.com/nowpa/gridgumshoe.git
git checkout -b my-change
python3 -m unittest discover -s tests
python3 gridgumshoe.py examples/messy.csv   # exits 1, 3 errors + 1 warning
python3 gridgumshoe.py examples/clean.csv   # exits 0
```

On Windows use `py -3` instead of `python3` (the `python3`
name is a Microsoft Store stub) and `Copy-Item` instead of
`cp` for the skill copy; see the README install notes.

Add tests in `tests/test_gridgumshoe.py` for new checks and for
every false-positive fix, using the smallest spreadsheet that
reproduces the case. Do not commit real spreadsheets containing
anyone's data — synthetic examples only.

## Pull requests

- Push your branch to your fork
  (`git push -u origin my-change`) and open a pull request
  against `nowpa/gridgumshoe` `main`. `main` is protected:
  changes land only by pull request, the branch must be up
  to date with `main` (strict status checks; sync with
  `git fetch upstream && git rebase upstream/main`), and
  history stays linear. First-time contributors' workflow
  runs need maintainer approval before CI starts, so a new
  PR may sit at "waiting for approval" — that is expected,
  not a failure.
- Keep one change per pull request and explain the spreadsheet
  shape that motivated it.
- CI (tests on Linux/macOS/Windows, Python 3.9, 3.12, and
  3.13) must pass. Dependency review will run on
  post-public pull requests and will be expected to pass
  there; it is not a required status check, and its first
  green post-public run will be recorded in QUEUE.md (the
  first release ships under the recorded exemption).
- Dependabot: minor/patch action updates are grouped weekly.
  Major-version PRs are reviewed individually against the
  upstream changelog within 7 days (security updates within
  48 hours); a major bump is never merged on a stale base —
  rebase and re-run the full matrix first.
- By contributing, you agree that your contribution is licensed
  under the same MIT License as the project (inbound = outbound).
  Only submit code and text you have the right to license that way.

## Succession and archive plan

GridGumshoe is maintained by nowpa. If it becomes
unmaintained, the repository will be marked archived on
GitHub (read-only) rather than left silently stale, and the
README will say so; the MIT licence lets anyone fork and
continue it. A successor maintainer, if one is appointed,
will be named here and in the README before any transfer.


## Commit messages and history

History is linear (no merge commits on `main`). Commit
subjects are descriptive and name the area touched, e.g.
`Database functions, P0 caps, HR KPIs` or
`QUEUE: pre-public assertions, slip rule`. No prefix
taxonomy is required and a body is optional (most
pre-public commits have none); when behaviour changes,
record test counts and evidence in the body or the pull
request. This describes the convention from the first
public release onward.
