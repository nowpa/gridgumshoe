## What this changes

<!-- One change per pull request. Name the spreadsheet shape that
     motivated it. -->

## False-positive / missed-check pair

<!-- For check changes: the case that must fire and the legal case
     that must not, with tests for both. -->

## Checklist

- [ ] `python3 -m unittest discover -s tests` passes (Windows: `py -3 -m unittest discover -s tests`)
- [ ] Demo still behaves: `examples/messy.csv` exits 1,
      `examples/clean.csv` exits 0
- [ ] README checks table / known limitations updated if behaviour changed
- [ ] `CHANGELOG.md` updated under Unreleased (create the `## Unreleased` heading if absent)
- [ ] Skill copy synced: `cp gridgumshoe.py skills/grid-gumshoe/gridgumshoe.py` (CI also syncs it)
- [ ] Action/pre-commit interfaces touched? CI self-tests updated
- [ ] AI assistance used? Disclosed here per CONTRIBUTING.md
      (tool and what it touched), or "none"
- [ ] No new dependencies, no network calls, input file never modified
- [ ] No real spreadsheet data in tests or examples (synthetic only)
