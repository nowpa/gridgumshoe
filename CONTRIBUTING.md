
# Contributing to GridGumshoe

Thanks for helping catch lying spreadsheets. Small, sharp changes
are the house style. Participation is governed by the
[code of conduct](CODE_OF_CONDUCT.md); for help rather than a
change, see [SUPPORT.md](SUPPORT.md).

## Ground rules

- **Zero dependencies.** GridGumshoe is one Python file using only
  the standard library (Python 3.9+). A change that adds a
  dependency needs a very good reason and a license check first.
- **No network, no telemetry, never modify the input file.** The
  checker reads a spreadsheet and reports; it must stay safe to
  point at an untrusted file.
- **False positives are bugs.** A finding on a correct sheet is as
  serious as a missed error. Every check change should come with
  both sides: a case that must fire and a legal case that must not.
- **Honest docs.** If a change alters behaviour, update the README
  checks table / known limitations and `CHANGELOG.md` in the same
  pull request. Claims must match what the code actually does.

## Development

```bash
git clone https://github.com/nowpa/gridgumshoe.git
cd gridgumshoe
python3 -m unittest discover -s tests
python3 gridgumshoe.py examples/messy.csv   # exits 1, 3 errors + 1 warning
python3 gridgumshoe.py examples/clean.csv   # exits 0
```

Add tests in `tests/test_gridgumshoe.py` for new checks and for
every false-positive fix, using the smallest spreadsheet that
reproduces the case. Do not commit real spreadsheets containing
anyone's data — synthetic examples only.

## Pull requests

- Keep one change per pull request and explain the spreadsheet
  shape that motivated it.
- CI (tests on Linux/macOS/Windows, Python 3.9, 3.12, and 3.13, plus
  dependency review) must pass.
- By contributing, you agree that your contribution is licensed
  under the same MIT License as the project (inbound = outbound).
  Only submit code and text you have the right to license that way.
