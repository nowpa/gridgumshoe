# Support

- **A check fired on a correct sheet?** Open a
  [false-positive report](https://github.com/nowpa/gridgumshoe/issues/new?template=false_positive.md)
  with the smallest synthetic file that reproduces it.
- **A wrong sheet reported clean?** Open a
  [missed-check report](https://github.com/nowpa/gridgumshoe/issues/new?template=missed_check.md).
  A false "No problems found" is the most serious bug here.
- **A file won't read, or the tool crashes?** Open a
  [bug report](https://github.com/nowpa/gridgumshoe/issues/new?template=bug_report.md)
  with the command, the exit code, and the error message. Never
  attach a real spreadsheet containing private data — a synthetic
  file with the same shape is enough.
- **Want a new check or format?** Open a
  [feature request](https://github.com/nowpa/gridgumshoe/issues/new?template=feature_request.md)
  with a concrete example shape and its false-positive risk.
- **Questions about a finding** are welcome as
  [question issues](https://github.com/nowpa/gridgumshoe/issues/new?template=question.md);
  include the finding code (for example `total-mismatch`) and
  the relevant cells.
- **Accessibility problems** with the report or docs: open an
  [accessibility report](https://github.com/nowpa/gridgumshoe/issues/new?template=accessibility.md).
- **Security issues** go through the private channel in
  [SECURITY.md](SECURITY.md), not public issues. Conduct problems
  follow [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md): there is no
  private conduct inbox, so conduct reports are public issues
  (minimum detail only), not a private channel.
- **Want to fix it yourself?** [CONTRIBUTING.md](CONTRIBUTING.md)
  explains the ground rules (zero dependencies, false positives
  are bugs, dual test cases).

GridGumshoe is maintained by one person as an open-source tool;
there is no commercial support or SLA. First response to a
new issue is best-effort (target: 48 hours); a fix may take longer and is
never rushed past its tests. Please check the README's
[known limitations](README.md#known-limitations) first — several
"misses" are documented scope, and a report that narrows one is
still welcome.

## Stale issues

Issues labelled `needs-info` with no reply for 30 days get a
reminder; after 60 days without the requested information they
may be closed as not planned. Reopening with the missing
information is always welcome. No stale-bot closes issues
without maintainer review.

## Reply templates

- Needs information: "Thanks for the report. Could you add the
  smallest synthetic file that reproduces this, plus the
  GridGumshoe version, Python version, OS, and the full report
  output? Synthetic data only — never a real spreadsheet."
- Documented limitation: "This shape is a known limitation
  (README, Known limitations). A synthetic example that narrows
  it is still welcome and will be tracked."
- Fixed: "Fixed in <version> with paired regression tests (legal
  case clean, wrong case flagged). Please reopen if it still
  reproduces on that version."
