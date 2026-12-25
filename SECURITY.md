
# Security policy

## Reporting a vulnerability

Please report security issues privately through GitHub's
[private vulnerability reporting](https://github.com/nowpa/gridgumshoe/security/advisories/new)
for this repository — not as a public issue. Include the smallest
file or input that reproduces the problem (synthetic data only,
never a real spreadsheet with someone's data) and what you
expected instead. Reports are acknowledged as soon as practical,
and fixes ship as a patch release with a changelog entry.

## Supported versions

Only the latest release is supported. GridGumshoe is a single
zero-dependency Python file; upgrading is replacing that file.

## Threat model

GridGumshoe is built to be pointed at untrusted spreadsheets:

- It makes no network requests, collects no telemetry, and never
  writes to the input file.
- `.xlsm` macros are ignored and never executed; external links
  are reported, never followed.
- `.xlsx` parts are parsed with the standard library's XML parser
  and zip reader. A deliberately crafted file can still consume
  memory or CPU while being parsed, so treat very large untrusted
  files the way you would with any parser: run with ordinary OS
  limits if that matters in your environment.
- Findings quote cell contents back to you. If you paste a report
  into a public issue, check it does not contain private data from
  the spreadsheet first.
