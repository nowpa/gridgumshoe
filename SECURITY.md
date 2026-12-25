# Security policy

## Reporting a vulnerability

Please report security issues privately through GitHub's
(private vulnerability reporting is enabled when the repo
 goes public; while it is private staging, that link may
 not resolve yet)
[private vulnerability reporting](https://github.com/nowpa/gridgumshoe/security/advisories/new)
for this repository — not as a public issue. Include the smallest
file or input that reproduces the problem (synthetic data only,
never a real spreadsheet with someone's data) and what you
expected instead. Fixes ship as a patch release with a changelog entry.

## Supported versions

| Version | Supported |
|---|---|
| Latest release (0.1.x, once published) | Yes |
| Anything older / pre-release snapshots | No — please upgrade first |

GridGumshoe is a single zero-dependency Python file; upgrading is
replacing that file. Reports are acknowledged within 48 hours; a fix ships as a
patch release as soon as it is verified. This is a
one-person project, so acknowledgement is prompt but a fix
is never rushed past its tests.
For ordinary bugs and questions use [SUPPORT.md](SUPPORT.md);
for conduct problems use [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md),
not this channel.

## Threat model

GridGumshoe is built to be pointed at untrusted spreadsheets:

- It makes no network requests, collects no telemetry, and never
  writes to the input file.
- `.xlsm` macros are ignored and never executed; external links
  are reported, never followed.
- `.xlsx` parts are parsed with the standard library's XML parser
  and zip reader. Input is capped (256 MiB file / decompressed
  workbook, 2M cells, 10k zip entries, 1,024 worksheets,
  100k defined names, 8,192-character formulas) and loading
  plus checking share a
  55-second budget; over-cap or over-budget input exits `2`,
  never a truncated or partial clean. A crafted file can still
  consume memory or CPU up to those caps, so run with ordinary
  OS limits if that matters in your environment.
- Findings quote cell contents back to you. If you paste a report
  into a public issue, check it does not contain private data from
  the spreadsheet first.
