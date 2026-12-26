# Security policy

## Reporting a vulnerability

Please report security issues privately through GitHub's
[private vulnerability reporting](https://github.com/nowpa/gridgumshoe/security/advisories/new)
for this repository — not as a public issue. Include the smallest
file or input that reproduces the problem (synthetic data only,
never a real spreadsheet with someone's data) and what you
expected instead. Fixes ship as a patch release with a changelog entry.

If private vulnerability reporting is unavailable to you,
open a public issue **without any vulnerability details**
asking the maintainer to open a private channel, and wait
for that channel before sharing specifics. Please do not
post exploit details, proof-of-concept files, or personal
data in public. (There is no security email address; do
not send reports to any address claiming to be one.)
Coordinated disclosure: please give the maintainer a
reasonable window to ship a fix before publishing details;
credit is offered in the changelog unless you prefer
anonymity.

## Supported versions

| Version | Supported |
|---|---|
| Latest release (0.1.x) | Yes |
| Anything older / pre-release snapshots | No — please upgrade first |

GridGumshoe is a single zero-dependency Python file; upgrading is
replacing that file. Reports are acknowledged on a best-effort basis (target:
48 hours; no SLA); a fix ships as a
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
- `.xlsm` macros are ignored, reported as unread
  content, and never executed; external links
  are reported, never followed.
- `.xlsx` parts are parsed with the standard library's XML parser
  and zip reader. Input is capped (256 MiB file / decompressed
  workbook, 2M cells, 10k zip entries, 1,024 worksheets,
  100k defined names, 8M XML elements / 512 XML depth
  with DOCTYPE rejected, 32,767-character string cap,
  4 MiB single-CSV-field cap (over-cap exits `2` instead
  of amplifying memory),
  streaming zip reads against the decompressed budget)
  and loading plus checking share a
  55-second budget, enforced at checkpoints in the load,
  per-cell, labelled-total and aggregate loops (CSV checking
  included); over-cap or over-budget input exits `2`.
  Formulas over Excel's 8,192-character limit warn
  `unresolved-reference` instead (they are disclosed, not
  silently checked clean),
  never a truncated or partial clean. The 55-second budget is
  enforced at checkpoints between load/check stages; a single
  XML part parse is not interruptible mid-parse, and an XML
  tree can occupy several times its decompressed size in
  memory before element counts are known, so peak memory can
  exceed the 256 MiB decompressed cap by that amplification
  factor. A crafted file can still consume memory or CPU up
  to those caps, so run with ordinary OS limits if that
  matters in your environment.
- Findings quote cell contents back to you. If you paste a report
  into a public issue, check it does not contain private data from
  the spreadsheet first.
