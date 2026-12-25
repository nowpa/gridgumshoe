
# Changelog

## Unreleased

## v0.1.0 — 2026-12-25

First public release.

- 11 checks for `.csv`/`.xlsx`/`.xlsm`: labelled totals that don't
  add up (including 總計／合計／小計 labels), stale
  `SUM`/`AVERAGE`/`COUNT`/`MIN`/`MAX` values, formula errors,
  broken references, circular references, division by literal
  zero, hard-coded magic numbers, hidden rows/columns inside
  aggregates, hidden sheets, external workbook links, and numbers
  stored as text. Markdown/JSON reports, `--fail-on` severity
  gate, exit codes 0/1/2 for CI, and a bundled agent skill
  (`skills/grid-gumshoe/`).
- Real-world file handling: money formats (`$1,200`, `NT$1,200`,
  `1,200 USD`, accounting `(1,200)`, trailing-minus `1,200-`,
  space-grouped numbers) and total-label variants (`Total:`,
  `Total Amount`, `Grand Total ($)`, `Amount Total`, `Subtotal:`)
  are recognised, so a wrong total in everyday formats cannot
  report a false "No problems found".
- First-contact honesty: an empty file exits 2 instead of
  reporting clean; UTF-16/32 Excel "Unicode Text" and Big5/CP950
  CSV are decoded; `;`/tab-delimited files are detected and `;`
  files read decimal commas (`1.200,50` = 1200.50); a renamed
  .xlsx/.xls with a .csv name fails with a rename hint; fields
  over the csv module's 128 KiB default limit are accepted;
  `nan`/`inf` are text, not numbers; `--format json` errors are
  parseable JSON on stdout; piping into `head` does not end in a
  BrokenPipe traceback.
- No false alarms from formula text: string literals
  (`="see #REF!"`) are not treated as broken references,
  divisions, or aggregates, and an aggregate inside a larger
  expression (`=SUM(A1:A2)+5`) is not compared with the cached
  value of the whole expression.
- Excel shared formulas are translated to their follower cells
  instead of escaping every formula check; multi-argument and
  whole-column/row aggregates (`SUM(A1,B1)`, `SUM(A:A)`) are
  re-evaluated; scientific-notation and leading-dot magic numbers
  (`1e3`, `.5`) are flagged.
- Reports are written as UTF-8 even on a Windows console
  defaulting to cp1252, which cannot encode the ✅ in a clean
  report.
- Sparse-sheet performance: checks iterate only cells that exist,
  so a stray value in the far corner of the grid (XFD1048576) or a
  `SUM` over the whole sheet does not hang the tool scanning
  billions of empty coordinates. Aggregates and labelled totals
  depending on formula cells without cached values are skipped
  instead of false-flagged, boolean cells in a `SUM` range are
  ignored matching Excel, and corrupt/unreadable files exit 2
  with a message, never a traceback.
