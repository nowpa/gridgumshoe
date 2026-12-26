# Accessibility

GridGumshoe is a command-line tool; its report is plain Markdown
text (or JSON with `--format json`), so it works with screen
readers, terminal magnifiers, and text-only environments. Findings
never rely on colour alone: every finding row carries a severity
word (`error`/`warning`), the sheet name, a cell address (or the
`(sheet)` sentinel for sheet-level findings), a check code, and
a plain-language explanation. Exit codes (`0` no findings at or
above the `--fail-on` threshold, `1` findings at or above
`--fail-on`, `2` unreadable input, bad arguments, or no cells)
let scripts and CI
act on the result without parsing the report at all.

Known limits: the Markdown report is a table, which some screen
readers announce cell by cell; `--format json` is the structured
alternative. Report language is English only for now (a Traditional
Chinese README summary is in [README.zh-TW.md](README.zh-TW.md)).
Reports and fixes are welcome via the issue tracker (label:
`accessibility`).
