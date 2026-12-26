# Demo image provenance

`demo.gif` / `demo.png` show the real stdout of
`python3 gridgumshoe.py examples/messy.csv` (exit 1) and
`python3 gridgumshoe.py examples/clean.csv` (exit 0),
captured from an actual run on 2026-12-26 and rendered
to an image for the README. They are **not** a screen
recording or a photograph of a terminal; long lines are
wrapped for legibility. Reproduce the exact text with the
two commands above (also shown verbatim in the README).

Alt text (also on the README image): "Terminal demo:
running GridGumshoe on examples/messy.csv reports 3
errors and 1 warning (broken reference, formula error,
total mismatch, hard-coded number) and exits 1; running
it on examples/clean.csv reports no problems and
exits 0".

`docs/` is export-ignored, so the images are not in the
release zip; the README alt text carries the content
there.
