#!/usr/bin/env python3
"""pre-commit entry point for GridGumshoe.

pre-commit passes every staged spreadsheet in one invocation,
while the checker CLI deliberately takes one file at a time
(its JSON/exit-code contract is per file). This wrapper runs
the checker once per file and aggregates the exit code:
2 (unreadable) wins over 1 (findings) wins over 0 (clean).

Contract limits, enforced rather than silently broken:
unknown options exit 2 (never treated as filenames), and
--format json with more than one file exits 2 because
concatenated per-file JSON objects are not one parseable
document -- run the checker per file for JSON. Option
spellings are canonicalised first (case-insensitive values
and argparse-style abbreviations such as --form), so
--format JSON or --form json cannot bypass the multi-file
JSON guard and emit concatenated JSON error objects.
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import gridgumshoe


def _canonical_option(name: str) -> str | None:
    """argparse-style unambiguous prefix -> canonical option."""
    for canonical in ("--format", "--fail-on"):
        if canonical.startswith(name) and len(name) >= 3:
            return canonical
    return None


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    options: list[str] = []
    files: list[str] = []
    fmt = None
    i = 0
    while i < len(args):
        arg = args[i]
        if arg == "--":
            files.extend(args[i + 1:])
            break
        name, eq, inline = arg.partition("=")
        canonical = _canonical_option(name) \
            if name.startswith("--") else None
        if canonical is not None:
            if eq:
                value, i = inline, i + 1
            elif i + 1 < len(args):
                value, i = args[i + 1], i + 2
            else:
                print(f"gridgumshoe: {canonical} needs a value",
                      file=sys.stderr)
                return 2
            value = value.casefold()
            allowed = ("markdown", "json") \
                if canonical == "--format" else \
                ("error", "warning", "never")
            if value not in allowed:
                print(f"gridgumshoe: invalid {canonical} value "
                      f"{value!r} (choose from "
                      f"{', '.join(allowed)})", file=sys.stderr)
                return 2
            if canonical == "--format":
                fmt = value
            options.extend([canonical, value])
        elif arg.startswith("-") and arg != "-":
            print(f"gridgumshoe: unknown option {arg!r} "
                  "(supported: --fail-on, --format, --)",
                  file=sys.stderr)
            return 2
        else:
            files.append(arg)
            i += 1
    if not files:
        print("gridgumshoe: no files to check", file=sys.stderr)
        return 2
    if fmt == "json" and len(files) > 1:
        print("gridgumshoe: --format json takes one file at "
              "a time (per-file JSON objects do not "
              "concatenate into one document); run the "
              "checker per file", file=sys.stderr)
        return 2
    worst = 0
    for name in files:
        try:
            # Options first, then -- so a staged file named
            # -budget.csv is a path, not an argparse flag.
            code = gridgumshoe.main([*options, "--", name])
        except SystemExit as exc:
            code = exc.code if isinstance(exc.code, int) else 2
        worst = max(worst, code)
    return worst


if __name__ == "__main__":
    raise SystemExit(main())
