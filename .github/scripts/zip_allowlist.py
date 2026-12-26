#!/usr/bin/env python3
"""Shared exact zip-allowlist guard for CI and release.

Usage: zip_allowlist.py <zip-path> <version> [git-ref]
Verifies exact 20-file namelist (duplicates fail), file
modes, and byte equality with the git blob at git-ref
(default HEAD). One copy, used by both workflows, so the
allowlist cannot drift between them.
"""
import hashlib
import subprocess
import sys
import zipfile

EXPECTED = [
    "gridgumshoe.py", "gridgumshoe_precommit.py",
    "action.yml", ".pre-commit-hooks.yaml",
    "README.md", "README.zh-TW.md", "CHANGELOG.md",
    "LICENSE", "CITATION.cff", "SECURITY.md",
    "SUPPORT.md", "CODE_OF_CONDUCT.md",
    "CONTRIBUTING.md", "ACCESSIBILITY.md",
    "security.txt", "examples/clean.csv",
    "examples/messy.csv",
    "skills/grid-gumshoe/SKILL.md",
    "skills/grid-gumshoe/LICENSE",
    "skills/grid-gumshoe/gridgumshoe.py"]


def main():
    zip_path, version = sys.argv[1], sys.argv[2]
    ref = sys.argv[3] if len(sys.argv) > 3 else "HEAD"
    prefix = f"gridgumshoe-{version}/"
    with zipfile.ZipFile(zip_path) as z:
        infos = [i for i in z.infolist()
                 if not i.filename.endswith("/")]
        names = [i.filename.removeprefix(prefix)
                 for i in infos]
        if sorted(names) != sorted(EXPECTED) or \
                len(names) != len(EXPECTED):
            sys.exit(f"zip namelist drift: {names}")
        for info, name in zip(infos, names):
            mode = info.external_attr >> 16
            want_mode = 0o100755 if name in (
                "gridgumshoe.py",
                "gridgumshoe_precommit.py",
                "skills/grid-gumshoe/gridgumshoe.py") else 0
            if mode != want_mode:
                sys.exit(f"zip mode {name} "
                         f"{oct(mode)} != {oct(want_mode)}")
            blob = subprocess.check_output(
                ["git", "show", f"{ref}:{name}"])
            if hashlib.sha256(z.read(info)).digest() != \
                    hashlib.sha256(blob).digest():
                sys.exit(f"zip content drift: {name}")
    print(f"zip allowlist OK: {len(names)} files")


if __name__ == "__main__":
    main()
