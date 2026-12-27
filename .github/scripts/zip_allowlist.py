#!/usr/bin/env python3
"""Shared zip-denylist guard for CI and release.

Usage: zip_allowlist.py <zip-path> <version> [git-ref]
The release zip is built with `git archive`, so new
user-facing files ship without editing an exact allowlist.
This guard blocks only internal/secret material (QUEUE,
tests, CI config, maintainer docs, credentials) and checks
the A-level essentials are present, entries are unique and
inside the version prefix, file modes are sane, and bytes
match the git blob at git-ref (default HEAD). One copy,
used by both workflows, so the denylist cannot drift.
"""
import fnmatch
import hashlib
import subprocess
import sys
import zipfile

# A-level essentials that must ship.
REQUIRED = {"gridgumshoe.py", "LICENSE", "README.md"}

# Internal trees/files that must never ship.
DENIED_PREFIXES = (
    "tests/", ".github/", "docs/", ".git/", ".ssh/",
    ".aws/", ".gnupg/", "__pycache__/", "dist/",
)
DENIED_NAMES = {
    "QUEUE.md", ".gitattributes", ".gitignore", ".env",
    ".netrc", "release-notes.md",
}
DENIED_PATTERNS = (
    ".env.*", "*.pem", "*.key", "*.p12", "*.pfx",
    "id_rsa*", "id_ed25519*", "credentials*",
    "*secret*", "*.pyc", "*.zip", "*.sha256",
)
EXECUTABLES = {
    "gridgumshoe.py",
    "gridgumshoe_precommit.py",
    "skills/grid-gumshoe/gridgumshoe.py",
}


def denied(name):
    base = name.rsplit("/", 1)[-1]
    if name in DENIED_NAMES or base in DENIED_NAMES:
        return True
    if name.startswith(DENIED_PREFIXES):
        return True
    if "/__pycache__/" in name:
        return True
    return any(fnmatch.fnmatch(base, pat)
               for pat in DENIED_PATTERNS)


def main():
    zip_path, version = sys.argv[1], sys.argv[2]
    ref = sys.argv[3] if len(sys.argv) > 3 else "HEAD"
    prefix = f"gridgumshoe-{version}/"
    with zipfile.ZipFile(zip_path) as z:
        infos = [i for i in z.infolist()
                 if not i.filename.endswith("/")]
        names = []
        for info in infos:
            if not info.filename.startswith(prefix):
                sys.exit(f"zip entry outside {prefix}: "
                         f"{info.filename}")
            name = info.filename.removeprefix(prefix)
            if not name or name.startswith("/") or \
                    ".." in name.split("/"):
                sys.exit(f"unsafe zip entry: {info.filename}")
            names.append(name)
        if len(names) != len(set(names)):
            sys.exit(f"duplicate zip entries: {names}")
        missing = sorted(REQUIRED - set(names))
        if missing:
            sys.exit(f"zip missing required files: {missing}")
        bad = sorted(n for n in names if denied(n))
        if bad:
            sys.exit(f"zip denylist violation: {bad}")
        for info, name in zip(infos, names):
            mode = info.external_attr >> 16
            if name in EXECUTABLES:
                if mode != 0o100755:
                    sys.exit(f"zip mode {name} "
                             f"{oct(mode)} != 0o100755")
            elif mode not in (0, 0o100644):
                sys.exit(f"zip mode {name} "
                         f"{oct(mode)} is executable/unusual")
            try:
                blob = subprocess.check_output(
                    ["git", "show", f"{ref}:{name}"],
                    stderr=subprocess.DEVNULL)
            except subprocess.CalledProcessError:
                sys.exit(f"zip entry not in git {ref}: {name}")
            if hashlib.sha256(z.read(info)).digest() != \
                    hashlib.sha256(blob).digest():
                sys.exit(f"zip content drift: {name}")
    print(f"zip denylist OK: {len(names)} files")


if __name__ == "__main__":
    main()
