"""App version comes from the release branch or tag name, never from a file in git.

`main` has no version. `release/1.2.0` (branch or tag) -> version `1.2.0`. A branch may add a suffix
(`release/1.2.0-latest`) so it does not share its name with the tag `release/1.2.0`.

    python scripts/version.py stamp [REF]   write app_version.py (git-ignored), print the version
    python scripts/version.py               print the version already stamped

REF defaults to $GITHUB_REF_NAME, then the current git branch. Anything that is
not `main` or `release/X.Y.Z` fails loudly: a build must never ship with a guessed version.
Source runs (no app_version.py) report "dev".
"""
import os
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
STAMP = ROOT / "app_version.py"
# A branch may carry a suffix (release/1.2.0-latest) so it never shares a name with the tag release/1.2.0.
REF_RE = re.compile(r"(?:refs/(?:heads|tags)/)?release/(\d+\.\d+\.\d+)(?:[-_][A-Za-z0-9._-]+)?")


# Builds of `main` have no version. Installers still need a number, so they get this placeholder
# and the app shows nothing for it. Only release/X.Y.Z refs carry a real version.
NO_VERSION = "0.0.1"


def from_ref(ref):
    if (ref or "").strip() in ("main", "refs/heads/main"):
        return NO_VERSION
    m = REF_RE.fullmatch((ref or "").strip())
    if not m:
        raise ValueError(f"cannot read a version from {ref!r}: the branch or tag must be named release/X.Y.Z (for example release/1.2.0)")
    return m.group(1)


def default_ref():
    # APP_REF names the release when the workflow is run by hand from main (GITHUB_* cannot be overridden).
    ref = os.environ.get("APP_REF", "").strip() or os.environ.get("GITHUB_REF_NAME", "").strip()
    if ref:
        return ref
    out = subprocess.run(["git", "rev-parse", "--abbrev-ref", "HEAD"], cwd=ROOT, capture_output=True, text=True)
    return out.stdout.strip()


def stamp(ref=None, path=STAMP):
    ver = from_ref(ref or default_ref())
    Path(path).write_text(f'VERSION = "{ver}"\n', encoding="utf-8")
    return ver


def current(path=STAMP):
    m = re.search(r'VERSION = "([^"]+)"', Path(path).read_text(encoding="utf-8")) if Path(path).exists() else None
    if not m:
        raise SystemExit("no version stamped: run `python scripts/version.py stamp` on a release/X.Y.Z branch first")
    return m.group(1)


if __name__ == "__main__":
    try:
        if len(sys.argv) > 1 and sys.argv[1] == "stamp":
            print(stamp(sys.argv[2] if len(sys.argv) > 2 else None))
        else:
            print(current())
    except ValueError as e:
        sys.exit(str(e))
