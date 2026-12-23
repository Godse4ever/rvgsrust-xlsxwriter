#!/usr/bin/env python3
"""Print GitHub release notes for a version, taken from CHANGELOG.md.

    release_notes.py 0.5.0                 # just the 0.5.0 section
    release_notes.py 0.4.1 --since 0.3.6   # every section after 0.3.6 up to 0.4.1

--since matters because some versions were merged but never tagged (0.3.7 and
0.4.0 shipped inside the 0.4.1 release); their notes belong in the release
that actually contained them. CI passes the previous tag as --since.
"""
import argparse
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def version_key(text):
    return tuple(int(p) for p in text.split("."))


def sections(changelog):
    """[(version, body)] in file order (newest first)."""
    parts = re.split(r"^## \[(\d+\.\d+\.\d+)\][^\n]*\n", changelog, flags=re.M)
    return [(parts[i], parts[i + 1].strip("\n")) for i in range(1, len(parts) - 1, 2)]


def build(version, since=None, changelog=None):
    changelog = changelog if changelog is not None else (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
    low = version_key(since) if since else None
    top = version_key(version)
    chosen = [
        (v, body) for v, body in sections(changelog)
        if version_key(v) <= top and (version_key(v) == top or low is None or version_key(v) > low)
    ]
    if low is None:                      # no --since: exactly one section
        chosen = [(v, b) for v, b in chosen if v == version]
    if not any(v == version for v, _ in chosen):
        raise SystemExit(f"CHANGELOG.md has no '## [{version}]' section")
    out = []
    if len(chosen) > 1:
        untagged = [v for v, _ in chosen if v != version]
        out.append(f"> Also includes the changes of {', '.join(untagged)}, which were merged but never tagged.\n")
    for v, body in chosen:
        out.append(body if len(chosen) == 1 else f"## {v}\n\n{body}")
    out.append(
        f"\n---\nInstall: `pip install -U rvgsrust-xlsxwriter=={version}` "
        f"([PyPI](https://pypi.org/project/rvgsrust-xlsxwriter/{version}/)). "
        "Upgrading from 0.3.x? See [MIGRATION.md](https://github.com/Godse4ever/rvgsrust-xlsxwriter/blob/main/MIGRATION.md)."
    )
    return "\n\n".join(out)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("version")
    ap.add_argument("--since", default="", help="previous released version (empty = single section)")
    args = ap.parse_args(argv)
    sys.stdout.write(build(args.version.lstrip("v"), args.since.lstrip("v") or None) + "\n")


if __name__ == "__main__":
    main()
