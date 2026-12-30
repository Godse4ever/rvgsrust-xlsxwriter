"""Things that must never be committed, and the audit configuration."""
import re
import subprocess
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent


def _tracked():
    try:
        out = subprocess.run(["git", "ls-files", "-z"], cwd=ROOT, capture_output=True, check=True).stdout
    except (OSError, subprocess.CalledProcessError):
        pytest.skip("not a git checkout")
    return [p for p in out.decode("utf-8").split("\0") if p]


def test_no_stray_workbooks_or_extensionless_files_are_tracked():
    allowed_dirs = ("tests/data/", "examples/", "benchmarks/")
    allowed_bare = {"LICENSE", "Makefile", "Dockerfile"}
    bad = []
    for name in _tracked():
        p = ROOT / name
        if not p.is_file():
            continue
        head = p.read_bytes()[:4]
        if head == b"PK\x03\x04" and not name.startswith(allowed_dirs) and not name.endswith((".whl", ".zip")):
            bad.append(f"{name} (an Office/zip file outside examples/tests data)")
        if "/" not in name and "." not in name and name not in allowed_bare:
            bad.append(f"{name} (extension-less file at the repo root)")
    assert not bad, bad


def test_audit_ignores_are_justified_and_still_true():
    """Every ignored advisory must carry a reason, and the reason must still
    hold: if the code starts using an affected API the ignore must go."""
    cfg = (ROOT / ".cargo" / "audit.toml").read_text(encoding="utf-8")
    block = re.search(r"^ignore\s*=\s*\[(.*?)^\]", cfg, re.S | re.M).group(1)
    ids = re.findall(r'"(RUSTSEC-\d+-\d+)"', block)
    reasons = re.findall(r'"RUSTSEC-\d+-\d+"\s*,\s*#\s*(\S.+)', block)
    assert ids and len(reasons) == len(ids), "every ignore needs a trailing '# reason' comment"
    src = (ROOT / "src" / "lib.rs").read_text(encoding="utf-8")
    assert "PyString::from_object" not in src        # RUSTSEC-2025-0020
    assert "new_closure" not in src                  # RUSTSEC-2026-0177


def test_audit_workflow_exists_and_is_scheduled():
    wf = (ROOT / ".github" / "workflows" / "audit.yml").read_text(encoding="utf-8")
    assert "schedule:" in wf and "rustsec/audit-check" in wf and "Cargo.lock" in wf


def test_ci_defaults_to_least_privilege_and_dependabot_is_configured():
    ci = (ROOT / ".github" / "workflows" / "CI.yml").read_text(encoding="utf-8")
    top = ci.split("\njobs:")[0]
    assert re.search(r"^permissions:\n  contents: read$", top, re.M), "CI.yml needs a top-level read-only permissions block"
    dep = (ROOT / ".github" / "dependabot.yml").read_text(encoding="utf-8")
    assert "github-actions" in dep and "cargo" in dep


def test_dependabot_holds_back_exactly_the_updates_known_not_to_work():
    dep = (ROOT / ".github" / "dependabot.yml").read_text(encoding="utf-8")
    assert "dependency-name: pyo3" in dep and "dependency-name: arrow" in dep
    cargo = (ROOT / "Cargo.toml").read_text(encoding="utf-8")
    # the holds are only valid while we are on the versions they protect
    assert re.search(r'^pyo3 = \{ version = "0\.22"', cargo, re.M)
    assert re.search(r'^arrow = \{ version = "58\.', cargo, re.M)
    assert re.search(r'^rust-version = "1\.89"', cargo, re.M)


def test_a_release_dry_run_runs_on_every_pr_with_the_publish_jobs_download_parameters():
    ci = (ROOT / ".github" / "workflows" / "CI.yml").read_text(encoding="utf-8")
    dry = ci[ci.index("  release-dry-run:"):ci.index("  publish:\n")]
    publish = ci[ci.index("  publish:\n"):ci.index("  # PyPI and GitHub Releases are separate things")]
    assert "startsWith(github.ref" not in dry               # not tag-only: that is the point
    assert "twine check --strict" in dry
    for param in ("pattern: wheels-*", "path: dist", "merge-multiple: true"):
        assert param in dry and param in publish, param      # identical download parameters
