"""The GitHub-release job is untestable until a tag is pushed, so everything
it depends on is checked here instead."""
import importlib.util
import re
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "scripts" / "release_notes.py"
pytestmark = pytest.mark.skipif(not SCRIPT.exists(), reason="repo scripts not shipped with this test run")

spec = importlib.util.spec_from_file_location("release_notes", SCRIPT)
rn = importlib.util.module_from_spec(spec)
spec.loader.exec_module(rn)

SAMPLE = """# Changelog

## [0.3.0] - 2026-01-03
three

## [0.2.1]
two-one

## [0.2.0]
two

## [0.1.0]
one
"""


def test_single_section():
    text = rn.build("0.3.0", changelog=SAMPLE)
    assert text.startswith("three") and "two-one" not in text


def test_since_folds_in_untagged_versions():
    text = rn.build("0.3.0", since="0.1.0", changelog=SAMPLE)
    assert "never tagged" in text and "0.2.1, 0.2.0" in text
    assert text.index("## 0.3.0") < text.index("## 0.2.1") < text.index("## 0.2.0")
    assert "one\n" not in text.replace("two-one", "")          # 0.1.0 itself is excluded


def test_missing_version_fails_loudly():
    with pytest.raises(SystemExit):
        rn.build("9.9.9", changelog=SAMPLE)


def test_version_comparison_is_numeric_not_textual():
    log = "## [0.10.0]\nten\n\n## [0.9.0]\nnine\n\n## [0.2.0]\ntwo\n"
    assert "nine" in rn.build("0.10.0", since="0.2.0", changelog=log)


def test_every_real_release_has_a_changelog_section():
    changelog = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
    declared = re.search(r'^version = "([^"]+)"', (ROOT / "Cargo.toml").read_text(encoding="utf-8"), re.M).group(1)
    assert rn.build(declared, changelog=changelog).strip()


def test_workflow_job_is_wired_up_safely():
    ci = (ROOT / ".github/workflows/CI.yml").read_text(encoding="utf-8")
    job = ci[ci.index("  github-release:"):]
    assert "needs: [publish]" in job                       # only after PyPI succeeded
    assert "startsWith(github.ref, 'refs/tags/')" in job
    assert "contents: write" in job
    assert "fetch-depth: 0" in job and "release_notes.py" in job
    assert "gh release view" in job                         # never overwrite an existing release
    publish = ci[ci.index("  publish:"):ci.index("  # PyPI and GitHub Releases are separate things")]
    assert "contents: write" not in publish                 # the PyPI job keeps its minimal permissions
