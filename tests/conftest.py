import pytest


@pytest.fixture(autouse=True)
def _run_in_a_scratch_directory(tmp_path, monkeypatch):
    """Tests run with a throwaway working directory, so a test that writes a
    relative path (or probes a method with a path argument) can never leave
    files in the repository. A stray 5 KB `x` workbook once got committed
    that way and shipped in the source distribution."""
    monkeypatch.chdir(tmp_path)
