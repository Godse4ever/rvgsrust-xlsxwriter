"""Every ```python block in README.md must run. Documentation that doesn't
execute is how stale claims ("not exposed yet", wrong signatures) survive."""
import os
import re
import shutil
import struct
import tempfile
import warnings
import zlib
from pathlib import Path

import pytest

README = Path(__file__).resolve().parent.parent / "README.md"
pytestmark = pytest.mark.skipif(not README.exists(), reason="README not shipped with this test run")


def _png(path):
    def chunk(t, d):
        c = struct.pack(">I", len(d)) + t + d
        return c + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    raw = b"".join(b"\x00" + b"\xff\x00\x00" * 20 for _ in range(20))
    Path(path).write_bytes(
        b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 20, 20, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")
    )


PRELUDE = '''
from rvgsrust_xlsxwriter import *
import pandas as pd, polars as pl, numpy as np, datetime as dt
wb = Workbook(); ws = wb.add_worksheet("Sheet1")
df = pd.DataFrame({"a": [1, 2, 3], "b": ["x", "y", "z"], "c": [1.5, 2.5, 3.5]})
pldf = pl.from_pandas(df)
money_format = wb.add_format(); header_fmt = wb.add_format(); fmt = wb.add_format()
'''


def _blocks():
    text = README.read_text(encoding="utf-8")
    return [(text[: m.start()].count("\n") + 2, m.group(1)) for m in re.finditer(r"```python\n(.*?)```", text, re.S)]


@pytest.mark.parametrize("line,code", _blocks(), ids=lambda v: f"L{v}" if isinstance(v, int) else "")
def test_readme_python_block_runs(line, code):
    old = os.getcwd()
    tmp = tempfile.mkdtemp()
    try:
        os.chdir(tmp)
        _png("logo.png")
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            exec(compile(PRELUDE + code, f"README.md:{line}", "exec"), {"__name__": "__main__"})
    finally:
        os.chdir(old)
        shutil.rmtree(tmp, ignore_errors=True)
