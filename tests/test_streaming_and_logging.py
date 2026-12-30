"""rust_xlsxwriter 0.107: streaming saves to a file-like object, and upstream
warnings routed through Python's logging instead of stderr."""
import io
import logging

import openpyxl
import pandas as pd
import pytest

from rvgsrust_xlsxwriter import Workbook


class Sink(io.RawIOBase):
    """Records every chunk handed to write(), like an HTTP response would."""

    def __init__(self):
        self.chunks = []

    def writable(self):
        return True

    def write(self, b):
        self.chunks.append(bytes(b))
        return len(b)

    @property
    def size(self):
        return sum(map(len, self.chunks))


def _open(data):
    return openpyxl.load_workbook(io.BytesIO(data))


def test_streaming_delivers_the_file_while_rows_are_still_being_added():
    sink = Sink()
    wb = Workbook()
    wb.save_to_writer_start(sink)
    ws = wb.add_worksheet("A", streaming=True)
    for r in range(20000):
        ws.write_row(r, 0, [r, f"text {r}", r * 0.5])
    before_finish = sink.size
    ws2 = wb.add_worksheet("B", streaming=True, low_memory=True)
    ws2.write(0, 0, "second")
    wb.save_to_writer_finish()
    total = sink.size
    assert before_finish > 0.5 * total                       # it really streamed
    book = _open(b"".join(sink.chunks))
    assert book.sheetnames == ["A", "B"]
    assert book["A"].max_row == 20000 and book["A"]["B20000"].value == "text 19999"
    assert book["B"]["A1"].value == "second"


def test_streaming_straight_into_a_file(tmp_path):
    path = tmp_path / "out.xlsx"
    with open(path, "wb") as fh:
        wb = Workbook()
        wb.save_to_writer_start(fh)
        ws = wb.add_worksheet(streaming=True)
        ws.write_dataframe(0, 0, pd.DataFrame({"a": range(1000), "b": ["x"] * 1000}))
        wb.save_to_writer_finish()
    ws = openpyxl.load_workbook(path).active
    assert ws.max_row == 1001 and ws["A1001"].value == 999


def test_a_writer_that_returns_none_is_accepted():
    class NoneWriter:
        def __init__(self):
            self.buf = io.BytesIO()

        def write(self, b):
            self.buf.write(b)            # returns None, like many file-likes

    w = NoneWriter()
    wb = Workbook()
    wb.save_to_writer_start(w)
    wb.add_worksheet(streaming=True).write(0, 0, 1)
    wb.save_to_writer_finish()
    assert _open(w.buf.getvalue()).active["A1"].value == 1


def test_streaming_worksheets_keep_the_row_order_guard():
    wb = Workbook()
    wb.save_to_writer_start(Sink())
    ws = wb.add_worksheet(streaming=True)
    ws.write(5, 0, "x")
    with pytest.raises(ValueError):
        ws.write(1, 0, "too late")


def test_invalid_combinations_and_call_order_fail_clearly():
    with pytest.raises(ValueError, match="alternative"):
        Workbook().add_worksheet(constant_memory=True, streaming=True)
    with pytest.raises(ValueError):
        Workbook().add_worksheet(streaming=True)          # save_to_writer_start() was never called
    with pytest.raises(TypeError, match="write"):
        Workbook().save_to_writer_start(object())


def test_a_failing_writer_surfaces_as_oserror():
    class Broken:
        def write(self, b):
            raise RuntimeError("socket closed")

    wb = Workbook()
    with pytest.raises(OSError, match="socket closed"):
        wb.save_to_writer_start(Broken())
        ws = wb.add_worksheet(streaming=True)
        for r in range(50000):
            ws.write_row(r, 0, [r, "x" * 50])
        wb.save_to_writer_finish()


def test_logging_bridge_carries_upstream_warnings(caplog):
    """These used to go to stderr, where services and notebooks lose them."""
    ws = Workbook().add_worksheet()
    with caplog.at_level(logging.WARNING, logger="rust_xlsxwriter"):
        ws.set_zoom(5)                                    # outside Excel's 10..400
    records = [r for r in caplog.records if r.name.startswith("rust_xlsxwriter")]
    assert records and "outside Excel range" in records[0].getMessage()
    assert records[0].levelno == logging.WARNING


def test_upstream_warnings_no_longer_print_to_stderr(capfd):
    Workbook().add_worksheet().set_zoom(5)
    assert "outside Excel range" not in capfd.readouterr().err
