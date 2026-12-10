"""Parser robustness: corrupt/hostile inputs must fail cleanly (an exception
the API turns into a 400), never hang or crash the process."""
import io
import os
import zipfile

import pytest

from app.excel_engine import parse_workbook


def test_random_bytes_rejected():
    with pytest.raises(Exception):
        parse_workbook(os.urandom(2048), "random.xlsx")


def test_truncated_zip_rejected():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("xl/worksheets/sheet1.xml", "<worksheet/>")
    with pytest.raises(Exception):
        parse_workbook(buf.getvalue()[:40], "truncated.xlsx")


def test_corrupt_content_types_rejected():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("[Content_Types].xml", "this is not xml <<<")
        zf.writestr("xl/worksheets/sheet1.xml", "<worksheet/>")
    with pytest.raises(Exception):
        parse_workbook(buf.getvalue(), "corrupt.xlsx")


def test_empty_upload_rejected():
    with pytest.raises(Exception):
        parse_workbook(b"", "empty.xlsx")
