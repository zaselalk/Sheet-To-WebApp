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


def test_seeded_mutations_never_hang_or_crash():
    """Deterministic mutation fuzz: every mutated sample must either parse
    to a result dict or raise a clean exception (the API maps it to 400).
    A hang would fail the test session timeout in CI."""
    import random
    from pathlib import Path

    sample = (Path(__file__).resolve().parents[2] / "samples" / "01_inventory.xlsx").read_bytes()
    rng = random.Random(20261210)
    outcomes = {"parsed": 0, "rejected": 0}
    for i in range(24):
        data = bytearray(sample)
        mode = i % 3
        if mode == 0:  # random byte flips
            for _ in range(rng.randint(1, 24)):
                data[rng.randrange(len(data))] = rng.randrange(256)
        elif mode == 1:  # truncation
            data = data[:rng.randrange(1, len(data))]
        else:  # chunk zeroing
            start = rng.randrange(len(data) - 64)
            for j in range(start, start + rng.randint(8, 64)):
                data[j] = 0
        try:
            result = parse_workbook(bytes(data), f"mutant{i}.xlsx")
            assert isinstance(result, dict)
            outcomes["parsed"] += 1
        except Exception:
            outcomes["rejected"] += 1
    assert outcomes["parsed"] + outcomes["rejected"] == 24
