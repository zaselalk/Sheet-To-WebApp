"""Copy the deterministic converter core into the frontend WASM bundle.

The browser (Pyodide) prototype runs backend/app/excel_engine.py +
formula.py unchanged. After modifying either file, run this script:

    python tools/sync_wasm_core.py

backend/tests/test_wasm_core_sync.py fails if the copies drift.
"""
import hashlib
import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "backend" / "app"
DST = ROOT / "frontend" / "public" / "wasm-core"
FILES = ["excel_engine.py", "formula.py"]


def main() -> int:
    DST.mkdir(parents=True, exist_ok=True)
    for name in FILES:
        src = SRC / name
        dst = DST / name
        shutil.copy2(src, dst)
        h = hashlib.sha256(dst.read_bytes()).hexdigest()[:12]
        print(f"{name} -> {dst.relative_to(ROOT)} sha256:{h}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
