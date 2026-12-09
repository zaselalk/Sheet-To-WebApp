"""Guard against drift between the server converter core and the
Pyodide (browser) copies in frontend/src/wasm/core/."""
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
FILES = ["excel_engine.py", "formula.py"]


def test_wasm_core_copies_match_backend():
    for name in FILES:
        backend = (ROOT / "backend" / "app" / name).read_bytes()
        wasm = ROOT / "frontend" / "public" / "wasm-core" / name
        assert wasm.exists(), f"missing {wasm} — run: python tools/sync_wasm_core.py"
        assert wasm.read_bytes() == backend, (
            f"{name} drifted from backend/app/{name} — run: python tools/sync_wasm_core.py"
        )
