"""Nightly benchmark regression gates (C7).

Reads corpus/benchmark_results.json (freshly written by tools/benchmark.py)
and fails CI when:
  * any file times out, or errors outside the expected-unsupported set
  * golden header accuracy drops below 100%
  * golden sheet inclusion drops below the committed baseline (5/5)
  * golden relationship precision/recall drops below 100% (annotated files)
  * overall formula agreement falls below AGREEMENT_FLOOR_PCT

Usage: python tools/check_gates.py [path-to-benchmark_results.json]
Exit code 0 = gates pass, 1 = a gate failed.
"""
import json
import sys
from pathlib import Path

AGREEMENT_FLOOR_PCT = 88.0

ROOT = Path(__file__).resolve().parent.parent


def main() -> int:
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "corpus" / "benchmark_results.json"
    data = json.loads(path.read_text(encoding="utf-8"))
    results = data.get("results") or []
    golden = data.get("golden") or {}
    failures: list[str] = []

    timeouts = [r["file"] for r in results if r.get("status") == "timeout"]
    if timeouts:
        failures.append(f"worker timeouts: {timeouts}")
    unexpected = [r["file"] for r in results
                  if r.get("status") == "error" and not r.get("expected_unsupported")]
    if unexpected:
        failures.append(f"unexpected parse errors: {unexpected}")

    if golden.get("header_total") and golden.get("header_ok") != golden.get("header_total"):
        failures.append(f"golden headers {golden.get('header_ok')}/{golden.get('header_total')} < 100%")
    if golden.get("include_total") and golden.get("include_ok") != golden.get("include_total"):
        failures.append(f"golden inclusion {golden.get('include_ok')}/{golden.get('include_total')} < 100%")
    for key, label in (("rel_precision", "relationship precision"),
                       ("rel_recall", "relationship recall")):
        value = golden.get(key)
        if value is not None and value < 1.0:
            failures.append(f"golden {label} {value:.0%} < 100%")

    match = sum((r.get("agreement") or {}).get("match", 0) for r in results if r.get("status") == "ok")
    denom = sum((r.get("agreement") or {}).get("match", 0)
                + (r.get("agreement") or {}).get("mismatch", 0)
                + (r.get("agreement") or {}).get("none_when_cached", 0)
                for r in results if r.get("status") == "ok")
    pct = (100.0 * match / denom) if denom else 0.0
    if pct < AGREEMENT_FLOOR_PCT:
        failures.append(f"formula agreement {pct:.1f}% < floor {AGREEMENT_FLOOR_PCT}%")

    if failures:
        print("BENCHMARK GATES FAILED:")
        for f in failures:
            print(f" - {f}")
        return 1
    print(f"Benchmark gates passed (agreement {pct:.1f}%, headers "
          f"{golden.get('header_ok')}/{golden.get('header_total')}, "
          f"inclusion {golden.get('include_ok')}/{golden.get('include_total')}).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
