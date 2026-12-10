# Release checklist

For maintainers cutting a new version of Sheet To WebApp.

## Before tagging

- [ ] `git status` clean; latest `main` pushed.
- [ ] Backend tests green: `python -m pytest backend/tests -q`
      (unit + API + exporter + WASM-sync guard + parser fuzz).
- [ ] WASM core in sync: `python tools/sync_wasm_core.py` shows no diff.
- [ ] Frontend builds: `npm run build --prefix frontend`.
- [ ] Full benchmark: `python tools/benchmark.py --timeout 300`
      - 67/67 corpus files parse; no timeouts; unexpected errors = 0.
      - Golden headers 100%, inclusion 100%, relationships P/R 100%.
      - Formula agreement ≥ 88% (no regression vs committed baseline).
      - `python tools/check_gates.py` exits 0.
      - If numbers improved, commit the refreshed
        `corpus/BASELINE_REPORT.md` + `corpus/benchmark_results.json` and
        update the metrics table in `docs/ROADMAP.md`.
- [ ] Spot-check conversion of one messy real-world file and one
      multi-table/linked file in the Review screen (classification
      overrides, split proposals, mismatch highlighting).
- [ ] Spot-check a browser-mode conversion (Pyodide worker loads,
      guardrail tiers behave).

## Packaging smoke tests

- [ ] Docker: `docker compose up` → register → convert sample → CRUD works.
- [ ] Standalone export: create a system, download its ZIP, run it
      (venv + `pip install -r requirements.txt`), seeded login works.
- [ ] Native scripts (`scripts/setup.*`) on a clean checkout succeed.

## Security review points

- [ ] Formula evaluator is the AST engine only — no `eval`/regex rewriting
      (`backend/app/formula.py`); macros detected, never executed.
- [ ] Upload guards intact: size + uncompressed caps return 413;
      corrupt/hostile inputs produce clean 400s (fuzz tests green).
- [ ] No secrets committed; default JWT secret warning visible on first
      run with the shipped default; demo/seed credentials only in
      clearly-marked dev fixtures.
- [ ] Dependencies: `pip-audit` / `npm audit` reviewed for criticals.

## Versioning

- [ ] Bump version strings: `frontend/package.json`, any `VERSION` file,
      Docker image tag.
- [ ] If the parse-result schema changed incompatibly, bump
      `SCHEMA_VERSION` in `backend/app/excel_engine.py`, add a migration
      step in `backend/app/migrations.py`, and note it in the changelog.
- [ ] Tag `vX.Y.Z`, write GitHub release notes (converter highlights,
      breaking changes, upgrade/migration notes for existing databases).
- [ ] CI green on the tag: tests job + nightly benchmark job.
