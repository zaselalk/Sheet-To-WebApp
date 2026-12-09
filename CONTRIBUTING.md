# Contributing to Sheet To WebApp

Thanks for helping build Sheet To WebApp! This project is **open source and
self-hostable by anyone** — see `README.md` for install/run instructions and
`docs/ROADMAP.md` for the phase-by-phase plan.

## Commit convention — Gitmoji

Every commit message **starts with an emoji** following the
[gitmoji](https://gitmoji.dev/) convention:

```
<emoji> <type>(<scope>): <short imperative summary>
```

Examples:

| Emoji | Gitmoji | Use for |
|---|---|---|
| ✨ | `:sparkles:` | New features (e.g. `✨ feat(parser): segmented multi-table sheets`) |
| 🐛 | `:bug:` | Bug fixes |
| 🚑 | `:ambulance:` | Critical hotfixes |
| 🎨 | `:art:` | Structure/formatting only, no behavior change |
| ⚡️ | `:zap:` | Performance improvements |
| 🔥 | `:fire:` | Removing code/files |
| 📝 | `:memo:` | Documentation |
| 💄 | `:lipstick:` | UI/visual changes |
| ✅ | `:white_check_mark:` | Tests |
| ♻️ | `:recycle:` | Refactors |
| 🔧 | `:wrench:` | Configuration/tooling |
| 🐳 | `:whale:` | Docker |
| 🔒 | `:lock:` | Security fixes |
| 🎉 | `:tada:` | Initial release / major milestones |

Keep the summary short and imperative; add a body paragraph when the *why*
isn't obvious from the title.

## Converter rules (please keep)

- The conversion core stays **deterministic — no AI/LLM calls** in
  `backend/app/excel_engine.py` / `formula.py` (see `docs/ROADMAP.md` §2).
- Parser changes must not regress the benchmark: run
  `python tools/benchmark.py` and compare against `corpus/BASELINE_REPORT.md`.
- After changing the converter core, run `python tools/sync_wasm_core.py`
  (the browser/WASM build uses byte-identical copies, guarded by tests).
- Add tests for behavior changes (`backend/tests/`).

## Before opening a PR

```powershell
.\.venv\Scripts\python -m pytest backend\tests -q
npm run build --prefix frontend
```
