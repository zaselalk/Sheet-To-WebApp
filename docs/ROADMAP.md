# Sheet To WebApp — Roadmap & Phase Plan

**Status:** living document · **Last updated:** 2026-12-10 (Track A complete)
**Companion docs:** `README.md` (run/install), `corpus/README.md` (test corpus)

This document is the single source of truth for what we build next, in what
order, and how we know each phase is done. Every converter change is measured
against the Phase 0 benchmark corpus before it ships.

---

## 1. Product vision

Turn any spreadsheet into a real, running web system — tables, forms,
workflows, roles, dashboards and exports — **without AI guessing**: a
deterministic converter proposes, a human reviews, and the resulting system
keeps your Excel formulas calculating.

Three ways to run a converted system:

1. **Hosted instance** — upload, review, use. Anyone can run their own
   instance instead (see Track C, M2).
2. **Standalone export** — the same system as an independent ZIP/Docker
   deployment with its own database, accounts and branding.
3. **Browser-only** — conversion runs 100% on-device (WASM), files never
   leave the tab.

## 2. Principles (non-negotiable)

1. **Deterministic core.** The converter is rule-based heuristics + a formula
   translator. No LLM/AI model participates in conversion decisions. Same
   input → same output, always. (Optional AI *assistants* may be added later
   as a separate, opt-in layer — never inside the conversion core.)
2. **Human in the loop.** Anything heuristic is a *suggestion* in the Review
   screen. Nothing goes live unreviewed.
3. **Benchmark-driven.** No parser change ships if `tools/benchmark.py`
   regresses (formula agreement, golden headers, parse errors) without an
   explicit, recorded reason.
4. **Backward compatibility.** Schema/API additions are additive and
   versioned; existing systems and standalone exports keep working.
5. **Privacy by architecture.** Browser mode (on-device), standalone mode
   (customer-hosted), and hosted-instance mode are all first-class options.
6. **Open source by default.** The full codebase is openly downloadable and
   self-hostable by anyone — no billing, license keys, quotas, or feature
   paywalls in the product. Self-hosting is a supported deployment, not an
   afterthought.

## 3. Current baseline (measured, Phase 0)

| Metric | Value |
|---|---|
| Corpus | 67 real files, 78 MB, 27 domains (`corpus/manifest.json`) |
| Parse success | **67/67** (legacy formats parse values-only since C4) |
| Data rows parsed | 442,341 |
| Golden header accuracy | **29/29 (100%)** |
| Golden sheet-inclusion accuracy | 5/5 |
| Golden relationships (precision/recall) | **100% / 100%** (4/4 on annotated files) |
| Formula agreement vs Excel cached values | **88.7%** of scorable sampled cells (9,507/10,716; 0 empty-where-Excel-has-a-value after C3.0 fallback) |
| Slowest files | sales-data suite ≈70 s · sales dashboard ≈62 s · 263k-row ERP export ≈56 s standard / 34.8 s streaming |
| Tests | 64 passing (unit + API + exporter + WASM-sync guard + fuzz + migrations) |

Remaining formula mismatches concentrate in a few workbooks (IF-heavy
next-row chains in the flood dataset, volatile `RAND` Monte-Carlo models,
external-workbook references). Every mismatch is flagged per column in
Review (`cached_mismatches`, C6) — never a silent empty.

### Latest progress — 2026-12-10 (Track A complete)

- **C1** adjacent side-by-side segmentation (offset headers; per-block
  titles + shorter-block signal) — no blank separator or Excel Table needed.
- **C3** structured references (`Table[Column]`, `Table[@Column]`) and
  dynamic arrays (`FILTER/UNIQUE/SORT/SORTBY/SEQUENCE/TAKE/DROP/TRANSPOSE`,
  spill `A1#`, implicit intersection `@`, array constants). Residual tail:
  `LAMBDA/MAP/TEXTSPLIT` family + volatile functions stay cached-fallback.
- **C4** streaming large-workbook path (openpyxl read-only over
  `EXCEL_STREAMING_THRESHOLD_MB`, default 30 MB) with warned degradations;
  server async parse jobs route files >2 MB in the UI.
- **C5** deterministic split proposals (user-confirmed, deduplicated),
  composite-key candidates, golden relationship set scored in the
  benchmark; dropdown links now target only PK/unique columns.
- **C6** per-cell mismatch highlighting in the Review preview and a
  per-column “keep formula / use Excel values (static)” choice.
- **C7** converted-system DB migrations (startup ALTER + idempotent
  stored-schema upgrades, verified on the existing local database),
  seeded mutation fuzzing, nightly benchmark gates
  (`tools/check_gates.py`), and `docs/RELEASE_CHECKLIST.md`.

**Next:** Track B, Wave 5 — P1 daily-use views (§8).

## 4. Roadmap at a glance

### Track A — Converter core ("convert almost any Excel")

| Phase | Goal | Size | Status |
|---|---|---|---|
| C0 | Benchmark corpus & harness | M | ✅ Done |
| C1 | Sheet segmentation & understanding | L | ✅ Done (incl. adjacent side-by-side) |
| C2 | Type inference & data quality v2 | M | ✅ Done |
| C3 | Formula engine v2 (incl. cached-value fallback) | L | 🔨 Core done (AST, structured refs, dynamic arrays basic) |
| C4 | Formats, performance & async processing | L | ✅ Done (formats, CSV, async jobs, streaming) |
| C5 | Relationships & data modelling | M | ✅ Done (scoring, splits, composite keys, golden P/R) |
| C6 | Diagnostics & trust UX in Review | M | ✅ Done (per-cell mismatch highlighting + static choice) |
| C7 | Hardening & release quality | M | ✅ Done (guards, migrations, fuzz, gates, checklist) |

### Track B — Product experience

| Phase | Goal | Size | Status |
|---|---|---|---|
| P1 | Daily-use views (saved views, Kanban, Calendar, trash, timestamps) | M | ⬜ Planned |
| P2 | Collaboration & control (comments, history, shares, staging) | L | ⬜ Planned |
| P3 | Automation & publishing (automations, attachments, embed, API) | L | ⬜ Planned |
| P4 | Browser-local edition (offline assets, IndexedDB persistence, PWA) | M–L | 🔨 Step 1 done (local systems + CRUD + recalc); offline/PWA next |

### Track C — Platform & open source

| Phase | Goal | Size | Status |
|---|---|---|---|
| M1 | Production platform (Postgres, HTTPS, backups, observability) | M | ⬜ Planned |
| M2 | Open-source release & self-hosting (license, hardening, community) | M | ⬜ Planned |
| M3 | Identity & access for larger deployments (SSO, custom domains, API keys) | M–L | ⬜ Planned |
| M4 | Native code export (bespoke codebase per system) | XL | ⬜ Planned |

Sizes: S ≈ days · M ≈ 1–3 weeks · L ≈ 1–2 months · XL ≈ a quarter+
(solo-scale estimates; re-estimate at each phase gate).

---

## 5. Track A — Converter core

### C0 — Benchmark corpus & harness ✅ Done
- 67-file corpus with hash manifest and structural probe (`tools/collect_corpus.py`)
- Coverage matrix with explicit gaps (`corpus/FEATURE_MATRIX.md`)
- Golden annotations for 21 files (`corpus/annotations.json`)
- Benchmark harness scoring parse success, golden accuracy, and formula
  agreement vs Excel cached values (`tools/benchmark.py`)
- Bugs found & fixed en route: range aggregates, row-bound ranges,
  date handling, criteria operators, external-lookup timeouts

**Exit criteria (met):** baseline report published; harness rerunnable in one command.

### C1 — Sheet segmentation & understanding
**Goal:** stop assuming "one sheet = one clean table".

**Status:** Slices 1–3 delivered — sheet classification
(data/report/dashboard/lookup/notes/form), merged & unmerged group-header
flattening, hidden row/column handling, subtotal, footnote, section-header
and repeated-header row exclusion, Excel-Table blocks, vertical blank-band
segmentation, horizontal blank-column segmentation, and transposed-form
conversion to a one-row field table (multiple tables per sheet, each with
its own range/header; golden inclusion 5/5, formula agreement unchanged
at 61.2%). Adjacent side-by-side blocks (neither Excel Table nor blank
separator, e.g. purchase-order stats blocks) split on conservative signals:
offset header depths with sparse titles, or shared header row with per-block
titles plus one block ending >=3 rows earlier. **C1 complete.**

Tasks:
- Multi-row / merged headers: flatten parent+child header bands
- **Multiple tables per sheet** (schema gains table ranges on a sheet;
  backward-compatible mapping from today's sheet→table model)
- Sheet classification: *data* vs *pivot/report output* vs *dashboard* vs
  *lookup list* vs *notes/instructions* vs *vertical form* — classification is
  a Review suggestion, user-overridable; pivot/report sheets default to
  "report", not editable data
- Row classification: data vs subtotal vs footer notes vs section subheaders;
  repeated mid-sheet header rows skipped
- Hidden rows/columns: excluded by default, visible/toggleable in Review
- Transposed form layouts (label-in-A / value-in-B) detected and offered as a
  single-record form table

**Deliverables:** segmentation module + schema v2 note; golden annotations
extended with multi-table and classification cases.
**Acceptance:** golden inclusion 5/5 (incl. the known Description-sheet miss);
no header-accuracy regression; synthetic edge-case suite green.
**Depends on:** C0. **Blocks:** P1 form views, C5 splitting.

### C2 — Type inference & data quality v2
**Goal:** infer types the way Excel displays them, and say how sure we are.

**Status:** Delivered — number-format signals (date-majority detection),
locale number parsing/normalisation (`1.234,56`, currency, `%`, accounting
parentheses), boolean-string inference, leading-zero preservation, and
per-column `confidence` + `warning` shown in Review and the browser
converter. Benchmark: zero formula-agreement regression (69.1% held).

Tasks:
- Use **cell number formats** (date/currency/percent/accounting) as a
  first-class inference signal alongside values
- Locale-tolerant numbers: thousand separators, decimal comma, currency
  symbols, percent text — with per-column locale voting
- Per-column **date-format voting** (YMD/DMY/MDY, two-digit years) instead of
  per-value guessing; ambiguous columns flagged, never silently coerced
- Boolean variants (`Yes/No`, `TRUE/FALSE`, `1/0`) unified
- Preserve leading-zero IDs and long-number precision (no float round-trips)
- **Confidence score + examples per column** stored additively in schema
  (`confidence`, `warnings[]`) and shown in Review

**Deliverables:** inference v2 + golden column-type annotations for the
golden set. **Acceptance:** type agreement measured on golden columns;
no formula-agreement regression > 1 pt.
**Depends on:** C0. **Blocks:** C6 confidence UI.

### C3 — Formula engine v2
**Goal:** ≥98% of formula cells either match Excel or are explicitly flagged —
zero silent empties.

**Status:** Milestones 3.0 + 3.1 delivered — cached-value fallback live
(agreement 61.2% → 69.1%), then a tokenizer+AST evaluator replacing the
regex/`eval` engine (agreement → 81.9%), then iterative row-order
evaluation with a workbook-wide memoised cache (agreement → **88.7%**;
previous-row chains resolve exactly). Structured references
(`Table[Column]`, `Table[@Column]`) and dynamic arrays delivered —
`FILTER`/`UNIQUE`/`SORT`/`SORTBY`/`SEQUENCE`/`TAKE`/`DROP`/`TRANSPOSE`,
spill references (`A1#`), implicit intersection (`@`), elementwise array
binops and array constants; single cells show the spill's top-left value,
`RANDARRAY` falls back to cached values with a warning. `DATEDIF`/`OFFSET`
and workbook defined names in formulas are supported. Remaining in C3:
`LAMBDA`/`MAP`/`TEXTSPLIT`-family functions and the residual ~11% mismatch
tail (flagged per-column via `cached_mismatches`, C6).

Milestone 3.0 (quick win, first):
- **Cached-value fallback:** dual-load (`data_only=False/True`); when the
  evaluator can't compute a cell, import Excel's last-calculated value and
  flag the column `formula_status: evaluated | cached_fallback | unsupported`
  with counts in the parse report. Imported data is then never empty where
  Excel shows a value (runtime recalculation limits remain visible in UI).

Milestone 3.1 (core):
- Replace regex rewriting with a proper **tokenizer + AST parser** (removes
  the restricted-`eval` sandbox entirely; handles nested calls, quoted sheet
  names, structured references `Table[Column]`, named ranges in formulas)
- **Iterative row-order evaluation with memoised precedents** — fixes
  previous-row chains (e.g. exponential-smoothing columns) that the current
  depth cap truncates
- Function coverage driven by the benchmark ranking: text
  (`LEFT/RIGHT/MID/LEN/UPPER/LOWER/TRIM/CONCAT/TEXTJOIN`), dates
  (`NETWORKDAYS/WORKDAY/EDATE/EOMONTH/DATEDIF/TODAY/NOW`), math
  (`SUMPRODUCT/ROUNDUP/ROUNDDOWN/INT/MOD`), stats
  (`AVERAGEIF(S)/MAXIFS/MINIFS/LARGE/SMALL/PERCENTILE.INC/NORM.INV/LOG/RANK.EQ`),
  lookup modes (`LOOKUP/HLOOKUP`, XLOOKUP approximations), `OFFSET`
- Volatile/dynamic-array/external-link formulas: cached fallback + explicit
  warning, never silent 0

**Deliverables:** new evaluator behind the existing API; per-function unit
tests; benchmark rerun.
**Acceptance:** ≥98% of *scorable* sampled cells match Excel **or** are
flagged `cached_fallback`; every remaining empty is categorised in the
report. **Depends on:** C0 (oracle), C2 (dates likely first).
**Blocks:** P2 trace UI (needs precedent model), M4 codegen (needs AST).

### C4 — Formats, performance & async processing
**Goal:** accept the file landscape, and never block a user on a huge workbook.

**Status:** Formats + CSV + async jobs delivered — `.xls/.xlsb/.ods`
values-only adapters (with `legacy_format_values_only` warning), CSV
encoding (UTF-8/Latin-1) and delimiter sniffing incl. semicolon locales,
and server parse jobs (`POST /api/parse/jobs` + polling; the UI routes
files >2 MB through them), and a streaming large-workbook path —
workbooks over `EXCEL_STREAMING_THRESHOLD_MB` (default 30 MB) parse via
openpyxl read-only mode with explicitly warned degradations (one segment
per sheet; no validations/hidden/group-headers/transposed forms);
263k-row ERP file: 34.8 s streaming vs 56.4 s standard, identical output.
Remaining in C4: browser self-hosted assets (tracked under P4).

Tasks:
- Readers for `.xls` (values-only), `.xlsb`, `.ods` behind one adapter
  interface; format-specific loss warnings (formulas/validations)
- Messy CSV: encoding detection (UTF-8/Latin-1), delimiter sniffing
  (incl. semicolon locales)
- Streaming/read-only large-workbook path (feature-degradation explicitly
  reported: e.g. no validations on the streaming path)
- **Async parse jobs** (queue + progress + cancel) in both server and
  browser modes; server upload limits via env, friendly errors
- Browser mode: keep byte-tier guardrails as decided (decision log §11);
  self-host Pyodide assets + openpyxl wheel for offline (see P4)

**Deliverables:** format adapters; job API + progress UI; perf report.
**Acceptance:** the 4 currently-erroring corpus files parse (schema-level for
values-only formats); 250k-row workbook < 15 s server-side (stretch goal);
no corpus file times out. **Depends on:** C0 timings. **Blocks:** P3 automations.

### C5 — Relationships & data modelling
**Goal:** from sheet-grids to a real relational model the user approves.

**Status:** Scoring v1 delivered — every suggestion carries a `score`
(formula-key 0.95, name-match 0.9, value-overlap scaled, dropdown-source
coverage), shown as “% match” in Review; dropdown values found in another
table's column now suggest a link. Also delivered: deterministic
sheet-splitting proposals (functional-dependency entity extraction,
user-confirmed in Review with deduplication + FK link), composite-key
candidates, and a golden relationship set in `corpus/annotations.json`
scored by the benchmark (precision/recall; dropdown-source links now only
target PK/unique columns, eliminating peer-table false positives).
Samples' links are asserted in unit tests. **C5 complete.**

Tasks:
- Excel **Tables (ListObjects)** as authoritative boundaries when present
- Scored relationship suggestions with evidence (name similarity, value
  overlap + uniqueness/cardinality, formula references, dropdown sources);
  aggregate formulas never create links (already enforced)
- Dropdowns fed from a lookup column become **FK pickers**, not static lists
- **Deterministic sheet-splitting:** detect denormalised groups (repeated
  entity columns per row, e.g. client fields repeated per project) and
  *propose* splitting into entity + FK tables with row deduplication —
  user confirms each proposal in Review
- Composite-key candidate detection (bounded search, capped columns)

**Deliverables:** relationship scoring + split proposals in Review.
**Acceptance:** precision/recall measured on a new golden relationship set;
no regression to C0 golden scores. **Depends on:** C1, C2.

### C6 — Diagnostics & trust UX
**Goal:** every heuristic decision is visible and correctable.

**Status:** v2 delivered — v1 warnings panel plus per-column
cached-mismatch counts (`cached_mismatches`, in Review + record forms),
sheet-classification override (incl. Ignore) honoured on create,
bulk type apply for same-named columns, and a formula trace in record
forms (“Uses: …” precedents with current values), per-cell mismatch
highlighting in the preview grid (hover shows formula vs Excel value), and
a per-column “Keep formula / Use Excel values (static)” choice applied on
create from the draft's aligned `excel_values`. **C6 complete.**

Tasks:
- Parse report in the draft payload: `warnings[]` with codes (unsupported
  function, ambiguous dates, excluded sheet/row reasons, cached-fallback
  counts, duplicate-header renames, external links)
- Confidence badges (from C2) + bulk fixes (apply type to similar columns)
- Evaluator-vs-Excel mismatch highlighting in the Review preview, with
  per-column choice: *keep formula* vs *keep Excel values as static*
- Sheet-classification override (Data / Report / Lookup / Ignore)
- **Formula trace** (with P1): click a calculated cell in the live system →
  formula + precedent inputs with values ("Why this number?")

**Deliverables:** diagnostics API + Review UI. **Acceptance:** every
benchmark warning category surfaces in UI; zero silent data loss.
**Depends on:** C1–C3 flags. **Blocks:** customer trust sign-off for C3.

### C7 — Hardening & release quality
**Status:** Complete — upload guardrails, schema versioning
(`schema_version: 2` in every parse result), DB migrations for converted
systems (`backend/app/migrations.py`: startup `ALTER TABLE` for existing
databases plus idempotent in-place upgrades of stored column schemas,
keyed off each app's `schema_version`), corrupt-input + seeded-mutation
fuzz tests in CI, nightly full-corpus benchmark with enforced regression
gates (`tools/check_gates.py`: no timeouts/unexpected errors, golden
headers/inclusion/relationships at 100%, agreement floor 88%), and a
release checklist (`docs/RELEASE_CHECKLIST.md`). The AST evaluator (C3)
removes `eval` entirely; macros are detected, never executed.
**Status (uploads):** Upload guardrails delivered — server-side size limit
(`MAX_UPLOAD_MB`, default 100) and uncompressed-workbook cap
(`MAX_UNCOMPRESSED_MB`, default 500) enforced on parse and re-import
with 413 responses. Remaining below.
- Schema versioning + migration path for converted systems
- Upload guards: size/row/column caps, zip-bomb and timeout protection,
  corrupt/encrypted-file error taxonomy
- Fuzz corpus (mutated workbooks) in CI; nightly full-benchmark run with
  regression gates (agreement ±0, headers 100%, parse errors only expected)
- Security review of the formula sandbox → AST evaluator (C3) removes `eval`

**Acceptance:** fuzz run clean; gates enforced in CI; release checklist doc.

---

## 6. Track B — Product experience

### P1 — Daily-use views
- Saved views per table/user (filters, sort, visible columns)
- **Kanban** (grouped by status/enum, drag to update) and **Calendar**
  (by date column) view switchers; Gallery cards for image/text-heavy tables
- Trash/restore for deleted records; created/updated stamps in the UI
**Acceptance:** view state persists per user; Kanban drag persists via API.
**Depends on:** current runtime. Small, frontend-led.

### P2 — Collaboration & control
- Row comments + notifications; full change history (who/when/field-level)
- Re-import **staging diff** (insert/update/delete preview, then publish)
- Field-level visibility/editability per role; row-level rules
  (e.g. only own records where an owner/department field matches the user)
- Password-protected public **share links** (read-only) and public
  **forms** (account-free create, token-scoped, rate-limited)

**Acceptance:** permission matrix enforced server-side (API tests per role);
staging diff matches a dry-run re-import exactly.
**Depends on:** P1, C6. **Blocks:** M3 identity & access.

### P3 — Automation & publishing
- Automations-lite: on create/update/field-change → webhook, email (SMTP),
  set-field, create related record; run history
- Attachments per record (local/S3 storage, size limits and abuse safeguards)
- **Publish-as-calculator:** choose input/output fields → public page +
  embed widget (iframe/script) with no login; outputs computed by the same
  formula engine; **headless API mode** (API keys, documented endpoints,
  rate limits) for the same inputs/outputs
- PDF/Excel report generation from templates
**Depends on:** C4 jobs, P2 permissions.

### P4 — Browser-local edition
**Status:** Step 1 delivered — browser conversions now create real local
systems: full rows come back from the WASM worker, the system is saved
on-device (IndexedDB via `frontend/src/localStore.ts`), listed under
“Systems stored in this browser”, and opens into a working local app
(table tabs, search, add/edit/delete records, FK/enum pickers, PK
duplicate check). Saves trigger recalculation of calculated fields in the
worker (`_recalc`, iterative passes for chained columns). Remaining:
self-hosted Pyodide assets (true offline), PWA shell, optional sync.
- Self-host Pyodide runtime + openpyxl wheel (true offline, no CDN)
- IndexedDB persistence: converted systems, records, Recalculation (reuse the
  extracted pure compute core), re-import — all on-device
- Installable PWA shell; optional sync to a server account later (explicit
  user action only — local-first by default)
**Depends on:** Track A core stability, shared compute-core extraction.
**Acceptance:** airplane-mode end-to-end (open → convert → edit → export)
on a mid-tier laptop; byte guardrails unchanged (decision §11).

## 7. Track C — Platform & open source

### M1 — Production platform
Postgres profile for Compose (+ migrations), HTTPS/reverse-proxy guide,
object storage for attachments, structured logging/metrics, backup/restore
drills, environment config audit. **Acceptance:** fresh-host deploy from
README in < 15 minutes; backup→restore round-trip tested.

### M2 — Open-source release & self-hosting
Make the project openly downloadable and runnable by anyone, anywhere:
- Choose and add an open-source license (**decision needed before first
  public release** — permissive MIT vs Apache-2.0; until a license file
  lands, treat the repo as source-available pending license)
- Self-host hardening: secrets/env guide, demo-credentials clearly marked
  dev-only, no phone-home/telemetry, backup & upgrade docs
- Release packaging: versioned Docker images/tags, install guides
  (Docker + native), upgrade notes, changelog discipline
- Community: CONTRIBUTING guide, issue templates, corpus contribution path
  (manifest format; binaries stay out of git), private security reporting
**Acceptance:** fresh clone → running instance from the README in <15 min on
a clean machine; no feature gated by a license key or payment anywhere in
code or docs. **Depends on:** M1.

### M3 — Identity & access for larger deployments
OAuth/OIDC (Google/Microsoft), SAML (for larger self-hosted deployments that
need it), custom domains for standalone deployments,
organisation/domain verification, instance audit log.

### M4 — Native code export
Generate a bespoke, editable codebase per system: real DB models + FK
constraints + migrations, per-entity API endpoints and screens, formula
translation (subset) with a `CODEGEN_REPORT.md` listing every unsupported
formula as an explicit stub, seed script (parents before children), README
and generated tests. Parity-checked against the runtime using the corpus
harness. **Depends on:** C3 AST (formula translation needs an AST),
C5 (relational model). This is the "your system, your code" export.

---

## 8. Recommended sequencing

| Wave | Content | Why first |
|---|---|---|
| **1** ✅ | C2 number-format signals + C6 warnings v1 (C3.0 cached fallback) | Stopped silent data loss; sized the remaining work |
| **2** ✅ | C1 segmentation (multi-table, classification, adjacent blocks) | Unlocked most "messy real file" failures |
| **3** 🔨 core done | C3 AST + function coverage + structured refs + dynamic arrays | Agreement 61.2% → 88.7%; residual tail flagged (see C3) |
| **4** ✅ | C4 formats/perf/async/streaming + C5 relationships/splitting | Breadth + speed |
| **5 (next)** | P1 views (formula trace ✅ already delivered in C6) | Daily-use polish on a stronger core |
| **6** | P2 collaboration/control, P3 automation/publishing, M1–M2 production platform & open-source release | Teams & self-hosters |
| **7** | P4 browser-local edition, M3 identity, M4 native codegen | Reach & larger deployments |

Waves 1–4 are delivered (2026-12-10); re-plan at each wave gate with
fresh benchmark numbers.

## 9. Quality gates (every phase)

- `tools/benchmark.py` rerun: no metric regresses without a recorded reason
- Golden headers stay 100%; inclusion 5/5; relationship precision/recall 100%
- Formula agreement non-decreasing (floor 88% in `tools/check_gates.py`); every new empty cell categorised
- `pytest` green (unit + API + exporter + WASM sync guard + fuzz + migrations)
- Nightly CI benchmark gates enforced (`tools/check_gates.py` exit 0)
- Browser prototype parity: WASM core copies byte-identical to backend core

## 10. Risks & mitigations

| Risk | Mitigation |
|---|---|
| Parser complexity explodes (every Excel quirk) | Corpus-first: features land only with corpus proof; unsupported = flagged, never faked |
| Performance on huge files | C4 streaming + async jobs; byte guardrails in browser mode |
| Schema churn breaks existing systems | Additive, versioned schema; migration tests with golden systems |
| Corpus licensing/PII | Binaries stay local & git-ignored; manifest records provenance; never shipped in exports/images |
| Scope creep into a generic app builder | Track B/C items enter only derivation-from-conversion first (views of converted data), builder last |

## 11. Decision log

| Decision | Choice | Rationale |
|---|---|---|
| AI in conversion | **None** — deterministic core; optional AI only as post-conversion assistants later | Reproducibility, privacy, testability |
| Macros/VBA | Detect & warn, never execute | Safety; replaced by form rules/automations |
| Browser guardrails | Byte tiers: ≤2 MB auto · 2–25 MB confirm w/ estimate · >25 MB block→server | Corpus shows >25 MB is rare (0/67 files); rows-per-MB varies 1→58k so bytes are a deliberately conservative proxy |
| Runtime data model | Metadata-driven generic runtime first; native codegen (M4) later | One codebase serves every conversion; codegen is an export tier, not the engine |
| Business model | **Open source — no billing, subscriptions, quotas, or paywalls** | Anyone can download and self-host the full feature set; sustainability via community contributions (see M2) |
| Default database | SQLite for dev/self-host single-node; Postgres for production (M1) | Zero-config start, proven scale path |
| Corpus handling | Local-only binaries, committed manifest/annotations/reports | Licensing hygiene; reproducibility via re-download |

## 12. Out of scope (for now)

- Billing, subscriptions, license keys, quotas, or feature paywalls
  (open-source project — see M2)
- Executing macros or external workbook links (cached values + warnings instead)
- Pixel-perfect Excel rendering (print layout, conditional-format artistry)
- Real-time collaborative editing (presence/cursors) — comments/history first
- Native mobile apps (responsive web + PWA instead)
- Replacing Excel itself — we convert *out* of it; the source file remains
  the user's audit artifact and re-import source

---

*Next step: Track B Wave 5 — P1 daily-use views (saved-views foundation first: per-user filters/sort/visible columns, then Kanban, Calendar, trash/restore), gated per §9. Track A (Waves 1–4) completed 2026-12-10.*
