import { useEffect, useMemo, useRef, useState } from 'react';

type SheetResult = {
  sheet_name: string; table_name: string; header_row: number; row_count: number;
  classification?: string; segment_index?: number; range?: string | null;
  chart_count: number; suggested_include: boolean; is_lookup_source?: boolean;
  columns: { name: string; label: string; type: string; is_pk?: boolean; is_calculated?: boolean; hidden?: boolean; formula?: string | null; formula_status?: string | null; confidence?: number; dropdown_values?: string[] }[];
  preview_rows: Record<string, unknown>[];
};
type ConvertResult = {
  filename: string; macro_detected: boolean; macros: string[];
  sheets: SheetResult[];
  relationships: { from_table: string; from_column: string; to_table: string; to_column: string; reason?: string }[];
  split_proposals?: { source_table: string; entity_table: string; key_column: string; descriptor_columns: string[]; estimated_rows: number }[];
  warnings?: { code: string; severity: string; message: string }[];
};

function fmt(v: unknown): string {
  if (v === null || v === undefined || v === '') return '—';
  if (typeof v === 'boolean') return v ? 'Yes' : 'No';
  if (typeof v === 'number') return Number.isInteger(v) ? String(v) : v.toFixed(2);
  return String(v);
}

/* --- Size guardrails: browser tabs have finite memory, so tier by file size.
   Estimates are parse-only, based on measured corpus timings (WASM runs a
   few× slower than the server; formula-heavy files can exceed the range). */
type Tier = { level: 'ok' | 'warn' | 'block'; label: string; lowSec: number; highSec: number };
const WARN_MB = 2;
const BLOCK_MB = 25;

function sizeTier(bytes: number): Tier {
  const mb = bytes / (1024 * 1024);
  if (mb > BLOCK_MB) return { level: 'block', label: 'over the browser limit', lowSec: 0, highSec: 0 };
  if (mb <= WARN_MB) return { level: 'ok', label: 'small file', lowSec: 1, highSec: 5 };
  if (mb <= 10) return { level: 'warn', label: 'medium file — expect a few seconds', lowSec: 5, highSec: 30 };
  return { level: 'warn', label: 'large file — expect a long parse', lowSec: 30, highSec: 120 };
}

function fmtSecs(sec: number): string {
  const s = Math.max(0, Math.round(sec));
  if (s < 60) return `${s}s`;
  const m = Math.floor(s / 60);
  const r = s % 60;
  return r ? `${m}m ${r}s` : `${m}m`;
}

function fmtMB(bytes: number): string {
  const mb = bytes / (1024 * 1024);
  return `${mb.toFixed(1)} MB`;
}

function formulaStatusText(status?: string | null): string {
  if (status === 'cached_fallback') return 'Excel-cached values — recalculation limited';
  if (status === 'unsupported') return 'cannot be recalculated yet';
  return '';
}

export default function BrowserConverter() {
  const workerRef = useRef<Worker | null>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const seqRef = useRef(0);
  const startedRef = useRef(performance.now());
  const parseStartedRef = useRef(0);
  const [stage, setStage] = useState('Starting…');
  const [runtimeMs, setRuntimeMs] = useState<number | null>(null);
  const [ready, setReady] = useState(false);
  const [busy, setBusy] = useState(false);
  const [drag, setDrag] = useState(false);
  const [error, setError] = useState('');
  const [result, setResult] = useState<ConvertResult | null>(null);
  const [parseMs, setParseMs] = useState<number | null>(null);
  const [tab, setTab] = useState(0);
  const [pendingFile, setPendingFile] = useState<{ file: File; tier: Tier } | null>(null);
  const [blocked, setBlocked] = useState(false);
  const [activeTier, setActiveTier] = useState<Tier | null>(null);
  const [elapsedMs, setElapsedMs] = useState(0);

  function handleWorkerMessage(e: MessageEvent) {
    const msg = e.data || {};
    if (msg.type === 'progress') {
      setStage(msg.message);
      if (msg.stage === 'ready') {
        setReady(true);
        setRuntimeMs(Math.round(performance.now() - startedRef.current));
      }
    } else if (msg.type === 'result') {
      setResult(msg.result);
      setParseMs(msg.parseMs);
      setBusy(false);
      setTab(0);
      setStage(`Done in ${(msg.parseMs / 1000).toFixed(1)}s — entirely on-device.`);
    } else if (msg.type === 'error') {
      setError(msg.message);
      setBusy(false);
      setStage('Conversion failed.');
    } else if (msg.type === 'fatal') {
      setError(`Could not start the WASM runtime: ${msg.message}`);
      setStage('Runtime failed to load (internet required on first visit for the CDN prototype).');
    }
  }

  function startWorker() {
    startedRef.current = performance.now();
    const worker = new Worker(new URL('./wasm/converterWorker.js', import.meta.url), { type: 'module' });
    workerRef.current = worker;
    worker.onmessage = handleWorkerMessage;
    worker.onerror = (e) => setError(String((e as ErrorEvent).message || e));
    return worker;
  }

  useEffect(() => {
    const worker = startWorker();
    return () => worker.terminate();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    if (!busy) return;
    const t = setInterval(() => setElapsedMs(Date.now() - parseStartedRef.current), 100);
    return () => clearInterval(t);
  }, [busy]);

  const startParse = async (file: File, tier: Tier) => {
    if (!workerRef.current) return;
    setPendingFile(null);
    setBlocked(false);
    setError(''); setResult(null); setBusy(true); setTab(0); setActiveTier(tier);
    parseStartedRef.current = Date.now();
    setElapsedMs(0);
    setStage(ready ? `Parsing ${file.name}…` : 'Waiting for runtime…');
    const buffer = await file.arrayBuffer();
    seqRef.current += 1;
    workerRef.current.postMessage(
      { type: 'parse', id: seqRef.current, filename: file.name, buffer },
      [buffer],
    );
  };

  const queueFile = (file: File) => {
    setError('');
    setBlocked(false);
    const tier = sizeTier(file.size);
    if (tier.level === 'block') {
      setPendingFile(null);
      setBlocked(true);
      setStage('File too large for the browser converter.');
      setError(`"${file.name}" is ${fmtMB(file.size)} — over the ${BLOCK_MB} MB browser limit. Large workbooks belong on the server converter (← Back to app), where parsing has the memory and time they need.`);
      return;
    }
    if (tier.level === 'warn') {
      setPendingFile({ file, tier });
      setStage('Large file — confirm below to start the in-browser parse.');
      return;
    }
    void startParse(file, tier);
  };

  const cancelParse = () => {
    workerRef.current?.terminate();
    setBusy(false);
    setPendingFile(null);
    setActiveTier(null);
    setElapsedMs(0);
    setReady(false);
    setRuntimeMs(null);
    setStage('Cancelled — restarting the WASM runtime…');
    startWorker();
  };

  const drop = (e: React.DragEvent) => {
    e.preventDefault(); setDrag(false);
    const f = e.dataTransfer.files?.[0];
    if (f) queueFile(f);
  };

  const sheet = result?.sheets[tab];
  const totalRows = useMemo(
    () => (result?.sheets || []).reduce((n, s) => n + (s.suggested_include ? s.row_count : 0), 0),
    [result],
  );

  const downloadJson = () => {
    if (!result) return;
    const blob = new Blob([JSON.stringify(result, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${result.filename.replace(/\.(xlsx|xlsm|csv)$/i, '')}-schema.json`;
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div>
      <header className="topbar">
        <div className="logo">X→S</div>
        <div className="brand">Sheet To WebApp<small>Browser Converter · Pyodide / WASM prototype — no server involved</small></div>
        <div className="spacer" />
        <a className="btn small" href="#/" onClick={() => { window.location.hash = ''; }}>← Back to app</a>
      </header>

      <main className="wrap">
        <div className="hero">
          <h1>Convert Excel entirely in your browser</h1>
          <p>The same deterministic converter that powers the server app — <span className="mono">excel_engine.py</span> + <span className="mono">formula.py</span> — running as WebAssembly in a tab worker. Your file is never uploaded anywhere.</p>
          <div className="feature-pills">
            <span>⚡ {runtimeMs ? `Runtime ready in ${(runtimeMs / 1000).toFixed(1)}s` : 'Runtime loading…'}</span>
            <span>{ready ? '● Ready' : '○ Starting…'}</span>
            <span>100% on-device</span>
          </div>
        </div>

        <div className="card mb">
          <div className="rowflex">
            <span className={`pill ${ready ? 'ok' : 'warn'}`}>{ready ? 'WASM ready' : 'WASM starting'}</span>
            <span className="meta" role="status" style={{ flex: 1 }}>{stage}</span>
            {!ready && <span className="meta">First visit downloads ~10 MB (Pyodide + openpyxl) and caches it.</span>}
            {busy && <button className="btn small danger-ghost" onClick={cancelParse}>Cancel conversion</button>}
          </div>
          {(busy || !ready) && (
            <>
              <div className="progress-track mt" role="progressbar" aria-label="Conversion progress">
                <div className="progress-bar" />
              </div>
              <div className="rowflex mt">
                {busy && <span className="meta">Elapsed <b>{fmtSecs(elapsedMs / 1000)}</b></span>}
                {busy && activeTier && (
                  <span className="meta">Estimated parse {fmtSecs(activeTier.lowSec)}–{fmtSecs(activeTier.highSec)} (formula-heavy files can exceed this)</span>
                )}
                {busy && activeTier && elapsedMs > activeTier.highSec * 1000 && (
                  <span className="pill warn">Running longer than estimated</span>
                )}
                {!busy && !ready && <span className="meta">Estimated 5–30s on first visit, then cached</span>}
              </div>
            </>
          )}
        </div>

        {error && <div className="err mb">{error}</div>}
        {blocked && (
          <div className="card mb rowflex">
            <span className="meta" style={{ flex: 1 }}>
              This file will convert faster and more reliably on the server — a browser tab simply has less memory than a server.
            </span>
            <a className="btn small primary" href="#/">Use the server converter →</a>
          </div>
        )}

        <div className={`dropzone ${drag ? 'drag' : ''}`}
          onDragOver={(e) => { e.preventDefault(); setDrag(true); }}
          onDragLeave={() => setDrag(false)}
          onDrop={drop}>
          <div className="dz-icon">XLSX</div>
          <h2>{busy ? 'Converting locally in your browser…' : 'Drop an Excel file here'}</h2>
          <p>.xlsx / .xlsm / .csv — parsed locally by the exact same Python core. Files up to 2 MB convert right away; 2–25 MB we confirm with an estimate first; over 25 MB please use the server converter. Try <span className="mono">samples/01_inventory.xlsx</span> or a project-tracker template.</p>
          <input ref={inputRef} type="file" accept=".xlsx,.xlsm,.xls,.xlsb,.ods,.csv" hidden
            onChange={(e) => { const f = e.target.files?.[0]; if (f) queueFile(f); e.target.value = ''; }} />
          <button className="btn primary" disabled={busy || !ready} onClick={() => inputRef.current?.click()}>
            {busy ? 'Working…' : ready ? 'Choose a file to convert' : 'Waiting for runtime…'}
          </button>
        </div>

        {pendingFile && (
          <div className="card confirm-panel mb" role="alert">
            <h3 style={{ margin: '0 0 6px' }}>Large file — convert in the browser?</h3>
            <p className="meta" style={{ marginBottom: 10 }}>
              <span className="mono">{pendingFile.file.name}</span> · {fmtMB(pendingFile.file.size)} · {pendingFile.tier.label}
            </p>
            <ul className="guard-list">
              <li>Estimated parse time <b>{fmtSecs(pendingFile.tier.lowSec)}–{fmtSecs(pendingFile.tier.highSec)}</b> — formula-heavy workbooks can take longer</li>
              <li>The page stays responsive (worker-based), but your device uses CPU/battery and the tab holds the workbook in memory</li>
              <li>Nothing is uploaded; you can cancel mid-parse at any time</li>
            </ul>
            <div className="rowflex mt">
              <button className="btn primary" onClick={() => void startParse(pendingFile.file, pendingFile.tier)}>
                Convert anyway (~{fmtSecs(pendingFile.tier.lowSec)}–{fmtSecs(pendingFile.tier.highSec)})
              </button>
              <button className="btn" onClick={() => { setPendingFile(null); setStage('Cancelled before starting — ready when you are.'); }}>Cancel</button>
              <a className="btn small" href="#/">Use server converter instead</a>
              <span className="meta">Estimates are rough guides, not guarantees — the server converter is usually faster for very large workbooks.</span>
            </div>
          </div>
        )}

        {result && (
          <>
            <div className="stats mt">
              <div className="stat"><div className="k">Tables detected</div><div className="v">{result.sheets.filter((s) => s.suggested_include).length}</div></div>
              <div className="stat"><div className="k">Data rows</div><div className="v">{totalRows.toLocaleString()}</div></div>
              <div className="stat"><div className="k">Parse time (WASM)</div><div className="v">{parseMs !== null ? `${(parseMs / 1000).toFixed(1)}s` : '—'}</div></div>
              <div className="stat"><div className="k">Relationships</div><div className="v">{result.relationships.length}</div></div>
            </div>

            {result.macro_detected && (
              <div className="warnbox mb">⚠ Macros detected (<span className="mono">{result.macros.join(', ')}</span>) — detected, not executed, same as the server converter.</div>
            )}

            <div className="tabs">
              {result.sheets.map((s, i) => (
                <button key={s.table_name + i} className={`tab ${i === tab ? 'active' : ''}`} onClick={() => setTab(i)}>
                  {s.sheet_name} <span className="meta">({s.row_count} rows{s.segment_index && s.segment_index > 1 && s.range ? ` · ${s.range}` : ''})</span>
                  {!s.suggested_include && <span className="pill excluded">excluded</span>}
                </button>
              ))}
            </div>

            {sheet && (
              <div className="card">
                <div className="rowflex mb">
                  <h3 style={{ margin: 0 }}>{sheet.sheet_name}</h3>
                  <span className="pill">header row {sheet.header_row}</span>
                  <span className="pill">{sheet.row_count.toLocaleString()} rows</span>
                  <span className="pill">{sheet.columns.length} fields</span>
                  {sheet.classification && sheet.classification !== 'data' && <span className="pill">{sheet.classification}</span>}
                  {sheet.chart_count > 0 && <span className="pill ok">{sheet.chart_count} chart(s) in source</span>}
                </div>
                <div className="tablewrap mb">
                  <table className="data">
                    <thead><tr><th>Key</th><th>Column</th><th>Type</th><th>Dropdown</th><th>Formula</th></tr></thead>
                    <tbody>
                      {sheet.columns.map((c) => (
                        <tr key={c.name}>
                          <td>{c.is_pk ? '🔑' : ''}</td>
                          <td className="mono">{c.name}{c.hidden ? <span className="meta"> · hidden</span> : null}</td>
                          <td>{c.type}{typeof c.confidence === 'number' ? <span className="meta"> · {Math.round(c.confidence * 100)}%</span> : null}</td>
                          <td>{c.type === 'enum' ? (c.dropdown_values || []).join(', ') : '—'}</td>
                          <td>{c.is_calculated ? <><code className="formula">{c.formula}</code>{formulaStatusText(c.formula_status) && <div className="meta">{formulaStatusText(c.formula_status)}</div>}</> : '—'}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                {sheet.preview_rows.length > 0 && (
                  <>
                    <h4 style={{ margin: '14px 0 8px' }}>Preview (first {sheet.preview_rows.length} rows)</h4>
                    <div className="preview-scroll">
                      <table className="data">
                        <thead><tr>{sheet.columns.map((c) => <th key={c.name}>{c.label}</th>)}</tr></thead>
                        <tbody>
                          {sheet.preview_rows.map((r, ri) => (
                            <tr key={ri}>{sheet.columns.map((c) => <td key={c.name}>{fmt(r[c.name])}</td>)}</tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </>
                )}
              </div>
            )}

            {result.relationships.length > 0 && (
              <div className="card mt">
                <h3 style={{ marginTop: 0 }}>Suggested links</h3>
                {result.relationships.map((r, i) => (
                  <div key={i} className="rowflex mb">
                    <span className="mono">{r.from_table}.{r.from_column}</span> → <span className="mono">{r.to_table}.{r.to_column}</span>
                    <span className="meta">{r.reason}</span>
                  </div>
                ))}
              </div>
            )}

            {result.split_proposals && result.split_proposals.length > 0 && (
              <div className="card mt">
                <h3 style={{ marginTop: 0 }}>Suggested table splits</h3>
                <p className="meta mb">Repeated entity columns that would become their own table in the full system (Review screen):</p>
                {result.split_proposals.map((p, i) => (
                  <div key={i} className="rowflex mb">
                    <span className="mono">{[p.key_column, ...p.descriptor_columns].join(', ')}</span>
                    <span className="meta">→ {p.entity_table} (~{p.estimated_rows} unique rows) from {p.source_table}</span>
                  </div>
                ))}
              </div>
            )}

            {result.warnings && result.warnings.length > 0 && (
              <div className="card mt">
                <h3 style={{ marginTop: 0 }}>Parse notes ({result.warnings.length})</h3>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 7, maxHeight: 240, overflow: 'auto' }}>
                  {result.warnings.slice(0, 20).map((w, i) => (
                    <div key={i} className="rowflex">
                      <span className={`pill ${w.severity === 'warning' ? 'warn' : 'ok'}`}>{w.code}</span>
                      <span className="meta" style={{ flex: 1 }}>{w.message}</span>
                    </div>
                  ))}
                  {result.warnings.length > 20 && <div className="meta">…and {result.warnings.length - 20} more</div>}
                </div>
              </div>
            )}

            <div className="rowflex mt">
              <button className="btn primary" onClick={downloadJson}>⬇ Download schema JSON</button>
              <span className="meta">Prototype scope: conversion + detection only. Browser-local persistence/CRUD is the next step if this validates.</span>
            </div>
          </>
        )}
      </main>
    </div>
  );
}
