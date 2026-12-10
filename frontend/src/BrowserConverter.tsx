import { useEffect, useMemo, useRef, useState } from 'react';
import { deleteApp, getApp, listApps, newAppId, saveApp } from './localStore';
import type { LocalApp, LocalColumn } from './localStore';

type SheetResult = {
  sheet_name: string; table_name: string; header_row: number; row_count: number;
  classification?: string; segment_index?: number; range?: string | null;
  chart_count: number; suggested_include: boolean; is_lookup_source?: boolean;
  columns: { name: string; label: string; type: string; letter?: string; is_pk?: boolean; is_calculated?: boolean; hidden?: boolean; formula?: string | null; formula_base_row?: number | null; formula_status?: string | null; cached_mismatches?: number; confidence?: number; dropdown_values?: string[] }[];
  preview_rows: Record<string, unknown>[];
  rows?: Record<string, unknown>[];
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
  // --- Browser-local system (P4): persisted in IndexedDB, CRUD on-device ---
  const recalcResolverRef = useRef<{ resolve: (a: LocalApp) => void; reject: (e: Error) => void } | null>(null);
  const [localApps, setLocalApps] = useState<LocalApp[]>([]);
  const [openApp, setOpenApp] = useState<LocalApp | null>(null);
  const [sysTab, setSysTab] = useState(0);
  const [appName, setAppName] = useState('');
  const [creating, setCreating] = useState(false);
  const [editing, setEditing] = useState<{ table: string; index: number | null } | null>(null);
  const [formData, setFormData] = useState<Record<string, unknown>>({});
  const [search, setSearch] = useState('');
  const [sysMsg, setSysMsg] = useState('');

  const cloneApp = (a: LocalApp): LocalApp => JSON.parse(JSON.stringify(a)) as LocalApp;

  const refreshLocalApps = async () => {
    try { setLocalApps(await listApps()); } catch { /* IndexedDB unavailable */ }
  };

  useEffect(() => { void refreshLocalApps(); }, []);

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
      setAppName(String(msg.result.filename || '').replace(/\.(xlsx|xlsm|csv)$/i, ''));
      setStage(`Done in ${(msg.parseMs / 1000).toFixed(1)}s — entirely on-device.`);
    } else if (msg.type === 'recalc-result') {
      recalcResolverRef.current?.resolve(msg.app as LocalApp);
      recalcResolverRef.current = null;
    } else if (msg.type === 'recalc-error') {
      recalcResolverRef.current?.reject(new Error(msg.message || 'Recalculation failed'));
      recalcResolverRef.current = null;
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

  const createSystem = async () => {
    if (!result) return;
    const included = result.sheets.filter((s) => s.suggested_include);
    if (!included.length) { setError('No included tables to create — the converter excluded every sheet.'); return; }
    setCreating(true); setSysMsg('');
    try {
      const now = new Date().toISOString();
      const app: LocalApp = {
        id: newAppId(),
        name: appName.trim() || result.filename.replace(/\.(xlsx|xlsm|csv)$/i, ''),
        source_filename: result.filename,
        created_at: now, updated_at: now,
        tables: included.map((s) => ({
          table_name: s.table_name, sheet_name: s.sheet_name,
          columns: s.columns as LocalColumn[],
          relationships: result.relationships.filter((r) => r.from_table === s.table_name),
        })),
        rows: Object.fromEntries(included.map((s) => [s.table_name, s.rows ?? s.preview_rows ?? []])),
      };
      await saveApp(app);
      await refreshLocalApps();
      setOpenApp(app);
      setSysTab(0); setSearch(''); setEditing(null);
      setSysMsg(`System “${app.name}” created locally — stored only in this browser.`);
    } catch (e) {
      setError(`Could not save the local system: ${String((e as Error).message || e)}`);
    }
    setCreating(false);
  };

  const openLocal = async (id: string) => {
    const app = await getApp(id);
    if (app) { setOpenApp(app); setSysTab(0); setSearch(''); setEditing(null); setSysMsg(''); }
  };

  const removeLocal = async (id: string) => {
    if (!window.confirm('Delete this locally stored system? This cannot be undone.')) return;
    await deleteApp(id);
    if (openApp?.id === id) setOpenApp(null);
    await refreshLocalApps();
  };

  const persist = async (next: LocalApp) => {
    const stamped = { ...next, updated_at: new Date().toISOString() };
    setOpenApp(stamped);
    await saveApp(stamped);
    await refreshLocalApps();
  };

  const recalcApp = (app: LocalApp): Promise<LocalApp> => new Promise((resolve, reject) => {
    if (!workerRef.current) { resolve(app); return; }
    seqRef.current += 1;
    const id = seqRef.current;
    recalcResolverRef.current = { resolve, reject };
    workerRef.current.postMessage({ type: 'recalc', id, app: cloneApp(app) });
    setTimeout(() => {
      if (recalcResolverRef.current) { recalcResolverRef.current = null; reject(new Error('Recalculation timed out')); }
    }, 120000);
  });

  const saveWithRecalc = async (next: LocalApp) => {
    setSysMsg('Saving & recalculating…');
    try {
      const recalculated = await recalcApp(next);
      await persist(recalculated);
      setSysMsg('Saved locally ✓ (calculated fields recalculated)');
    } catch {
      await persist(next);
      setSysMsg('Saved locally ✓ (recalculation unavailable — values kept)');
    }
  };

  const fkFor = (table: string, column: string) =>
    (openApp?.tables.find((t) => t.table_name === table)?.relationships || [])
      .find((r) => r.from_column === column);

  const startAdd = (table: string) => {
    const t = openApp?.tables.find((x) => x.table_name === table);
    const init: Record<string, unknown> = {};
    for (const c of t?.columns || []) init[c.name] = c.type === 'boolean' ? false : '';
    setFormData(init);
    setEditing({ table, index: null });
  };

  const startEdit = (table: string, index: number) => {
    const row = openApp?.rows[table]?.[index] || {};
    setFormData({ ...row });
    setEditing({ table, index });
  };

  const saveRecord = async () => {
    if (!openApp || !editing) return;
    const table = openApp.tables.find((t) => t.table_name === editing.table);
    if (!table) return;
    const existing = editing.index !== null ? (openApp.rows[editing.table]?.[editing.index] || {}) : {};
    const row: Record<string, unknown> = {};
    for (const c of table.columns) {
      if (c.is_calculated) { row[c.name] = existing[c.name] ?? null; continue; }
      const v = formData[c.name];
      if (c.type === 'number' || c.type === 'integer') {
        if (v === '' || v === null || v === undefined) row[c.name] = null;
        else {
          const n = Number(v);
          row[c.name] = Number.isFinite(n) ? (c.type === 'integer' ? Math.trunc(n) : n) : v;
        }
      } else if (c.type === 'boolean') {
        row[c.name] = Boolean(v);
      } else {
        row[c.name] = v === '' || v === undefined ? null : v;
      }
    }
    const pk = table.columns.find((c) => c.is_pk);
    if (pk && row[pk.name] !== null && row[pk.name] !== undefined && row[pk.name] !== '') {
      const dup = (openApp.rows[editing.table] || []).some(
        (r, i) => i !== editing.index && String(r[pk.name]) === String(row[pk.name]));
      if (dup) { setSysMsg(`⚠ Another record already has ${pk.name} = ${fmt(row[pk.name])} — change it and save again.`); return; }
    }
    const next = cloneApp(openApp);
    const rows = [...(next.rows[editing.table] || [])];
    if (editing.index === null) rows.push(row); else rows[editing.index] = row;
    next.rows[editing.table] = rows;
    setEditing(null);
    await saveWithRecalc(next);
  };

  const deleteRecord = async (table: string, index: number) => {
    if (!openApp) return;
    if (!window.confirm('Delete this record?')) return;
    const next = cloneApp(openApp);
    next.rows[table] = (next.rows[table] || []).filter((_, i) => i !== index);
    await saveWithRecalc(next);
  };

  const curTable = openApp?.tables[sysTab];
  const curRows: Record<string, unknown>[] = (curTable && openApp?.rows[curTable.table_name]) || [];
  const filteredRows = curRows
    .map((r, i) => ({ r, i }))
    .filter(({ r }) => !search || Object.values(r).some((v) => String(v ?? '').toLowerCase().includes(search.toLowerCase())));

  return (
    <div>
      <header className="topbar">
        <div className="logo">X→S</div>
        <div className="brand">Sheet To WebApp<small>Browser Converter · convert, create & edit locally — no server involved</small></div>
        <div className="spacer" />
        <a className="btn small" href="#/" onClick={() => { window.location.hash = ''; }}>← Back to app</a>
      </header>

      <main className="wrap">
        {openApp ? (
          <>
            <div className="card mb">
              <div className="rowflex">
                <button className="btn small" onClick={() => { setOpenApp(null); setEditing(null); }}>← All local systems</button>
                <h2 style={{ margin: 0, flex: 1 }}>{openApp.name}</h2>
                <span className="pill ok">stored locally · IndexedDB</span>
              </div>
              <p className="meta mt">From <span className="mono">{openApp.source_filename}</span> · created {new Date(openApp.created_at).toLocaleString()} · updated {new Date(openApp.updated_at).toLocaleString()}. Everything stays in this browser — no server involved.</p>
              {sysMsg && <div className="meta mt" role="status">{sysMsg}</div>}
            </div>

            <div className="tabs">
              {openApp.tables.map((t, i) => (
                <button key={t.table_name + i} className={`tab ${i === sysTab ? 'active' : ''}`} onClick={() => { setSysTab(i); setEditing(null); setSearch(''); }}>
                  {t.sheet_name} <span className="meta">({(openApp.rows[t.table_name] || []).length} rows)</span>
                </button>
              ))}
            </div>

            {curTable && (
              <div className="card">
                <div className="rowflex mb">
                  <input className="input" style={{ maxWidth: 320 }} placeholder={`Search ${curTable.sheet_name}…`}
                    value={search} onChange={(e) => setSearch(e.target.value)} aria-label="Search records" />
                  <button className="btn primary" onClick={() => startAdd(curTable.table_name)}>＋ Add record</button>
                  <span className="meta">Showing {Math.min(100, filteredRows.length)} of {filteredRows.length} matching record(s)</span>
                </div>
                <div className="tablewrap">
                  <table className="data">
                    <thead><tr>
                      {curTable.columns.filter((c) => !c.hidden).map((c) => (
                        <th key={c.name}>{c.label || c.name}{c.is_calculated ? ' ƒx' : ''}{c.is_pk ? ' 🔑' : ''}</th>
                      ))}
                      <th>Actions</th>
                    </tr></thead>
                    <tbody>
                      {filteredRows.slice(0, 100).map(({ r, i }) => (
                        <tr key={i}>
                          {curTable.columns.filter((c) => !c.hidden).map((c) => <td key={c.name}>{fmt(r[c.name])}</td>)}
                          <td>
                            <button className="btn small" onClick={() => startEdit(curTable.table_name, i)}>Edit</button>{' '}
                            <button className="btn small danger-ghost" onClick={() => void deleteRecord(curTable.table_name, i)}>Delete</button>
                          </td>
                        </tr>
                      ))}
                      {filteredRows.length === 0 && (
                        <tr><td colSpan={curTable.columns.length + 1} className="meta">No records{search ? ' match your search' : ' yet — add one above'}.</td></tr>
                      )}
                    </tbody>
                  </table>
                </div>
                {filteredRows.length > 100 && <p className="meta mt">Only the first 100 matching records are shown — narrow the search to see others. All records are stored and searchable.</p>}
              </div>
            )}

            {editing && curTable && (
              <div className="modal-back" onClick={() => setEditing(null)}>
                <div className="modal" onClick={(e) => e.stopPropagation()} role="dialog" aria-label="Record form">
                  <h3>{editing.index === null ? 'Add record' : 'Edit record'} — {curTable.sheet_name}</h3>
                  <p className="modal-sub">Calculated fields (ƒx) update automatically when you save.</p>
                  {curTable.columns.filter((c) => !c.hidden).map((c) => {
                    const fk = fkFor(curTable.table_name, c.name);
                    const fkValues = fk
                      ? [...new Set((openApp.rows[fk.to_table] || []).map((r) => r[fk.to_column]).filter((v) => v !== null && v !== undefined))]
                      : [];
                    return (
                      <div className="field" key={c.name}>
                        <label>{c.label || c.name}{c.is_pk ? ' 🔑 key' : ''}{c.is_calculated ? ' ƒx calculated' : ''}</label>
                        {c.is_calculated ? (
                          <>
                            <input className="input" disabled value={fmt(formData[c.name])} />
                            <div className="meta"><code className="formula">{c.formula}</code>{formulaStatusText(c.formula_status) && <span> — {formulaStatusText(c.formula_status)}</span>}</div>
                          </>
                        ) : fk ? (
                          <select className="input" value={String(formData[c.name] ?? '')}
                            onChange={(e) => setFormData((p) => ({ ...p, [c.name]: e.target.value }))}>
                            <option value="">—</option>
                            {fkValues.map((v) => <option key={String(v)} value={String(v)}>{fmt(v)}</option>)}
                          </select>
                        ) : c.type === 'enum' ? (
                          <select className="input" value={String(formData[c.name] ?? '')}
                            onChange={(e) => setFormData((p) => ({ ...p, [c.name]: e.target.value }))}>
                            <option value="">—</option>
                            {(c.dropdown_values || []).map((v) => <option key={v} value={v}>{v}</option>)}
                          </select>
                        ) : c.type === 'boolean' ? (
                          <input type="checkbox" checked={Boolean(formData[c.name])}
                            onChange={(e) => setFormData((p) => ({ ...p, [c.name]: e.target.checked }))} />
                        ) : c.type === 'date' ? (
                          <input className="input" type="date" value={String(formData[c.name] ?? '').slice(0, 10)}
                            onChange={(e) => setFormData((p) => ({ ...p, [c.name]: e.target.value }))} />
                        ) : (
                          <input className="input" type={c.type === 'number' || c.type === 'integer' ? 'number' : 'text'}
                            value={formData[c.name] === null || formData[c.name] === undefined ? '' : String(formData[c.name])}
                            onChange={(e) => setFormData((p) => ({ ...p, [c.name]: e.target.value }))} />
                        )}
                      </div>
                    );
                  })}
                  <div className="modal-foot rowflex">
                    <button className="btn primary" onClick={() => void saveRecord()}>Save record</button>
                    <button className="btn" onClick={() => setEditing(null)}>Cancel</button>
                  </div>
                </div>
              </div>
            )}
          </>
        ) : (
          <>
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

        {localApps.length > 0 && (
          <div className="card mb">
            <h3 style={{ marginTop: 0 }}>Systems stored in this browser</h3>
            <p className="meta mb">Created from earlier conversions — stored on-device in IndexedDB. Open one to keep working, or delete it to free space.</p>
            {localApps.map((a) => (
              <div key={a.id} className="rowflex mb">
                <span style={{ flex: 1 }}>
                  <b>{a.name}</b>{' '}
                  <span className="meta">· {a.source_filename} · {a.tables.length} table(s) · {Object.values(a.rows).reduce((n, rs) => n + rs.length, 0).toLocaleString()} records · {new Date(a.created_at).toLocaleString()}</span>
                </span>
                <button className="btn small primary" onClick={() => void openLocal(a.id)}>Open</button>
                <button className="btn small danger-ghost" onClick={() => void removeLocal(a.id)}>Delete</button>
              </div>
            ))}
          </div>
        )}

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
              <input className="input" style={{ maxWidth: 280 }} value={appName} placeholder="System name"
                onChange={(e) => setAppName(e.target.value)} aria-label="System name" />
              <button className="btn primary" disabled={creating} onClick={() => void createSystem()}>
                {creating ? 'Creating…' : 'Create system in this browser'}
              </button>
              <button className="btn" onClick={downloadJson}>⬇ Download schema JSON</button>
              <span className="meta">The system is stored only in this browser (IndexedDB) — open it here to add, edit and delete records with recalculation. For accounts, sharing and multi-device access, use the server converter.</span>
            </div>
          </>
        )}
          </>
        )}
      </main>
    </div>
  );
}
