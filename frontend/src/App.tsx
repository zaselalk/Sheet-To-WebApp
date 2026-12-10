import { useCallback, useEffect, useRef, useState } from 'react';
import BrowserConverter from './BrowserConverter';

type Column = {
  name: string; label: string; type: string; letter?: string;
  dropdown_values?: string[]; is_calculated?: boolean; formula?: string | null;
  formula_base_row?: number | null; is_pk?: boolean; hidden?: boolean;
  formula_status?: string | null; fallback_cells?: number; cached_mismatches?: number;
  confidence?: number; warning?: string | null;
};
type MismatchCell = { row_index: number; column: string; cached: unknown; evaluated: unknown };
type TableDef = {
  sheet_name: string; table_name: string; columns: Column[];
  mismatch_cells?: MismatchCell[]; excel_values?: Record<string, unknown[]>;
  relationships?: Rel[]; row_count?: number; suggested_include?: boolean;
  classification?: string; segment_index?: number; range?: string | null;
  is_lookup_source?: boolean; preview_rows?: Record<string, unknown>[];
  header_row?: number; chart_count?: number;
};
type Rel = { from_table: string; from_column: string; to_table: string; to_column: string; reason?: string; score?: number };
type AppDef = {
  id: number; name: string; source_filename: string; role: string;
  macro_detected: boolean; created_at: string; tables: TableDef[];
};
type ParseWarning = { code: string; severity: string; sheet?: string; column?: string; message: string };
type SplitProposal = { source_table: string; entity_table: string; key_column: string; descriptor_columns: string[]; estimated_rows: number; score?: number };
type Draft = {
  draft_id: string; filename: string; macro_detected: boolean; macros: string[];
  sheets: TableDef[]; relationships: Rel[]; warnings?: ParseWarning[]; split_proposals?: SplitProposal[];
};

const tokenKey = 'ets_token';
function getToken() { return localStorage.getItem(tokenKey) || ''; }

async function api(path: string, opts: RequestInit = {}) {
  const res = await fetch(path, {
    ...opts,
    headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${getToken()}`, ...(opts.headers || {}) },
  });
  const text = await res.text();
  let data: unknown = null;
  try { data = text ? JSON.parse(text) : null; } catch { data = text; }
  if (!res.ok) {
    const msg = (data as { detail?: string })?.detail || `Request failed (${res.status})`;
    throw new Error(msg);
  }
  return data as any; // eslint-disable-line @typescript-eslint/no-explicit-any
}

async function apiBlob(path: string) {
  const res = await fetch(path, { headers: { Authorization: `Bearer ${getToken()}` } });
  if (!res.ok) throw new Error('Export failed');
  return res.blob();
}

function fmt(v: unknown): string {
  if (v === null || v === undefined || v === '') return '—';
  if (typeof v === 'boolean') return v ? 'Yes' : 'No';
  if (typeof v === 'number') return Number.isInteger(v) ? String(v) : v.toFixed(2);
  return String(v);
}

function formulaStatusText(status?: string | null): string {
  if (status === 'cached_fallback') return 'Excel-cached values — recalculation limited';
  if (status === 'unsupported') return 'cannot be recalculated yet';
  return '';
}

const TYPES = ['text', 'integer', 'number', 'date', 'boolean', 'enum'];

export default function App() {
  const [user, setUser] = useState<{ id: number; name: string; email: string } | null>(null);
  const [checking, setChecking] = useState(true);
  const [instanceConfig, setInstanceConfig] = useState<{ standalone: boolean; app_name: string; allow_registration: boolean }>(
    { standalone: false, app_name: '', allow_registration: true });
  const [view, setView] = useState<'home' | 'review' | 'app'>('home');
  const [apps, setApps] = useState<AppDef[]>([]);
  const [draft, setDraft] = useState<Draft | null>(null);
  const [currentApp, setCurrentApp] = useState<AppDef | null>(null);
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);

  useEffect(() => {
    document.title = currentApp && view === 'app'
      ? `${currentApp.name} — Sheet To WebApp`
      : instanceConfig.standalone && instanceConfig.app_name
        ? `${instanceConfig.app_name} — Sheet To WebApp`
        : 'Sheet To WebApp — Turn spreadsheets into working systems';
  }, [instanceConfig, currentApp, view]);

  const [browserMode, setBrowserMode] = useState(() => window.location.hash.startsWith('#/browser'));
  useEffect(() => {
    const onHash = () => setBrowserMode(window.location.hash.startsWith('#/browser'));
    window.addEventListener('hashchange', onHash);
    return () => window.removeEventListener('hashchange', onHash);
  }, []);

  const loadApps = useCallback(async () => {
    try { setApps(await api('/api/apps')); } catch { /* surfaced elsewhere */ }
  }, []);

  useEffect(() => {
    (async () => {
      let cfg = { standalone: false, app_name: '', allow_registration: true };
      try {
        const res = await fetch('/api/config');
        if (res.ok) { cfg = await res.json(); setInstanceConfig(cfg); }
      } catch { /* default to SaaS mode */ }
      if (!getToken()) { setChecking(false); return; }
      try {
        const me = await api('/api/auth/me');
        setUser(me as never);
        const list = await api('/api/apps') as unknown as AppDef[];
        setApps(list);
        if (cfg.standalone && list[0]) { setCurrentApp(list[0]); setView('app'); }
      } catch { localStorage.removeItem(tokenKey); }
      setChecking(false);
    })();
  }, [loadApps]);

  const onAuth = async (u: { id: number; name: string; email: string }, token: string) => {
    localStorage.setItem(tokenKey, token);
    setUser(u); setError('');
    const list = await api('/api/apps') as unknown as AppDef[];
    setApps(list);
    if (instanceConfig.standalone && list[0]) { setCurrentApp(list[0]); setView('app'); }
  };

  const logout = () => { localStorage.removeItem(tokenKey); setUser(null); setView('home'); setCurrentApp(null); };

  const openApp = async (id: number) => {
    setError('');
    try {
      const a = await api(`/api/apps/${id}`);
      setCurrentApp(a as never); setView('app');
    } catch (e) { setError(String((e as Error).message)); }
  };

  const handleFile = async (file: File) => {
    setBusy(true); setError('');
    try {
      const fd = new FormData(); fd.append('file', file);
      if (file.size > 2 * 1024 * 1024) {
        // Large workbook: async server parse job with polling (C4)
        const jobRes = await fetch('/api/parse/jobs', { method: 'POST', headers: { Authorization: `Bearer ${getToken()}` }, body: fd });
        const jobData = await jobRes.json();
        if (!jobRes.ok) throw new Error(jobData.detail || 'Could not start parse job');
        let job = null;
        for (let i = 0; i < 600; i++) {
          await new Promise((r) => setTimeout(r, 1000));
          job = await api(`/api/parse/jobs/${jobData.job_id}`);
          if (job.status === 'done') break;
          if (job.status === 'error') throw new Error(job.error || 'Parse failed');
        }
        if (!job || job.status !== 'done') throw new Error('Parsing timed out — try again or use a smaller file');
        setDraft(job.result as Draft); setView('review');
        return;
      }
      const res = await fetch('/api/parse', { method: 'POST', headers: { Authorization: `Bearer ${getToken()}` }, body: fd });
      const data = await res.json();
      if (!res.ok) throw new Error(data.detail || 'Parse failed');
      setDraft(data as Draft); setView('review');
    } catch (e) { setError(String((e as Error).message)); }
    setBusy(false);
  };

  if (browserMode) return <BrowserConverter />;
  if (checking) return <div className="wrap"><p className="meta">Loading…</p></div>;
  if (!user) return <AuthScreen onAuth={onAuth} standalone={instanceConfig.standalone} appName={instanceConfig.app_name} />;

  return (
    <div>
      <header className="topbar">
        <div className="logo">X→S</div>
        <div className="brand">{instanceConfig.standalone && instanceConfig.app_name ? instanceConfig.app_name : 'Sheet To WebApp'}
          <small>{instanceConfig.standalone ? 'Standalone system' : 'Spreadsheets in. Working systems out.'}</small></div>
        <div className="spacer" />
        <span className="userchip">{user.name} · {user.email}</span>
        <button className="btn" onClick={logout}>Sign out</button>
      </header>

      {error && view !== 'home' && <div className="wrap" style={{ paddingBottom: 0 }}><div className="err">{error}</div></div>}
      {view === 'home' && (
        <Home apps={apps} busy={busy} error={error} onFile={handleFile}
          onOpen={openApp} onReload={loadApps} setError={setError} />
      )}
      {view === 'review' && draft && (
        <Review draft={draft} setError={setError}
          onCancel={() => { setDraft(null); setView('home'); }}
          onCreated={async (a) => { await loadApps(); setCurrentApp(a); setDraft(null); setView('app'); }} />
      )}
      {view === 'app' && currentApp && (
        <AppView app={currentApp} setApp={setCurrentApp} setError={setError} standalone={instanceConfig.standalone}
          onBack={async () => { await loadApps(); setCurrentApp(null); setView('home'); }} />
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
function AuthScreen({ onAuth, standalone, appName }: { onAuth: (u: { id: number; name: string; email: string }, t: string) => void; standalone: boolean; appName: string }) {
  const [mode, setMode] = useState<'login' | 'register'>(standalone ? 'login' : 'register');
  const [name, setName] = useState('');
  const [email, setEmail] = useState(standalone ? '' : 'demo@exceltosystem.app');
  const [password, setPassword] = useState(standalone ? '' : 'demo1234');
  const [err, setErr] = useState('');
  const [busy, setBusy] = useState(false);

  const submit = async () => {
    setErr(''); setBusy(true);
    try {
      const path = mode === 'login' ? '/api/auth/login' : '/api/auth/register';
      const res = await fetch(path, {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name: mode === 'register' ? name : undefined, email, password }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.detail || 'Auth failed');
      onAuth(data.user, data.token);
    } catch (e) { setErr(String((e as Error).message)); }
    setBusy(false);
  };

  return (
    <div className="auth-shell">
      <div className="card auth-card">
        <div className="rowflex mb"><div className="logo">X→S</div>
          <div><div className="brand">{standalone ? (appName || 'Standalone system') : 'Sheet To WebApp'}</div>
          <div className="meta">{standalone ? 'Sign in to your system.' : 'Upload an Excel file, get a working system.'}</div></div>
        </div>
        {!standalone && (
        <div className="tabs">
          <button className={`tab ${mode === 'register' ? 'active' : ''}`} onClick={() => setMode('register')}>Create account</button>
          <button className={`tab ${mode === 'login' ? 'active' : ''}`} onClick={() => setMode('login')}>Sign in</button>
        </div>
        )}
        {err && <div className="err mb">{err}</div>}
        {mode === 'register' && (
          <div className="field"><label>Your name</label><input className="input" value={name} onChange={(e) => setName(e.target.value)} placeholder="Alex Example" /></div>
        )}
        <div className="field"><label>Email</label><input className="input" type="email" value={email} onChange={(e) => setEmail(e.target.value)} /></div>
        <div className="field"><label>Password</label><input className="input" type="password" value={password} onChange={(e) => setPassword(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && submit()} /></div>
        <button className="btn primary" style={{ width: '100%' }} disabled={busy} onClick={submit}>
          {busy ? 'Please wait…' : mode === 'register' ? 'Create free account' : 'Sign in'}
        </button>
        {!standalone && (
          <button className="btn" style={{ width: '100%', marginTop: 10 }} onClick={() => { window.location.hash = '/browser-converter'; }}>
            🧪 Try the browser-only converter — no sign-up, files stay on your device
          </button>
        )}
        <p className="meta mt">{standalone
          ? 'Use the admin account from this system\'s .env file (see README-STANDALONE.md). New accounts are created by an admin under Team & roles.'
          : 'Demo credentials are pre-filled — just click the button. Sheets become tables, dropdowns become fields, formulas keep calculating, lookups become relationships.'}</p>
        <ul className="auth-points">
          {standalone ? (<>
            <li>Your own private instance — own database &amp; accounts</li>
            <li>Excel re-import sync stays available</li>
          </>) : (<>
            <li>Sheets become tables; formulas keep calculating</li>
            <li>Dropdowns, lookups &amp; dashboards generated for you</li>
            <li>Export any system as an independent standalone app</li>
          </>)}
        </ul>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
function Home({ apps, busy, error, onFile, onOpen, onReload, setError }: {
  apps: AppDef[]; busy: boolean; error: string; onFile: (f: File) => void;
  onOpen: (id: number) => void; onReload: () => void; setError: (s: string) => void;
}) {
  const [drag, setDrag] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);

  const drop = (e: React.DragEvent) => {
    e.preventDefault(); setDrag(false);
    const f = e.dataTransfer.files?.[0]; if (f) onFile(f);
  };

  const del = async (id: number, name: string) => {
    if (!confirm(`Delete the system "${name}"? This cannot be undone.`)) return;
    try { await api(`/api/apps/${id}`, { method: 'DELETE' }); onReload(); }
    catch (e) { setError(String((e as Error).message)); }
  };

  return (
    <main className="wrap">
      <div className="hero">
        <h1>Turn an Excel file into a working system</h1>
        <p>Drop in any <b>.xlsx</b>, <b>.xlsm</b> or <b>.csv</b> — we detect your tables, fields, dropdowns, formulas and links between sheets. You review the result, then get a live app with login, search, dashboards and export.</p>
        <div className="feature-pills">
          <span>Sheets → tables</span><span>Formulas keep working</span><span>Roles &amp; permissions</span><span>Excel re-import sync</span><span>Standalone export</span>
        </div>
      </div>
      {error && <div className="err mb">{error}</div>}

      <div className="steps">
        <div className="step"><div className="stepnum">1</div><div><b>Upload</b><span>Any workbook — clean or messy. Try the samples in the <span className="mono">samples/</span> folder.</span></div></div>
        <div className="step"><div className="stepnum">2</div><div><b>Review</b><span>Confirm tables, types, dropdowns and links we detected before anything goes live.</span></div></div>
        <div className="step"><div className="stepnum">3</div><div><b>Run it</b><span>Search, edit, dashboard, export — and cut the system loose as its own independent app anytime.</span></div></div>
      </div>

      <div className={`dropzone ${drag ? 'drag' : ''}`}
        onDragOver={(e) => { e.preventDefault(); setDrag(true); }} onDragLeave={() => setDrag(false)} onDrop={drop}>
        <div className="dz-icon">XLSX</div>
        <h2>{busy ? 'Reading your workbook…' : 'Drop your Excel file here'}</h2>
        <p>Each sheet becomes a table. Formula cells become calculated fields. Dropdowns become select lists. <span className="mono">VLOOKUP</span>s become relationships.</p>
        <input ref={inputRef} type="file" accept=".xlsx,.xlsm,.xls,.xlsb,.ods,.csv" hidden
          onChange={(e) => { const f = e.target.files?.[0]; if (f) onFile(f); e.target.value = ''; }} />
        <button className="btn primary" disabled={busy} onClick={() => inputRef.current?.click()}>
          {busy ? 'Parsing…' : 'Choose a file'}
        </button>
        <div className="mt">
          <button className="btn small" onClick={() => { window.location.hash = '/browser-converter'; }}>
            ⚡ Or convert 100% in your browser (WASM, no upload)
          </button>
        </div>
      </div>

      <h2 className="section-title">My systems ({apps.length})</h2>
      <p className="sub" style={{ marginBottom: 0 }}>Everything you have converted from Excel, in one place.</p>
      {apps.length === 0 ? (
        <div className="card empty mt">No systems yet — upload your first Excel file above.</div>
      ) : (
        <div className="grid-apps">
          {apps.map((a) => (
            <div className="card appcard" key={a.id}>
              <div className="rowflex">
                <span className="pill">{a.tables.length} tables</span>
                <span className="pill">{a.tables.reduce((n, t) => n + (t.row_count ?? 0), 0).toLocaleString()} rows</span>
                {a.macro_detected && <span className="pill warn">⚠ macros detected</span>}
                <span className="pill ok">{a.role}</span>
              </div>
              <h3>{a.name}</h3>
              <div className="meta">{a.source_filename} · {new Date(a.created_at).toLocaleDateString()}</div>
              <div className="tables-line" title={a.tables.map((t) => t.table_name).join(' · ')}>{a.tables.map((t) => t.table_name).join(' · ')}</div>
              <div className="spacer" />
              <div className="rowflex mt">
                <button className="btn primary small" onClick={() => onOpen(a.id)}>Open system →</button>
                {a.role === 'owner' && <button className="btn small danger-ghost" onClick={() => del(a.id, a.name)}>Delete</button>}
              </div>
            </div>
          ))}
        </div>
      )}
    </main>
  );
}

/* ------------------------------------------------------------------ */
function Review({ draft, onCancel, onCreated, setError }: {
  draft: Draft; onCancel: () => void; onCreated: (a: AppDef) => void; setError: (s: string) => void;
}) {
  const [appName, setAppName] = useState(draft.filename.replace(/\.(xlsx|xlsm|csv)$/i, ''));
  const [sheets, setSheets] = useState<TableDef[]>(() =>
    draft.sheets.map((s) => ({ ...s, columns: s.columns.map((c) => ({ ...c })), suggested_include: s.suggested_include !== false })));
  const [tab, setTab] = useState(0);
  const [rels, setRels] = useState<(Rel & { include: boolean })[]>(draft.relationships.map((r) => ({ ...r, include: true })));
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState('');
  const [overrides, setOverrides] = useState<Record<string, string>>({});
  const [acceptedSplits, setAcceptedSplits] = useState<Record<string, boolean>>({});
  const [staticCols, setStaticCols] = useState<Record<string, boolean>>({});

  const sheet = sheets[tab];
  const dupSheetNames = new Set(
    sheets.filter((s, i, a) => a.findIndex((x) => x.sheet_name === s.sheet_name) !== i).map((s) => s.sheet_name),
  );

  const updateCol = (idx: number, patch: Partial<Column>) => {
    setSheets((prev) => prev.map((s, si) => si !== tab ? s : {
      ...s, columns: s.columns.map((c, ci) => ci === idx ? { ...c, ...patch } : c),
    }));
  };
  const setPk = (idx: number) => {
    setSheets((prev) => prev.map((s, si) => si !== tab ? s : {
      ...s, columns: s.columns.map((c, ci) => ({ ...c, is_pk: ci === idx })),
    }));
  };
  const setType = (idx: number, type: string) => {
    updateCol(idx, { type, dropdown_values: type === 'enum' ? (sheet.columns[idx].dropdown_values?.length ? sheet.columns[idx].dropdown_values : []) : sheet.columns[idx].dropdown_values });
  };
  const applyTypeEverywhere = (idx: number) => {
    const src = sheets[tab].columns[idx];
    if (!src) return;
    setSheets((prev) => prev.map((s, si) => si === tab ? s : {
      ...s,
      columns: s.columns.map((c) => c.name === src.name
        ? { ...c, type: src.type, dropdown_values: src.dropdown_values }
        : c),
    }));
  };

  const create = async () => {
    setBusy(true); setErr('');
    try {
      const payload = {
        draft_id: draft.draft_id, app_name: appName,
        sheets: sheets.map((s) => ({ ...s, preview_rows: undefined, classification_override: overrides[s.table_name] || undefined })),
        relationships: rels.filter((r) => r.include),
        split_proposals: (draft.split_proposals || []).filter((p) => acceptedSplits[p.source_table]),
        static_columns: Object.fromEntries(
          sheets.map((s) => [s.table_name, s.columns.filter((c) => staticCols[`${s.table_name}:${c.name}`]).map((c) => c.name)])
            .filter(([, cols]) => cols.length > 0)),
      };
      const a = await api('/api/apps/from-draft', { method: 'POST', body: JSON.stringify(payload) });
      onCreated(a as never);
    } catch (e) { setErr(String((e as Error).message)); }
    setBusy(false);
  };

  return (
    <main className="wrap">
      <h1 className="page">Review your system before it goes live</h1>
      <p className="sub">We found <b>{draft.sheets.reduce((n, s) => n + (s.suggested_include !== false ? 1 : 0), 0)}</b> table(s) in <span className="mono">{draft.filename}</span>. Fix anything we guessed wrong — types, dropdown values, the key column, links between sheets — then create the system.</p>
      {err && <div className="err mb">{err}</div>}
      {draft.macro_detected && (
        <div className="warnbox mb">⚠ This workbook contains macros (VBA: <span className="mono">{draft.macros.join(', ')}</span>). Macros aren't executed — replace them with calculated fields and form rules. Everything else converts normally.</div>
      )}
      {draft.warnings && draft.warnings.length > 0 && (
        <div className="card mb">
          <h3 style={{ marginTop: 0 }}>Parse notes ({draft.warnings.length})</h3>
          <p className="meta mb">Everything the converter flagged while reading this file — excluded sheets, low-confidence columns, and formulas it could only partially recalculate.</p>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 7, maxHeight: 270, overflow: 'auto' }}>
            {draft.warnings.slice(0, 30).map((w, i) => (
              <div key={i} className="rowflex">
                <span className={`pill ${w.severity === 'warning' ? 'warn' : 'ok'}`}>{w.code}</span>
                <span className="meta" style={{ flex: 1 }}>{w.message}</span>
              </div>
            ))}
            {draft.warnings.length > 30 && <div className="meta">…and {draft.warnings.length - 30} more</div>}
          </div>
        </div>
      )}

      <div className="card mb">
        <div className="field" style={{ maxWidth: 420 }}>
          <label>System name</label>
          <input className="input" value={appName} onChange={(e) => setAppName(e.target.value)} />
        </div>
        <div className="tabs">
          {sheets.map((s, i) => (
            <button key={s.table_name} className={`tab ${i === tab ? 'active' : ''}`} onClick={() => setTab(i)}>
              {s.sheet_name}{dupSheetNames.has(s.sheet_name) && s.range ? <span className="meta"> · {s.range}</span> : null} <span className="meta">({s.row_count ?? s.preview_rows?.length ?? 0} rows{s.chart_count ? `, ${s.chart_count} chart(s)` : ''})</span>{s.is_lookup_source ? ' · lookup list' : ''}
              {s.classification && s.classification !== 'data' && <span className="pill">{s.classification}</span>}
              {!s.suggested_include && <span className="pill excluded">excluded</span>}
            </button>
          ))}
        </div>

        {sheet && (
          <>
            <label className="rowflex mb" style={{ fontSize: 14 }}>
              <input type="checkbox" checked={!!sheet.suggested_include}
                onChange={(e) => setSheets((p) => p.map((s, si) => si === tab ? { ...s, suggested_include: e.target.checked } : s))} />
              Include this sheet as a table
              {sheet.is_lookup_source && <span className="meta">— looks like a dropdown source list; leave off unless you want it as data</span>}
            </label>
            <div className="field" style={{ maxWidth: 300 }}>
              <label>Sheet type override</label>
              <select className="input" value={overrides[sheet.table_name] || ''}
                onChange={(e) => setOverrides((p) => ({ ...p, [sheet.table_name]: e.target.value }))}>
                <option value="">Auto ({sheet.classification || 'data'})</option>
                <option value="data">Data table</option>
                <option value="report">Report / pivot output</option>
                <option value="dashboard">Dashboard</option>
                <option value="lookup">Lookup list</option>
                <option value="notes">Notes</option>
                <option value="form">Form</option>
                <option value="ignore">Ignore sheet</option>
              </select>
            </div>

            <div className="tablewrap review-table">
              <table className="data">
                <thead><tr><th>Key</th><th>Column</th><th>Label</th><th>Type</th><th>Dropdown values</th><th>Formula</th></tr></thead>
                <tbody>
                  {sheet.columns.map((c, ci) => (
                    <tr key={c.name + ci}>
                      <td><input type="radio" name={`pk-${tab}`} checked={!!c.is_pk} onChange={() => setPk(ci)} title="Primary key" /></td>
                      <td className="mono">{c.name}{c.hidden ? <span className="meta"> · hidden</span> : null}</td>
                      <td><input className="input" style={{ minWidth: 130 }} value={c.label} onChange={(e) => updateCol(ci, { label: e.target.value })} /></td>
                      <td>
                        <select className="input" value={c.type} onChange={(e) => setType(ci, e.target.value)}>
                          {TYPES.map((t) => <option key={t} value={t}>{t}</option>)}
                        </select>
                        {typeof c.confidence === 'number' && (
                          <div className="meta" title={c.warning || undefined}>{Math.round(c.confidence * 100)}% match{c.warning ? ' · mixed data?' : ''}</div>
                        )}
                        {sheets.length > 1 && (
                          <button className="btn small danger-ghost" title="Apply this type to columns with the same name in other sheets" onClick={() => applyTypeEverywhere(ci)}>⧉ all sheets</button>
                        )}
                      </td>
                      <td>
                        {c.type === 'enum'
                          ? <input className="input" style={{ minWidth: 180 }} value={(c.dropdown_values || []).join(', ')}
                              placeholder="A, B, C" onChange={(e) => updateCol(ci, { dropdown_values: e.target.value.split(',').map((x) => x.trim()).filter(Boolean) })} />
                          : <span className="meta">—</span>}
                      </td>
                      <td>{c.is_calculated ? <><code className="formula">{c.formula}</code>{(formulaStatusText(c.formula_status) || c.cached_mismatches) && <div className="meta">{[formulaStatusText(c.formula_status), c.cached_mismatches ? `${c.cached_mismatches} differ from Excel` : ''].filter(Boolean).join(' · ')}</div>}{(c.cached_mismatches ?? 0) > 0 && (
                        <label className="meta" style={{ display: 'block', marginTop: 4 }}>Values:{' '}
                          <select className="input" style={{ width: 'auto', display: 'inline-block', padding: '2px 6px' }}
                            value={staticCols[`${sheet.table_name}:${c.name}`] ? 'static' : 'formula'}
                            onChange={(e) => setStaticCols((p) => ({ ...p, [`${sheet.table_name}:${c.name}`]: e.target.value === 'static' }))}>
                            <option value="formula">Keep formula</option>
                            <option value="static">Use Excel values (static)</option>
                          </select>
                        </label>)}</> : <span className="meta">—</span>}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            {sheet.preview_rows && sheet.preview_rows.length > 0 && (
              <>
                <h4 style={{ margin: '18px 0 8px' }}>Data preview (first {Math.min(10, sheet.preview_rows.length)} rows)</h4>
                {(sheet.mismatch_cells?.length ?? 0) > 0 && <p className="meta">Highlighted cells differ from Excel's cached values — hover for both values, or switch that column to “Use Excel values” above.</p>}
                <div className="preview-scroll">
                  <table className="data">
                    <thead><tr>{sheet.columns.map((c) => <th key={c.name}>{c.label}</th>)}</tr></thead>
                    <tbody>
                      {sheet.preview_rows.slice(0, 10).map((r, ri) => (
                        <tr key={ri}>{sheet.columns.map((c) => {
                          const mm = sheet.mismatch_cells?.find((m) => m.row_index === ri && m.column === c.name);
                          return <td key={c.name} style={mm ? { background: '#fef3c7' } : undefined}
                            title={mm ? `Formula gives ${fmt(mm.evaluated)} — Excel had ${fmt(mm.cached)}` : undefined}>{fmt(r[c.name])}</td>;
                        })}</tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </>
            )}
          </>
        )}
      </div>

      {rels.length > 0 && (
        <div className="card mb">
          <h3 style={{ marginTop: 0 }}>Links between tables</h3>
          {rels.map((r, i) => (
            <label key={i} className="rowflex mb" style={{ fontSize: 14 }}>
              <input type="checkbox" checked={r.include} onChange={(e) => setRels((p) => p.map((x, xi) => xi === i ? { ...x, include: e.target.checked } : x))} />
              <span className="mono">{r.from_table}.{r.from_column}</span> → <span className="mono">{r.to_table}.{r.to_column}</span>
              <span className="meta">{r.reason}{r.score ? ` · ${Math.round(r.score * 100)}% match` : ''}</span>
            </label>
          ))}
          <p className="meta">Linked fields get dropdown pickers in forms instead of free-text boxes.</p>
        </div>
      )}

      {draft.split_proposals && draft.split_proposals.length > 0 && (
        <div className="card mb">
          <h3 style={{ marginTop: 0 }}>Suggested table splits</h3>
          <p className="meta mb">These columns repeat per row but are really a separate entity — tick to split them into their own table (deduplicated) with a link from the main table.</p>
          {draft.split_proposals.map((p) => (
            <label key={p.source_table} className="rowflex mb" style={{ fontSize: 14 }}>
              <input type="checkbox" checked={!!acceptedSplits[p.source_table]}
                onChange={(e) => setAcceptedSplits((prev) => ({ ...prev, [p.source_table]: e.target.checked }))} />
              <span>Split <span className="mono">{[p.key_column, ...p.descriptor_columns].join(', ')}</span> out of <span className="mono">{p.source_table}</span> into <span className="mono">{p.entity_table}</span> (~{p.estimated_rows} unique rows)</span>
            </label>
          ))}
        </div>
      )}

      <div className="sticky-actions">
        <button className="btn primary" disabled={busy} onClick={create}>{busy ? 'Creating…' : '✨ Create my system'}</button>
        <button className="btn" onClick={onCancel}>Cancel</button>
        <span className="meta">You can re-import a newer Excel file later to sync rows.</span>
      </div>
    </main>
  );
}

/* ------------------------------------------------------------------ */
function AppView({ app, setApp, onBack, setError, standalone }: {
  app: AppDef; setApp: (a: AppDef) => void; onBack: () => void; setError: (s: string) => void; standalone: boolean;
}) {
  const [tableName, setTableName] = useState(app.tables[0]?.table_name || '');
  const [records, setRecords] = useState<{ id: number; data: Record<string, unknown> }[]>([]);
  const [total, setTotal] = useState(0);
  const [page, setPage] = useState(1);
  const [search, setSearch] = useState('');
  const [dash, setDash] = useState<{ tables: Record<string, unknown>[] } | null>(null);
  const [editing, setEditing] = useState<{ id: number | null; data: Record<string, unknown> } | null>(null);
  const [notice, setNotice] = useState('');
  const [loadingRecords, setLoadingRecords] = useState(false);
  const [showMembers, setShowMembers] = useState(false);
  const [sort, setSort] = useState<{ col: string; dir: 'asc' | 'desc' } | null>(null);
  const reimportRef = useRef<HTMLInputElement>(null);

  const table: TableDef | undefined = app.tables.find((t) => t.table_name === tableName) || app.tables[0];
  const dupSheetNames = new Set(
    app.tables.filter((t, i, a) => a.findIndex((x) => x.sheet_name === t.sheet_name) !== i).map((t) => t.sheet_name),
  );
  const canEdit = app.role !== 'viewer';

  const loadRecords = useCallback(async () => {
    if (!table) return;
    setLoadingRecords(true);
    try {
      const q = new URLSearchParams({ page: String(page), page_size: '25' });
      if (search) q.set('search', search);
      if (sort) { q.set('sort', sort.col); q.set('order', sort.dir); }
      const data = await api(`/api/apps/${app.id}/tables/${table.table_name}/records?${q}`);
      setRecords(data.records); setTotal(data.total);
    } catch (e) { setError(String((e as Error).message)); }
    finally { setLoadingRecords(false); }
  }, [app.id, table, page, search, sort, setError]);

  const loadDash = useCallback(async () => {
    try { setDash(await api(`/api/apps/${app.id}/dashboard`) as never); } catch { /* non-fatal */ }
  }, [app.id]);

  const refresh = useCallback(async () => {
    const a = await api(`/api/apps/${app.id}`);
    setApp(a as never);
    await loadDash();
  }, [app.id, setApp, loadDash]);

  useEffect(() => { loadRecords(); }, [loadRecords]);
  useEffect(() => { loadDash(); }, [loadDash]);
  useEffect(() => {
    if (!notice) return;
    const t = setTimeout(() => setNotice(''), 6500);
    return () => clearTimeout(t);
  }, [notice]);
  useEffect(() => { setPage(1); }, [tableName, search, sort]);

  if (!table) return <main className="wrap"><div className="card empty">This system has no tables.</div></main>;

  const dashTable = dash?.tables.find((t) => (t as { table_name: string }).table_name === table.table_name) as
    { row_count: number; numeric_summaries: { label: string; sum: number; avg: number }[]; group_counts: { label: string; agg?: string; agg_label?: string | null; values: Record<string, number> }[] } | undefined;
  const group = dashTable?.group_counts?.[0];
  const groupMax = group ? Math.max(...Object.values(group.values), 1) : 1;

  const delRecord = async (id: number) => {
    if (!confirm('Delete this record?')) return;
    try { await api(`/api/apps/${app.id}/tables/${table.table_name}/records/${id}`, { method: 'DELETE' }); setNotice('Record deleted.'); await Promise.all([loadRecords(), loadDash()]); }
    catch (e) { setError(String((e as Error).message)); }
  };

  const download = async (format: string) => {
    try {
      const blob = await apiBlob(`/api/apps/${app.id}/tables/${table.table_name}/export?format=${format}`);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url; a.download = `${table.table_name}.${format}`; a.click();
      URL.revokeObjectURL(url);
    } catch (e) { setError(String((e as Error).message)); }
  };

  const exportStandalone = async () => {
    if (!confirm('Download this system as an independent standalone ZIP?\n\nThe ZIP contains the full application code, ALL of this system\'s data, and a generated admin login (in README-STANDALONE.md). Anyone holding the ZIP can sign in — treat it like a password document.')) return;
    setNotice('Building standalone ZIP…');
    try {
      const res = await fetch(`/api/apps/${app.id}/export-standalone`, {
        method: 'POST', headers: { Authorization: `Bearer ${getToken()}` },
      });
      if (!res.ok) {
        const data = await res.json().catch(() => ({}));
        throw new Error(data.detail || 'Export failed');
      }
      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${app.name.toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '') || 'system'}-standalone.zip`;
      a.click();
      URL.revokeObjectURL(url);
      setNotice('Standalone ZIP downloaded. Unzip it anywhere and run: docker compose up --build');
    } catch (e) { setError(String((e as Error).message)); setNotice(''); }
  };

  const reimport = async (file: File) => {
    setNotice('Syncing…');
    try {
      const fd = new FormData(); fd.append('file', file);
      const res = await fetch(`/api/apps/${app.id}/reimport`, { method: 'POST', headers: { Authorization: `Bearer ${getToken()}` }, body: fd });
      const data = await res.json();
      if (!res.ok) throw new Error(data.detail || 'Re-import failed');
      setNotice(`Sync complete: ${data.inserted} new row(s) added, ${data.updated} updated.`);
      await refresh();
    } catch (e) { setError(String((e as Error).message)); setNotice(''); }
  };

  const saveRecord = async () => {
    if (!editing) return;
    const payload: Record<string, unknown> = {};
    for (const c of table.columns) {
      if (c.is_calculated) continue;
      const v = editing.data[c.name];
      payload[c.name] = v === '' ? null : v;
    }
    if (editing.id === null) {
      await api(`/api/apps/${app.id}/tables/${table.table_name}/records`, { method: 'POST', body: JSON.stringify({ data: payload }) });
    } else {
      await api(`/api/apps/${app.id}/tables/${table.table_name}/records/${editing.id}`, { method: 'PATCH', body: JSON.stringify({ data: payload }) });
    }
    setEditing(null); setNotice('Saved.');
    await Promise.all([loadRecords(), loadDash()]);
  };

  const toggleSort = (col: string) => {
    setSort((s) => s?.col === col ? { col, dir: s.dir === 'asc' ? 'desc' : 'asc' } : { col, dir: 'asc' });
  };

  return (
    <main className="wrap">
      <div className="rowflex" style={{ marginBottom: 4 }}>
        {!standalone && <button className="btn small" onClick={onBack}>← All systems</button>}
        <h1 className="page" style={{ margin: 0 }}>{app.name}</h1>
        <span className="pill">{app.role}</span>
        {app.macro_detected && <span className="pill warn">⚠ macros in source file (not executed)</span>}
        <div className="spacer" style={{ flex: 1 }} />
        <button className="btn small" onClick={() => setShowMembers(true)}>Team & roles</button>
        {app.role === 'owner' && !standalone && (
          <button className="btn small" onClick={exportStandalone}>⬇ Export independent system (.zip)</button>
        )}
        {canEdit && (
          <>
            <input ref={reimportRef} type="file" accept=".xlsx,.xlsm,.xls,.xlsb,.ods,.csv" hidden
              onChange={(e) => { const f = e.target.files?.[0]; if (f) reimport(f); e.target.value = ''; }} />
            <button className="btn small" onClick={() => reimportRef.current?.click()}>⇪ Re-import Excel to sync</button>
          </>
        )}
      </div>
      <p className="meta mb">{app.tables.length} tables · {app.tables.reduce((n, t) => n + (t.row_count ?? 0), 0).toLocaleString()} records · from <span className="mono">{app.source_filename}</span></p>
      {notice && (
        <div className="toast" role="status">
          <span style={{ flex: 1 }}>{notice}</span>
          <button className="toast-x" aria-label="Dismiss" onClick={() => setNotice('')}>×</button>
        </div>
      )}

      <div className="layout">
        <aside className="sidebar">
          <h4>Tables</h4>
          {app.tables.map((t) => (
            <button key={t.table_name} className={`sidebtn ${t.table_name === table.table_name ? 'active' : ''}`}
              onClick={() => setTableName(t.table_name)}>
              <span>{t.sheet_name}{dupSheetNames.has(t.sheet_name) && t.range ? <span className="meta" style={{ color: '#8494b8' }}> · {t.range}</span> : null}</span><span className="count">{t.row_count ?? ''}</span>
            </button>
          ))}
          {table.relationships && table.relationships.length > 0 && (
            <>
              <h4 style={{ marginTop: 16 }}>Links</h4>
              {table.relationships.map((r, i) => (
                <div key={i} className="link-line">
                  <span className="mono">{r.from_column} → {r.to_table}</span>
                </div>
              ))}
            </>
          )}
        </aside>

        <section>
          <div className="stats">
            <div className="stat"><div className="k">Records</div><div className="v">{dashTable?.row_count ?? total}</div></div>
            {(dashTable?.numeric_summaries || []).slice(0, 3).map((n) => (
              <div className="stat" key={n.label}><div className="k">Σ {n.label}</div><div className="v">{fmt(Math.round(n.sum * 100) / 100)}</div><div className="meta">avg {fmt(Math.round(n.avg * 100) / 100)}</div></div>
            ))}
          </div>

          {group && Object.keys(group.values).length > 1 && (
            <div className="card mb">
              <h4 style={{ margin: '0 0 10px' }}>{group.agg === 'sum' ? `Σ ${group.agg_label || 'Sum'} by ${group.label}` : `Records by ${group.label}`}</h4>
              <div className="bars">
                {Object.entries(group.values).sort((a, b) => b[1] - a[1]).slice(0, 8).map(([k, v]) => (
                  <div className="bar-row" key={k}>
                    <span>{k}</span>
                    <div className="bar-track"><div className="bar-fill" style={{ width: `${Math.max(4, (v / groupMax) * 100)}%` }} /></div>
                    <span className="meta">{fmt(v)}</span>
                  </div>
                ))}
              </div>
            </div>
          )}

          <div className="card">
            <div className="rowflex mb">
              <h3 style={{ margin: 0, fontSize: 16 }}>{table.sheet_name}</h3>
              <span className="pill">{total.toLocaleString()} records</span>
              <span className="meta">{table.columns.length} fields</span>
            </div>
            <div className="rowflex mb">
              <div className="search-wrap">
                <span className="search-icon" aria-hidden="true">⌕</span>
                <input className="input" placeholder="Search this table…" aria-label="Search records" value={search} onChange={(e) => setSearch(e.target.value)} />
              </div>
              {canEdit && <button className="btn primary small" onClick={() => setEditing({ id: null, data: {} })}>+ Add record</button>}
              <div style={{ flex: 1 }} />
              <button className="btn small" onClick={() => download('csv')}>Export CSV</button>
              <button className="btn small" onClick={() => download('xlsx')}>Export Excel</button>
            </div>

            <div className="table-scroll">
              <table className="data">
                <thead>
                  <tr>
                    {table.columns.map((c) => (
                      <th key={c.name} className="sortable" onClick={() => toggleSort(c.name)} title="Sort" aria-sort={sort?.col === c.name ? (sort.dir === 'asc' ? 'ascending' : 'descending') : undefined}>
                        {c.label || c.name}{sort?.col === c.name ? (sort.dir === 'asc' ? ' ▲' : ' ▼') : ''}
                      </th>
                    ))}
                    {canEdit && <th></th>}
                  </tr>
                </thead>
                <tbody>
                  {loadingRecords && [0, 1, 2, 3, 4].map((i) => (
                    <tr key={`sk-${i}`}>{table.columns.map((c) => <td key={c.name}><div className="skeleton" /></td>)}</tr>
                  ))}
                  {!loadingRecords && records.length === 0 && <tr><td colSpan={table.columns.length + 1}><div className="empty">No records{search ? ' match your search' : ' yet'}. {canEdit && !search ? 'Add your first one above.' : ''}</div></td></tr>}
                  {records.map((r) => (
                    <tr key={r.id}>
                      {table.columns.map((c) => <td key={c.name}>{fmt(r.data[c.name])}</td>)}
                      {canEdit && (
                        <td className="rowflex">
                          <button className="btn small" aria-label="Edit record" onClick={() => setEditing({ id: r.id, data: { ...r.data } })}>Edit</button>
                          <button className="btn small danger-ghost" aria-label="Delete record" onClick={() => delRecord(r.id)}>Delete</button>
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="rowflex mt">
              <button className="btn small" disabled={page <= 1} onClick={() => setPage((p) => p - 1)}>← Prev</button>
              <span className="meta">Showing {total === 0 ? 0 : (page - 1) * 25 + 1}–{Math.min(page * 25, total)} of {total.toLocaleString()} · page {page} of {Math.max(1, Math.ceil(total / 25))}</span>
              <button className="btn small" disabled={page * 25 >= total} onClick={() => setPage((p) => p + 1)}>Next →</button>
            </div>
          </div>
        </section>
      </div>

      {editing && (
        <RecordForm app={app} table={table} editing={editing} setEditing={setEditing} onSave={saveRecord} />
      )}
      {showMembers && <Members appId={app.id} standalone={standalone} onClose={() => setShowMembers(false)} setError={setError} />}
    </main>
  );
}

/* ------------------------------------------------------------------ */
function RecordForm({ app, table, editing, setEditing, onSave }: {
  app: AppDef; table: TableDef;
  editing: { id: number | null; data: Record<string, unknown> };
  setEditing: (e: { id: number | null; data: Record<string, unknown> } | null) => void;
  onSave: () => void;
}) {
  const [options, setOptions] = useState<Record<string, { value: string; label: string }[]>>({});
  const [err, setErr] = useState('');

  useEffect(() => {
    (async () => {
      const out: Record<string, { value: string; label: string }[]> = {};
      for (const rel of table.relationships || []) {
        try {
          const data = await api(`/api/apps/${app.id}/tables/${rel.to_table}/records?page=1&page_size=200`);
          const target = app.tables.find((t) => t.table_name === rel.to_table);
          const second = target?.columns.find((c) => !c.is_pk && c.type === 'text')?.name;
          out[rel.from_column] = (data.records as { data: Record<string, unknown> }[]).map((r) => ({
            value: String(r.data[rel.to_column] ?? ''),
            label: second ? `${String(r.data[rel.to_column] ?? '')} — ${String(r.data[second] ?? '')}` : String(r.data[rel.to_column] ?? ''),
          }));
        } catch { /* leave free-text fallback */ }
      }
      setOptions(out);
    })();
  }, [app.id, table]);

  const set = (name: string, v: unknown) => setEditing({ ...editing, data: { ...editing.data, [name]: v } });

  const traceFor = (c: Column): string | null => {
    if (!c.formula) return null;
    const rangeMatch = c.formula.match(/([A-Z]+)(\d+):([A-Z]+)(\d+)/i);
    const cleaned = c.formula.replace(/([A-Z]+)(\d+):([A-Z]+)(\d+)/gi, '');
    const refs = [...cleaned.matchAll(/(?<![A-Za-z0-9_!])([A-Z]+)(\d+)/gi)].map((m) => m[1].toUpperCase());
    const byLetter: Record<string, Column> = {};
    for (const col of table.columns) {
      if (col.letter) byLetter[col.letter.toUpperCase()] = col;
    }
    const parts = [...new Set(refs)]
      .map((l) => byLetter[l])
      .filter(Boolean)
      .map((col) => `${col.label || col.name}: ${fmt(editing.data[col.name])}`);
    if (rangeMatch) parts.push(`range ${rangeMatch[0]} (source rows)`);
    return parts.length ? `Uses: ${parts.join(' · ')}` : null;
  };

  const save = async () => {
    try { await onSave(); }
    catch (e) { setErr(String((e as Error).message)); }
  };

  return (
    <div className="modal-back" onClick={() => setEditing(null)}>
      <div className="modal" onClick={(e) => e.stopPropagation()}>
        <h3>{editing.id === null ? 'New record' : 'Edit record'} — {table.sheet_name}</h3>
        <p className="modal-sub">Fields marked <code className="formula">fx</code> in the table view calculate automatically from your Excel formulas.</p>
        {err && <div className="err mb">{err}</div>}
        <div className="form-grid">
          {table.columns.map((c) => {
            const relOptions = options[c.name];
            const v = editing.data[c.name];
            return (
              <div className="field" key={c.name}>
                <label htmlFor={`f-${c.name}`}>{c.label || c.name}{c.is_pk ? ' (key)' : ''}</label>
                {c.is_calculated ? (
                  <>
                    <input id={`f-${c.name}`} className="input" disabled value={v === undefined || v === null ? 'will calculate on save' : String(v)} />
                    <div className="meta mt"><code className="formula">{c.formula}</code>{formulaStatusText(c.formula_status) && <span> — {formulaStatusText(c.formula_status)}</span>}{(c.cached_mismatches ?? 0) > 0 && <span> · {c.cached_mismatches} differ from Excel</span>}{traceFor(c) && <div style={{ marginTop: 2 }}>{traceFor(c)}</div>}</div>
                  </>
                ) : relOptions ? (
                  <select id={`f-${c.name}`} className="input" value={String(v ?? '')} onChange={(e) => set(c.name, e.target.value)}>
                    <option value="">— pick —</option>
                    {relOptions.map((o) => <option key={o.value} value={o.value}>{o.label}</option>)}
                  </select>
                ) : c.type === 'enum' ? (
                  <select id={`f-${c.name}`} className="input" value={String(v ?? '')} onChange={(e) => set(c.name, e.target.value)}>
                    <option value="">— pick —</option>
                    {(c.dropdown_values || []).map((o) => <option key={o} value={o}>{o}</option>)}
                  </select>
                ) : c.type === 'boolean' ? (
                  <select id={`f-${c.name}`} className="input" value={v === undefined || v === null ? '' : String(v)} onChange={(e) => set(c.name, e.target.value === '' ? null : e.target.value === 'true')}>
                    <option value="">—</option><option value="true">Yes</option><option value="false">No</option>
                  </select>
                ) : (
                  <input id={`f-${c.name}`} className="input"
                    type={c.type === 'date' ? 'date' : c.type === 'integer' || c.type === 'number' ? 'number' : 'text'}
                    step={c.type === 'number' ? 'any' : undefined}
                    value={v === undefined || v === null ? '' : String(v)}
                    onChange={(e) => set(c.name, c.type === 'integer' || c.type === 'number'
                      ? (e.target.value === '' ? null : Number(e.target.value)) : e.target.value)} />
                )}
              </div>
            );
          })}
        </div>
        <div className="modal-foot">
          <button className="btn primary" onClick={save}>Save record</button>
          <button className="btn" onClick={() => setEditing(null)}>Cancel</button>
          <span className="meta">Calculated fields update automatically from your Excel formulas.</span>
        </div>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
function Members({ appId, standalone, onClose, setError }: { appId: number; standalone: boolean; onClose: () => void; setError: (s: string) => void }) {
  const [members, setMembers] = useState<{ id: number; name: string; email: string; role: string }[]>([]);
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [role, setRole] = useState('viewer');
  const [err, setErr] = useState('');

  const load = useCallback(async () => {
    try { setMembers(await api(`/api/apps/${appId}/members`) as never); } catch (e) { setError(String((e as Error).message)); }
  }, [appId, setError]);

  useEffect(() => { load(); }, [load]);

  const add = async () => {
    setErr('');
    try {
      const body: Record<string, unknown> = { email, role };
      if (password) body.password = password;
      const updated = await api(`/api/apps/${appId}/members`, { method: 'POST', body: JSON.stringify(body) });
      setMembers(updated as never); setEmail(''); setPassword('');
    } catch (e) { setErr(String((e as Error).message)); }
  };

  return (
    <div className="modal-back" onClick={onClose}>
      <div className="modal" onClick={(e) => e.stopPropagation()}>
        <h3>Team &amp; roles</h3>
        {err && <div className="err mb">{err}</div>}
        <div className="tablewrap mb">
          <table className="data">
            <thead><tr><th>Name</th><th>Email</th><th>Role</th></tr></thead>
            <tbody>
              {members.map((m) => <tr key={m.id}><td>{m.name}</td><td>{m.email}</td><td><span className="pill">{m.role}</span></td></tr>)}
            </tbody>
          </table>
        </div>
        <p className="meta">Roles: <b>viewer</b> = read-only · <b>editor</b> = add/edit records &amp; re-import · <b>admin</b> = manage team · <b>owner</b> = everything.</p>
        <div className="rowflex mt">
          <input className="input" style={{ maxWidth: 240 }} placeholder="teammate@example.com" value={email} onChange={(e) => setEmail(e.target.value)} />
          <input className="input" style={{ maxWidth: 220 }} type="password" placeholder="Password (new account only)" value={password} onChange={(e) => setPassword(e.target.value)} />
          <select className="input" style={{ maxWidth: 140 }} value={role} onChange={(e) => setRole(e.target.value)}>
            <option value="viewer">viewer</option><option value="editor">editor</option><option value="admin">admin</option>
          </select>
          <button className="btn primary small" disabled={!email} onClick={add}>Add / update</button>
          <button className="btn small" onClick={onClose}>Close</button>
        </div>
        <p className="meta mt">{standalone
          ? 'Registration is disabled on this standalone system. To add a teammate who has no account yet, enter their email AND a password above — that creates their account and adds them. Tell them the password securely.'
          : 'Teammates must register an account first, then you invite them by email — or supply a password here to create their account directly.'}</p>
      </div>
    </div>
  );
}
