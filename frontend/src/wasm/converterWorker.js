// Browser converter worker: runs the exact Python converter core
// (backend/app/excel_engine.py + formula.py, synced into public/wasm-core/
// by tools/sync_wasm_core.py) inside Pyodide (CPython -> WebAssembly).
// No file ever leaves the tab.

const PYODIDE_VERSION = '0.27.7';
const CDN = `https://cdn.jsdelivr.net/pyodide/v${PYODIDE_VERSION}/full/`;

let pyodide = null;
let initPromise = null;

function progress(stage, message) {
  postMessage({ type: 'progress', stage, message });
}

async function init() {
  if (pyodide) return pyodide;
  if (initPromise) return initPromise;
  initPromise = (async () => {
    progress('runtime', 'Loading Python/WASM runtime from CDN (cached after first visit)…');
    const pkg = await import(/* @vite-ignore */ `${CDN}pyodide.mjs`);
    pyodide = await pkg.loadPyodide({ indexURL: CDN });

    progress('openpyxl', 'Installing openpyxl + legacy-format readers (pure-Python wheels)…');
    try {
      await pyodide.loadPackage('micropip');
      const micropip = pyodide.pyimport('micropip');
      for (const pkg of ['openpyxl==3.1.5', 'xlrd', 'odfpy', 'pyxlsb']) {
        try { await micropip.install(pkg); }
        catch (e) { if (pkg.startsWith('openpyxl')) throw e; }
      }
    } catch (e) {
      await pyodide.loadPackage('openpyxl');
    }

    progress('core', 'Loading converter core…');
    const base = import.meta.env.BASE_URL || '/';
    const [formulaSrc, excelEngineSrc] = await Promise.all([
      fetch(`${base}wasm-core/formula.py`).then((r) => { if (!r.ok) throw new Error(`formula.py fetch ${r.status}`); return r.text(); }),
      fetch(`${base}wasm-core/excel_engine.py`).then((r) => { if (!r.ok) throw new Error(`excel_engine.py fetch ${r.status}`); return r.text(); }),
    ]);
    try { pyodide.FS.mkdir('/ets_core'); } catch (e) { /* exists */ }
    pyodide.FS.writeFile('/ets_core/__init__.py', '');
    pyodide.FS.writeFile('/ets_core/formula.py', formulaSrc);
    pyodide.FS.writeFile('/ets_core/excel_engine.py', excelEngineSrc);
    pyodide.runPython(`
import sys
sys.path.insert(0, '/')
import json as _json
import ets_core.excel_engine as _ee

def _convert(data_bytes, filename):
    parsed = _ee.parse_workbook(data_bytes, filename)
    sheets = []
    for s in parsed['sheets']:
        item = {k: v for k, v in s.items() if k != 'rows'}
        item['preview_rows'] = s['rows'][:20]
        item['rows'] = s['rows']  # full rows: needed to create a local system
        sheets.append(item)
    return _json.dumps({
        'filename': parsed['filename'],
        'macro_detected': parsed['macro_detected'],
        'macros': parsed['macros'],
        'sheets': sheets,
        'relationships': parsed['relationships'],
        'split_proposals': parsed.get('split_proposals', []),
        'warnings': parsed.get('warnings', []),
    }, default=str)

def _recalc(app):
    # Re-evaluate calculated columns for every row of a locally stored
    # system (mirrors the server runtime in main.py). Iterative passes so
    # chained calculated columns settle.
    import ets_core.formula as _fx
    tables_ctx = {}
    for t in app['tables']:
        calc_cols = [c for c in t['columns'] if c.get('is_calculated') and c.get('formula') and c.get('letter')]
        base = next((c.get('formula_base_row') or 2 for c in calc_cols), 2)
        rows_ctx = []
        for idx, raw in enumerate(app['rows'].get(t['table_name'], [])):
            rows_ctx.append({
                'by_letter': {c['letter']: raw.get(c['name']) for c in t['columns'] if c.get('letter')},
                'excel_row': base + idx,
                'formulas_by_letter': {c['letter']: c['formula'] for c in calc_cols},
            })
        tables_ctx[t['sheet_name']] = rows_ctx
    for _pass in range(3):
        changed = False
        for t in app['tables']:
            calc_cols = [c for c in t['columns'] if c.get('is_calculated') and c.get('formula') and c.get('letter')]
            if not calc_cols:
                continue
            rows_ctx = tables_ctx[t['sheet_name']]
            for idx, raw in enumerate(app['rows'].get(t['table_name'], [])):
                for c in calc_cols:
                    base_row = int(c.get('formula_base_row') or 2)
                    ctx = {
                        'by_letter': rows_ctx[idx]['by_letter'],
                        'formulas_by_letter': rows_ctx[idx]['formulas_by_letter'],
                        'base_row': base_row,
                        'current_excel_row': base_row + idx,
                        'current_table': t['sheet_name'],
                        'tables': tables_ctx,
                    }
                    v = _fx.first_scalar(_fx.evaluate(c['formula'], ctx))
                    if v is not None and v != raw.get(c['name']):
                        raw[c['name']] = v
                        rows_ctx[idx]['by_letter'][c['letter']] = v
                        changed = True
        if not changed:
            break
    return app
`);
    progress('ready', 'Converter ready — it runs entirely in this tab.');
    return pyodide;
  })();
  return initPromise;
}

init().catch((e) => {
  postMessage({ type: 'fatal', message: String((e && e.message) || e) });
});

self.onmessage = async (event) => {
  const msg = event.data || {};
  if (msg.type === 'recalc') {
    const { id, app } = msg;
    try {
      const py = await init();
      py.FS.writeFile('/tmp/app.json', JSON.stringify(app));
      const json = py.runPython(`
import json as _json2
_json2.dumps(_recalc(_json2.load(open('/tmp/app.json'))))
`);
      postMessage({ type: 'recalc-result', id, app: JSON.parse(json) });
    } catch (e) {
      postMessage({ type: 'recalc-error', id, message: String((e && e.message) || e) });
    }
    return;
  }
  if (msg.type !== 'parse') return;
  const { id, filename, buffer } = msg;
  try {
    const py = await init();
    progress('parsing', `Parsing ${filename}…`);
    py.FS.writeFile('/tmp/upload.bin', new Uint8Array(buffer));
    const t0 = Date.now();
    const json = py.runPython(`_convert(open('/tmp/upload.bin','rb').read(), ${JSON.stringify(filename)})`);
    postMessage({ type: 'result', id, parseMs: Date.now() - t0, result: JSON.parse(json) });
  } catch (e) {
    postMessage({ type: 'error', id, message: String((e && e.message) || e) });
  }
};
