/**
 * Pyodide In-Browser Bridge for GitHub Pages Deployment
 * Runs the exact AutoFill Pro Python engine (openpyxl, python-docx, matching,
 * ExcelWriter, IntegrityVerifier, AuditGenerator) 100% locally in the browser
 * via WebAssembly (Pyodide). Uploaded files never leave the user's device.
 *
 * Activated only when window.__AUTOFILL_PYODIDE__ === true.
 */
(function () {
  if (!window.__AUTOFILL_PYODIDE__) return;

  const PYODIDE_CDN = 'https://cdn.jsdelivr.net/pyodide/v0.27.5/full/';
  const origFetch = window.fetch.bind(window);
  let pyReadyPromise = null;
  let pyodide = null;

  function showStatusBanner(text, done = false) {
    let el = document.getElementById('pyodide-status-banner');
    if (!el) {
      el = document.createElement('div');
      el.id = 'pyodide-status-banner';
      el.style.cssText = [
        'position:fixed', 'bottom:16px', 'left:16px', 'z-index:9999',
        'padding:10px 14px', 'border-radius:10px', 'font-size:12px',
        'font-family:Inter,system-ui,sans-serif', 'font-weight:600',
        'box-shadow:0 8px 24px rgba(15,23,42,0.2)',
        'display:flex', 'align-items:center', 'gap:8px',
        'transition:opacity 0.3s ease'
      ].join(';');
      document.body.appendChild(el);
    }
    if (done) {
      el.style.background = '#065f46';
      el.style.color = '#ecfdf5';
      el.textContent = text;
      setTimeout(() => {
        el.style.opacity = '0';
        setTimeout(() => el.remove(), 350);
      }, 2800);
    } else {
      el.style.background = '#1e293b';
      el.style.color = '#f8fafc';
      el.textContent = text;
    }
  }

  function loadScript(src) {
    return new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = src;
      s.onload = resolve;
      s.onerror = () => reject(new Error(`Failed to load ${src}`));
      document.head.appendChild(s);
    });
  }

  async function initPyodide() {
    if (pyReadyPromise) return pyReadyPromise;
    pyReadyPromise = (async () => {
      try {
        showStatusBanner('Loading in-browser Python engine (first visit takes ~5–15s)...');
        await loadScript(`${PYODIDE_CDN}pyodide.js`);
        pyodide = await window.loadPyodide({ indexURL: PYODIDE_CDN });

        showStatusBanner('Installing Excel & Word libraries in browser...');
        await pyodide.loadPackage(['lxml', 'micropip']);
        await pyodide.runPythonAsync(`
import micropip
await micropip.install(['openpyxl', 'python-docx'])
`);

        showStatusBanner('Loading AutoFill Pro SWL Mapping engine...');
        // Register lightweight pure-Python rapidfuzz shim using stdlib difflib
        await pyodide.runPythonAsync(`
import sys, types, difflib, re, os

rf = types.ModuleType('rapidfuzz')
fuzz_mod = types.ModuleType('rapidfuzz.fuzz')

def _norm(s):
    return str(s or '').lower().strip()

def ratio(a, b):
    return difflib.SequenceMatcher(None, _norm(a), _norm(b)).ratio() * 100.0

def token_sort_ratio(a, b):
    ta = ' '.join(sorted(re.findall(r'[a-z0-9]+', _norm(a))))
    tb = ' '.join(sorted(re.findall(r'[a-z0-9]+', _norm(b))))
    return difflib.SequenceMatcher(None, ta, tb).ratio() * 100.0

def token_set_ratio(a, b):
    sa = set(re.findall(r'[a-z0-9]+', _norm(a)))
    sb = set(re.findall(r'[a-z0-9]+', _norm(b)))
    if not sa or not sb:
        return ratio(a, b)
    inter = sorted(sa & sb)
    diff_a = sorted(sa - sb)
    diff_b = sorted(sb - sa)
    t0 = ' '.join(inter)
    t1 = ' '.join(inter + diff_a)
    t2 = ' '.join(inter + diff_b)
    return max(ratio(t0, t1), ratio(t0, t2), ratio(t1, t2))

fuzz_mod.ratio = ratio
fuzz_mod.token_sort_ratio = token_sort_ratio
fuzz_mod.token_set_ratio = token_set_ratio
rf.fuzz = fuzz_mod
sys.modules['rapidfuzz'] = rf
sys.modules['rapidfuzz.fuzz'] = fuzz_mod

os.makedirs('/tmp/autofill_app/app/core', exist_ok=True)
os.makedirs('/tmp/autofill_storage', exist_ok=True)
`);

        // Fetch Python source files listed in ./py/manifest.json into Pyodide VFS
        const manifestRes = await origFetch('./py/manifest.json');
        if (!manifestRes.ok) {
          throw new Error('Could not load ./py/manifest.json');
        }
        const pyFiles = await manifestRes.json();
        for (const relPath of pyFiles) {
          const fileRes = await origFetch(`./py/${relPath}`);
          if (!fileRes.ok) {
            throw new Error(`Failed to fetch ./py/${relPath}`);
          }
          const code = await fileRes.text();
          const fullPath = `/tmp/autofill_app/${relPath}`;
          const dir = fullPath.substring(0, fullPath.lastIndexOf('/'));
          pyodide.FS.mkdirTree(dir);
          pyodide.FS.writeFile(fullPath, code, { encoding: 'utf8' });
        }

        // Bootstrap in-browser JobManager and API router
        await pyodide.runPythonAsync(`
import sys, json, os, base64, traceback
from urllib.parse import urlparse, parse_qs, unquote

if '/tmp/autofill_app' not in sys.path:
    sys.path.insert(0, '/tmp/autofill_app')

from app.job_manager import JobManager

_jm = JobManager('/tmp/autofill_storage')

def _resp(obj, status=200):
    return json.dumps({'status': status, 'body': obj}, default=str)

def _err(msg, status=400):
    return _resp({'error': str(msg), 'success': False}, status)

def _dispatch_api(method, raw_url, json_body_str=None, uploads_list=None):
    try:
        parsed = urlparse(raw_url)
        path = parsed.path
        qs = parse_qs(parsed.query)
        method = method.upper()
        body = json.loads(json_body_str) if json_body_str else {}

        if path == '/api/status' and method == 'GET':
            return _resp({
                'service': 'AutoFill Pro (In-Browser SWL Mapping Engine)',
                'status': 'online',
                'runtime': 'pyodide',
                'active_jobs_count': len(_jm.jobs)
            })

        if path == '/api/jobs':
            if method == 'GET':
                return _resp({'jobs': _jm.list_jobs()})
            if method == 'POST':
                s = _jm.create_job()
                return _resp({'job_id': s.job_id, 'status': s.status, 'created_at': s.created_at}, 201)

        parts = [p for p in path.split('/') if p]
        # /api/jobs/{job_id}/...
        if len(parts) >= 3 and parts[0] == 'api' and parts[1] == 'jobs':
            job_id = unquote(parts[2])
            action = parts[3] if len(parts) >= 4 else ''

            if action == 'load-sample' and method == 'POST':
                s = _jm.get_job(job_id) or _jm.create_job()
                ds = qs.get('dataset', ['swl_mapping'])[0]
                res = s.load_samples(dataset=ds)
                return _resp({
                    'success': True,
                    'job_id': s.job_id,
                    'dataset': ds,
                    'scenario_name': s.scenario_name,
                    'excel_filename': res['excel_filename'],
                    'word_filenames': res['word_filenames']
                })

            s = _jm.get_job(job_id)
            if not s:
                return _err('Job not found', 404)

            if action == 'reset' and method == 'POST':
                s.reset()
                return _resp({'success': True, 'job_id': job_id, 'status': s.status, 'manifest': s.get_manifest()})

            if action == 'manifest' and method == 'GET':
                return _resp({'job_id': job_id, 'manifest': s.get_manifest()})

            if action == 'scenario':
                if method == 'GET':
                    return _resp({
                        'success': True, 'job_id': job_id,
                        'scenario_name': s.scenario_name,
                        'sheet_processing_scopes': s.sheet_processing_scopes
                    })
                if method == 'PUT':
                    sc = body.get('scenario_name') or body.get('scenario')
                    s.set_scenario(sc)
                    return _resp({
                        'success': True, 'job_id': job_id,
                        'scenario_name': s.scenario_name,
                        'sheet_processing_scopes': s.sheet_processing_scopes,
                        'total_proposals': len(s.proposals)
                    })

            if action == 'word-files' and len(parts) >= 5 and method == 'DELETE':
                fname = unquote(parts[4])
                s.remove_word_file(fname)
                return _resp({
                    'success': True, 'job_id': job_id,
                    'removed_filename': fname,
                    'remaining_word_files': s.word_filenames
                })

            if action == 'upload-excel' and method == 'POST':
                if not uploads_list:
                    return _err("No Excel file uploaded in form field 'excel_file'")
                fname, raw_b64 = uploads_list[0]
                if not (fname.lower().endswith('.xlsx') or fname.lower().endswith('.xlsm')):
                    return _err('Only .xlsx and .xlsm files are supported')
                s.save_excel_file(fname, base64.b64decode(raw_b64))
                return _resp({'success': True, 'filename': fname, 'job_id': job_id, 'status': s.status})

            if action == 'upload-word' and method == 'POST':
                if not uploads_list:
                    return _err("No Word files uploaded in form field 'word_files'")
                saved = []
                for fname, raw_b64 in uploads_list:
                    if fname.lower().endswith('.docx'):
                        s.save_word_file(fname, base64.b64decode(raw_b64))
                        saved.append(fname)
                return _resp({
                    'success': True, 'saved_count': len(saved),
                    'filenames': saved, 'total_word_files': len(s.word_filenames),
                    'job_id': job_id
                })

            if action == 'analyze' and method == 'POST':
                analysis = s.run_analysis()
                return _resp({'success': True, 'job_id': job_id, 'analysis': analysis})

            if action == 'doc-sheet-matches':
                if method == 'GET':
                    return _resp({
                        'job_id': job_id, 'scenario_name': s.scenario_name,
                        'doc_sheet_confirmed': s.doc_sheet_confirmed,
                        'doc_sheet_matches': s.doc_sheet_proposals,
                        'active_doc_sheet_map': s.confirmed_doc_sheet_map,
                        'sheet_processing_scopes': s.sheet_processing_scopes
                    })
                if method == 'PUT':
                    analysis = s.update_doc_sheet_matches(body.get('updates', []), confirmed=body.get('confirmed'))
                    return _resp({
                        'success': True, 'job_id': job_id,
                        'scenario_name': s.scenario_name,
                        'doc_sheet_confirmed': s.doc_sheet_confirmed,
                        'doc_sheet_matches': s.doc_sheet_proposals,
                        'active_doc_sheet_map': s.confirmed_doc_sheet_map,
                        'sheet_processing_scopes': s.sheet_processing_scopes,
                        'unmatched_documents': analysis.get('unmatched_documents', []),
                        'unmatched_worksheets': analysis.get('unmatched_worksheets', []),
                        'uncertain_matches': analysis.get('uncertain_matches', []),
                        'proposals': s.proposals,
                        'summary': analysis.get('summary', {})
                    })

            if action == 'mappings':
                if method == 'GET':
                    return _resp({'job_id': job_id, 'proposals': s.proposals})
                if method == 'PUT':
                    updated = s.update_mappings(body.get('updates', []))
                    return _resp({
                        'success': True, 'job_id': job_id,
                        'proposals': updated,
                        'approved_count': sum(1 for p in updated if p.get('approved'))
                    })

            if action == 'apply' and method == 'POST':
                result = s.apply_modifications(apply_payload=body if body else None)
                return _resp({'success': True, 'job_id': job_id, 'result': result})

            if action == 'audit-data' and method == 'GET':
                return _resp({
                    'job_id': job_id,
                    'scenario_name': s.scenario_name,
                    'sheet_processing_scopes': s.sheet_processing_scopes,
                    'verification': s.verification_result,
                    'mappings': s.proposals,
                    'conflicts': s.conflicts,
                    'unmatched_fields': s.unmatched_fields,
                    'excel_filename': s.excel_filename,
                    'output_excel_filename': s.output_excel_filename,
                    'word_filenames': s.word_filenames
                })

            if action == 'download-excel' and method == 'GET':
                if not s.output_excel_path or not os.path.exists(s.output_excel_path):
                    return _err('Output Excel workbook not found', 404)
                with open(s.output_excel_path, 'rb') as f:
                    b64 = base64.b64encode(f.read()).decode('ascii')
                return _resp({
                    'filename': s.output_excel_filename,
                    'mime': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                    'b64': b64
                })

            if action == 'download-audit' and method == 'GET':
                fmt = qs.get('format', ['excel'])[0].lower()
                if fmt == 'csv':
                    fp = s.audit_csv_path
                    mime = 'text/csv; charset=utf-8'
                else:
                    fp = s.audit_excel_path
                    mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                if not fp or not os.path.exists(fp):
                    return _err('Audit report not found', 404)
                with open(fp, 'rb') as f:
                    b64 = base64.b64encode(f.read()).decode('ascii')
                return _resp({
                    'filename': os.path.basename(fp),
                    'mime': mime,
                    'b64': b64
                })

        return _err(f'Unknown endpoint: {method} {path}', 404)
    except ValueError as ve:
        return _err(str(ve), 400)
    except Exception as ex:
        traceback.print_exc()
        return _err(str(ex), 500)
`);

        showStatusBanner('Ready — running 100% locally in your browser', true);
      } catch (err) {
        console.error('Pyodide init failed:', err);
        showStatusBanner(`Python engine error: ${err.message}`);
        throw err;
      }
    })();
    return pyReadyPromise;
  }

  function arrayBufferToBase64(buffer) {
    const bytes = new Uint8Array(buffer);
    let binary = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  function base64ToBlob(b64, mime) {
    const binary = atob(b64);
    const len = binary.length;
    const bytes = new Uint8Array(len);
    for (let i = 0; i < len; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    return new Blob([bytes], { type: mime });
  }

  let apiQueue = Promise.resolve();

  function callPythonApi(method, url, init) {
    const run = async () => {
      await initPyodide();
      let jsonBody = null;
      const uploads = [];

      if (init && init.body) {
        if (init.body instanceof FormData) {
          for (const [, val] of init.body.entries()) {
            if (val && typeof val.arrayBuffer === 'function') {
              const buf = await val.arrayBuffer();
              uploads.push([val.name, arrayBufferToBase64(buf)]);
            }
          }
        } else if (typeof init.body === 'string') {
          jsonBody = init.body;
        }
      }

      pyodide.globals.set('_req_method', method);
      pyodide.globals.set('_req_url', url);
      pyodide.globals.set('_req_json', jsonBody);
      pyodide.globals.set('_req_uploads', pyodide.toPy(uploads));

      try {
        const rawOut = await pyodide.runPythonAsync(`_dispatch_api(_req_method, _req_url, _req_json, _req_uploads)`);
        return JSON.parse(rawOut);
      } finally {
        try { pyodide.globals.delete('_req_uploads'); } catch (_) {}
      }
    };

    const next = apiQueue.then(run, run);
    apiQueue = next.catch(() => {});
    return next;
  }

  window.fetch = async function (input, init) {
    const rawUrl = typeof input === 'string'
      ? input
      : (input && (input.url || input.href)) || String(input || '');
    let urlPath = rawUrl;
    if (urlPath.startsWith(window.location.origin)) {
      urlPath = urlPath.slice(window.location.origin.length);
    }
    if (urlPath.startsWith('/api/')) {
      const method = (init && init.method) || (input && typeof input === 'object' && input.method) || 'GET';
      const result = await callPythonApi(method, urlPath, init);
      return new Response(JSON.stringify(result.body), {
        status: result.status,
        headers: { 'Content-Type': 'application/json' }
      });
    }
    return origFetch(input, init);
  };

  window.__autofillDownload = async function (urlPath) {
    const result = await callPythonApi('GET', urlPath, null);
    if (result.status !== 200 || !result.body || !result.body.b64) {
      alert((result.body && result.body.error) || 'Download failed');
      return;
    }
    const blob = base64ToBlob(result.body.b64, result.body.mime);
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = result.body.filename;
    document.body.appendChild(link);
    link.click();
    setTimeout(() => {
      URL.revokeObjectURL(link.href);
      link.remove();
    }, 1000);
  };

  // Start loading Pyodide immediately on page load
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', () => initPyodide().catch(() => {}));
  } else {
    initPyodide().catch(() => {});
  }
})();
