import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="MacMap MFN Extractor",
    page_icon="📊",
    layout="wide"
)

# Minimal outer styling
st.markdown("""
<style>
    .block-container { padding: 0 !important; max-width: 100% !important; }
    #MainMenu, header, footer { visibility: hidden; }
    iframe { border: none !important; }
</style>
""", unsafe_allow_html=True)

# Full tool as a self-contained HTML page served via components.html
# The key: Streamlit serves this on its own domain, but we proxy the
# MacMap API calls via st.query_params so we avoid CORS.
# Actually simpler: serve the HTML directly - user opens it, and since
# it's served from a real https:// domain (Streamlit Cloud), the fetch
# to macmap.org works via CORS (macmap.org allows cross-origin fetches
# from authenticated sessions via credentials:include).

TOOL_HTML = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>MacMap MFN Extractor</title>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
  *,*::before,*::after{box-sizing:border-box;margin:0;padding:0;}
  body{background:#f5f4f0;font-family:system-ui,sans-serif;color:#1a1a18;min-height:100vh;padding:1.5rem 1rem;}
  .wrap{max-width:900px;margin:0 auto;}
  h1{font-size:22px;font-weight:700;margin-bottom:4px;}
  .sub{font-size:13px;color:#6b6b67;margin-bottom:1.5rem;}
  .card{background:#fff;border:1px solid #e2e0d8;border-radius:10px;padding:1.25rem;margin-bottom:1rem;}
  .grid2{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:12px;}
  .grid4{display:grid;grid-template-columns:1fr 1fr 1fr 1fr;gap:8px;margin-bottom:12px;}
  label{font-size:11px;color:#666;display:block;margin-bottom:3px;}
  input[type=text],input[type=number],textarea{width:100%;padding:7px 9px;border:1px solid #ddd;border-radius:5px;font-size:13px;background:#fafafa;color:#111;}
  input:focus,textarea:focus{outline:none;border-color:#2563eb;}
  .drop-zone{border:2px dashed #d1d5db;border-radius:8px;padding:2rem;text-align:center;cursor:pointer;background:#fafafa;transition:background .15s;margin-bottom:10px;}
  .drop-zone:hover,.drop-zone.over{background:#eff6ff;border-color:#2563eb;}
  .drop-zone strong{font-size:14px;}
  .drop-zone small{color:#888;display:block;margin-top:4px;}
  .metric{background:#f9fafb;border:1px solid #e5e7eb;border-radius:8px;padding:10px;text-align:center;}
  .metric.green{background:#f0fdf4;border-color:#bbf7d0;}
  .metric.amber{background:#fffbeb;border-color:#fde68a;}
  .metric.red{background:#fef2f2;border-color:#fecaca;}
  .metric-label{font-size:10px;color:#888;text-transform:uppercase;letter-spacing:.05em;margin-bottom:3px;}
  .metric-val{font-size:22px;font-weight:700;}
  .metric.green .metric-val{color:#15803d;}
  .metric.amber .metric-val{color:#b45309;}
  .metric.red .metric-val{color:#b91c1c;}
  .progress-track{background:#e5e7eb;border-radius:99px;height:8px;overflow:hidden;margin:8px 0 4px;}
  .progress-fill{height:100%;background:#2563eb;border-radius:99px;width:0%;transition:width .3s;}
  .pct{font-size:11px;color:#888;margin-bottom:10px;}
  .log{height:180px;overflow-y:auto;background:#f9fafb;border:1px solid #e5e7eb;border-radius:6px;padding:8px;font-size:11px;font-family:monospace;margin-bottom:12px;}
  .ll{padding:1px 0;border-bottom:1px solid #f0f0f0;}
  .ll-ok{color:#15803d;} .ll-err{color:#b91c1c;} .ll-info{color:#2563eb;} .ll-warn{color:#b45309;}
  .btn-row{display:flex;gap:8px;flex-wrap:wrap;align-items:center;}
  button{padding:8px 18px;font-size:13px;font-weight:500;border-radius:6px;cursor:pointer;border:1px solid #d1d5db;background:#fff;color:#111;transition:all .15s;}
  button:hover{background:#f0f0f0;}
  button:disabled{opacity:.4;cursor:not-allowed;}
  .btn-start{background:#1e40af;color:white;border-color:#1e40af;}
  .btn-start:hover{background:#1d4ed8;}
  .btn-stop{background:#fee2e2;color:#b91c1c;border-color:#fecaca;}
  .btn-export{background:#f0fdf4;color:#15803d;border-color:#bbf7d0;}
  #statusMsg{font-size:12px;color:#888;}
  .badge{display:inline-block;font-size:11px;padding:3px 10px;border-radius:99px;background:#eff6ff;color:#2563eb;border:1px solid #bfdbfe;font-weight:500;}
  .notice{background:#fffbeb;border:1px solid #fde68a;border-radius:8px;padding:10px 14px;font-size:12px;color:#92400e;margin-bottom:1rem;}
  .notice a{color:#92400e;}
  table{width:100%;border-collapse:collapse;font-size:12px;}
  th{text-align:left;padding:5px 8px;background:#f5f4f0;border-bottom:1px solid #e2e0d8;font-size:10px;text-transform:uppercase;letter-spacing:.05em;color:#888;}
  td{padding:4px 8px;border-bottom:1px solid #f5f4f0;}
</style>
</head>
<body>
<div class="wrap">
  <h1>📊 MacMap MFN Duty Extractor</h1>
  <p class="sub">Bulk-extract MFN applied tariffs · Türkiye → Moldova or any country pair</p>

  <div class="notice">
    ⚠️ <strong>Requires macmap.org session:</strong> You must be <strong>logged in or have visited</strong>
    <a href="https://www.macmap.org" target="_blank">macmap.org</a> in this browser recently.
    Open macmap.org in another tab first, then come back here.
  </div>

  <div class="card">
    <div style="font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.08em;color:#888;margin-bottom:12px;">Configuration</div>
    <div class="grid2">
      <div><label>Reporter — Importer country code</label><input type="text" id="reporter" value="498" placeholder="498 = Moldova"></div>
      <div><label>Partner — Exporter country code</label><input type="text" id="partner" value="792" placeholder="792 = Türkiye"></div>
      <div><label>Concurrent requests (1–15)</label><input type="number" id="concurrency" value="5" min="1" max="15"></div>
      <div><label>Delay between batches (ms)</label><input type="number" id="delay" value="300" min="0"></div>
    </div>
    <div style="font-size:11px;color:#888;">Common codes: 498 Moldova · 792 Türkiye · 276 Germany · 840 USA · 156 China · 356 India</div>
  </div>

  <div class="card">
    <div style="font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.08em;color:#888;margin-bottom:12px;">HS Codes Input</div>
    <div class="drop-zone" id="dropZone" onclick="document.getElementById('fileInput').click()">
      <strong>📂 Drop Excel / CSV file here or click to browse</strong>
      <small>Needs a column named "Dutiable HS" · .xlsx .xls .csv</small>
      <input type="file" id="fileInput" accept=".xlsx,.xls,.csv" style="display:none">
    </div>
    <label>Or paste HS codes manually (one per line)</label>
    <textarea id="manualInput" rows="4" placeholder="010121000&#10;010129100&#10;020441000&#10;..."></textarea>
    <div style="margin-top:8px;min-height:20px;" id="loadInfo"></div>
  </div>

  <div class="card" id="progressCard" style="display:none">
    <div style="font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.08em;color:#888;margin-bottom:12px;">Progress</div>
    <div class="grid4">
      <div class="metric"><div class="metric-label">Total</div><div class="metric-val" id="mTotal">0</div></div>
      <div class="metric green"><div class="metric-label">Found</div><div class="metric-val" id="mFound">0</div></div>
      <div class="metric amber"><div class="metric-label">No data</div><div class="metric-val" id="mNoData">0</div></div>
      <div class="metric red"><div class="metric-label">Errors</div><div class="metric-val" id="mErrors">0</div></div>
    </div>
    <div class="progress-track"><div class="progress-fill" id="progFill"></div></div>
    <div class="pct" id="pctText">0%</div>
    <div class="log" id="logBox"></div>
  </div>

  <div class="card" id="previewCard" style="display:none">
    <div style="font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.08em;color:#888;margin-bottom:8px;">Results Preview (last 20)</div>
    <div style="overflow-x:auto;"><table><thead><tr><th>HS Code</th><th>Applied Tariff (MFN)</th><th>AVE</th><th>Year</th><th>Status</th></tr></thead><tbody id="previewBody"></tbody></table></div>
  </div>

  <div class="btn-row" style="margin-top:1rem;">
    <button class="btn-start" id="startBtn" onclick="startExtraction()">▶ Start Extraction</button>
    <button id="pauseBtn" onclick="togglePause()" style="display:none">⏸ Pause</button>
    <button class="btn-stop" id="stopBtn" onclick="stopExtraction()" style="display:none">■ Stop</button>
    <button class="btn-export" id="exportBtn" onclick="exportResults()" style="display:none">⬇ Export to Excel</button>
    <button id="resumeBtn" onclick="resumeCheckpoint()" style="display:none">↩ Resume Checkpoint</button>
    <span id="statusMsg"></span>
  </div>
</div>

<script>
// Wait for XLSX to load
function waitXLSX(cb, attempts) {
  attempts = attempts || 0;
  if (window.XLSX && typeof window.XLSX.read === 'function') { cb(window.XLSX); return; }
  if (attempts > 50) { addLog('XLSX library failed to load', 'err'); return; }
  setTimeout(function() { waitXLSX(cb, attempts + 1); }, 100);
}

var hsCodes = [], results = {}, paused = false, stopped = false;
var startTime = null, origWb = null, origSn = null, hsColIdx = -1, tarciaColIdx = -1;
var XL = null;

waitXLSX(function(X) {
  XL = X;
  addLog('Ready — upload a file or paste HS codes', 'info');
  setupDropZone();
});

function setupDropZone() {
  var dz = document.getElementById('dropZone');
  var fi = document.getElementById('fileInput');
  dz.addEventListener('dragover', function(e) { e.preventDefault(); dz.classList.add('over'); });
  dz.addEventListener('dragleave', function() { dz.classList.remove('over'); });
  dz.addEventListener('drop', function(e) { e.preventDefault(); dz.classList.remove('over'); loadFile(e.dataTransfer.files[0]); });
  fi.addEventListener('change', function(e) { loadFile(e.target.files[0]); });
}

function loadFile(f) {
  if (!f || !XL) return;
  var reader = new FileReader();
  reader.onload = function(e) {
    try {
      var wb = XL.read(e.target.result, { type: 'array' });
      origWb = wb; origSn = wb.SheetNames[0];
      var ws = wb.Sheets[origSn];
      var data = XL.utils.sheet_to_json(ws, { header: 1, defval: '' });
      var hdrs = data[0].map(function(h) { return String(h).trim(); });
      hsColIdx = hdrs.indexOf('Dutiable HS'); if (hsColIdx < 0) hsColIdx = 0;
      tarciaColIdx = hdrs.indexOf('Turcia');
      var codes = data.slice(1).map(function(r) { return String(r[hsColIdx]).trim(); })
                      .filter(function(c) { return c && /^\d+$/.test(c); });
      hsCodes = Array.from(new Set(codes));
      document.getElementById('loadInfo').innerHTML = '<span class="badge">' + hsCodes.length.toLocaleString() + ' HS codes loaded from ' + f.name + '</span>';
      addLog(hsCodes.length.toLocaleString() + ' unique codes loaded · output col: ' + (tarciaColIdx >= 0 ? hdrs[tarciaColIdx] : 'new column'), 'info');
    } catch(err) { addLog('File error: ' + err.message, 'err'); }
  };
  reader.readAsArrayBuffer(f);
}

function addLog(msg, type) {
  var box = document.getElementById('logBox');
  if (!box) return;
  var el = document.createElement('div');
  el.className = 'll ll-' + (type || 'info');
  el.textContent = '[' + new Date().toLocaleTimeString() + '] ' + msg;
  box.appendChild(el);
  box.scrollTop = box.scrollHeight;
}

function updateMetrics(total, ok, nd, err) {
  var done = ok + nd + err;
  document.getElementById('mTotal').textContent = total.toLocaleString();
  document.getElementById('mFound').textContent = ok.toLocaleString();
  document.getElementById('mNoData').textContent = nd.toLocaleString();
  document.getElementById('mErrors').textContent = err.toLocaleString();
  var pct = total > 0 ? Math.round(done / total * 100) : 0;
  document.getElementById('progFill').style.width = pct + '%';
  document.getElementById('pctText').textContent = pct + '% (' + done.toLocaleString() + ' / ' + total.toLocaleString() + ')';
  if (startTime && done > 0) {
    var rate = done / ((Date.now() - startTime) / 1000);
    var rem = (total - done) / rate;
    document.getElementById('statusMsg').textContent = 'ETA: ' + (rem > 3600 ? (rem/3600).toFixed(1) + 'h' : rem > 60 ? Math.round(rem/60) + 'm' : Math.round(rem) + 's');
  }
}

function updatePreview() {
  var entries = Object.entries(results).slice(-20);
  document.getElementById('previewBody').innerHTML = entries.map(function(e) {
    var r = e[1];
    var color = r.status === 'ok' ? '#15803d' : r.status === 'error' ? '#b91c1c' : '#b45309';
    return '<tr><td>' + e[0] + '</td><td>' + (r.tariff || '—') + '</td><td>' + (r.ave || '—') + '</td><td>' + (r.year || '—') + '</td><td style="color:' + color + '">' + r.status + '</td></tr>';
  }).join('');
}

async function fetchMFN(hs, reporter, partner) {
  var url = 'https://www.macmap.org/api/results/customduties?reporter=' + reporter + '&partner=' + partner + '&product=' + hs;
  var r = await fetch(url, { credentials: 'include', mode: 'cors' });
  if (!r.ok) throw new Error('HTTP ' + r.status);
  var d = await r.json();
  if (d && d.CustomDuty && Array.isArray(d.CustomDuty)) {
    var mfn = d.CustomDuty.find(function(x) { return x.TariffRegime && x.TariffRegime.includes('MFN'); });
    if (mfn) return { tariff: mfn.TariffReported || '', ave: mfn.TariffAve || '', year: d.Year || '', status: 'ok' };
    return { tariff: '', ave: '', year: d.Year || '', status: 'no_mfn' };
  }
  return { tariff: '', ave: '', year: '', status: 'no_data' };
}

async function startExtraction() {
  var codes = hsCodes.length ? hsCodes :
    document.getElementById('manualInput').value.trim().split('\\n').map(function(l) { return l.trim(); }).filter(Boolean);
  if (!codes.length) { alert('No HS codes. Upload a file or paste codes.'); return; }
  if (!XL) { alert('Excel library not ready yet. Wait a moment and try again.'); return; }
  hsCodes = codes; results = {}; paused = false; stopped = false; startTime = Date.now();
  var reporter = document.getElementById('reporter').value.trim();
  var partner = document.getElementById('partner').value.trim();
  var conc = Math.max(1, Math.min(15, parseInt(document.getElementById('concurrency').value) || 5));
  var delay = Math.max(0, parseInt(document.getElementById('delay').value) || 300);
  document.getElementById('progressCard').style.display = 'block';
  document.getElementById('previewCard').style.display = 'block';
  document.getElementById('startBtn').style.display = 'none';
  document.getElementById('pauseBtn').style.display = 'inline-block';
  document.getElementById('stopBtn').style.display = 'inline-block';
  document.getElementById('exportBtn').style.display = 'none';
  document.getElementById('resumeBtn').style.display = 'none';
  addLog('Starting ' + codes.length.toLocaleString() + ' codes · reporter=' + reporter + ' partner=' + partner + ' conc=' + conc, 'info');
  var ok = 0, nd = 0, err = 0;
  for (var i = 0; i < codes.length; i += conc) {
    if (stopped) { addLog('Stopped by user', 'warn'); break; }
    while (paused) { await new Promise(function(r) { setTimeout(r, 300); }); }
    var batch = codes.slice(i, i + conc);
    var bres = await Promise.allSettled(batch.map(function(hs) { return fetchMFN(hs, reporter, partner); }));
    bres.forEach(function(res, idx) {
      var hs = batch[idx];
      if (res.status === 'fulfilled') {
        results[hs] = res.value;
        if (res.value.status === 'ok') { ok++; addLog(hs + ' → ' + res.value.tariff, 'ok'); }
        else { nd++; addLog(hs + ' → no MFN data', 'warn'); }
      } else {
        err++; results[hs] = { tariff: '', ave: '', year: '', status: 'error' };
        addLog(hs + ' → ERR: ' + (res.reason && res.reason.message), 'err');
      }
    });
    updateMetrics(codes.length, ok, nd, err);
    updatePreview();
    try { sessionStorage.setItem('_mmcp', JSON.stringify({ results: results, hsCodes: codes })); } catch(e) {}
    if (i + conc < codes.length) await new Promise(function(r) { setTimeout(r, delay); });
  }
  document.getElementById('startBtn').style.display = 'inline-block';
  document.getElementById('pauseBtn').style.display = 'none';
  document.getElementById('stopBtn').style.display = 'none';
  document.getElementById('exportBtn').style.display = 'inline-block';
  if (stopped) document.getElementById('resumeBtn').style.display = 'inline-block';
  document.getElementById('statusMsg').textContent = stopped ? 'Stopped' : '✓ Complete';
  addLog('Done · Found:' + ok + ' NoData:' + nd + ' Errors:' + err, 'info');
}

function togglePause() {
  paused = !paused;
  document.getElementById('pauseBtn').textContent = paused ? '▶ Resume' : '⏸ Pause';
  document.getElementById('statusMsg').textContent = paused ? 'Paused' : '';
  addLog(paused ? 'Paused' : 'Resumed', 'info');
}

function stopExtraction() { stopped = true; document.getElementById('statusMsg').textContent = 'Stopping…'; }

function resumeCheckpoint() {
  try {
    var cp = JSON.parse(sessionStorage.getItem('_mmcp'));
    if (!cp) { alert('No checkpoint found'); return; }
    results = cp.results; hsCodes = cp.hsCodes;
    addLog('Checkpoint loaded: ' + Object.keys(results).length + ' done, ' + hsCodes.length + ' total', 'info');
    document.getElementById('loadInfo').innerHTML = '<span class="badge">' + hsCodes.length.toLocaleString() + ' codes (from checkpoint)</span>';
    startExtraction();
  } catch(e) { addLog('Checkpoint error: ' + e.message, 'err'); }
}

function exportResults() {
  if (!XL || !Object.keys(results).length) { alert('No results to export'); return; }
  var wb2;
  if (origWb) {
    var ws = origWb.Sheets[origSn];
    var data = XL.utils.sheet_to_json(ws, { header: 1, defval: '' });
    var tc = tarciaColIdx >= 0 ? tarciaColIdx : data[0].length;
    if (tarciaColIdx < 0) data[0].push('MFN Tariff');
    for (var i = 1; i < data.length; i++) {
      var hs = String(data[i][hsColIdx] || '').trim();
      if (results[hs]) {
        while (data[i].length <= tc) data[i].push('');
        data[i][tc] = results[hs].status === 'ok' ? results[hs].tariff : (results[hs].status !== 'error' ? 'No data' : '');
      }
    }
    var nws = XL.utils.aoa_to_sheet(data);
    wb2 = XL.utils.book_new(); XL.utils.book_append_sheet(wb2, nws, origSn);
  } else {
    var rows = [['HS Code', 'MFN Applied Tariff', 'AVE', 'Year', 'Status']];
    Object.entries(results).forEach(function(e) { rows.push([e[0], e[1].tariff, e[1].ave, e[1].year, e[1].status]); });
    var nws = XL.utils.aoa_to_sheet(rows);
    nws['!cols'] = [{wch:14},{wch:24},{wch:10},{wch:8},{wch:10}];
    wb2 = XL.utils.book_new(); XL.utils.book_append_sheet(wb2, nws, 'MFN Duties');
  }
  XL.writeFile(wb2, 'MFN_Results_' + new Date().toISOString().slice(0,10) + '.xlsx');
  addLog('Exported successfully!', 'ok');
}
</script>
</body>
</html>"""

components.html(TOOL_HTML, height=1100, scrolling=True)
