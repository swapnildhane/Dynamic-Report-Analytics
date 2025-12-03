// ---------- Day3 Part2 - Full JS (cleaned & fixed) ----------

// Excel import storage
let importedData = [];
let importedColumns = [];

// Initialize GridStack
var grid;
document.addEventListener("DOMContentLoaded", function () {
    grid = GridStack.init({ cellHeight: 120, float: true, disableOneColumnMode: false }, '#grid-dashboard');

    // load excel cache if present
    if (localStorage.getItem('excelData')) {
        importedData = JSON.parse(localStorage.getItem('excelData'));
        importedColumns = JSON.parse(localStorage.getItem('excelColumns') || '[]');
        RenderImportedTable(importedData);
    }

    // after init, load saved dashboard
    LoadDashboard();
});

// ---------------- Excel Import ----------------
function ReadExcel() {
    const fileInput = document.getElementById('excelFile');
    if (!fileInput || !fileInput.files || !fileInput.files[0]) {
        alert('Please select an Excel file!');
        return;
    }
    const file = fileInput.files[0];
    const reader = new FileReader();
    reader.onload = function (e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        importedData = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        if (!importedData || importedData.length === 0) {
            alert('Excel has no data');
            return;
        }
        importedColumns = Object.keys(importedData[0]);

        localStorage.setItem('excelData', JSON.stringify(importedData));
        localStorage.setItem('excelColumns', JSON.stringify(importedColumns));

        RenderImportedTable(importedData);
    };
    reader.readAsArrayBuffer(file);
}

function RenderImportedTable(rows) {
    if (!rows || rows.length === 0) {
        document.getElementById('excelPreview').innerHTML = '<div class="text-muted">No preview</div>';
        return;
    }
    let html = '<div class="table-responsive"><table class="table table-bordered table-sm"><thead><tr>';
    importedColumns.forEach(c => html += `<th>${c}</th>`);
    html += '</tr></thead><tbody>';
    rows.forEach(r => {
        html += '<tr>';
        importedColumns.forEach(c => html += `<td>${r[c] ?? ''}</td>`);
        html += '</tr>';
    });
    html += '</tbody></table></div>';
    document.getElementById('excelPreview').innerHTML = html;
}

// ---------- Widget creation (chart/table/kpi) ----------
function AddChartWidget() { AddWidget('chart'); }
function AddTableWidget() { AddWidget('table'); }
function AddKPIWidget() { AddWidget('kpi'); }

function AddWidget(type) {
    // unique id
    const id = 'w_' + Date.now() + '_' + Math.floor(Math.random() * 9999);
    const el = document.createElement('div');
    el.className = 'grid-stack-item';
    el.setAttribute('gs-w', '4');
    el.setAttribute('gs-h', '4');
    el.setAttribute('data-id', id);
    el.setAttribute('data-type', type);

    // widget inner html
    let inner = `
    <div class="grid-stack-item-content bg-white shadow p-2 rounded border">
      <div class="d-flex justify-content-between align-items-center">
        <h6 class="mb-0">${type.toUpperCase()} Widget</h6>
        <div>
          ${type === 'chart' ? `<button class="btn btn-sm btn-info" onclick="OpenChartSettings('${id}')">⚙</button>` : ''}
          <button class="btn btn-sm btn-danger" onclick="RemoveWidget(this)">X</button>
        </div>
      </div>
      <div class="widget-body mt-2" style="height:260px; position:relative;">
        ${type === 'chart' ? `<canvas id="${id}_canvas" style="width:100%; height:100%; display:block;"></canvas>` : ''}
        ${type === 'table' ? `<div class="table-responsive"><table id="${id}_table" class="table table-sm table-striped"></table></div>` : ''}
        ${type === 'kpi' ? `<div class="d-flex align-items-center justify-content-center" style="height:100%"><h2 id="${id}_value" class="mb-0 text-primary">0</h2></div>` : ''}
      </div>
    </div>
  `;
    el.innerHTML = inner;

    // append & initialize widget
    document.getElementById('grid-dashboard').appendChild(el);
    grid.makeWidget(el);

    // init type specific content
    if (type === 'chart') InitDefaultChart(id);
    if (type === 'table') InitTable(id);
    if (type === 'kpi') InitKPI(id);

    // auto-save small delay
    setTimeout(SaveDashboard, 200);
}

// ---------- Chart init (default: use first col for labels, numeric cols as datasets) ----------
function InitDefaultChart(widgetId) {
    if (!importedData || importedData.length === 0) {
        // create empty demo chart
        const canvas = document.getElementById(widgetId + '_canvas');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');
        if (window[widgetId]) window[widgetId].destroy();
        window[widgetId] = new Chart(ctx, { type: 'bar', data: { labels: ['No Data'], datasets: [{ label: 'No Data', data: [0], backgroundColor: '#888' }] }, options: { responsive: true, maintainAspectRatio: false } });
        return;
    }

    const labelCol = importedColumns[0];
    const numericCols = importedColumns.slice(1).filter(c => importedData.every(r => r[c] === '' || !isNaN(Number(r[c]))));

    const labels = importedData.map(r => r[labelCol]);
    const datasets = numericCols.map(c => ({ label: c, data: importedData.map(r => Number(r[c]) || 0), backgroundColor: randomHexColor() }));

    const canvas = document.getElementById(widgetId + '_canvas');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');

    if (window[widgetId]) window[widgetId].destroy();
    window[widgetId] = new Chart(ctx, {
        type: 'bar',
        data: { labels, datasets },
        options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: true } } }
    });

    // store default config
    window[widgetId + '_config'] = { type: 'bar', x: labelCol, y: numericCols, seriesColors: {}, legend: true };
}

// ---------- Open chart settings (populate selects/colors) ----------
function OpenChartSettings(widgetId) {
    if (!importedData || !importedData.length) { alert('Please import Excel first'); return; }
    document.getElementById('currentWidgetId').value = widgetId;

    const cfg = window[widgetId + '_config'] || {};
    document.getElementById('chartType').value = cfg.type || (window[widgetId] ? window[widgetId].config.type : 'bar');

    // populate xAxis
    const xSel = document.getElementById('xAxis');
    xSel.innerHTML = importedColumns.map(c => `<option value="${c}">${c}</option>`).join('');
    if (cfg.x) xSel.value = cfg.x;

    // populate yAxisMulti
    const ySel = document.getElementById('yAxisMulti');
    ySel.innerHTML = importedColumns.map(c => `<option value="${c}">${c}</option>`).join('');
    if (cfg.y && Array.isArray(cfg.y)) {
        Array.from(ySel.options).forEach(o => o.selected = cfg.y.includes(o.value));
    } else {
        // default: auto select numeric cols
        const numeric = importedColumns.slice(1).filter(c => importedData.every(r => r[c] === '' || !isNaN(Number(r[c]))));
        Array.from(ySel.options).forEach(o => o.selected = numeric.includes(o.value));
    }

    // legend
    document.getElementById('toggleLegend').checked = (cfg.legend !== undefined) ? cfg.legend : true;

    // build color pickers for selected Ys
    BuildColorPickers();

    // show modal
    new bootstrap.Modal(document.getElementById('widgetSettings')).show();
}

// when multi-select changes, rebuild color pickers
document.addEventListener('change', function (e) {
    if (e.target && e.target.id === 'yAxisMulti') BuildColorPickers();
});

function BuildColorPickers() {
    const selected = Array.from(document.getElementById('yAxisMulti').selectedOptions).map(o => o.value);
    const widgetId = document.getElementById('currentWidgetId').value;
    const cfg = window[widgetId + '_config'] || {};
    let html = '';
    selected.forEach(col => {
        const prev = (cfg.seriesColors && cfg.seriesColors[col]) ? cfg.seriesColors[col] : randomHexColor();
        html += `<div class="d-flex align-items-center mb-2" style="gap:8px;">
      <div style="min-width:140px">${col}</div>
      <input type="color" class="series-color" data-col="${col}" value="${prev}">
      <button class="btn btn-sm btn-outline-secondary ms-2" onclick="toggleSeriesPreview('${col}')">Hide/Show</button>
    </div>`;
    });
    document.getElementById('colorsArea').innerHTML = html;
}

// toggle dataset visibility in currently selected widget (preview only)
function toggleSeriesPreview(colName) {
    const widgetId = document.getElementById('currentWidgetId').value;
    const chart = window[widgetId];
    if (!chart) return;
    const idx = chart.data.datasets.findIndex(d => d.label === colName);
    if (idx === -1) return;
    const meta = chart.getDatasetMeta(idx);
    meta.hidden = meta.hidden === null ? true : !meta.hidden;
    chart.update();
}

// apply settings (build datasets from importedData)
function ApplyWidgetSettings() {
    const widgetId = document.getElementById('currentWidgetId').value;
    const type = document.getElementById('chartType').value;
    const xCol = document.getElementById('xAxis').value;
    const ySelected = Array.from(document.getElementById('yAxisMulti').selectedOptions).map(o => o.value);
    const legendToggle = document.getElementById('toggleLegend').checked;

    if (!xCol || !ySelected.length) { alert('Select X and at least one Y'); return; }

    // series colors
    const seriesColors = {};
    Array.from(document.querySelectorAll('.series-color')).forEach(inp => seriesColors[inp.dataset.col] = inp.value);

    const labels = importedData.map(r => r[xCol]);
    const datasets = ySelected.map(col => ({
        label: col,
        data: importedData.map(r => Number(r[col]) || 0),
        backgroundColor: seriesColors[col] || randomHexColor(),
        borderColor: seriesColors[col] || randomHexColor(),
        fill: type === 'line' ? false : true
    }));

    const canvas = document.getElementById(widgetId + '_canvas');
    if (!canvas) { alert('Canvas missing for widget: ' + widgetId); return; }
    const parent = canvas.closest('.widget-body');
    if (parent) parent.style.height = '320px';
    const ctx = canvas.getContext('2d');

    if (window[widgetId]) window[widgetId].destroy();
    const chart = new Chart(ctx, {
        type: type,
        data: { labels, datasets },
        options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: legendToggle } } }
    });

    window[widgetId] = chart;
    window[widgetId + '_config'] = { type, x: xCol, y: ySelected, seriesColors, legend: legendToggle };

    bootstrap.Modal.getInstance(document.getElementById('widgetSettings')).hide();

    SaveDashboard();
}

// export current widget chart to PNG
function ExportChartPNG() {
    const widgetId = document.getElementById('currentWidgetId').value;
    const chart = window[widgetId];
    if (!chart) return alert('No chart to export');
    const url = chart.toBase64Image();
    const a = document.createElement('a'); a.href = url; a.download = widgetId + '_chart.png'; document.body.appendChild(a); a.click(); a.remove();
}

// ---------- Table & KPI initializers ----------
function InitTable(widgetId) {
    const table = document.getElementById(widgetId + '_table');
    if (!table || !importedData || !importedData.length) { table && (table.innerHTML = '<div class="text-muted">No data</div>'); return; }
    // build header + rows
    let html = '<thead><tr>';
    importedColumns.forEach(c => html += `<th>${c}</th>`);
    html += '</tr></thead><tbody>';
    importedData.forEach(r => {
        html += '<tr>'; importedColumns.forEach(c => html += `<td>${r[c] ?? ''}</td>`); html += '</tr>';
    });
    html += '</tbody>';
    table.innerHTML = html;
    // initialize DataTable if jQuery DataTable available
    if (window.jQuery && window.jQuery.fn && window.jQuery.fn.DataTable) {
        try { $('#' + widgetId + '_table').DataTable(); } catch (e) { /* ignore */ }
    }
}
function InitKPI(widgetId) {
    if (!importedData || !importedData.length) { document.getElementById(widgetId + '_value').innerText = '0'; return; }
    const col = importedColumns[1] || importedColumns[0];
    GenerateKPI(widgetId, col, 'sum');
}
function GenerateKPI(id, column, type) {
    const values = importedData.map(r => Number(r[column]) || 0);
    let result = 0;
    if (type === 'sum') result = values.reduce((a, b) => a + b, 0);
    if (type === 'avg') result = values.reduce((a, b) => a + b, 0) / values.length;
    if (type === 'min') result = Math.min(...values);
    if (type === 'max') result = Math.max(...values);
    document.getElementById(id + '_value').innerText = Number.isFinite(result) ? result : 0;
}

// ---------- Remove widget ----------
function RemoveWidget(btn) {
    const item = btn.closest('.grid-stack-item');
    if (!item) return;
    grid.removeWidget(item);
    SaveDashboard();
}

// ---------- Save / Load Dashboard ----------
function SaveDashboard() {
    const layout = grid.save(false); // returns nodes array
    // attach chartConfig if exists
    layout.forEach(n => {
        const cfg = window[n.id + '_config'];
        if (cfg) n.chartConfig = cfg;
    });
    localStorage.setItem('dashboard', JSON.stringify(layout));
    // no alert to avoid spam; you can uncomment
    // alert('Dashboard saved');
}

function LoadDashboard() {
    const saved = JSON.parse(localStorage.getItem('dashboard') || 'null');
    if (!saved || !Array.isArray(saved)) return;
    // clear existing widgets
    // remove all grid children
    const existing = Array.from(document.querySelectorAll('#grid-dashboard .grid-stack-item'));
    existing.forEach(e => grid.removeWidget(e));
    // recreate widgets from saved
    saved.forEach(n => {
        const id = n.id || ('w_' + Date.now() + '_' + Math.floor(Math.random() * 9999));
        const type = n.type || (n.el && n.el.dataset && n.el.dataset.type) || 'chart';
        // create element similar to AddWidget but preserve x,y,w,h
        const el = document.createElement('div');
        el.className = 'grid-stack-item';
        el.setAttribute('gs-x', n.x ?? 0);
        el.setAttribute('gs-y', n.y ?? 0);
        el.setAttribute('gs-w', n.w ?? 4);
        el.setAttribute('gs-h', n.h ?? 4);
        el.setAttribute('data-id', id);
        el.setAttribute('data-type', type);

        let content = `
      <div class="grid-stack-item-content bg-white shadow p-2 rounded border">
        <div class="d-flex justify-content-between align-items-center">
          <h6 class="mb-0">${type.toUpperCase()} Widget</h6>
          <div>
            ${type === 'chart' ? `<button class="btn btn-sm btn-info" onclick="OpenChartSettings('${id}')">⚙</button>` : ''}
            <button class="btn btn-sm btn-danger" onclick="RemoveWidget(this)">X</button>
          </div>
        </div>
        <div class="widget-body mt-2" style="height:260px; position:relative;">
          ${type === 'chart' ? `<canvas id="${id}_canvas" style="width:100%; height:100%; display:block;"></canvas>` : ''}
          ${type === 'table' ? `<div class="table-responsive"><table id="${id}_table" class="table table-sm table-striped"></table></div>` : ''}
          ${type === 'kpi' ? `<div class="d-flex align-items-center justify-content-center" style="height:100%"><h2 id="${id}_value" class="mb-0 text-primary">0</h2></div>` : ''}
        </div>
      </div>
    `;
        el.innerHTML = content;
        document.getElementById('grid-dashboard').appendChild(el);
        grid.makeWidget(el);
        // restore chart if config present
        if (type === 'chart') {
            const cfg = n.chartConfig || window[id + '_config'];
            if (cfg && importedData && importedData.length) {
                // restore config into window and render chart
                window[id + '_config'] = cfg;
                const labels = importedData.map(r => r[cfg.x]);
                const datasets = cfg.y.map(col => ({
                    label: col,
                    data: importedData.map(r => Number(r[col]) || 0),
                    backgroundColor: (cfg.seriesColors && cfg.seriesColors[col]) ? cfg.seriesColors[col] : randomHexColor()
                }));
                const canvas = document.getElementById(id + '_canvas');
                if (canvas) {
                    if (window[id]) window[id].destroy();
                    window[id] = new Chart(canvas.getContext('2d'), {
                        type: cfg.type,
                        data: { labels, datasets },
                        options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: cfg.legend !== false } } }
                    });
                }
            } else {
                // fallback default
                InitDefaultChart(id);
            }
        } else if (type === 'table') {
            InitTable(id);
        } else if (type === 'kpi') {
            InitKPI(id);
        }
    });
}

// ---------------- Utility ----------------
function randomHexColor() {
    const r = Math.floor(Math.random() * 200) + 30;
    const g = Math.floor(Math.random() * 200) + 30;
    const b = Math.floor(Math.random() * 200) + 30;
    return '#' + [r, g, b].map(x => x.toString(16).padStart(2, '0')).join('');
}
