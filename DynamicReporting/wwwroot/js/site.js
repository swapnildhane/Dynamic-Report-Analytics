// -------------------------------
// EXCEL IMPORT (Already done by you)
// -------------------------------
let importedData = [];
let importedColumns = [];

function ReadExcel() {
    const fileInput = document.getElementById("excelFile");
    const file = fileInput.files[0];

    if (!file) {
        alert("Please select an Excel file!");
        return;
    }

    const reader = new FileReader();

    reader.onload = function (e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];

        // Convert sheet → json rows
        importedData = XLSX.utils.sheet_to_json(sheet, { defval: "" });

        // Extract column names dynamically
        importedColumns = Object.keys(importedData[0]);


        localStorage.setItem("excelData", JSON.stringify(importedData));
        localStorage.setItem("excelColumns", JSON.stringify(importedColumns));
        // Render preview
        RenderImportedTable(importedData);
    };

    reader.readAsArrayBuffer(file);
}
function RenderImportedTable(rows) {
    let html = "<table class='table table-bordered'><thead><tr>";

    importedColumns.forEach(col => {
        html += `<th>${col}</th>`;
    });

    html += "</tr></thead><tbody>";

    rows.forEach(r => {
        html += "<tr>";
        importedColumns.forEach(col => {
            html += `<td>${r[col]}</td>`;
        });
        html += "</tr>";
    });

    html += "</tbody></table>";

    // PRINT IT HERE
    document.getElementById("excelPreview").innerHTML = html;
}



// -------------------------------
// DAY 2 : GRIDSTACK + WIDGET PALETTE + SAVE/LOAD
// -------------------------------

var grid;

// UNIQUE WIDGET ID GENERATOR
function generateId() {
    return "wid-" + Math.random().toString(36).substr(2, 9);
}

document.addEventListener("DOMContentLoaded", function () {
    grid = GridStack.init({
        cellHeight: 120,
        float: true,
        disableOneColumnMode: false
    });

    // Only load dashboard if we already have Excel cached in localStorage
    if (localStorage.getItem("excelData")) {
        importedData = JSON.parse(localStorage.getItem("excelData"));
        importedColumns = Object.keys(importedData[0]);
        LoadDashboard();
    }

});



// ----------------------------------
// 🔵 Add Chart Widget
// ----------------------------------
function AddChartWidget() {
    AddWidget("chart");
}

// ----------------------------------
// 🟢 Add Table Widget
// ----------------------------------
function AddTableWidget() {
    AddWidget("table");
}

// ----------------------------------
// 🟡 Add KPI Widget
// ----------------------------------
function AddKPIWidget() {
    AddWidget("kpi");
}

// Common Widget Function
function AddWidget(type) {
    const id = "w_" + Date.now();

    const item = document.createElement("div");
    item.className = "grid-stack-item";
    item.setAttribute("gs-w", "4");
    item.setAttribute("gs-h", "4");
    item.setAttribute("data-widget-id", id);
    item.setAttribute("data-widget-type", type);

    let bodyContent = "";

    if (type === "chart") {
        bodyContent = `
            <canvas id="${id}_canvas"></canvas>
        `;
    } else {
        bodyContent = `<p class="text-muted">Empty widget</p>`;
    }

    item.innerHTML = `
      <div class="grid-stack-item-content bg-white shadow p-2 rounded border">
        <div class="d-flex justify-content-between">
          <h6>${type.toUpperCase()} Widget</h6>
          <div>
            <button class="btn btn-sm btn-info" onclick="ConfigureWidget('${id}')">⚙</button>
            <button class="btn btn-sm btn-danger" onclick="RemoveWidget(this)">X</button>
          </div>
        </div>
        <div class="widget-body">${bodyContent}</div>
      </div>
    `;

    document.getElementById("grid-dashboard").appendChild(item);
    grid.makeWidget(item);

    if (type === "chart") {
        InitDefaultChart(id);
    }
}

function InitDefaultChart(id) {

    const ctx = document.getElementById(id + "_canvas").getContext("2d");

    // first column is label (Name)
    const labelCol = importedColumns[0];

    // keep only numeric columns from the remaining ones
    const numericColumns = importedColumns.slice(1).filter(col =>
        importedData.every(r => r[col] === "" || !isNaN(Number(r[col])))
    );

    const labels = importedData.map(r => r[labelCol]);

    const datasets = numericColumns.map(col => ({
        label: col,
        data: importedData.map(r => Number(r[col])),
        backgroundColor: randomColor(),
        borderColor: randomColor(),
        borderWidth: 1
    }));

    const chart = new Chart(ctx, {
        type: "bar",
        data: { labels, datasets },
        options: {
            responsive: true,
            maintainAspectRatio: false
        }
    });
    window[id] = chart;
}


function ChangeChartType(id, type) {
    let chart = window[id];
    chart.config.type = type;
    chart.update();
}

function ToggleColumn(id, datasetIndex) {
    let chart = window[id];
    let meta = chart.getDatasetMeta(datasetIndex);

    meta.hidden = meta.hidden === null ? true : !meta.hidden;
    chart.update();
}

function UpdateColor(id, datasetIndex, color) {
    let chart = window[id];
    chart.data.datasets[datasetIndex].backgroundColor = color;
    chart.update();
}

function randomColor() {
    return `rgba(${Math.random() * 255}, ${Math.random() * 255}, ${Math.random() * 255}, 0.6)`;
}



function GenerateChartFromExcel() {

    const data = window.reportData;
    if (!data || data.length < 2) return null;

    const headers = data[0];         // First row → labels
    const firstRow = data[1];        // Second row → values

    const labels = headers.slice(1); // Skip first column
    const values = firstRow.slice(1);

    return {
        labels: labels,
        datasets: [{
            label: firstRow[0] || "Data",
            data: values
        }]
    };
}

function ConfigureWidget(id) {
    document.getElementById("configWidgetId").value = id;
    const chart = window[id];

    if (chart) {
        document.getElementById("chartTitle").value = chart.data.datasets[0].label;
        document.getElementById("chartType").value = chart.config.type;
    }

    const modal = new bootstrap.Modal(document.getElementById("configModal"));
    modal.show();
}

function SaveChartConfig() {
    const id = document.getElementById("configWidgetId").value;
    const newTitle = document.getElementById("chartTitle").value;
    const newType = document.getElementById("chartType").value;

    const oldChart = window[id];
    const oldData = oldChart.data;

    oldChart.destroy();

    const ctx = document.getElementById(id + "_canvas").getContext("2d");

    const newChart = new Chart(ctx, {
        type: newType,
        data: oldData,
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                title: { display: true, text: newTitle }
            }
        }
    });

    window[id] = newChart;

    bootstrap.Modal.getInstance(configModal).hide();
}


// ----------------------------------
// ❌ Remove widget
// ----------------------------------
function RemoveWidget(btn) {
    const item = btn.closest('.grid-stack-item');
    grid.removeWidget(item);
    SaveDashboard(); // auto-save after delete
}


// ----------------------------------
// 💾 Save Dashboard to Local Storage
// ----------------------------------
function SaveDashboard() {

    const layout = [];

    document.querySelectorAll('.grid-stack-item').forEach(item => {

        const node = item.gridstackNode;

        layout.push({
            id: item.getAttribute("data-widget-id"),
            type: item.getAttribute("data-widget-type"),
            x: node.x,
            y: node.y,
            w: node.w,
            h: node.h
        });
    });

    localStorage.setItem("dashboardLayout", JSON.stringify(layout));

    alert("Dashboard saved 🎉");
}


// ----------------------------------
// 🔁 Load Dashboard
// ----------------------------------
function LoadDashboard() {

    const data = localStorage.getItem("dashboardLayout");
    if (!data) return;

    const layout = JSON.parse(data);

    layout.forEach(w => {

        const item = document.createElement('div');
        item.className = 'grid-stack-item';
        item.setAttribute("gs-x", w.x);
        item.setAttribute("gs-y", w.y);
        item.setAttribute("gs-w", w.w);
        item.setAttribute("gs-h", w.h);
        item.setAttribute("data-widget-id", w.id);
        item.setAttribute("data-widget-type", w.type);

        let content = "";

        if (w.type === "chart") {
            content = `<canvas id="${w.id}_canvas"></canvas>`;
        } else if (w.type === "table") {
            content = `<p class="text-muted">Table widget (data coming soon)</p>`;
        } else if (w.type === "kpi") {
            content = `<h2 class="text-center text-primary">KPI</h2>`;
        }

        item.innerHTML = `
          <div class="grid-stack-item-content bg-white shadow p-2 rounded border">
            <div class="d-flex justify-content-between">
              <strong>${w.type.toUpperCase()} Widget</strong>
              <button class="btn btn-sm btn-danger" onclick="RemoveWidget(this)">X</button>
            </div>
            <div class="widget-body mt-2">
              ${content}
            </div>
          </div>
        `;

        document.getElementById("grid-dashboard").appendChild(item);
        grid.makeWidget(item);

        // 🔁 recreate chart instance for loaded chart widgets
        if (w.type === "chart") {
            InitDefaultChart(w.id);
        }
    });
}


