
window.API_BASE = window.API_BASE || '';  
// helper to fetch from backend if API_BASE is set
async function fetchFromApi(path){
if(window.API_BASE){
const url = window.API_BASE.replace(/\/$/, '') + path;
const resp = await fetch(url);
if(!resp.ok) throw new Error('API fetch failed');
return await resp.json();
}
throw new Error('API_BASE not set');
}
// Professional Dark Dashboard — script.js
let rawData = [];
let filteredData = [];
let charts = {};

const dom = {
  fileInput: document.getElementById('file-input'),
  search: document.getElementById('search'),
  from: document.getElementById('from'),
  to: document.getElementById('to'),
  dateCol: document.getElementById('date-col'),
  catCol: document.getElementById('cat-col'),
  numCol: document.getElementById('num-col'),
  applyBtn: document.getElementById('apply-filters'),
  resetBtn: document.getElementById('reset-btn'),
  tableContainer: document.getElementById('table-container'),
  kpiTotal: document.getElementById('kpi-total'),
  kpiSum: document.getElementById('kpi-sum'),
  kpiAvg: document.getElementById('kpi-avg'),
  kpiUniq: document.getElementById('kpi-uniq'),
  exportCsv: document.getElementById('export-csv'),
  exportJson: document.getElementById('export-json'),
  downloadSample: document.getElementById('download-sample')
};

dom.fileInput.addEventListener('change', handleFile);
dom.applyBtn.addEventListener('click', applyFilters);
dom.resetBtn.addEventListener('click', resetAll);
dom.exportCsv.addEventListener('click', ()=>downloadCSV(filteredData || rawData, 'filtered_data.csv'));
dom.exportJson.addEventListener('click', ()=>downloadJSON(filteredData || rawData, 'filtered_data.json'));
dom.downloadSample.addEventListener('click', ()=>downloadCSV((filteredData||rawData).slice(0,200), 'sample.csv'));

function handleFile(evt){
  const f = evt.target.files[0];
  if(!f) return;
  const name = f.name.toLowerCase();
  if(name.endsWith('.csv')) readCSVFile(f);
  else readExcelFile(f);
}

function readCSVFile(file){
  const reader = new FileReader();
  reader.onload = e=>{
    const text = e.target.result;
    rawData = csvToJson(text);
    onDataLoaded();
  };
  reader.readAsText(file);
}

function readExcelFile(file){
  const reader = new FileReader();
  reader.onload = e=>{
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, {type:'array'});
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    rawData = XLSX.utils.sheet_to_json(sheet, {defval:''});
    onDataLoaded();
  };
  reader.readAsArrayBuffer(file);
}

// simple CSV parser (handles quoted fields without complex regex)
function csvToJson(csv){
  const lines = csv.split('\n').filter(l=>l.trim() !== '');
  if(!lines.length) return [];
  const headers = parseCsvLine(lines[0]);
  const rows = [];
  for(let i=1;i<lines.length;i++){
    const line = lines[i];
    const cols = parseCsvLine(line);
    const obj = {};
    headers.forEach((h,idx)=> obj[h] = cols[idx] !== undefined ? cols[idx] : '');
    rows.push(obj);
  }
  return rows;
}

function parseCsvLine(line){
  const res = [];
  let cur = '';
  let inQuotes = false;
  for(let i=0;i<line.length;i++){
    const ch = line[i];
    if(ch === '"' ){
      if(inQuotes && i+1 < line.length && line[i+1] === '"'){ cur += '"'; i++; } // escaped quote
      else inQuotes = !inQuotes;
    } else if(ch === ',' && !inQuotes){
      res.push(cur);
      cur = '';
    } else {
      cur += ch;
    }
  }
  res.push(cur);
  return res.map(s=> s.replace(/(^"|"$)/g,'').trim());
}

function onDataLoaded(){
  filteredData = rawData.slice();
  populateColumnSelectors();
  autoDetectColumns();
  renderAll();
}

function populateColumnSelectors(){
  const cols = Object.keys(rawData[0] || {});
  [dom.dateCol, dom.catCol, dom.numCol].forEach(sel=>{
    sel.innerHTML = '<option value="">(auto)</option>' + cols.map(c=>`<option value="${c}">${c}</option>`).join('');
  });
}

function autoDetectColumns(){
  const cols = Object.keys(rawData[0]||{});
  for(const c of cols){
    if(c.toLowerCase().includes('date') || c.toLowerCase().includes('created') || c.toLowerCase().includes('time')){ dom.dateCol.value = c; break }
  }
  for(const c of cols){
    if(rawData.every(r=> r[c] === '' || !isNaN(Number(r[c])) )){ dom.numCol.value = c; break }
  }
  for(const c of cols){
    if(rawData.some(r=> typeof r[c] === 'string' && r[c].length>0 && isNaN(Number(r[c])) )){ dom.catCol.value = c; break }
  }
}

function applyFilters(){
  const search = dom.search.value.trim().toLowerCase();
  const dateCol = dom.dateCol.value;
  const from = dom.from.value; const to = dom.to.value;
  const catCol = dom.catCol.value; const numCol = dom.numCol.value;
  filteredData = rawData.filter(r=>{
    if(search && !JSON.stringify(Object.values(r)).toLowerCase().includes(search)) return false;
    if(dateCol && (from || to)){
      const val = r[dateCol] ? String(r[dateCol]).split('T')[0] : '';
      if(from && val < from) return false;
      if(to && val > to) return false;
    }
    return true;
  });
  renderAll();
}

function resetAll(){
  rawData = [];
  filteredData = [];
  document.getElementById('file-input').value = '';
  dom.tableContainer.innerHTML = '';
  dom.kpiTotal.innerText = '—'; dom.kpiSum.innerText='—'; dom.kpiAvg.innerText='—'; dom.kpiUniq.innerText='—';
  Object.values(charts).forEach(c=>{ try{ c.destroy() }catch(e){} }); charts = {};
}

function renderAll(){
  renderKPIs();
  renderTable();
  renderCharts();
}

function renderKPIs(){
  const data = filteredData || rawData;
  dom.kpiTotal.innerText = data.length;
  const numCol = dom.numCol.value;
  if(numCol){
    const nums = data.map(r=> Number(r[numCol])||0);
    const sum = nums.reduce((a,b)=>a+b,0);
    const avg = nums.length? sum / nums.length : 0;
    dom.kpiSum.innerText = sum.toLocaleString();
    dom.kpiAvg.innerText = avg.toFixed(2);
  } else { dom.kpiSum.innerText='N/A'; dom.kpiAvg.innerText='N/A' }
  const catCol = dom.catCol.value;
  if(catCol){ dom.kpiUniq.innerText = new Set(data.map(r=>r[catCol]).filter(Boolean)).size } else dom.kpiUniq.innerText='N/A';
}

function renderTable(){
  const data = filteredData || rawData;
  const cols = Object.keys(data[0]||{});
  const table = document.createElement('table');
  const thead = document.createElement('thead');
  const tr = document.createElement('tr');
  cols.forEach(c=>{ const th=document.createElement('th'); th.innerText=c; tr.appendChild(th) });
  thead.appendChild(tr); table.appendChild(thead);
  const tbody = document.createElement('tbody');
  data.slice(0,500).forEach(row=>{ const r=document.createElement('tr'); cols.forEach(c=>{ const td=document.createElement('td'); td.innerText = row[c]; r.appendChild(td) }); tbody.appendChild(r) });
  table.appendChild(tbody); dom.tableContainer.innerHTML=''; dom.tableContainer.appendChild(table);
}

function renderCharts(){
  const data = filteredData || rawData;
  if(!data.length) return;
  const dateCol = dom.dateCol.value;
  const catCol = dom.catCol.value;
  const numCol = dom.numCol.value;
  const limitSelect = document.getElementById('chart-limit');
  const limitValue = limitSelect ? limitSelect.value : '500';
  const limit = (limitValue === 'all') ? data.length : parseInt(limitValue);
  const limitedData = data.slice(0, limit);

  // Time series
  if(dateCol && numCol){
    const map = {};
    limitedData.forEach(r=>{
      const d = r[dateCol] ? String(r[dateCol]).split('T')[0] : r[dateCol];
      const val = Number(r[numCol])||0;
      if(!d) return; map[d] = (map[d]||0) + val;
    });
    const labels = Object.keys(map).sort();
    const values = labels.map(l=> map[l]);
    drawChart('timeChart','line',labels,values, numCol + ' over time');
  } else if(dateCol){
    const map = {};
    limitedData.forEach(r=>{ const d = r[dateCol] ? String(r[dateCol]).split('T')[0] : r[dateCol]; if(!d) return; map[d] = (map[d]||0) + 1 });
    const labels = Object.keys(map).sort(); const values = labels.map(l=> map[l]);
    drawChart('timeChart','line',labels,values,'Rows over time');
  }

  // Time series
  if(dateCol && numCol){
    const map = {};
    data.forEach(r=>{
      const d = r[dateCol] ? String(r[dateCol]).split('T')[0] : r[dateCol];
      const val = Number(r[numCol])||0;
      if(!d) return; map[d] = (map[d]||0) + val;
    });
    const labels = Object.keys(map).sort();
    const values = labels.map(l=> map[l]);
    drawChart('timeChart','line',labels,values, numCol + ' over time');
  } else if(dateCol){
    const map = {};
    data.forEach(r=>{ const d = r[dateCol] ? String(r[dateCol]).split('T')[0] : r[dateCol]; if(!d) return; map[d] = (map[d]||0) + 1 });
    const labels = Object.keys(map).sort(); const values = labels.map(l=> map[l]);
    drawChart('timeChart','line',labels,values,'Rows over time');
  }

  // Bar + Pie charts
  if(catCol){
    const counts = {};
    limitedData.forEach(r=>{ const k = r[catCol] || 'Unknown'; counts[k] = (counts[k]||0) + (numCol ? (Number(r[numCol])||0) : 1) });
    const pairs = Object.entries(counts).sort((a,b)=> b[1]-a[1]).slice(0,12);
    drawChart('barChart','bar', pairs.map(p=>p[0]), pairs.map(p=>p[1]), 'Top ' + catCol);
    drawChart('pieChart','pie', pairs.map(p=>p[0]), pairs.map(p=>p[1]), 'Distribution');
  }
}


function drawChart(elId, type, labels, dataSet, label) {
  const ctx = document.getElementById(elId).getContext('2d');
  if (charts[elId]) charts[elId].destroy();

  const cfg = {
    type: type,
    data: {
      labels,
      datasets: [{
        label: label,
        data: dataSet,
        tension: 0.4,
        borderWidth: 2,
        pointRadius: 3,
        backgroundColor: type === 'pie' ? undefined : 'rgba(14,165,183,0.2)',
        borderColor: '#0ea5b7',
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      animation: {
        duration: 800,
        easing: 'easeOutCubic'
      },
      plugins: {
        legend: {
          display: true,
          labels: {
            color: '#e6eef6',
            font: { size: 13, family: 'Inter' }
          }
        },
        title: {
          display: true,
          text: label,
          color: '#fff',
          font: { size: 16, weight: 'bold' }
        },
        tooltip: {
          bodyFont: { size: 13 },
          titleFont: { size: 14 }
        }
      },
      scales: {
        x: {
          ticks: { color: '#cbd5e1', font: { size: 12 } },
          grid: { color: 'rgba(255,255,255,0.05)' }
        },
        y: {
          ticks: { color: '#cbd5e1', font: { size: 12 } },
          grid: { color: 'rgba(255,255,255,0.05)' }
        }
      }
    }
  };
  charts[elId] = new Chart(ctx, cfg);
}

function downloadChartImage(btn){
  const id = btn.getAttribute('data-chart');
  const chart = charts[id];
  if(!chart) return alert('Chart not ready');
  const url = chart.toBase64Image();
  const a = document.createElement('a'); a.href = url; a.download = id + '.png'; a.click();
}

function downloadCSV(arr, filename='data.csv'){
  if(!arr || !arr.length) return alert('No data to download');
  const cols = Object.keys(arr[0]);
  const rows = arr.map(r=> cols.map(c=> '"' + String(r[c]||'').replace(/"/g,'""') + '"').join(','));
  const csv = [cols.join(',')].concat(rows).join('\n');
  const blob = new Blob([csv],{type:'text/csv'}); const url = URL.createObjectURL(blob);
  const a = document.createElement('a'); a.href = url; a.download = filename; a.click(); URL.revokeObjectURL(url);
}

function downloadJSON(arr, filename='data.json'){
  const a = document.createElement('a'); const blob = new Blob([JSON.stringify(arr,null,2)],{type:'application/json'}); const url=URL.createObjectURL(blob); a.href=url; a.download=filename; a.click(); URL.revokeObjectURL(url);
}

// helper to expose store-level download from html attr
window.downloadChartImage = downloadChartImage;

// auto: if a CSV exists next to page named kroger_carts_dashboard.csv, try fetch (useful when hosting)
(async function tryLoadBundledCSV(){
  try{
    const r = await fetch('kroger_carts_dashboard.csv');
    if(!r.ok) return;
    const text = await r.text(); rawData = csvToJson(text); if(rawData.length) onDataLoaded();
  }catch(e){}
})();
