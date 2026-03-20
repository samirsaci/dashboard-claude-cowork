import json, pandas as pd, numpy as np

# Pre-aggregate current data (same as before)
df = pd.read_excel('/sessions/eager-serene-cerf/mnt/uploads/transactions.xlsx')
item_agg = df.groupby(['ITEM']).agg(SKU=('SKU','first'),FAMILY=('FAMILY','first'),TOTAL_QTY=('QTY','sum'),TOTAL_TO=('TO','sum')).reset_index()
daily_qty = df.groupby(['ITEM','STORE','DAY'])['QTY'].sum().reset_index()
item_cv = daily_qty.groupby('ITEM')['QTY'].agg(['mean','std']).reset_index()
item_cv.columns = ['ITEM','AVG_DEMAND','STD_DEMAND']
item_cv['CV'] = np.where(item_cv['AVG_DEMAND']>0, item_cv['STD_DEMAND']/item_cv['AVG_DEMAND'], 0)
item_agg = item_agg.merge(item_cv[['ITEM','AVG_DEMAND','STD_DEMAND','CV']], on='ITEM', how='left')
item_agg = item_agg.sort_values('TOTAL_TO', ascending=False).reset_index(drop=True)
total_revenue = item_agg['TOTAL_TO'].sum()
item_agg['PCT_TO'] = item_agg['TOTAL_TO']/total_revenue*100
item_agg['CUM_PCT'] = item_agg['PCT_TO'].cumsum()
item_agg['RANK'] = range(1, len(item_agg)+1)
item_agg['CLASS'] = item_agg['CUM_PCT'].apply(lambda x: 'A' if x<=80 else ('B' if x<=95 else 'C'))

families = sorted([f for f in df['FAMILY'].dropna().unique()])
stores = sorted([s for s in df['STORE'].dropna().unique()])

abc_table = item_agg[['RANK','ITEM','SKU','FAMILY','TOTAL_QTY','TOTAL_TO','PCT_TO','CUM_PCT','CLASS','AVG_DEMAND','STD_DEMAND','CV']].round(4).to_dict('records')
class_summary = item_agg.groupby('CLASS').agg(n_items=('ITEM','count'),total_to=('TOTAL_TO','sum'),total_qty=('TOTAL_QTY','sum'),avg_cv=('CV','mean')).reset_index().round(4).to_dict('records')

raw = {
    'kpis': {'total_revenue':round(total_revenue,2),'total_items':len(item_agg),'total_qty':int(item_agg['TOTAL_QTY'].sum()),'n_stores':len(stores),'n_families':len(families)},
    'abc_table': abc_table,
    'class_summary': class_summary,
    'pareto': item_agg[['RANK','ITEM','FAMILY','TOTAL_TO','PCT_TO','CUM_PCT','CLASS']].round(4).to_dict('records'),
    'families': families,
    'stores': stores
}
data_json = json.dumps(raw)

html = '''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>ABC Analysis Dashboard</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.5.1" integrity="sha384-jb8JQMbMoBUzgWatfe6COACi2ljcDdZQ2OxczGA3bGNeWe+6DChMTBJemed7ZnvJ" crossorigin="anonymous"></script>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
:root {
    --bg:#f0f2f5;--card:#fff;--hdr:#1a1a2e;--htxt:#fff;--text:#212529;--text2:#6c757d;
    --clA:#2563eb;--clB:#f59e0b;--clC:#9ca3af;--clA-bg:#dbeafe;--clB-bg:#fef3c7;--clC-bg:#f3f4f6;
    --green:#16a34a;--orange:#ea580c;--red:#dc2626;--gap:16px;--r:10px;
}
*{margin:0;padding:0;box-sizing:border-box;}
body{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;background:var(--bg);color:var(--text);}
.container{max-width:1440px;margin:0 auto;padding:var(--gap);}
header{background:var(--hdr);color:var(--htxt);padding:20px 28px;border-radius:var(--r);margin-bottom:var(--gap);display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;}
header h1{font-size:22px;font-weight:700;}
.subtitle{font-size:13px;opacity:.7;}
.controls{display:flex;gap:12px;align-items:center;flex-wrap:wrap;}
.controls label{font-size:12px;color:rgba(255,255,255,.6);}
.controls select{padding:6px 12px;border:1px solid rgba(255,255,255,.2);border-radius:6px;background:rgba(255,255,255,.1);color:#fff;font-size:13px;cursor:pointer;}
.controls select option{background:#1a1a2e;color:#fff;}
.btn-refresh{padding:8px 18px;border:none;border-radius:6px;font-size:13px;font-weight:600;cursor:pointer;display:flex;align-items:center;gap:6px;transition:all .2s;}
.btn-upload{background:rgba(255,255,255,.15);color:#fff;border:1px dashed rgba(255,255,255,.4);}
.btn-upload:hover{background:rgba(255,255,255,.25);}
.btn-export{background:#16a34a;color:#fff;}
.btn-export:hover{background:#15803d;}
#file-input{display:none;}
.refresh-banner{background:#dbeafe;border:1px solid #93c5fd;border-radius:var(--r);padding:14px 20px;margin-bottom:var(--gap);display:none;align-items:center;justify-content:space-between;gap:12px;font-size:14px;color:#1e40af;}
.refresh-banner.show{display:flex;}
.refresh-banner .close-banner{background:none;border:none;font-size:18px;cursor:pointer;color:#1e40af;}
.kpi-row{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:var(--gap);margin-bottom:var(--gap);}
.kpi{background:var(--card);border-radius:var(--r);padding:20px 24px;box-shadow:0 1px 3px rgba(0,0,0,.06);}
.kpi-label{font-size:12px;color:var(--text2);text-transform:uppercase;letter-spacing:.5px;margin-bottom:4px;}
.kpi-val{font-size:26px;font-weight:700;}
.kpi-sub{font-size:12px;color:var(--text2);margin-top:2px;}
.row{display:grid;gap:var(--gap);margin-bottom:var(--gap);}
.row-2{grid-template-columns:2fr 1fr;} .row-2e{grid-template-columns:1fr 1fr;} .row-1{grid-template-columns:1fr;}
.card{background:var(--card);border-radius:var(--r);padding:20px 24px;box-shadow:0 1px 3px rgba(0,0,0,.06);}
.card h3{font-size:14px;font-weight:600;margin-bottom:14px;} .card canvas{max-height:340px;}
.badge{display:inline-block;padding:2px 10px;border-radius:12px;font-size:11px;font-weight:700;}
.badge-A{background:var(--clA-bg);color:var(--clA);} .badge-B{background:var(--clB-bg);color:var(--clB);} .badge-C{background:var(--clC-bg);color:var(--clC);}
.summary-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin-bottom:18px;}
.summary-card{border-radius:8px;padding:16px;text-align:center;}
.summary-card.A{background:var(--clA-bg);border-left:4px solid var(--clA);}
.summary-card.B{background:var(--clB-bg);border-left:4px solid var(--clB);}
.summary-card.C{background:var(--clC-bg);border-left:4px solid var(--clC);}
.sc-class{font-size:20px;font-weight:800;} .sc-label{font-size:11px;color:var(--text2);text-transform:uppercase;} .sc-val{font-size:16px;font-weight:600;}
table{width:100%;border-collapse:collapse;font-size:13px;}
thead th{text-align:left;padding:10px 12px;border-bottom:2px solid #dee2e6;color:var(--text2);font-weight:600;font-size:11px;text-transform:uppercase;letter-spacing:.5px;cursor:pointer;user-select:none;white-space:nowrap;}
thead th:hover{color:var(--text);background:#f8f9fa;}
tbody td{padding:9px 12px;border-bottom:1px solid #f0f0f0;} tbody tr:hover{background:#f8f9fa;}
.search-box{width:100%;padding:8px 14px;border:1px solid #ddd;border-radius:6px;font-size:13px;margin-bottom:12px;}
.pagination{display:flex;justify-content:space-between;align-items:center;margin-top:12px;font-size:13px;color:var(--text2);}
.pagination button{padding:6px 14px;border:1px solid #ddd;border-radius:6px;background:#fff;cursor:pointer;font-size:13px;}
.pagination button:disabled{opacity:.4;cursor:default;}
.cv-bar{display:inline-block;height:8px;border-radius:4px;min-width:4px;}
footer{text-align:center;padding:16px;color:var(--text2);font-size:12px;}
.loading-overlay{position:fixed;top:0;left:0;width:100%;height:100%;background:rgba(0,0,0,.4);display:none;justify-content:center;align-items:center;z-index:999;}
.loading-overlay.show{display:flex;}
.loading-box{background:#fff;border-radius:12px;padding:32px 48px;text-align:center;box-shadow:0 8px 32px rgba(0,0,0,.2);}
.spinner{width:40px;height:40px;border:4px solid #e5e7eb;border-top:4px solid var(--clA);border-radius:50%;animation:spin 1s linear infinite;margin:0 auto 12px;}
@keyframes spin{to{transform:rotate(360deg)}}
@media(max-width:900px){.row-2,.row-2e{grid-template-columns:1fr;}.summary-grid{grid-template-columns:1fr;}}
@media print{.controls{display:none;}}
</style>
</head>
<body>

<div class="loading-overlay" id="loading"><div class="loading-box"><div class="spinner"></div><div id="loading-msg">Processing data...</div></div></div>

<div class="container">
<header>
    <div><h1>ABC Analysis Dashboard</h1><div class="subtitle">Sales Transactions — Turnover & Demand Variability</div></div>
    <div class="controls">
        <div><label>Family</label><br><select id="f-family" onchange="D.filter()"><option value="all">All Families</option></select></div>
        <button class="btn-refresh btn-upload" onclick="document.getElementById('file-input').click()">&#128194; Upload New Data</button>
        <input type="file" id="file-input" accept=".xlsx,.xls,.csv" onchange="D.handleFileUpload(event)">
        <button class="btn-refresh btn-export" onclick="D.exportCSV()">&#128229; Export ABC</button>
    </div>
</header>

<div class="refresh-banner" id="refresh-banner">
    <span id="banner-msg"></span>
    <button class="close-banner" onclick="this.parentElement.classList.remove('show')">&times;</button>
</div>

<section class="kpi-row" id="kpis"></section>
<section class="summary-grid" id="class-summary"></section>

<div class="row row-2">
    <div class="card"><h3>Pareto Chart — Cumulative Turnover</h3><canvas id="paretoChart"></canvas></div>
    <div class="card"><h3>Turnover Contribution by Class</h3><canvas id="donutTO"></canvas></div>
</div>
<div class="row row-2e">
    <div class="card"><h3>Demand Variability by ABC Class (CV Distribution)</h3><canvas id="cvChart"></canvas></div>
    <div class="card"><h3>Turnover by Family & Class</h3><canvas id="familyChart"></canvas></div>
</div>

<div class="row row-1">
    <div class="card">
        <h3>Item-Level ABC Detail</h3>
        <input class="search-box" id="tbl-search" placeholder="Search by item, SKU or family..." oninput="D.renderTable()">
        <div id="table-container"></div>
        <div class="pagination" id="pagination"></div>
    </div>
</div>

<footer>ABC Analysis Dashboard — Data refreshed: <span id="data-ts"></span></footer>
</div>

<script>
const INITIAL_DATA = ''' + data_json + ''';

function processRawRows(rows) {
    // rows: array of {SKU,ITEM,FAMILY,CATEGORY,STORE,DAY,QTY,TO}
    // Aggregate by ITEM
    const itemMap = {};
    const dailyMap = {}; // ITEM -> [{qty}]
    rows.forEach(r => {
        const item = r.ITEM || r.Item || r.item || '';
        const sku = r.SKU || r.Sku || r.sku || '';
        const family = r.FAMILY || r.Family || r.family || '';
        const store = r.STORE || r.Store || r.store || '';
        const day = r.DAY || r.Day || r.day || 0;
        const qty = parseFloat(r.QTY || r.Qty || r.qty || 0) || 0;
        const to = parseFloat(r.TO || r.To || r.to || r.TURNOVER || r.Turnover || 0) || 0;
        if (!item) return;
        if (!itemMap[item]) itemMap[item] = {ITEM:item,SKU:sku,FAMILY:family,TOTAL_QTY:0,TOTAL_TO:0,dailyQtys:[]};
        itemMap[item].TOTAL_QTY += qty;
        itemMap[item].TOTAL_TO += to;
        const dkey = item+'|'+store+'|'+day;
        if (!dailyMap[dkey]) dailyMap[dkey] = {item, qty:0};
        dailyMap[dkey].qty += qty;
    });

    // Compute CV per item
    const itemDailies = {};
    Object.values(dailyMap).forEach(d => {
        if (!itemDailies[d.item]) itemDailies[d.item] = [];
        itemDailies[d.item].push(d.qty);
    });
    Object.keys(itemMap).forEach(item => {
        const vals = itemDailies[item] || [0];
        const mean = vals.reduce((a,b)=>a+b,0)/vals.length;
        const std = Math.sqrt(vals.reduce((s,v)=>s+(v-mean)**2,0)/vals.length);
        itemMap[item].AVG_DEMAND = mean;
        itemMap[item].STD_DEMAND = std;
        itemMap[item].CV = mean > 0 ? std/mean : 0;
    });

    let items = Object.values(itemMap).sort((a,b)=>b.TOTAL_TO-a.TOTAL_TO);
    const totalRev = items.reduce((s,r)=>s+r.TOTAL_TO,0);
    let cum = 0;
    items.forEach((r,i) => {
        r.PCT_TO = totalRev > 0 ? r.TOTAL_TO/totalRev*100 : 0;
        cum += r.PCT_TO;
        r.CUM_PCT = cum;
        r.CLASS = cum<=80?'A':cum<=95?'B':'C';
        r.RANK = i+1;
        delete r.dailyQtys;
    });

    const families = [...new Set(items.map(r=>r.FAMILY).filter(Boolean))].sort();
    const stores = [...new Set(rows.map(r=>r.STORE||r.Store||r.store||'').filter(Boolean))].sort();
    const classSummary = ['A','B','C'].map(c => {
        const cl = items.filter(r=>r.CLASS===c);
        return {CLASS:c, n_items:cl.length, total_to:cl.reduce((s,r)=>s+r.TOTAL_TO,0), total_qty:cl.reduce((s,r)=>s+r.TOTAL_QTY,0), avg_cv:cl.length>0?cl.reduce((s,r)=>s+r.CV,0)/cl.length:0};
    });

    return {
        kpis:{total_revenue:Math.round(totalRev*100)/100,total_items:items.length,total_qty:items.reduce((s,r)=>s+r.TOTAL_QTY,0),n_stores:stores.length,n_families:families.length},
        abc_table: items,
        pareto: items.map(r=>({RANK:r.RANK,ITEM:r.ITEM,FAMILY:r.FAMILY,TOTAL_TO:r.TOTAL_TO,PCT_TO:r.PCT_TO,CUM_PCT:r.CUM_PCT,CLASS:r.CLASS})),
        class_summary: classSummary,
        families, stores
    };
}

class Dashboard {
    constructor(raw) {
        this.raw = raw;
        this.filtered = raw;
        this.charts = {};
        this.sortCol='RANK'; this.sortDir='asc'; this.page=0; this.pageSize=30;
        this.initFilters();
        this.render();
        document.getElementById('data-ts').textContent = new Date().toLocaleString();
    }

    showBanner(msg, type) {
        const b = document.getElementById('refresh-banner');
        const m = document.getElementById('banner-msg');
        m.textContent = msg;
        b.style.background = type==='success'?'#dcfce7':'#dbeafe';
        b.style.borderColor = type==='success'?'#86efac':'#93c5fd';
        m.style.color = type==='success'?'#166534':'#1e40af';
        b.classList.add('show');
    }

    handleFileUpload(event) {
        const file = event.target.files[0];
        if (!file) return;
        const ext = file.name.split('.').pop().toLowerCase();
        document.getElementById('loading').classList.add('show');
        document.getElementById('loading-msg').textContent = 'Processing ' + file.name + '...';

        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                let rows;
                if (ext === 'csv') {
                    const text = e.target.result;
                    const wb = XLSX.read(text, {type:'string'});
                    rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
                } else {
                    const data = new Uint8Array(e.target.result);
                    const wb = XLSX.read(data, {type:'array'});
                    rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
                }

                this.raw = processRawRows(rows);
                this.filtered = this.raw;
                this.page = 0;

                // Rebuild family filter
                const sel = document.getElementById('f-family');
                sel.innerHTML = '<option value="all">All Families</option>';
                this.raw.families.forEach(f => { const o=document.createElement('option'); o.value=f; o.textContent=f; sel.appendChild(o); });

                this.render();
                document.getElementById('data-ts').textContent = new Date().toLocaleString();
                this.showBanner('Data refreshed from ' + file.name + ' — ' + rows.length.toLocaleString() + ' rows processed, ' + this.raw.kpis.total_items + ' items classified.', 'success');
            } catch(err) {
                alert('Error processing file: ' + err.message);
            }
            document.getElementById('loading').classList.remove('show');
            event.target.value = '';
        };
        if (ext === 'csv') reader.readAsText(file);
        else reader.readAsArrayBuffer(file);
    }

    exportCSV() {
        const items = this.filtered.abc_table;
        const headers = ['Rank','Item','SKU','Family','Class','Total Qty','Total Turnover','% Revenue','Cumulative %','Avg Demand','Std Demand','CV'];
        const csvRows = [headers.join(',')];
        items.forEach(r => {
            csvRows.push([r.RANK,r.ITEM,r.SKU,r.FAMILY,r.CLASS,r.TOTAL_QTY,r.TOTAL_TO.toFixed(2),r.PCT_TO.toFixed(4),r.CUM_PCT.toFixed(2),(r.AVG_DEMAND||0).toFixed(2),(r.STD_DEMAND||0).toFixed(2),(r.CV||0).toFixed(3)].join(','));
        });
        const blob = new Blob([csvRows.join('\\n')], {type:'text/csv'});
        const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = 'abc_analysis_export.csv'; a.click();
    }

    initFilters() {
        const sel = document.getElementById('f-family');
        this.raw.families.forEach(f => { const o=document.createElement('option'); o.value=f; o.textContent=f; sel.appendChild(o); });
    }

    filter() {
        const fam = document.getElementById('f-family').value;
        let items = this.raw.abc_table;
        if (fam !== 'all') items = items.filter(r=>r.FAMILY===fam);
        items = [...items].sort((a,b)=>b.TOTAL_TO-a.TOTAL_TO);
        const total = items.reduce((s,r)=>s+r.TOTAL_TO,0);
        let cum = 0;
        items.forEach((r,i) => {
            r.PCT_TO = total>0?r.TOTAL_TO/total*100:0;
            cum += r.PCT_TO; r.CUM_PCT = cum;
            r.CLASS = cum<=80?'A':cum<=95?'B':'C'; r.RANK = i+1;
        });
        this.filtered = {
            ...this.raw,
            abc_table: items,
            pareto: items.map(r=>({RANK:r.RANK,ITEM:r.ITEM,FAMILY:r.FAMILY,TOTAL_TO:r.TOTAL_TO,PCT_TO:r.PCT_TO,CUM_PCT:r.CUM_PCT,CLASS:r.CLASS})),
            kpis: {total_revenue:Math.round(items.reduce((s,r)=>s+r.TOTAL_TO,0)*100)/100,total_items:items.length,total_qty:items.reduce((s,r)=>s+r.TOTAL_QTY,0),n_stores:this.raw.kpis.n_stores,n_families:fam==='all'?this.raw.kpis.n_families:1},
            class_summary:['A','B','C'].map(c=>{const cl=items.filter(r=>r.CLASS===c);return{CLASS:c,n_items:cl.length,total_to:Math.round(cl.reduce((s,r)=>s+r.TOTAL_TO,0)*100)/100,total_qty:cl.reduce((s,r)=>s+r.TOTAL_QTY,0),avg_cv:cl.length>0?cl.reduce((s,r)=>s+(r.CV||0),0)/cl.length:0};})
        };
        this.page = 0;
        this.render();
    }

    render() { this.renderKPIs(); this.renderClassSummary(); this.renderPareto(); this.renderDonut(); this.renderCV(); this.renderFamily(); this.renderTable(); }

    fmt(v,t) {
        if(t==='currency') return v>=1e6?'$'+(v/1e6).toFixed(1)+'M':v>=1e3?'$'+(v/1e3).toFixed(1)+'K':'$'+v.toFixed(0);
        if(t==='pct') return v.toFixed(1)+'%';
        return v.toLocaleString();
    }

    renderKPIs() {
        const k = this.filtered.kpis, cs = this.filtered.class_summary;
        const aI = cs.find(c=>c.CLASS==='A')?.n_items||0;
        document.getElementById('kpis').innerHTML =
            `<div class="kpi"><div class="kpi-label">Total Revenue</div><div class="kpi-val">${this.fmt(k.total_revenue,'currency')}</div></div>
            <div class="kpi"><div class="kpi-label">Total Items</div><div class="kpi-val">${k.total_items.toLocaleString()}</div></div>
            <div class="kpi"><div class="kpi-label">Total Quantity Sold</div><div class="kpi-val">${k.total_qty.toLocaleString()}</div></div>
            <div class="kpi"><div class="kpi-label">Class A Items</div><div class="kpi-val">${aI}</div><div class="kpi-sub">${k.total_items>0?(aI/k.total_items*100).toFixed(1):0}% of items drive ~80% revenue</div></div>
            <div class="kpi"><div class="kpi-label">Stores</div><div class="kpi-val">${k.n_stores}</div></div>`;
    }

    renderClassSummary() {
        const cs = this.filtered.class_summary;
        const tTO = cs.reduce((s,c)=>s+c.total_to,0), tI = cs.reduce((s,c)=>s+c.n_items,0);
        document.getElementById('class-summary').innerHTML = cs.map(c => {
            const pTO = tTO>0?(c.total_to/tTO*100).toFixed(1):0, pI = tI>0?(c.n_items/tI*100).toFixed(1):0;
            return `<div class="summary-card ${c.CLASS}"><div class="sc-class">${c.CLASS}</div><div class="sc-val">${c.n_items} items (${pI}%)</div><div class="sc-label">Turnover share</div><div class="sc-val">${pTO}%</div><div class="sc-label">Avg CV</div><div class="sc-val">${c.avg_cv?.toFixed(2)||'—'}</div></div>`;
        }).join('');
    }

    renderPareto() {
        const p = this.filtered.pareto;
        if(this.charts.pareto) this.charts.pareto.destroy();
        const colors = p.map(r=>r.CLASS==='A'?'rgba(37,99,235,.75)':r.CLASS==='B'?'rgba(245,158,11,.75)':'rgba(156,163,175,.6)');
        this.charts.pareto = new Chart(document.getElementById('paretoChart').getContext('2d'), {
            type:'bar', data:{labels:p.map(r=>r.ITEM),datasets:[
                {type:'bar',label:'% Turnover',data:p.map(r=>r.PCT_TO),backgroundColor:colors,borderWidth:0,barPercentage:1,categoryPercentage:1,yAxisID:'y',order:2},
                {type:'line',label:'Cumulative %',data:p.map(r=>r.CUM_PCT),borderColor:'#dc2626',borderWidth:2.5,pointRadius:0,pointHoverRadius:4,fill:false,yAxisID:'y2',order:1}
            ]},
            options:{responsive:true,maintainAspectRatio:false,animation:false,interaction:{mode:'index',intersect:false},
                plugins:{legend:{position:'top',labels:{usePointStyle:true,padding:16}},tooltip:{callbacks:{title:c=>c[0]?.label||'',label:c=>c.dataset.label+': '+c.parsed.y.toFixed(2)+'%'}}},
                scales:{x:{display:false},y:{position:'left',title:{display:true,text:'% of Turnover'},beginAtZero:true},y2:{position:'right',title:{display:true,text:'Cumulative %'},min:0,max:105,grid:{drawOnChartArea:false},ticks:{callback:v=>v+'%'}}}}
        });
    }

    renderDonut() {
        const cs = this.filtered.class_summary;
        if(this.charts.donut) this.charts.donut.destroy();
        this.charts.donut = new Chart(document.getElementById('donutTO').getContext('2d'), {
            type:'doughnut', data:{labels:cs.map(c=>'Class '+c.CLASS+' ('+c.n_items+' items)'),datasets:[{data:cs.map(c=>Math.round(c.total_to)),backgroundColor:['rgba(37,99,235,.8)','rgba(245,158,11,.8)','rgba(156,163,175,.7)'],borderColor:'#fff',borderWidth:3}]},
            options:{responsive:true,maintainAspectRatio:false,cutout:'58%',plugins:{legend:{position:'bottom',labels:{usePointStyle:true,padding:14}},tooltip:{callbacks:{label:c=>{const t=c.dataset.data.reduce((a,b)=>a+b,0);return c.label+': $'+c.parsed.toLocaleString()+' ('+(c.parsed/t*100).toFixed(1)+'%)'}}}}}
        });
    }

    renderCV() {
        const items = this.filtered.abc_table;
        const buckets=[0,.5,1,1.5,2,2.5,3,100], labels=['0-0.5','0.5-1','1-1.5','1.5-2','2-2.5','2.5-3','3+'];
        const ds = ['A','B','C'].map((c,ci)=>{
            const cvs=items.filter(r=>r.CLASS===c).map(r=>r.CV||0);
            return{label:'Class '+c,data:labels.map((_,bi)=>cvs.filter(v=>v>=buckets[bi]&&v<buckets[bi+1]).length),
                backgroundColor:['rgba(37,99,235,.65)','rgba(245,158,11,.65)','rgba(156,163,175,.55)'][ci],
                borderColor:['#2563eb','#f59e0b','#9ca3af'][ci],borderWidth:1,borderRadius:3};
        });
        if(this.charts.cv) this.charts.cv.destroy();
        this.charts.cv = new Chart(document.getElementById('cvChart').getContext('2d'), {
            type:'bar', data:{labels,datasets:ds},
            options:{responsive:true,maintainAspectRatio:false,animation:false,plugins:{legend:{position:'top',labels:{usePointStyle:true,padding:14}},tooltip:{mode:'index',intersect:false}},scales:{x:{title:{display:true,text:'Coefficient of Variation (CV)'}},y:{title:{display:true,text:'Number of Items'},beginAtZero:true}}}
        });
    }

    renderFamily() {
        const items = this.filtered.abc_table;
        const fams = [...new Set(items.map(r=>r.FAMILY).filter(Boolean))].sort();
        const ds = ['A','B','C'].map((c,ci)=>({label:'Class '+c,data:fams.map(f=>Math.round(items.filter(r=>r.FAMILY===f&&r.CLASS===c).reduce((s,r)=>s+r.TOTAL_TO,0))),
            backgroundColor:['rgba(37,99,235,.75)','rgba(245,158,11,.75)','rgba(156,163,175,.65)'][ci],borderRadius:3}));
        if(this.charts.family) this.charts.family.destroy();
        this.charts.family = new Chart(document.getElementById('familyChart').getContext('2d'), {
            type:'bar', data:{labels:fams,datasets:ds},
            options:{responsive:true,maintainAspectRatio:false,animation:false,plugins:{legend:{position:'top',labels:{usePointStyle:true,padding:14}},tooltip:{mode:'index',intersect:false,callbacks:{label:c=>'Class '+['A','B','C'][c.datasetIndex]+': $'+c.parsed.y.toLocaleString()}}},scales:{x:{stacked:true,title:{display:true,text:'Product Family'}},y:{stacked:true,title:{display:true,text:'Turnover ($)'},beginAtZero:true,ticks:{callback:v=>v>=1e3?'$'+(v/1e3).toFixed(0)+'K':'$'+v}}}}
        });
    }

    renderTable() {
        const q = (document.getElementById('tbl-search').value||'').toLowerCase();
        let items = this.filtered.abc_table;
        if(q) items = items.filter(r=>(r.ITEM+' '+r.SKU+' '+(r.FAMILY||'')).toLowerCase().includes(q));
        items = [...items].sort((a,b)=>{let av=a[this.sortCol],bv=b[this.sortCol];if(typeof av==='string') return this.sortDir==='asc'?av.localeCompare(bv):bv.localeCompare(av);return this.sortDir==='asc'?av-bv:bv-av;});
        const total=items.length, pages=Math.ceil(total/this.pageSize);
        if(this.page>=pages) this.page=Math.max(0,pages-1);
        const start=this.page*this.pageSize, slice=items.slice(start,start+this.pageSize);
        const cols=[['RANK','Rank'],['ITEM','Item'],['SKU','SKU'],['FAMILY','Family'],['CLASS','Class'],['TOTAL_QTY','Total Qty'],['TOTAL_TO','Turnover'],['PCT_TO','% Revenue'],['CUM_PCT','Cum %'],['CV','CV (Variability)']];
        const arrow = c => this.sortCol===c?(this.sortDir==='asc'?' &#9650;':' &#9660;'):'';
        let html = '<table><thead><tr>';
        cols.forEach(([k,l])=>{ html+=`<th onclick="D.sort('${k}')">${l}${arrow(k)}</th>`; });
        html += '</tr></thead><tbody>';
        slice.forEach(r=>{
            const cvC=(r.CV||0)<1?'var(--green)':(r.CV||0)<2?'var(--orange)':'var(--red)', cvW=Math.min((r.CV||0)/3*100,100);
            html+=`<tr><td>${r.RANK}</td><td>${r.ITEM}</td><td>${r.SKU}</td><td>${r.FAMILY||'—'}</td><td><span class="badge badge-${r.CLASS}">${r.CLASS}</span></td><td>${r.TOTAL_QTY.toLocaleString()}</td><td>$${r.TOTAL_TO.toLocaleString(undefined,{minimumFractionDigits:2})}</td><td>${r.PCT_TO.toFixed(2)}%</td><td>${r.CUM_PCT.toFixed(1)}%</td><td>${(r.CV||0).toFixed(2)} <span class="cv-bar" style="width:${cvW}px;background:${cvC}"></span></td></tr>`;
        });
        html += '</tbody></table>';
        document.getElementById('table-container').innerHTML = html;
        document.getElementById('pagination').innerHTML = `<span>Showing ${start+1}–${Math.min(start+this.pageSize,total)} of ${total} items</span><div><button onclick="D.prevPage()" ${this.page===0?'disabled':''}>Previous</button> <button onclick="D.nextPage()" ${this.page>=pages-1?'disabled':''}>Next</button></div>`;
    }

    sort(col){if(this.sortCol===col)this.sortDir=this.sortDir==='asc'?'desc':'asc';else{this.sortCol=col;this.sortDir=col==='RANK'?'asc':'desc';}this.renderTable();}
    prevPage(){this.page=Math.max(0,this.page-1);this.renderTable();}
    nextPage(){this.page++;this.renderTable();}
}

const D = new Dashboard(INITIAL_DATA);
</script>
</body>
</html>'''

with open('/sessions/eager-serene-cerf/mnt/outputs/abc_dashboard.html', 'w') as f:
    f.write(html)
print(f"Dashboard v2 written: {len(html)} chars")
