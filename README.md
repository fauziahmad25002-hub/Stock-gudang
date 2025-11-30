<!doctype html>
<html lang="id">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>Stock Gudang — GitHub Pages Version</title>
<style>
body{font-family:Inter,system-ui,Segoe UI,Roboto,Arial;background:#f6f9fc;margin:0;padding:12px;color:#0b1720}
.wrap{max-width:1200px;margin:0 auto}
.header{display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;margin-bottom:6px}
.header-left{font-weight:700}
.header-right a{font-size:13px;color:#0b63b7;font-weight:600;text-decoration:none}
h1{font-size:18px;margin:4px 0 6px}
.table-wrap{overflow-x:auto}
table{width:100%;border-collapse:collapse;background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 2px 6px rgba(8,20,40,0.06)}
thead th{background:#f3f7ff;color:#0b1720;font-weight:700;padding:6px;font-size:12px;text-align:left;border-bottom:1px solid #e6eef6}
td{padding:4px;font-size:12px;vertical-align:middle}
input[type="number"], input[type="text"]{box-sizing:border-box;border-radius:6px}
input.big-num.qty-large{width:90px;font-size:14px;padding:4px 6px;text-align:right;border:1px solid #bcd4f5}
input.small-num{width:60px;font-size:13px;padding:3px 5px;text-align:right;border:1px solid #bcd4f5}
input.text-remark{width:120px;font-size:13px;padding:4px 6px;border:1px solid #bcd4f5;text-align:left}
.mono{font-family:ui-monospace,Menlo,Monaco,"Roboto Mono",monospace}
.right{text-align:right}
tfoot td{background:#fbfdff;font-weight:700;padding:6px;border-top:2px solid #e6eef6;font-size:12px}
.btn{background:#0b63b7;color:#fff;border:0;padding:8px 10px;border-radius:8px;cursor:pointer;font-size:14px}
.btn.large{padding:10px 14px;font-size:16px;border-radius:10px}
.variance-positive{color:green;font-weight:700}
.variance-negative{color:red;font-weight:700}
/* Lebar Nama Produk lebih nyaman baca */
td:nth-child(3){min-width:240px;}
/* Kolom CTN lebih sempit */
thead th:nth-child(4), td:nth-child(4){width:50px;text-align:right}
/* Kotak untuk Qty Ending */
td.ending-box{border:1px solid #bcd4f5;background:#eef3fc;text-align:right;padding:4px;}
.toolbar{margin-bottom:8px}
</style>
</head>
<body>
<div class="wrap">
  <div class="header">
    <div class="header-left">FMCG DPC - Indramayu</div>
    <div class="header-right"><a href="https://wa.me/6287795275507" target="_blank">Created By. A. Fauzi</a></div>
  </div>
  <h1># Stock Gudang — Input Manual</h1>
  <div class="toolbar">
    <button id="exportExcel" class="btn large">📥 Export Excel</button>
    <input type="file" id="importCSV" style="margin-left:10px"/>
    <span id="currentDateTime" style="margin-left:10px;font-weight:600"></span>
  </div>
  <div class="table-wrap">
    <table>
      <thead>
        <tr>
          <th>#</th><th>SKU</th><th>Nama Produk</th><th>CTN</th>
          <th>Qty WMS</th><th>Qty Actual</th><th>CTN</th><th>Pcs/Renceng</th>
          <th>Additional</th><th>UnloadfrVan</th>
          <th>Qty Ending (pcs)</th><th>Ending Conv</th>
          <th>Variance (pcs)</th><th>Variance Conv</th>
          <th>Reconcile</th><th>Remark</th>
        </tr>
      </thead>
      <tbody id="tbody"></tbody>
      <tfoot>
        <tr>
          <td colspan="8" class="right">Total Additional / UnloadfrVan (pcs):</td>
          <td id="total-add" class="right mono">0</td>
          <td id="total-unload" class="right mono">0</td>
          <td colspan="6"></td>
        </tr>
      </tfoot>
    </table>
  </div>
</div>

<script>
// ==== DATA ====
const ROWS_DEF=[
  {sku:'100238',name:'ABC Kecap MNS PCH 250G',pack:24,type:'abc'},
  {sku:'101003',name:'ABC Kecap Hitam MNS PCH 62G',pack:60,type:'abc'},
  {sku:'150327',name:'ABC Sambal Asli RCG 14X36 8G',pack:504,type:'abc'},
  {sku:'150365',name:'ABC SAM TERASI SCT 18G',pack:10,type:'abc'},
  {sku:'150374',name:'ABC Sambal Extra Pedas BTL 130ML',pack:48,type:'abc'},
  {sku:'100240',name:'ABC Kecap MNS PCH 62G',pack:48,type:'abc'},
  {sku:'100265',name:'ABC KCP MNS SCT 18G',pack:288,type:'100265'},
  {sku:'150340',name:'ABC Sambal Extra Pedas RCG 15G',pack:30,type:'abc'},
  {sku:'MET1000025',name:'MATERAI',pack:1,type:'materai'},
  {sku:'ED1STDCRIT01',name:'Cricket Standard',pack:500,type:'cricket'},
  {sku:'ED1FCICRIT01',name:'Cricket Circus',pack:500,type:'cricket'},
  {sku:'ED1FINCRIT01',name:'Cricket Fusion',pack:500,type:'cricket'},
  {sku:'ED1GLDCRIT01',name:'Cricket Black Gold',pack:500,type:'cricket'},
  {sku:'EDFROCRIT01',name:'Cricket Frosted',pack:500,type:'cricket'}
];
const CTN_100265=288,RENCENG_100265=24,CRICKET_BIG=500,CRICKET_SMALL=25;

let rows=ROWS_DEF.map(r=>({...r,qtyWMS:'',qtyActual:'',additional:'',unload:'',ending:0,ctn:0,rem:0,endingConv:'',variance:0,varianceConv:'',reconcile:'',remark:''}));

const tbody=document.getElementById('tbody');
const totalAddEl=document.getElementById('total-add');
const totalUnloadEl=document.getElementById('total-unload');

function render(){
  tbody.innerHTML='';
  rows.forEach((r,i)=>{
    const tr=document.createElement('tr');
    tr.innerHTML=`
      <td class="mono">${i+1}</td>
      <td class="mono">${r.sku}</td>
      <td>${r.name}</td>
      <td class="right">${r.pack>0?r.pack+' pcs':'-'}</td>
      <td><input type="number" min="0" max="100000" step="1" data-row="${i}" data-field="qtyWMS" class="big-num qty-large" value="${r.qtyWMS}"></td>
      <td><input type="number" min="0" max="100000" step="1" data-row="${i}" data-field="qtyActual" class="big-num qty-large" value="${r.qtyActual}"></td>
      <td class="right mono" id="ctn-${i}">${r.ctn}</td>
      <td class="right mono" id="rem-${i}">${r.rem}</td>
      <td><input type="number" min="0" max="1000" step="1" data-row="${i}" data-field="additional" class="small-num" value="${r.additional}"></td>
      <td><input type="number" min="0" max="1000" step="1" data-row="${i}" data-field="unload" class="small-num" value="${r.unload}"></td>
      <td class="ending-box mono" id="ending-${i}">${r.ending}</td>
      <td class="mono" id="endingConv-${i}">${r.endingConv}</td>
      <td class="mono" id="variance-${i}">${r.variance}</td>
      <td class="mono" id="varianceConv-${i}">${r.varianceConv}</td>
      <td><input type="number" step="1" data-row="${i}" data-field="reconcile" class="small-num" value="${r.reconcile}"></td>
      <td><input type="text" data-row="${i}" data-field="remark" class="text-remark" value="${r.remark}"></td>
    `;
    tbody.appendChild(tr);
  });
  tbody.querySelectorAll('input').forEach(inp=>{inp.addEventListener('input',onInput);});
  computeAll();
}

function convPack(ending,pack,type){
  if(type==='100265'){
    const ctn=Math.floor(ending/CTN_100265);
    const remPcs=ending%CTN_100265;
    const renc=Math.floor(remPcs/RENCENG_100265);
    const pcs=remPcs%RENCENG_100265;
    return {ctn,rem:`${renc} r + ${pcs} pcs`,conv:`${ctn} CTN + ${renc} renceng + ${pcs} pcs`};
  } else if(type==='cricket'){
    const big=Math.floor(ending/CRICKET_BIG);
    const remBig=ending%CRICKET_BIG;
    const small=Math.floor(remBig/CRICKET_SMALL);
    const pcs=remBig%CRICKET_SMALL;
    return {ctn:big,rem:`${small} small + ${pcs} pcs`,conv:`${big} big + ${small} small + ${pcs} pcs`};
  } else{
    const box=Math.floor(ending/pack);
    const pcs=ending%pack;
    return {ctn:box,rem:`${pcs} pcs`,conv:`${box} box + ${pcs} pcs`};
  }
}

function onInput(e){
  const idx=Number(e.target.dataset.row);
  const field=e.target.dataset.field;
  rows[idx][field]=e.target.value||'';
  computeRow(idx);
  updateTotals();
}

function computeAll(){rows.forEach((_,i)=>computeRow(i));updateTotals();}

function computeRow(i){
  const r=rows[i];
  const qtyActualNum=Number(r.qtyActual)||0;
  const unloadNum=Number(r.unload)||0;
  const additionalNum=Number(r.additional)||0;
  const qtyWMSNum=Number(r.qtyWMS)||0;
  const reconcileNum=Number(r.reconcile)||0;

  let ending = qtyActualNum + unloadNum - additionalNum;
  if(reconcileNum>=0){ ending -= reconcileNum; } else { ending += Math.abs(reconcileNum); }
  r.ending = Math.max(0, ending);

  const conv=convPack(r.ending,r.pack,r.type);
  r.ctn=conv.ctn; r.rem=conv.rem; r.endingConv=conv.conv;

  r.variance = r.ending - qtyWMSNum;
  const varEl=document.getElementById(`variance-${i}`);
  const varConvEl=document.getElementById(`varianceConv-${i}`);
  if(r.variance<0){
    varEl.textContent=r.variance;
    varConvEl.textContent=`0 box - ${Math.abs(r.variance)} pcs`;
    varEl.className='mono variance-negative';
    varConvEl.className='variance-negative';
  } else{
    const vConv=convPack(r.variance,r.pack,r.type);
    r.varianceConv=vConv.conv;
    varEl.textContent=r.variance;
    varConvEl.textContent=r.varianceConv;
    varEl.className='mono variance-positive';
    varConvEl.className='variance-positive';
  }

  document.getElementById(`ending-${i}`).textContent=r.ending;
  document.getElementById(`endingConv-${i}`).textContent=r.endingConv;
  document.getElementById(`ctn-${i}`).textContent=r.ctn;
  document.getElementById(`rem-${i}`).textContent=r.rem;
}

function updateTotals(){
  const totalAdd=rows.reduce((s,r)=>s+Number(r.additional||0),0);
  const totalUnload=rows.reduce((s,r)=>s+Number(r.unload||0),0);
  totalAddEl.textContent=totalAdd;
  totalUnloadEl.textContent=totalUnload;
}

// Export CSV / Excel
document.getElementById('exportExcel').addEventListener('click',()=>{
  let csv='SKU,Nama Produk,Qty WMS,Qty Actual,Additional,UnloadfrVan,Qty Ending,Ending Conv,Variance,Variance Conv,Reconcile,Remark\n';
  rows.forEach(r=>{
    csv+=`${r.sku},"${r.name}",${r.qtyWMS||0},${r.qtyActual||0},${r.additional||0},${r.unload||0},${r.ending},${r.endingConv},${r.variance},${r.varianceConv},${r.reconcile||0},"${r.remark}"\n`;
  });
  const blob=new Blob([csv],{type:'text/csv'});
  const link=document.createElement('a');
  link.href=URL.createObjectURL(blob);
  link.download='StockGudang.csv';
  link.click();
});

// Import CSV (SKU + Qty WMS)
document.getElementById('importCSV').addEventListener('change',function(e){
  const file=e.target.files[0];
  if(!file) return;
  const reader=new FileReader();
  reader.onload=function(evt){
    const content=evt.target.result;
    const lines=content.split('\n').filter(l=>l.trim());
    lines.forEach(line=>{
      const [sku,qtyWMS]=line.split(',');
      const idx=rows.findIndex(r=>r.sku===sku.trim());
      if(idx>=0){ rows[idx].qtyWMS=qtyWMS.trim(); computeRow(idx); }
    });
    updateTotals();
  };
  reader.readAsText(file);
});

// Realtime date-time
function updateDateTime(){
  const now=new Date();
  const options={weekday:'long',day:'2-digit',month:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit',second:'2-digit'};
  document.getElementById('currentDateTime').textContent=now.toLocaleDateString('id-ID',options);
}
setInterval(updateDateTime,1000);
updateDateTime();

render();
</script>
</body>
</html>
