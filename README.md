<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>Mill Shift Log Sheet</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<style>
:root{--bg:#e9ecef;--bar:#fff;--ink:#111;--hdr:#e7e7e7;--btn:#1f3a5f;--btnink:#fff;--muted:#5b6672;--line:#d5dae0;--ok:#1b7a3d;--warn:#b45309}
@media (prefers-color-scheme:dark){:root{--bg:#1d2126;--bar:#2a2f36;--ink:#eee;--btn:#6d9bd6;--btnink:#10151b;--muted:#a3adb8;--line:#3a414a;--ok:#5fd08a;--warn:#f0b35a}}
html{color-scheme:light dark}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);font-family:Arial,Helvetica,sans-serif;color:#111;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}
.toolbar{background:var(--bar);color:var(--ink);position:sticky;top:0;z-index:5;border-bottom:1px solid var(--line);box-shadow:0 2px 8px #0002}
.tb1{display:flex;gap:10px 12px;align-items:center;flex-wrap:wrap;padding:10px 16px 6px}
.brand{margin-right:auto;min-width:200px}.bt{font-size:17px;font-weight:700;letter-spacing:.2px}.bs{font-size:11px;color:var(--muted);margin-top:1px}
.acts{display:flex;gap:6px;align-items:center;flex-wrap:wrap}
.sep{width:1px;align-self:stretch;min-height:22px;background:var(--line);margin:0 4px}
.chip{font-size:12px;font-weight:600;padding:4px 10px;border-radius:999px;border:1px solid currentColor;white-space:nowrap}
.chip.ok{color:var(--ok)}.chip.warn{color:var(--warn)}
.tabs{display:flex;gap:4px;padding:0 12px;overflow-x:auto}
button{font:inherit;font-size:13px;padding:8px 14px;border:0;border-radius:6px;background:var(--btn);color:var(--btnink);cursor:pointer;transition:filter .15s,background .15s}
button:hover{filter:brightness(1.12)}button:focus-visible{outline:2px solid var(--btn);outline-offset:2px}
button.alt{background:transparent;color:var(--ink);border:1px solid var(--line)}button.alt:hover{background:#8881;filter:none}
button.sm{padding:3px 8px;font-size:11px}
button.tab{background:transparent;color:var(--muted);border:0;border-bottom:3px solid transparent;border-radius:6px 6px 0 0;padding:10px 18px 9px;font-weight:600;font-size:14px;display:flex;align-items:center;gap:8px;white-space:nowrap}
button.tab:hover{background:#8881;color:var(--ink);filter:none}
button.tab.on{color:var(--ink);border-bottom-color:var(--btn);background:transparent}
.badge{font-size:11px;font-weight:700;min-width:20px;padding:1px 7px;border-radius:999px;background:var(--btn);color:var(--btnink);text-align:center}
body[data-v="rec"] .fo{display:none!important}
.rep h2{font-size:17px;text-align:left;padding-bottom:8px;border-bottom:2px solid var(--btn);margin-bottom:6px}
.rep thead th{position:sticky;top:0}
#rt tbody tr:nth-child(even) td{background:#f4f6f8}#rt tbody tr:hover td{background:#e8eef7}
.ctl{background:#f4f6f8;border:1px solid #dde2e8;border-radius:8px;padding:10px 12px}
.ctl label{font-size:12px;font-weight:600;display:flex;align-items:center;gap:6px}
.scroll{overflow-x:auto;padding:14px}
.view{display:none}.view.on{display:block}
.sheet{background:#fff;color:#111;width:1060px;margin:0 auto;padding:16px 18px 18px;box-shadow:0 2px 12px #0003}
h1,h2,h3{margin:0;text-align:center}
h1{font-size:20px}h2{font-size:15px;margin-top:2px}h3{font-size:14px;margin:2px 0 8px}
.top{display:grid;grid-template-columns:1.25fr 1fr 1fr;gap:12px;align-items:start;margin-bottom:8px;font-size:11px}
table{border-collapse:collapse;width:100%}
td,th{border:1px solid #111;padding:0;text-align:center;font-size:11px}
th{background:var(--hdr);padding:4px 2px;font-size:10.5px;color:#111}
.info td{height:26px}.info td.l{text-align:left;font-weight:700;padding-left:4px}
.meta{text-align:center;font-size:10px;line-height:1.5}.code{font-size:13px;font-weight:700}
input,select{width:100%;border:0;background:transparent;font:inherit;font-size:13px;text-align:center;padding:0 2px;height:32px;color:#111;outline:none;border-radius:0}
select{appearance:none;-webkit-appearance:none;cursor:pointer}
input[data-k="12"],input[data-k="13"]{font-size:12px;padding:0;white-space:nowrap;min-width:0}
input[data-k="12"]::-webkit-calendar-picker-indicator{width:9px;margin:0 1px 0 0;padding:0;flex:none}
input:focus,select:focus{background:#fff8c4}
input[readonly]{cursor:default}
textarea{display:block;width:100%;border:0;background:transparent;font:inherit;font-size:11px;line-height:1.25;padding:7px 6px 0;resize:none;overflow:hidden;height:27px;color:#111;outline:none;border-radius:0}
textarea:focus{background:#fff8c4}
#shift,#incharge{font-weight:700;font-size:14px}
input.rs{text-align:left;font-size:11px;padding-left:6px}
td.hr{font-weight:700;white-space:nowrap;padding:0 6px}
tr.tot td{background:var(--hdr);font-weight:700;font-size:13px;height:30px;color:#111}
tr.tot input{font-size:11px}
.sign{display:grid;grid-template-columns:1fr 1fr 1fr;gap:70px;margin-top:38px;font-weight:700;font-size:11px;text-align:center}
.sign div{border-top:1px solid #111;padding-top:3px}
.rep{max-width:1200px;margin:0 auto;background:#fff;color:#111;padding:16px 18px;box-shadow:0 2px 12px #0003}
.ctl{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin:10px 0}
.ctl select,.ctl input{width:auto;border:1px solid #888;height:32px;border-radius:4px;background:#fff;font-size:13px;padding:0 8px}
.rep td,.rep th{padding:4px 5px}.rep td.l{text-align:left}
.rep tr.tot td{font-size:12px}
.msg{font-size:12px;color:#2a6a2a;min-height:16px;margin:0 0 4px}
.hdr{display:flex;align-items:center;justify-content:center;gap:22px}
.logo{width:64px;height:64px;flex:none;display:block}.logo img,.logo svg{width:100%;height:100%;object-fit:contain;display:block}
@page{size:A4 landscape;margin:7mm}
@media print{
  html,body{background:#fff!important;padding:0}
  .toolbar,.noprint{display:none!important}
  .scroll{padding:0;overflow:visible}
  .sheet,.rep{width:100%;max-width:none;margin:0;padding:0;box-shadow:none}
  input,select{height:8.2mm}
  .logo{width:48px;height:48px}
  textarea{font-size:9px;padding:1.5mm 4px 0}
  input:focus,select:focus{background:transparent}
  *{-webkit-print-color-adjust:exact;print-color-adjust:exact}
}

/* ===== Screen-only professional theme (print, Excel and image export keep the original look) ===== */
@media screen{
body:not(.plain){--navy:#0f2a47;--navy2:#173d66;--steel:#2b6cb0;--amber:#f59e0b;--tint:#eaf1f9;background:linear-gradient(180deg,#e4ebf3,#eef2f7 260px);}
@media (prefers-color-scheme:dark){body:not(.plain){background:#10161d}}
body:not(.plain) .toolbar{background:linear-gradient(135deg,var(--navy),var(--navy2));color:#fff;border-bottom:0;box-shadow:0 3px 14px #0006}
body:not(.plain) .bt{color:#fff;font-size:18px;letter-spacing:.4px}
body:not(.plain) .bs{color:#a9bfd8}
body:not(.plain) .toolbar .sep{background:#ffffff33}
body:not(.plain) .toolbar button{background:var(--steel);color:#fff;border:1px solid transparent;box-shadow:0 1px 2px #0004}
body:not(.plain) .toolbar button:hover{background:#3b82c9;filter:none}
body:not(.plain) .toolbar #bSave{background:var(--amber);color:#1b1300;font-weight:700}
body:not(.plain) .toolbar #bSave:hover{background:#fbb62e}
body:not(.plain) .toolbar button.alt{background:#ffffff12;color:#e8f0fa;border:1px solid #ffffff40;box-shadow:none}
body:not(.plain) .toolbar button.alt:hover{background:#ffffff26}
body:not(.plain) .toolbar button.tab{background:transparent;color:#b4c7de;border:0;border-bottom:3px solid transparent;box-shadow:none;border-radius:8px 8px 0 0}
body:not(.plain) .toolbar button.tab:hover{background:#ffffff14;color:#fff}
body:not(.plain) .toolbar button.tab.on{background:#ffffff1c;color:#fff;border-bottom-color:var(--amber)}
body:not(.plain) .toolbar .badge{background:var(--amber);color:#1b1300}
body:not(.plain) .chip{background:#ffffff14;border-color:transparent}
body:not(.plain) .chip.ok{color:#7ee2a8}body:not(.plain) .chip.warn{color:#fcd34d;background:#f59e0b26}
body:not(.plain) .scroll{padding:20px 14px 36px}
/* the log sheet */
body:not(.plain) .sheet{border-radius:10px;border-top:5px solid var(--navy);box-shadow:0 8px 28px #0f2a4733}
body:not(.plain) .sheet h1,body:not(.plain) .sheet h2,body:not(.plain) .sheet h3{color:var(--navy)}
body:not(.plain) .sheet th{background:#dbe7f3;color:var(--navy)}
body:not(.plain) .sheet thead tr:first-child th:nth-child(1),body:not(.plain) .sheet thead tr:first-child th:nth-child(2){background:#c9dbee}
body:not(.plain) .sheet thead tr:first-child th[colspan="2"]:nth-child(3),body:not(.plain) .sheet thead tr:nth-child(2) th:nth-child(-n+2){background:#d5eddc;color:#14532d}
body:not(.plain) .sheet thead tr:first-child th[colspan="7"],body:not(.plain) .sheet thead tr:nth-child(2) th:nth-child(n+3):nth-child(-n+9){background:#fde9c4;color:#7a4a00}
body:not(.plain) .sheet thead tr:first-child th[colspan="2"]:nth-child(6),body:not(.plain) .sheet thead tr:nth-child(2) th:nth-child(n+10){background:#f9d6d6;color:#7f1d1d}
body:not(.plain) .sheet td.hr{background:#eef3f9;color:var(--navy)}
body:not(.plain) .sheet tbody tr:nth-child(even) td{background:#f7fafd}
body:not(.plain) .sheet tbody tr:nth-child(even) td.hr{background:#e6eef7}
body:not(.plain) .sheet tbody.night tr td.hr{background:#dfe6f5}
body:not(.plain) .sheet tbody tr:hover td{background:#eaf3ff}
body:not(.plain) .sheet tr.tot td{background:#cfe0f1;color:var(--navy)}
body:not(.plain) .sheet input:focus,body:not(.plain) .sheet select:focus,body:not(.plain) .sheet textarea:focus{background:#dcecff;box-shadow:inset 0 0 0 2px var(--steel)}
body:not(.plain) .sheet td.l{color:var(--navy)}
body:not(.plain) .sheet .sign div{border-top-color:var(--navy);color:var(--navy)}
/* records and reports */
body:not(.plain) .rep{border-radius:10px;border-top:5px solid var(--navy);box-shadow:0 8px 28px #0f2a4733}
body:not(.plain) .rep h2{color:var(--navy);border-bottom-color:var(--amber)}
body:not(.plain) .ctl{background:var(--tint);border-color:#c5d8ec}
body:not(.plain) .ctl button{background:var(--steel);color:#fff}body:not(.plain) .ctl button.alt{background:#fff;color:var(--navy);border:1px solid #9db8d4}
body:not(.plain) .ctl select,body:not(.plain) .ctl input{border-color:#9db8d4}
body:not(.plain) #rt thead th{background:var(--navy);color:#fff;border-color:#2c4d73}
body:not(.plain) #rt tbody tr:nth-child(even) td{background:#f3f7fb}
body:not(.plain) #rt tbody tr:hover td{background:#e2eefb}
body:not(.plain) #rt tfoot td,body:not(.plain) #rt tr.tot td{background:#cfe0f1;color:var(--navy)}
body:not(.plain) #rt button.sm{background:var(--steel);color:#fff;border:0}
body:not(.plain) #rt button.sm.alt{background:#fff;color:var(--navy);border:1px solid #9db8d4}
body:not(.plain) #rt button.sm[data-del]{background:#fff;color:#b91c1c;border:1px solid #e5a3a3}
body:not(.plain) #rt button.sm[data-del]:hover{background:#fee2e2}
body:not(.plain) .msg{color:#166534;font-weight:600}
}
</style>
</head>
<body data-v="form">
<header class="toolbar">
  <div class="tb1">
    <div class="brand"><div class="bt">Mill Shift Log</div><div class="bs">MMCO/WI/RM/018 &middot; MMC Steel Division</div></div>
    <span id="stat" class="chip ok">&#9679; All saved</span>
    <div class="acts">
      <button id="bSave" class="fo">Save record</button>
      <button id="bNew" class="alt fo">New form</button>
      <span class="sep fo"></span>
      <button id="bPrint" class="alt fo">Print</button>
      <button id="bImg" class="alt fo">Export image</button>
      <button id="bXls" class="alt fo">Export to Excel</button>
      <span class="sep"></span>
      <button id="bBak" class="alt">Backup</button>
      <button id="bRes" class="alt">Restore</button><input type="file" id="fRes" accept=".json,application/json" style="display:none"><button id="bLogo" class="alt" title="Choose the company logo image">Set logo</button><input type="file" id="fLogo" accept="image/*" style="display:none">
    </div>
  </div>
  <nav class="tabs" role="tablist" aria-label="Sections">
    <button id="tForm" class="tab on" role="tab" aria-selected="true">Shift Log Form</button>
    <button id="tRec" class="tab" role="tab" aria-selected="false">Records &amp; Reports <span class="badge" id="nrec">0</span></button>
  </nav>
</header>

<div class="scroll">
<div id="vForm" class="view on"><div class="sheet">
  <p class="msg noprint" id="msg"></p>
  <div class="hdr"><span class="logo" id="logoL"></span><div><h1>MULJIBHAI MADHVANI &amp; COMPANY LIMITED</h1><h2>STEEL DIVISION</h2><h3>MILL SHIFT LOG SHEET <span id="rng" style="font-weight:400;font-size:12px"></span></h3></div><span class="logo" id="logoR"></span></div>
  <div class="top">
    <table class="info">
      <tr><td class="l" style="width:34%">SHIFT</td>
        <td><select id="shift"><option value=""></option><option>DAY</option><option>NIGHT</option></select></td>
        <td rowspan="2" style="width:15%;font-weight:700">MILL<br>SPEED</td><td rowspan="2" style="width:22%"><input id="speed"></td></tr>
      <tr><td class="l">SHIFT INCHARGE</td><td><select id="incharge"><option value=""></option><option>Isaac Abiria</option><option>Jethro T</option></select></td></tr>
    </table>
    <table class="info">
      <tr><td class="l" style="width:48%">BILLET SIZE</td><td><input id="bsize"></td></tr>
      <tr><td class="l">BILLET LENGTH</td><td><input id="blen"></td></tr>
    </table>
    <div>
      <div style="display:flex;align-items:center;justify-content:space-between;gap:8px">
        <span class="code">MMCO/WI/RM/018</span><b style="font-size:12px">DATE:</b>
        <input id="date" type="date" style="width:140px;border-bottom:1px solid #111;font-size:13px">
      </div>
      <div class="meta">Date of Issue: 16/02/24 &nbsp;|&nbsp; Revision Date: 20/11/2023<br>ISO 17025:2017 &nbsp;|&nbsp; Revision No: 001</div>
    </div>
  </div>
  <table id="log">
    <thead>
      <tr><th rowspan="2" style="width:7.5%">HOURS</th><th rowspan="2" style="width:6%">SECTION</th>
        <th colspan="2">BILLETS ROLLED</th><th rowspan="2" style="width:5.5%">MISROLL</th><th rowspan="2" style="width:5.5%">HOTOUT</th>
        <th colspan="7">AGENCY (DELAY IN MINS)</th><th colspan="2">DELAY</th><th rowspan="2" style="width:6%">HFO USED<br>(LITRES)</th><th rowspan="2" style="width:5.5%">TEMP<br>(&deg;C)</th>
        <th rowspan="2" style="width:14%">REASON &amp; CORRECTIVE ACTION TAKEN</th></tr>
      <tr><th style="width:5.5%">TARGET</th><th style="width:5.5%">ACTUAL</th>
        <th>OPER</th><th>MECH</th><th>ELEC</th><th>S/C</th><th>RHF</th><th>CL</th><th>OTHERS</th>
        <th style="width:6.5%">FROM</th><th style="width:6.5%">TO</th></tr>
    </thead>
    <tbody></tbody>
    <tfoot><tr class="tot"><td colspan="2">TOTAL</td><td data-sum="1"></td><td data-sum="2"></td><td data-sum="3"></td><td data-sum="4"></td><td data-sum="5"></td><td data-sum="6"></td><td data-sum="7"></td><td data-sum="8"></td><td data-sum="9"></td><td data-sum="10"></td><td data-sum="11"></td><td></td><td></td><td data-sum="15"></td><td></td><td><textarea id="totreason" class="rs" rows="1" placeholder="Total remarks / corrective measures"></textarea></td></tr></tfoot>
  </table>
  <div class="sign"><div>CHECKED BY</div><div>SHIFT INCHARGE</div><div>MILL INCHARGE</div></div>
</div></div>

<div id="vRec" class="view"><div class="rep">
  <h2>RECORDS &amp; PERIOD TOTALS</h2>
  <div class="ctl noprint">
    <label>Period <select id="ptype"><option value="week">Week (Mon&ndash;Sun)</option><option value="month">Month</option></select></label>
    <label>Date in period <input id="pdate" type="date"></label>
    <button id="bRepXls">Export period to Excel</button>
    <button id="bAllXls" class="alt">Export all to Excel</button>
    <button id="bRepPrint" class="alt">Print report</button>
  </div>
  <p id="plabel" style="text-align:center;font-weight:700;margin:6px 0"></p>
  <table id="rt"><thead><tr>
    <th>DATE</th><th>SHIFT</th><th>SHIFT INCHARGE</th><th>TARGET</th><th>ACTUAL</th><th>MISROLL</th><th>HOTOUT</th>
    <th>OPER</th><th>MECH</th><th>ELEC</th><th>S/C</th><th>RHF</th><th>CL</th><th>OTHERS</th><th>TOTAL DELAY</th><th>HFO (L)</th><th class="noprint"></th>
  </tr></thead><tbody></tbody><tfoot></tfoot></table>
  <p class="noprint" style="font-size:12px;color:#555">Records are stored in this browser on this computer. Use Export to Excel to keep a copy elsewhere.</p>
</div></div>
</div>

<script>
(function(){
var $=function(i){return document.getElementById(i)};
function hoursFor(s){var o=s=="NIGHT"?19:7,a=[],p=function(n){return(n<10?"0":"")+n};for(var i=0;i<12;i++)a.push(p((o+i)%24)+":00-"+p((o+i+1)%24)+":00");return a}
var NR=12,KEY="mpsl.records.v1",mem=[];
function load(){try{return JSON.parse(localStorage.getItem(KEY)||"[]")}catch(e){return mem}}
function store(a){mem=a;try{var j=JSON.stringify(a);localStorage.setItem(KEY,j);if(localStorage.getItem(KEY)!==j)throw 0;return true}catch(e){alert("WARNING: this record could NOT be stored permanently in this browser (private/incognito mode, blocked storage, or the disk is full). It will be lost when you close the page. Use Backup now to download your records, and open this file in a normal browser window.");return false}}
try{if(navigator.storage&&navigator.storage.persist)navigator.storage.persist()}catch(e){}
(function(){try{localStorage.setItem("mpsl.t","1");localStorage.removeItem("mpsl.t")}catch(e){setTimeout(function(){alert("WARNING: this browser is blocking permanent storage, so saved records will NOT be kept. Open the file in a normal (non-private) window.")},300)}})();
var dirty=false,LB="mpsl.lastbackup";
document.addEventListener("input",function(e){if(e.target.closest&&e.target.closest("#vForm"))dirty=true});
window.addEventListener("beforeunload",function(e){if(dirty){e.preventDefault();e.returnValue=""}});
function say(t){$("msg").textContent=t;setTimeout(function(){$("msg").textContent=""},3500)}

/* ---------- logos ---------- */
var B64_EMBED="";/* paste your original logo base64 between these quotes (optional; or use the Set logo button) */
var B64=(function(){try{return localStorage.getItem("mpsl.logo")||B64_EMBED}catch(e){return B64_EMBED}})();
function logoImg(){return B64?'<img alt="" src="data:image/png;base64,'+B64+'">':'<svg viewBox="0 0 64 64" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="MMC"><circle cx="32" cy="32" r="30" fill="#0f2a47"/><circle cx="32" cy="32" r="25" fill="none" stroke="#f59e0b" stroke-width="2"/><text x="32" y="38" text-anchor="middle" font-family="Arial,Helvetica,sans-serif" font-weight="700" font-size="17" fill="#fff">MMC</text></svg>'}
$("logoL").innerHTML=$("logoR").innerHTML=logoImg();
function logoPngs(cb){cb([B64,B64])}
function mkwb(cb){logoPngs(function(p){var wb=new ExcelJS.Workbook();if(p[0]&&p[1])wb._lg=[wb.addImage({base64:p[0],extension:"png"}),wb.addImage({base64:p[1],extension:"png"})];cb(wb)})}
function addLogos(wb,ws){if(!wb._lg)return;ws.addImage(wb._lg[0],{tl:{col:0.3,row:0.1},ext:{width:58,height:57}});ws.addImage(wb._lg[1],{tl:{col:17.6,row:0.1},ext:{width:58,height:57}})}

var SEC=["8mm","10mm","12mm","16mm","20mm","25mm","32mm","36mm"];
var h="";
for(var r=0;r<NR;r++){h+='<tr><td class="hr" id="hr'+r+'"></td>';
  [0,1,2,3,4,5,6,7,8,9,10,11,12,13,15,16,14].forEach(function(k){
    if(k==0)h+='<td><select data-r="'+r+'" data-k="0"><option value=""></option>'+SEC.map(function(x){return'<option>'+x+'</option>'}).join("")+'</select></td>';
    else if(k==14)h+='<td><textarea class="rs" rows="1" data-r="'+r+'" data-k="14"></textarea></td>';
    else h+='<td><input data-r="'+r+'" data-k="'+k+'"'+(k==0?' readonly tabindex="-1"':'')+((k>=1&&k<=11)||k==15||k==16?' inputmode="numeric"':'')+(k==14?' class="rs"':'')+'></td>'});
  h+='</tr>'}
document.querySelector("#log tbody").innerHTML=h;
function grow(t){t.style.height="auto";t.style.height=Math.max(27,t.scrollHeight)+"px"}
function growAll(){document.querySelectorAll("textarea").forEach(grow)}
document.addEventListener("input",function(e){if(e.target.tagName=="TEXTAREA")grow(e.target)});
function setSec(r,v){var c=cell(r,0);if(v&&!Array.prototype.some.call(c.options,function(o){return o.value==v})){var e=document.createElement("option");e.textContent=v;c.appendChild(e)}c.value=v||""}
var prevFirst="";
function syncSec(){var v=cell(0,0).value;for(var r=1;r<NR;r++){var c=cell(r,0);if(c.value===""||c.value===prevFirst)c.value=v}prevFirst=v}
cell(0,0).onchange=syncSec;
function fixIn(v){var o=$("incharge");if(v&&!Array.prototype.some.call(o.options,function(x){return x.value==v})){var e=document.createElement("option");e.textContent=v;o.appendChild(e)}}
(function(){function dl(id,arr,inp){var d=document.createElement("datalist");d.id=id;d.innerHTML=arr.map(function(x){return'<option value="'+x+'">'}).join("");document.body.appendChild(d);$(inp).setAttribute("list",id)}
var sz=["100x100mm","110x110mm","120x120mm","125x125mm","130x130mm","150x150mm"],ln=[],sp=[],i;
for(i=0;i<=15;i++)ln.push((3+i*0.2).toFixed(1)+"m");ln.push("9.0m","12.0m");
for(i=0;i<=60;i++)sp.push((1+i*0.05).toFixed(2)+" m/s");
dl("dlSz",sz,"bsize");dl("dlLn",ln,"blen");dl("dlSp",sp,"speed")})();
function setHours(){var v=$("shift").value,n=v=="NIGHT",H=hoursFor(v);
  for(var r=0;r<NR;r++)$("hr"+r).textContent=H[r];
  for(var r=0;r<NR;r++){var id="dlFrom"+r,d=$(id);if(!d){d=document.createElement("datalist");d.id=id;document.body.appendChild(d);cell(r,12).setAttribute("list",id)}
    var hh=H[r].slice(0,2),o="";for(var m=0;m<60;m++)o+='<option value="'+hh+":"+("0"+m).slice(-2)+'">';d.innerHTML=o;
    var id2="dlTo"+r,d2=$(id2);if(!d2){d2=document.createElement("datalist");d2.id=id2;document.body.appendChild(d2);cell(r,13).setAttribute("list",id2)}
    var h2=H[r].slice(6,8),o2="";for(var m2=0;m2<60;m2++)o2+='<option value="'+hh+":"+("0"+m2).slice(-2)+'">';for(var m3=0;m3<60;m3++)o2+='<option value="'+h2+":"+("0"+m3).slice(-2)+'">';d2.innerHTML=o2}
  document.querySelector("#log tbody").className=n?"night":"";
  $("rng").textContent=v?"\u00b7 "+(n?"NIGHT SHIFT 19:00\u201307:00":"DAY SHIFT 07:00\u201319:00"):""}
$("shift").onchange=setHours;setHours();
function cell(r,k){return document.querySelector('[data-r="'+r+'"][data-k="'+k+'"]')}
function totals(){document.querySelectorAll("[data-sum]").forEach(function(td){var k=td.getAttribute("data-sum"),s=0;
  document.querySelectorAll('input[data-k="'+k+'"]').forEach(function(i){var v=parseFloat(i.value);if(!isNaN(v))s+=v});td.textContent=s?s:""})}
document.addEventListener("input",totals);
function parseT(v){var m=/^(\d{1,2})\s*[:.]?\s*(\d{2})$/.exec((v||"").trim());if(!m)return null;var h=+m[1],n=+m[2];return h<24&&n<60?h*60+n:null}
function fmtT(t){t=((t%1440)+1440)%1440;return("0"+Math.floor(t/60)).slice(-2)+":"+("0"+t%60).slice(-2)}
function autoTo(r){var to=cell(r,13),f=parseT(cell(r,12).value),d=0,k;
  for(k=5;k<=11;k++)d+=num(cell(r,k).value);
  if(to.value&&to.dataset.auto!=="1")return;
  if(f===null||!d){if(to.dataset.auto==="1"){to.value="";to.dataset.auto=""}return}
  to.value=fmtT(f+d);to.dataset.auto="1"}
document.addEventListener("input",function(e){var t=e.target,k=t.getAttribute&&t.getAttribute("data-k"),r=t.getAttribute&&t.getAttribute("data-r");
  if(k===null||r===null)return;k=+k;r=+r;
  if(k==13)t.dataset.auto="";
  else if(k==12||(k>=5&&k<=11))autoTo(r)});
function getRec(){var rows=[];for(var r=0;r<NR;r++){var a=[];for(var k=0;k<=16;k++)a.push(cell(r,k).value);rows.push(a)}
  return{date:$("date").value,shift:$("shift").value,incharge:$("incharge").value,speed:$("speed").value,bsize:$("bsize").value,blen:$("blen").value,rows:rows,totreason:$("totreason").value}}
function setRec(c){c=c||{rows:[]};$("date").value=c.date||(c.rows.length?"":iso(new Date()));$("shift").value=c.shift||"";fixIn(c.incharge);$("incharge").value=c.incharge||"";
  $("speed").value=c.speed||"";$("bsize").value=c.bsize||"";$("blen").value=c.blen||"";$("totreason").value=c.totreason||"";
  for(var r=0;r<NR;r++)for(var k=0;k<=16;k++){var v=(c.rows[r]&&c.rows[r][k])||"";if(k==0)setSec(r,v);else cell(r,k).value=v}prevFirst=cell(0,0).value;setHours();totals();growAll();dirty=false;if(typeof xSync==="function")xSync()}
function num(v){var n=parseFloat(v);return isNaN(n)?0:n}
function hf(c){var t=0;(c.rows||[]).forEach(function(r){t+=num(r[15])});return t}
function sums(c,lo,hi){var s=[];lo=lo||0;hi=hi||NR;for(var k=1;k<=11;k++){var t=0;for(var r=lo;r<hi;r++)t+=num((c.rows[r]||[])[k]);s.push(t)}return s}
function esc(s){return String(s||"").replace(/</g,"&lt;")}

$("bSave").onclick=function(){
  var c=getRec();
  if(!c.date||!c.shift){alert("Please select the date and the shift (Day or Night) before saving.");return}
  var a=load();if(a.some(function(x){return x.date==c.date&&x.shift==c.shift})&&!confirm("A "+c.shift+" shift record for "+c.date+" is already saved. Replace it?"))return;
  a=a.filter(function(x){return !(x.date==c.date&&x.shift==c.shift)});
  a.push(c);if(!store(a))return;dirty=false;var lb=0;try{lb=+localStorage.getItem(LB)||0}catch(e){}
  say("Saved: "+c.date+" "+c.shift+" shift."+(Date.now()-lb>7*864e5?" Reminder: you have not downloaded a backup in over 7 days (use Backup).":""));renderRec()};
$("bNew").onclick=function(){if(!dirty||confirm("You have UNSAVED entries on this form. Start a new blank form and lose them?")){setRec();}};
$("bBak").onclick=function(){var a=load();if(!a.length){alert("There are no saved records to back up yet.");return}
  var b=new Blob([JSON.stringify({app:"mill-shift-log",records:a},null,1)],{type:"application/json"}),u=URL.createObjectURL(b),l=document.createElement("a");
  l.href=u;l.download="Mill_Shift_Log_Backup_"+iso(new Date())+".json";document.body.appendChild(l);l.click();l.remove();setTimeout(function(){URL.revokeObjectURL(u)},1000);
  try{localStorage.setItem(LB,String(Date.now()))}catch(e){}say("Backup downloaded ("+a.length+" records). Keep the file somewhere safe.")};
$("bRes").onclick=function(){$("fRes").click()};
$("fRes").onchange=function(){var f=this.files[0],inp=this;if(!f)return;var rd=new FileReader();rd.onload=function(){try{var d=JSON.parse(rd.result),n=d.records||d;
  if(!Array.isArray(n)||n.some(function(x){return !x.date||!x.shift||!x.rows}))throw 0;
  var a=load(),clash=n.filter(function(x){return a.some(function(y){return y.date==x.date&&y.shift==x.shift})}).length;
  if(!confirm("Restore "+n.length+" records from this backup?"+(clash?"\n\n"+clash+" existing record(s) with the same date and shift will be OVERWRITTEN.":"")))return;
  a=a.filter(function(y){return !n.some(function(x){return y.date==x.date&&y.shift==x.shift})}).concat(n);
  if(store(a)){say("Restored "+n.length+" records.");renderRec()}}catch(e){alert("That file is not a valid Mill Shift Log backup.")}inp.value=""};rd.readAsText(f)};
function iso(d){var m=d.getMonth()+1,x=d.getDate();return d.getFullYear()+"-"+(m<10?"0":"")+m+"-"+(x<10?"0":"")+x}
function range(){var v=$("pdate").value;if(!v)return null;var p=v.split("-").map(Number),t=$("ptype").value;
  if(t=="week"){var dow=(new Date(p[0],p[1]-1,p[2]).getDay()+6)%7,s=new Date(p[0],p[1]-1,p[2]-dow),e=new Date(p[0],p[1]-1,p[2]-dow+6);return{a:iso(s),b:iso(e),label:"Week: "+iso(s)+" to "+iso(e)}}
  var s2=new Date(p[0],p[1]-1,1),e2=new Date(p[0],p[1],0);return{a:iso(s2),b:iso(e2),label:"Month: "+s2.toLocaleString("en-GB",{month:"long",year:"numeric"})}}
function period(){var r=range();if(!r)return{recs:[],label:""};
  var a=load().filter(function(x){return x.date>=r.a&&x.date<=r.b}).sort(function(x,y){return x.date<y.date?-1:x.date>y.date?1:(x.shift<y.shift?-1:1)});
  return{recs:a,label:r.label}}
function renderRec(){var p=period();$("plabel").textContent=p.label;var tb="",th=0,tot=new Array(11).fill(0);
  p.recs.forEach(function(c){var s=sums(c),d=s.slice(4).reduce(function(x,y){return x+y},0);s.forEach(function(v,i){tot[i]+=v});th+=hf(c);
    tb+='<tr><td>'+c.date+'</td><td>'+esc(c.shift)+'</td><td class="l">'+esc(c.incharge)+'</td>'+s.map(function(v){return'<td>'+(v||"")+'</td>'}).join("")+'<td>'+(d||"")+'</td><td>'+(hf(c)||"")+'</td>'+
      '<td class="noprint"><button class="sm alt" data-open="'+c.date+'|'+c.shift+'">Open</button> <button class="sm alt" data-del="'+c.date+'|'+c.shift+'">Delete</button></td></tr>'});
  if(!p.recs.length)tb='<tr><td colspan="17" style="padding:14px;color:#666">No saved records in this period.</td></tr>';
  document.querySelector("#rt tbody").innerHTML=tb;
  var td=tot.slice(4).reduce(function(x,y){return x+y},0);
  document.querySelector("#rt tfoot").innerHTML='<tr class="tot"><td colspan="3">TOTAL ('+p.recs.length+' shift'+(p.recs.length==1?"":"s")+')</td>'+tot.map(function(v){return'<td>'+(v||"")+'</td>'}).join("")+'<td>'+(td||"")+'</td><td>'+(th||"")+'</td><td class="noprint"></td></tr>'}
document.addEventListener("click",function(e){var t=e.target,o=t.getAttribute&&t.getAttribute("data-open"),d=t.getAttribute&&t.getAttribute("data-del");
  if(o||d){var q=(o||d).split("|"),a=load();
    if(o){var f=a.filter(function(x){return x.date==q[0]&&x.shift==q[1]})[0];if(f){setRec(f);show("form")}}
    else if(confirm("PERMANENTLY delete the record for "+q[0]+" ("+q[1]+")?\n\nThis cannot be undone. Download a Backup first if you may need it again.")){store(a.filter(function(x){return !(x.date==q[0]&&x.shift==q[1])}));renderRec()}}});
$("ptype").onchange=$("pdate").onchange=renderRec;
$("pdate").value=iso(new Date());$("date").value=iso(new Date());
["date","pdate"].forEach(function(id){$(id).addEventListener("click",function(){try{this.showPicker()}catch(e){}})});
function show(v){$("vForm").className="view"+(v=="form"?" on":"");$("vRec").className="view"+(v=="rec"?" on":"");document.body.setAttribute("data-v",v);
  [["tForm","form"],["tRec","rec"]].forEach(function(t){var e=$(t[0]),on=v==t[1];e.className="tab"+(on?" on":"");e.setAttribute("aria-selected",on?"true":"false")});
  if(v=="rec")renderRec();if(v=="form")growAll();window.scrollTo(0,0)}
function badge(){try{$("nrec").textContent=load().length}catch(e){}}
setInterval(function(){var e=$("stat"),w=dirty;e.className="chip "+(w?"warn":"ok");e.innerHTML=w?"&#9679; Unsaved changes":"&#9679; All saved";badge()},500);badge();
$("tForm").onkeydown=$("tRec").onkeydown=function(e){if(e.key=="ArrowRight"){show("rec");$("tRec").focus()}else if(e.key=="ArrowLeft"){show("form");$("tForm").focus()}};
$("tForm").onclick=function(){show("form")};$("tRec").onclick=function(){show("rec")};
$("bPrint").onclick=function(){show("form");window.print()};
$("bRepPrint").onclick=function(){window.print()};

/* ===== SHIFT ACTIVITIES: independent of the shift log ===== */
var XACT=[
{id:"att",t:"1. ATTENDANCE",n:20,c:[["NAME","l:@staff",26],["ROLE / SECTION","l:Mill incharge|Roller|Assistant roller|Furnace (RHF) operator|Billet charger|Shear operator|Cooling bed attendant|Straightening / bundling|Crane operator|Mechanical fitter|Electrician|Welder|Hydraulics / utilities|Quality inspector|Safety / HSE|Helper / general hand",17],["STATUS","s:Present,Absent,Late,Leave,Off",11],["TIME IN","m",9],["TIME OUT","m",9],["REMARKS","t",0]]},
{id:"inv",t:"2. INVENTORY / MATERIAL REQUESTED",n:12,c:[["ITEM DESCRIPTION","l:Roll|Entry / delivery guide|Bearing|Coupling|Gear oil|Hydraulic oil|Grease|Burner|Refractory brick|Shear blade|Cooling bed chain|Pinch roll|V-belt|Motor|Contactor / relay|Cable|Proximity sensor|Hydraulic hose|Welding electrodes|PPE (gloves / boots / helmet)",24],["PART / CODE","t",11],["QTY","n",5],["UNIT","l:pcs|kg|m|set|ltr|box|pair|roll|drum|bag",6],["EQUIPMENT / SECTION","l:Billet yard / charging|Reheating furnace (RHF)|Roughing stands|Intermediate stands|Finishing stands|Shear / cooling bed|Straightening / bundling|Cooling water / utilities|Electrical / MCC|Cranes|Workshop|General",14],["URGENCY","s:Normal,Urgent,Critical",8],["REQUESTED BY","l:@staff",11],["STORE STATUS","s:Pending,Issued,Partial,Not in stock",10]]},
{id:"oth",t:"3. OTHER SHIFT ACTIVITIES / HANDOVER NOTES",n:8,c:[["ACTIVITY / NOTE","a",0]]},
{id:"inc",t:"4. INCIDENT / ACCIDENT REPORTS",n:3,c:[["TIME OF INCIDENT","m",2],["TYPE OF INCIDENT","s:Injury,Near miss,Equipment damage,Fire / spill,Mill wreck / cobble,Furnace / RHF,Electrical,Product quality,Environmental,Other",3],["LOCATION / EQUIPMENT","t",6],["WHAT HAPPENED","a",12],["PERSONS INVOLVED (name / role)","t",6],["INJURY?","s:No,Yes",2],["IMMEDIATE ACTION TAKEN","a",6],["REPORTED TO","t",3],["INCIDENT REF. NO.","t",2],["SEVERITY","s:Minor,Moderate,Major,Critical",2],["MILL AREA","s:Billet yard / charging,Reheating furnace (RHF),Roughing stands,Intermediate stands,Finishing stands,Shear / cooling bed,Straightening / bundling,Utilities / water,Electrical / MCC,Other",3],["NATURE OF INJURY / BODY PART","t",4],["FIRST AID / MEDICAL TREATMENT","t",6],["DOWNTIME (MINS)","n",4],["PRODUCTION LOSS (BILLETS / TONNES)","t",4],["IMMEDIATE CAUSE","a",4],["ROOT CAUSE","a",4],["CAUSE CATEGORY","s:Man,Machine,Method,Material,Environment,Management",4],["CORRECTIVE / PREVENTIVE ACTION","a",6],["ACTION OWNER","t",3],["TARGET DATE","d",3],["STATUS","s:Open,In progress,Closed",3],["WITNESSES","t",12],["PPE WORN PROPERLY?","s:Yes,No,N/A",6],["PROPERTY / EQUIPMENT DAMAGE & EST. COST","t",4],["LOTO / PERMIT TO WORK IN PLACE?","s:Yes,No,N/A",6]]}
];
var XMETA={att:{rt:"SHIFT ATTENDANCE REGISTER",sg:["PREPARED BY (SHIFT INCHARGE)","VERIFIED BY (HR / SUPERVISOR)","MILL INCHARGE"]},inv:{rt:"MATERIAL / SPARES REQUISITION",sg:["REQUESTED BY (SHIFT INCHARGE)","APPROVED BY (MILL INCHARGE)","STORES ISSUED BY"]},oth:{rt:"SHIFT HANDOVER NOTES",sg:["HANDING OVER (OUTGOING INCHARGE)","TAKING OVER (INCOMING INCHARGE)","MILL INCHARGE"]},inc:{rt:"INCIDENT / ACCIDENT REPORT - ROLLING MILL",sg:["REPORTED BY (SHIFT INCHARGE)","INVESTIGATED BY (HSE / ENGINEER)","MILL MANAGER"]}};

/* ===== SIMPLIFIED INCIDENT REPORTING =====
   Column numbers of the saved data are unchanged (older records still open);
   the form and the printout now show only the essential fields (XG below). */
var XI=XACT[3],F={};
function nf(key,label,type,span){F[key]=XI.c.push([label,type,span])-1}
nf("lik","RECURRENCE LIKELIHOOD","s:Rare,Unlikely,Possible,Likely,Almost certain",3);/* kept only so older saved records keep their column positions */
nf("idate","DATE OF INCIDENT","d",3);
XI.n=6;
/* simplified field layout (12-column grid). Fields not listed here are not shown or printed. */
(function(){var s=function(k,l,sp){if(l)XI.c[k][0]=l;XI.c[k][2]=sp};
 s(8,0,3);s(F.idate,"DATE",3);s(0,0,2);s(9,"SEVERITY",4);
 s(1,0,4);s(10,0,4);s(2,"LOCATION / SPECIFIC POINT",4);
 s(4,"PERSONS INVOLVED / WITNESSES (name, role)",10);s(5,0,2);s(11,0,6);s(12,0,6);
 s(3,"WHAT HAPPENED",12);s(6,"IMMEDIATE ACTION TAKEN",12);
 var ty=function(k,v){XI.c[k][1]=v};
 ty(2,"l:Billet charging table|Pusher / charging door|RHF burners|RHF discharge door|Descaler|Roughing stand R1|Roughing stand R2|Roughing stand R3|Intermediate stand|Finishing stand|Looping / repeater area|Flying shear|Cooling bed|Cold shear|Bundling / tying area|Straightener|Switch room / MCC|Pump house / cooling tower|Compressor house|Crane bay|Workshop|Stores");ty(4,"l:@staff");ty(7,"l:Shift Incharge|Mill Incharge|Mill Manager|HSE Officer|Maintenance Manager|Electrical Engineer|Plant Manager|Clinic / first aider|Security");ty(11,"l:Cut / laceration|Burn (heat)|Crush / pinch|Fracture|Sprain / strain|Bruise|Eye injury|Foreign body in eye|Electric shock|Inhalation (fumes / dust)|Amputation|Other");
 ty(12,"s:None required,First aid on site,Clinic treatment,Referred to hospital,Hospital admission");
 ty(13,"l:5|10|15|20|30|45|60|90|120|180|240|360");ty(19,"l:Mill Incharge|Shift Incharge|Maintenance Manager|Mechanical Engineer|Electrical Engineer|HSE Officer|Production Manager|Stores / Procurement|Training Officer");
 s(16,"ROOT CAUSE",8);s(17,0,4);s(18,"CORRECTIVE / PREVENTIVE ACTION",6);s(19,0,2);s(20,0,2);s(21,"STATUS",2);s(13,0,4);s(7,0,8)})();
var XG=[["A. INCIDENT DETAILS",[8,F.idate,0,9,1,10,2]],
 ["B. PEOPLE & INJURY",[4,5,11,12]],
 ["C. WHAT HAPPENED & IMMEDIATE ACTION  (sequence of events, product / stand involved)",[3,6]],
 ["D. CAUSE & FOLLOW-UP",[16,17,18,19,20,21,13,7]]];
var XPICK={
 3:["Billet jammed in furnace / entry guide","Cobble / mill wreck at stand","Misroll","Roll breakage","Guide failure","Cooling bed jam","Power trip / supply failure","Hydraulic oil leak","Cooling water leak","Fire on equipment","Slip / trip / fall","Struck by moving object","Contact with hot billet / scale","Hand caught in machine","Crane / lifting incident","Forklift / vehicle incident"],
 6:["Mill stopped and area isolated","First aid administered","Injured taken to clinic / hospital","Fire extinguished","Equipment locked out (LOTO)","Billet / cobble cleared","Spill contained and cleaned","Supervisor informed","Area barricaded","Production resumed after inspection"],
 16:["Worn guide / roll","Lack of lubrication","Incorrect setting / alignment","Poor billet quality / temperature","Equipment overloaded","Operator error","Procedure not followed","Inadequate training","Missing / inadequate guarding","Poor housekeeping","Sensor / electrical fault","Hydraulic / pneumatic failure","Cooling water failure","Power supply failure","Fatigue / manning","Maintenance overdue"],
 18:["Repair / replace component","Adjust / recalibrate","Retrain operators","Revise work instruction","Install guard / barrier","Improve housekeeping","Add to preventive maintenance plan","Toolbox talk to all crews","Inspect similar equipment","Procure spare part"]};
var XDL={},XDN=0;
function xListId(y){var s=y.slice(2),id;if(s=="@staff")id="dlStaff";else{if(XDL[s])return XDL[s];id=XDL[s]="dlx"+(++XDN)}
 if(!$(id)){var d=document.createElement("datalist");d.id=id;if(s!="@staff")d.innerHTML=s.split("|").map(function(x){return'<option value="'+x+'">'}).join("");document.body.appendChild(d)}return id}
function xStaff(){var s={};[].slice.call($("incharge").options).forEach(function(o){if(o.value)s[o.value]=1});
 xLoad().forEach(function(c){((c.act&&c.act.att)||[]).forEach(function(r){var n=(r[0]||"").trim();if(n)s[n]=1})});
 document.querySelectorAll('#vAct [data-a="att"][data-c="0"]').forEach(function(e){var n=e.value.trim();if(n)s[n]=1});
 xListId("l:@staff");$("dlStaff").innerHTML=Object.keys(s).sort().map(function(n){return'<option value="'+n.replace(/"/g,"&quot;")+'">'}).join("")}
function xAddDays(iso0,n){if(!iso0)return"";var q=iso0.split("-").map(Number);return iso(new Date(q[0],q[1]-1,q[2]+n))}
function xAutoDate(t){var d=$("xDate").value;if(!d)return"";var m=/^(\d\d):/.exec(t||"");return $("xShift").value=="NIGHT"&&m&&+m[1]<12?xAddDays(d,1):d}
var INJF=[11,12],XREQ=[0,1,3,9],xIncShown=1,xIncOnly=null,XSEV={Minor:1,Moderate:2,Major:3,Critical:4},XLIK={Rare:1,Unlikely:2,Possible:3,Likely:4,"Almost certain":5},XSC={Minor:"#2e7d32",Moderate:"#b7791f",Major:"#d9480f",Critical:"#b91c1c"};
var _xc=xCell,XEL={};xCell=function(s,r,k){var key=s+"|"+r+"|"+k;return XEL[key]||(XEL[key]=_xc(s,r,k))};
function xRisk(s,l){var n=(XSEV[s]||0)*(XLIK[l]||0);return n?(n<=4?{t:"LOW",c:"#2e7d32"}:n<=8?{t:"MEDIUM",c:"#b7791f"}:n<=12?{t:"HIGH",c:"#d9480f"}:{t:"EXTREME",c:"#b91c1c"}):null}
function xHas(r){return(r||[]).some(function(v,i){return i!=F.idate&&i!=20&&(v||"").trim()})}
(function(){var st=document.createElement("style");st.textContent=[
'.ireg{border:1px solid #c9d6e6;border-radius:8px;background:#fff;margin-top:12px;overflow:hidden}',
'.ireg .rb{display:flex;gap:18px;flex-wrap:wrap;align-items:center;padding:8px 12px;background:#eef3f9;font-size:12px;color:#0f2a47;border-bottom:1px solid #c9d6e6}.ireg .rb b{font-size:16px}',
'.ireg table{margin:0}.ireg th{background:#0f2a47!important;color:#fff!important;border-color:#2c4d73;font-size:10px;padding:5px 4px}',
'.ireg td{font-size:11px;padding:5px 6px;cursor:pointer}.ireg td.l{text-align:left}.ireg tr:hover td{background:#eaf3ff!important}',
'.ireg .none{padding:12px;text-align:center;color:#6b7a8c;font-size:12px}',
'.pill{display:inline-block;border-radius:999px;padding:1px 9px;font-size:10px;font-weight:700;color:#fff;letter-spacing:.4px}',
'.ic.ihid{display:none}.ic .ich{cursor:pointer;user-select:none;gap:10px}',
'.ic .ihl{display:flex;align-items:baseline;gap:12px;min-width:0}.ic .isum{font-weight:400;font-size:11px;opacity:.9;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}',
'.ic .ihr{display:flex;align-items:center;gap:8px;flex:none}',
'.ic .ich button.sm{background:#fff;color:#0f2a47;border:1px solid #fff;padding:2px 9px}.ic .ich button.sm.alt{background:transparent;color:#fff;border:1px solid #ffffff88}',
'.irk{border-radius:999px;padding:2px 10px;font-size:10px;font-weight:700;color:#fff;border:1px solid #ffffff66}',
'.icmp{border-radius:999px;padding:2px 10px;font-size:10px;font-weight:700;background:#ffffff26;border:1px solid #ffffff66}.icmp.ok{background:#2e7d32;border-color:#2e7d32}.icmp.no{background:#d4a017;border-color:#d4a017;color:#1b1300}',
'.ic .chev{transition:transform .15s;font-size:14px}.ic.collapsed .chev{transform:rotate(-90deg)}.ic.collapsed .ibody,.ic.collapsed .ialert{display:none!important}',
'.ialert{display:none;background:#fdecea;color:#7f1d1d;border-bottom:1px solid #e5a3a3;font-weight:700;font-size:12px;padding:7px 12px;text-align:left}',
'.ic[data-sev="Major"] .ialert,.ic[data-sev="Critical"] .ialert{display:block}',
'.if.req>span::after{content:" *";color:#b91c1c}.if.miss>span{color:#b91c1c}.if.miss input,.if.miss select,.if.miss textarea{border-bottom-color:#e58f8f}',
'.injna{display:none;padding:7px 12px;font-size:11px;color:#51647a;font-style:italic;text-align:left;border-bottom:1px solid #e3eaf2}',
'.ic:not([data-inj="Yes"]) .if.injf{display:none}.ic:not([data-inj="Yes"]) .injna{display:block}',
'.iadd{margin:10px 0 2px}',
'@media print{.ic.collapsed .ibody{display:block!important}.ic .ich button{display:none}}',
'.xr .bd{display:flex;gap:6px}.xr .al{background:#fdecea;color:#7f1d1d;border-bottom:1px solid #b91c1c;padding:3px 8px;font-size:8.5pt;font-weight:700}',
'.xr .pt td,.xr .pt th{border:1px solid #8a97a8}.xr .pt,.xr .ig{break-inside:avoid}.xr .gt{break-after:avoid}'].join("\n");
document.head.appendChild(st)})();
xIncForm=function(S){var h='<div class="sec">'+xSecHd(S)+'</div><div class="ireg noprint" id="iReg"></div>';
 for(var r=0;r<S.n;r++){
  h+='<div class="ic" id="ic'+r+'" data-r="'+r+'"><div class="ich" title="Click to collapse / expand"><span class="ihl"><b>INCIDENT REPORT No. '+(r+1)+'</b><span class="isum"></span></span><span class="ihr"><span class="irk noprint"></span><span class="sevp">SEVERITY: \u2014</span><span class="icmp noprint"></span><button class="sm noprint" data-ipr="'+r+'">Print this incident</button><button class="sm alt noprint" data-iclr="'+r+'">Clear</button><span class="chev noprint">\u25be</span></span></div>'+
   '<div class="ialert noprint">\u26a0 HIGH-SEVERITY INCIDENT \u2014 notify the Mill Manager and HSE immediately. Preserve the scene and the equipment condition until released.</div><div class="ibody">';
  XG.forEach(function(g){h+='<div class="igt">'+g[0]+'</div><div class="ig">'+g[1].map(function(k){var c=S.c[k],y=c[1],t=y.charAt(0),at=' data-a="inc" data-r="'+r+'" data-c="'+k+'"',ctl;
   if(t=="a")ctl=(XPICK[k]?'<select class="qp" data-qp="'+k+'"><option value="">+ Add standard text\u2026</option>'+XPICK[k].map(function(x){return'<option>'+x+'</option>'}).join("")+'</select>':"")+'<textarea class="rs"'+at+' rows="2"></textarea>';
   else if(y=="m")ctl='<select data-tm="1"'+at+'><option></option></select>';
   else if(t=="s")ctl='<select'+at+'><option></option>'+y.slice(2).split(",").map(function(x){return'<option>'+x+'</option>'}).join("")+'</select>';
   else if(t=="l")ctl='<input class="rs" list="'+xListId(y)+'"'+at+'>';
   else ctl='<input'+(y=="d"?' type="date"':y=="n"?' inputmode="numeric"':' class="rs"')+at+'>';
   return'<label class="if'+(XREQ.indexOf(k)>-1?" req":"")+(INJF.indexOf(k)>-1?" injf":"")+'" style="grid-column:span '+c[2]+'"><span>'+c[0]+'</span>'+ctl+'</label>'+(k==5?'<div class="injna" style="grid-column:span 10">No injury reported \u2014 injury details are not required.</div>':"")}).join("")+'</div>'});
  var shown={};XG.forEach(function(g){g[1].forEach(function(k){shown[k]=1})});
  h+='<div style="display:none">'+S.c.map(function(c,k){return shown[k]?"":'<input type="hidden" data-a="inc" data-r="'+r+'" data-c="'+k+'">'}).join("")+'</div>';
  h+='</div></div>'}
 return h+'<div class="iadd noprint"><button class="alt" id="iAdd">+ Add another incident report</button><span class="ahint"> Up to '+S.n+' per shift. Empty reports are not printed.</span></div>'};
function xActOpen(v){return(v[18]||"").trim()&&v[21]!="Closed"?1:0}
function xIncReg(rows){var n=0,inj=0,hi=0,open=0,acts=0,b="";
 rows.forEach(function(v,r){if(!xHas(v))return;n++;if(v[5]=="Yes")inj++;if(v[9]=="Major"||v[9]=="Critical")hi++;if(v[21]!="Closed")open++;var ao=xActOpen(v);acts+=ao;
  b+='<tr data-igo="'+r+'"><td>'+(r+1)+'</td><td>'+xe(v[8])+'</td><td>'+xe(v[0])+'</td><td class="l">'+xe(v[1])+'</td><td class="l">'+xe(v[10]||v[2])+'</td><td>'+(v[9]?'<span class="pill" style="background:'+XSC[v[9]]+'">'+xe(v[9]).toUpperCase()+'</span>':"")+'</td><td>'+(v[5]=="Yes"?"YES":xe(v[5]))+'</td><td>'+(ao||"")+'</td><td>'+xe(v[21]||"Open")+'</td></tr>'});
 $("iReg").innerHTML='<div class="rb"><span><b>'+n+'</b> incident'+(n==1?"":"s")+' this shift</span><span><b>'+inj+'</b> with injury</span><span><b>'+hi+'</b> major / critical</span><span><b>'+open+'</b> open</span><span><b>'+acts+'</b> open actions</span></div>'+
  (n?'<table><thead><tr><th>No.</th><th>REF.</th><th>TIME</th><th>TYPE</th><th>AREA / LOCATION</th><th>SEVERITY</th><th>INJURY</th><th>OPEN ACTIONS</th><th>STATUS</th></tr></thead><tbody>'+b+'</tbody></table>':'<div class="none">No incidents recorded for this shift. If nothing happened, no entry is needed \u2014 empty reports are not printed.</div>')}
xIncUI=function(){var S=XACT[3],rows=[],last=-1,r;
 for(r=0;r<S.n;r++){var v=S.c.map(function(c,k){return xCell("inc",r,k).value});rows.push(v);if(xHas(v))last=r}
 xIncShown=Math.min(S.n,Math.max(xIncShown,last+1,1));
 var dt=$("xDate").value.replace(/-/g,""),sh=$("xShift").value;
 rows.forEach(function(v,r){var ic=$("ic"+r),has=xHas(v);if(!ic)return;
  ic.classList.toggle("ihid",r>=xIncShown);
  if(has&&!v[8]){var ref="INC-"+(dt||"00000000")+"-"+(sh?sh.charAt(0):"X")+"-"+(r<9?"0":"")+(r+1);xCell("inc",r,8).value=ref;v[8]=ref}
  var de=xCell("inc",r,F.idate),ad=xAutoDate(v[0]);
  if(ad&&(!de.value||de.value===(de.dataset.auto||""))){de.value=ad;de.dataset.auto=ad;v[F.idate]=ad}
  var te=xCell("inc",r,20),tx=(v[18]||"").trim();
  if(tx&&(!te.value||te.value===(te.dataset.auto||""))){var tdv=xAddDays(v[F.idate]||$("xDate").value,7);te.value=tdv;te.dataset.auto=tdv;v[20]=tdv}
  else if(!tx&&te.value&&te.value===(te.dataset.auto||"")){te.value="";te.dataset.auto="";v[20]=""}
  var miss=has?XREQ.filter(function(k){return !(v[k]||"").trim()}):[];
  S.c.forEach(function(c,k){var el=xCell("inc",r,k).parentNode;el.classList.toggle("miss",miss.indexOf(k)>-1)});
  var sev=v[9];
  ic.setAttribute("data-sev",sev);ic.setAttribute("data-inj",v[5]);
  ic.querySelector(".sevp").textContent="SEVERITY: "+(sev?sev.toUpperCase():"\u2014");
  var pr=ic.querySelector(".irk");pr.textContent="";pr.style.display="none";
  var cp=ic.querySelector(".icmp");cp.textContent=has?(miss.length?"Incomplete \u00b7 "+miss.length+" missing":"Complete"):"Draft";cp.className="icmp noprint"+(has?(miss.length?" no":" ok"):"");
  ic.querySelector(".isum").textContent=has?[v[0],v[1],v[2]].filter(Boolean).join("  \u00b7  "):"New incident \u2014 fill in the details below"});
 xIncReg(rows);$("iAdd").style.display=xIncShown>=S.n?"none":""};
var _xs=xSet;xSet=function(c){xIncShown=1;document.querySelectorAll("#vAct [data-a=\"inc\"][data-c=\""+F.idate+"\"],#vAct [data-a=\"inc\"][data-c=\"20\"]").forEach(function(e){delete e.dataset.auto});_xs(c);xStaff()};
/* compact incident printout: one A4 page per incident */
xIncRep=function(S,a,blank,solo,inch){var list=[];
 if(blank)list.push({n:1,r:S.c.map(function(){return""})});
 else(a.inc||[]).forEach(function(r,j){if(xIncOnly!=null&&j!=xIncOnly)return;if(xHas(r))list.push({n:j+1,r:r})});
 var h=solo?"":'<div class="st">'+xe(S.t)+'</div>';
 if(!list.length)return h+'<table><tbody><tr><td class="none">No incidents recorded for this shift.</td></tr></tbody></table>';
 var ck=function(t,on){return'<span class="cbx'+(on?" on":"")+'">'+(on?"&#9746;":"&#9744;")+" "+xe(t)+'</span>'};
 list.forEach(function(o){var r=o.r,v=function(k){return r[k]||""},sev=v(9),yes=v(5)=="Yes",stt=v(21)||"Open",
  cell=function(k){
   if(!blank&&!yes&&INJF.indexOf(k)>-1)return k==INJF[0]?'<div class="if" style="grid-column:span 12"><span>Injury details</span><div class="v">N/A &mdash; no injury reported</div></div>':"";
   var c=S.c[k],x=v(k),y=c[1],t=y.charAt(0),op=t=="s"?y.slice(2).split(","):[],body;
   if(op.length&&op.length<=6)body='<div class="cb">'+op.map(function(q){return ck(q,q==x)}).join("")+'</div>';
   else body='<div class="v'+(t=="a"?" a":"")+'">'+xe(t=="d"?fmtd(x):x)+'</div>';
   return'<div class="if" style="grid-column:span '+c[2]+'"><span>'+xe(c[0])+'</span>'+body+'</div>'};
  h+='<div class="ib'+(solo?" pg":"")+(blank?" bl":"")+'"><div class="ibh"><span>INCIDENT / ACCIDENT REPORT No. '+o.n+(v(8)?" &mdash; "+xe(v(8)):"")+'</span><span class="bd">'+
   '<span class="sv" style="background:'+(XSC[sev]||"transparent")+'">'+(sev?"SEVERITY: "+xe(sev).toUpperCase():"SEVERITY: ______")+'</span>'+
   '<span class="sv" style="background:'+(stt=="Closed"?"#2e7d32":"#34506f")+'">'+xe(stt).toUpperCase()+'</span></span></div>'+
   (sev=="Major"||sev=="Critical"?'<div class="al">HIGH-SEVERITY INCIDENT &mdash; Mill Manager and HSE to be notified immediately.</div>':"")+
   XG.map(function(g){return'<div class="gt">'+xe(g[0])+'</div><div class="ig">'+g[1].map(cell).join("")+'</div>'}).join("")+
   (solo?'<div class="isg">'+["REPORTED BY (SHIFT INCHARGE)","INVESTIGATED BY (HSE / ENGINEER)","REVIEWED BY (MILL MANAGER)"].map(function(t,j){return'<div class="sgl"><span class="nm">'+(j==0&&!blank?xe(inch):"")+'</span><span class="lb">'+t+'</span><span class="dt">Date: ____________</span></div>'}).join("")+'</div>':"")+'</div>'});
 return h};
xAddInc=function(ws,r,S,rows){rows.forEach(function(row,i){if(!xHas(row))return;
 put(ws,r,1,r,9,"INCIDENT REPORT No. "+(i+1)+(row[8]?"  -  "+row[8]:"")+(row[9]?"  -  SEVERITY: "+row[9].toUpperCase():""),{b:1,fill:"h",h:"left",sz:10});r++;
 XG.forEach(function(g){put(ws,r,1,r,9,g[0],{b:1,h:"left",sz:9});r++;
  g[1].forEach(function(k){var c=S.c[k],t=c[1].charAt(0),v=row[k]||"";if(!v.trim())return;v=t=="d"?fmtd(v):v;
   put(ws,r,1,r,3,c[0],{b:1,h:"left",sz:9});put(ws,r,4,r,9,v,{h:"left",ind:1,sz:10});ws.getRow(r).height=Math.max(18,Math.ceil(v.length/70)*13+5);r++})});
 r++});return r};
document.addEventListener("click",function(e){var t=e.target,q=function(s){return t.closest?t.closest(s):null},b;
 if(b=q("[data-ipr]")){var i=+b.getAttribute("data-ipr");if(!xHas(xGet().act.inc[i])){alert("This incident report is empty.");return}xIncOnly=i;var h=xReport(xGet(),false,"inc");xIncOnly=null;xDoPrint(h);return}
 if(b=q("[data-iclr]")){var j=+b.getAttribute("data-iclr");if(confirm("Clear everything entered in incident report No. "+(j+1)+"?")){XACT[3].c.forEach(function(c,k){xCell("inc",j,k).value=""});xdirty=true;xMirror();growAll()}return}
 if(b=q("[data-igo]")){var g=$("ic"+b.getAttribute("data-igo"));g.classList.remove("collapsed");g.scrollIntoView({behavior:"smooth",block:"start"});return}
 if(q("#iAdd")){if(xIncShown<XACT[3].n){xIncShown++;xIncUI();$("ic"+(xIncShown-1)).scrollIntoView({behavior:"smooth",block:"center"})}return}
 if((b=q(".ic .ich"))&&!q("button"))b.parentNode.classList.toggle("collapsed")});
document.addEventListener("change",function(e){var t=e.target;if(!t.getAttribute)return;
 if(t.getAttribute("data-qp")!==null){var ta=t.parentNode.querySelector("textarea");if(t.value){ta.value=(ta.value.trim()?ta.value.replace(/[\s;]+$/,"")+"; ":"")+t.value;ta.dispatchEvent(new Event("input",{bubbles:true}))}t.value="";return}
 if(t.getAttribute("data-a")=="att"&&t.getAttribute("data-c")=="0")xStaff()});
(function(){var st=document.createElement("style");st.textContent='.ic .qp{display:block;width:100%;height:24px;margin:1px 0 3px;font-size:11px;color:#0f2a47;background:#f3f7fb;border:1px dashed #9db8d4;border-radius:4px;padding:0 4px}';document.head.appendChild(st)})();
/* ===== end incident reporting ===== */
(function(){var st=document.createElement("style");st.textContent=[
'.sec{display:flex;align-items:center;justify-content:space-between;gap:8px}',
'.secb{display:flex;gap:6px}.secb button{padding:2px 9px;font-size:11px;background:#fff!important;color:#0f2a47!important;border:1px solid #fff!important}.secb button.alt{background:transparent!important;color:#fff!important;border-color:#ffffff88!important}',
'.xps{width:auto!important;height:26px!important;font-size:11px!important;border:1px solid #9db8d4!important;border-radius:4px;background:#fff!important;color:#0f2a47!important;padding:0 6px!important}',
'.ic{border:1px solid #111;margin-top:12px}.ich{background:#7f1d1d;color:#fff;font-weight:700;font-size:12px;letter-spacing:.5px;padding:5px 8px;display:flex;justify-content:space-between;align-items:center;text-align:left}',
'.ic .igt{background:#dbe7f3;color:#0f2a47;font-weight:700;font-size:10.5px;padding:3px 8px;border-top:1px solid #111;border-bottom:1px solid #999;text-align:left}',
'.ic .ig{display:grid;grid-template-columns:repeat(12,1fr)}.ic .if{display:block;border-right:1px solid #bbb;border-bottom:1px solid #bbb;padding:2px 5px 3px;text-align:left;min-width:0}',
'.ic .if span{display:block;font-size:9px;font-weight:700;color:#5b6672;text-transform:uppercase;letter-spacing:.2px}',
'.ic input,.ic select{text-align:left;height:26px;font-size:12px;padding:0}.ic textarea{height:44px;font-size:11.5px;padding:2px 0 0}',
'@media print{.ic{break-inside:avoid}.ic input,.ic select{height:6mm}.ic textarea{font-size:9px}}'].join("\n");document.head.appendChild(st)})();
function xSecHd(S){return'<span>'+S.t+'</span><span class="noprint secb"><button class="sm" data-sp="'+S.id+'">Print this section</button><button class="sm alt" data-sb="'+S.id+'">Print blank</button></span>'}
var XK="mpsl.activities.v1",xmem=[],xdirty=false;
function xLoad(){try{return JSON.parse(localStorage.getItem(XK)||"[]")}catch(e){return xmem}}
function xStore(a){xmem=a;try{var j=JSON.stringify(a);localStorage.setItem(XK,j);if(localStorage.getItem(XK)!==j)throw 0;return true}catch(e){alert("WARNING: this activities sheet could NOT be stored permanently in this browser (private mode, blocked storage, or full disk). Use Backup to download it, and open this file in a normal browser window.");return false}}
window.addEventListener("beforeunload",function(e){if(xdirty){e.preventDefault();e.returnValue=""}});
(function(){var st=document.createElement("style");st.textContent=
'.sec{font-weight:700;font-size:12px;letter-spacing:.4px;background:var(--hdr);color:#111;padding:5px 8px;margin:14px 0 0;border:1px solid #111;border-bottom:0;text-align:left}'+
'.at td.hr{width:3%;white-space:nowrap}.asum{font-size:11px;padding:5px 8px;border:1px solid #111;border-top:0;margin-bottom:6px;text-align:left}'+
'.ainfo input:disabled,.ainfo select:disabled{color:#111;opacity:1;-webkit-text-fill-color:#111}.ainfo td{height:24px;font-weight:700;font-size:13px}.ainfo td.l{text-align:left;padding-left:5px}.ainfo input,.ainfo select{font-weight:700;font-size:13px}.ahint{font-size:12px;color:#5b6672}'+
'.xrp{width:1060px;max-width:100%;margin:16px auto 0}#xrt td.l{text-align:left}'+
'body[data-v="act"] .fo,body[data-v="act"] #bBak,body[data-v="act"] #bRes,body[data-v="act"] #stat,body[data-v="act"] .tb1 .sep{display:none!important}'+
'@media screen{body:not(.plain) .sheet.act thead th{background:#dbe7f3!important;color:var(--navy)}body:not(.plain) .sec{background:linear-gradient(135deg,var(--navy),var(--navy2));color:#fff;border-color:var(--navy)}.pb{margin-top:26px;padding-top:16px;border-top:2px dashed #9db8d4}body:not(.plain) #xrt thead th{background:var(--navy);color:#fff;border-color:#2c4d73}body:not(.plain) #xrt tbody tr:nth-child(even) td{background:#f3f7fb}body:not(.plain) #xrt button.sm{background:var(--steel);color:#fff;border:0}body:not(.plain) #xrt button.sm.alt{background:#fff;color:var(--navy);border:1px solid #9db8d4}}'+
'@media print{.pb{break-before:page;margin-top:0;padding-top:0;border:0}.act input,.act select{height:6.6mm;font-size:11px}.act textarea{font-size:9px}.act tr{break-inside:avoid}.sec{margin-top:3mm}.act .hdr{margin-bottom:2mm}}';
document.head.appendChild(st)})();
function xHead(p){var L='<span class="logo">'+logoImg()+'</span>',f=p==1,
 fl=function(c,h){return f?h:'<span class="'+c+'"></span>'};
 return'<div class="hdr">'+L+'<div><h1>MULJIBHAI MADHVANI &amp; COMPANY LIMITED</h1><h2>STEEL DIVISION &middot; ROLLING MILL</h2><h3>MILL SHIFT ACTIVITIES SHEET</h3></div>'+L+'</div>'+
 '<table class="info ainfo"><tr><td class="l" style="width:9%">DATE</td><td style="width:16%">'+fl("xD",'<input type="date" id="xDate">')+'</td><td class="l" style="width:9%">SHIFT</td><td style="width:13%">'+fl("xS",'<select id="xShift"><option></option><option>DAY</option><option>NIGHT</option></select>')+'</td><td class="l" style="width:15%">SHIFT INCHARGE</td><td>'+fl("xI",'<select id="xInc"></select>')+'</td><td style="width:20%;font-size:10px;font-weight:400;line-height:1.5">MMCO/WI/RM/018 &middot; Supplement<br>Page '+p+' of 2</td></tr></table>'}
function xTbl(S){if(S.id=="inc")return xIncForm(S);var h='<div class="sec">'+xSecHd(S)+'</div><table class="at"><thead><tr><th style="width:3%">#</th>'+S.c.map(function(c){return'<th'+(c[2]?' style="width:'+c[2]+'%"':'')+'>'+c[0]+'</th>'}).join("")+'</tr></thead><tbody>';
 for(var r=0;r<S.n;r++){h+='<tr><td class="hr">'+(r+1)+'</td>'+S.c.map(function(c,k){var at=' data-a="'+S.id+'" data-r="'+r+'" data-c="'+k+'"',y=c[1];
  if(y=="a")return'<td><textarea class="rs"'+at+' rows="1"></textarea></td>';
  if(y=="m")return'<td><select data-tm="1"'+at+'><option></option></select></td>';
  if(y.charAt(0)=="s")return'<td><select'+at+'><option></option>'+y.slice(2).split(",").map(function(x){return'<option>'+x+'</option>'}).join("")+'</select></td>';
  if(y.charAt(0)=="l")return'<td><input class="rs" list="'+xListId(y)+'"'+at+'></td>';
  return'<td><input'+(y=="n"?' inputmode="numeric"':' class="rs"')+at+'></td>'}).join("")+'</tr>'}
 return h+'</tbody></table>'}
var xva=document.createElement("div");xva.id="vAct";xva.className="view";
xva.innerHTML='<div class="sheet act"><div class="ctl noprint" style="margin:0 0 8px"><button id="xSave">Save activities</button><button id="xNew" class="alt">New sheet</button><button id="xRep">Print report</button><button id="xPrint" class="alt">Print sheet</button><button id="xBlank" class="alt">Print blank form</button><button id="xXls" class="alt">Export to Excel</button><button id="xXlsAll" class="alt">Export all to Excel</button><button id="xBak" class="alt">Backup</button><button id="xRes" class="alt">Restore</button><label style="display:flex;align-items:center;gap:5px;font-size:12px;font-weight:600"><input type="checkbox" id="xLink" checked style="width:auto;height:auto"> Sync with Shift Log</label><button id="xSyncNow" class="alt">Sync now</button><input type="file" id="xFile" accept=".json,application/json" style="display:none"><span class="ahint" id="xMsg">Independent of the shift log: has its own date, shift and records.</span></div>'+
 xHead(1)+xTbl(XACT[0])+'<div class="asum" id="xSumBar"></div>'+xTbl(XACT[1])+'<div class="pb">'+xHead(2)+xTbl(XACT[2])+xTbl(XACT[3])+'<div class="sign"><div>PREPARED BY (SHIFT INCHARGE)</div><div>VERIFIED BY (STORES / HSE)</div><div>MILL INCHARGE</div></div></div></div>'+
 '<div class="rep noprint xrp"><h2>SAVED SHIFT ACTIVITIES</h2><table id="xrt"><thead><tr><th>DATE</th><th>SHIFT</th><th>SHIFT INCHARGE</th><th>PRESENT</th><th>ABSENT</th><th>INVENTORY ITEMS</th><th>INCIDENTS</th><th></th></tr></thead><tbody></tbody></table></div>';
document.querySelector(".scroll").appendChild(xva);
$("xInc").innerHTML=$("incharge").innerHTML;
$("tRec").insertAdjacentHTML("afterend",'<button id="tAct" class="tab" role="tab" aria-selected="false">Shift Activities</button>');
var xTS=null;
function xPut(el,v){if(el.tagName=="SELECT"&&v&&!Array.prototype.some.call(el.options,function(o){return o.value==v})){var e=document.createElement("option");e.textContent=v;el.appendChild(e)}el.value=v}
function xTimeList(sh){var st=sh=="NIGHT"?18*60:sh=="DAY"?6*60:0,n=sh?57:96,a=[];for(var i=0;i<n;i++)a.push(fmtT(st+i*15));return a}
function xFillTimes(){var sh=$("xShift").value;if(xTS===sh)return;xTS=sh;var L=xTimeList(sh),o='<option></option>'+L.map(function(t){return'<option>'+t+'</option>'}).join("");
 document.querySelectorAll('#vAct select[data-tm]').forEach(function(sel){var k=sel.value;sel.innerHTML=o;xPut(sel,k)})}
function xCell(s,r,k){return document.querySelector('#vAct [data-a="'+s+'"][data-r="'+r+'"][data-c="'+k+'"]')}
function xSay(t){$("xMsg").textContent=t;setTimeout(function(){$("xMsg").textContent="Independent of the shift log: has its own date, shift and records."},4000)}
function xGet(){var o={};XACT.forEach(function(S){o[S.id]=[];for(var r=0;r<S.n;r++)o[S.id].push(S.c.map(function(c,k){return xCell(S.id,r,k).value}))});o.inc.forEach(function(r){if(!xHas(r)){r[F.idate]="";r[20]=""}});return{date:$("xDate").value,shift:$("xShift").value,incharge:$("xInc").value,act:o,live:true,log:xLogNow()}}
function xSet(c){c=c||{};var a=c.act||{},o=$("xInc");
 $("xDate").value=c.date||(c.act?"":iso(new Date()));$("xShift").value=c.shift||"";xFillTimes();
 if(c.incharge&&!Array.prototype.some.call(o.options,function(x){return x.value==c.incharge})){var e=document.createElement("option");e.textContent=c.incharge;o.appendChild(e)}
 o.value=c.incharge||"";
 XACT.forEach(function(S){for(var r=0;r<S.n;r++)S.c.forEach(function(x,k){xPut(xCell(S.id,r,k),((a[S.id]||[])[r]||[])[k]||"")})});
 xSum();xMirror();growAll();xdirty=false}
function xMirror(){xIncUI();xFillTimes();var li=xLogNow()||{},v={xD:fmtd($("xDate").value),xS:$("xShift").value,xI:$("xInc").value,xLs:li.speed||"",xLb:li.bsize||"",xLl:li.blen||"",xLt:li.actual!=null?"Rolled "+li.actual+" / Target "+li.target+"  |  Delay "+li.delay+" min  |  HFO "+li.hfo+" L":""};for(var k in v)document.querySelectorAll("#vAct span."+k).forEach(function(e){e.textContent=v[k]})}
function xCnt(a){var c={Present:0,Absent:0,Late:0,Leave:0,Off:0,n:0};((a&&a.att)||[]).forEach(function(r){if((r[0]||"").trim())c.n++;if(c.hasOwnProperty(r[2]))c[r[2]]++});return c}
function xRows(a){return(a||[]).filter(function(r){return r.some(function(v){return(v||"").trim()})}).length}
function xSum(){var c=xCnt(xGet().act);$("xSumBar").innerHTML='<b>Listed:</b> '+c.n+' &nbsp;|&nbsp; <b>Present:</b> '+c.Present+' &nbsp;|&nbsp; <b>Late:</b> '+c.Late+' &nbsp;|&nbsp; <b>Absent:</b> '+c.Absent+' &nbsp;|&nbsp; <b>Leave/Off:</b> '+(c.Leave+c.Off)}
function xRender(){xStaff();var a=xLoad().sort(function(p,q){return p.date<q.date?1:p.date>q.date?-1:(p.shift<q.shift?1:-1)}),tb="";
 a.forEach(function(c){var t=xCnt(c.act),k=c.date+"|"+c.shift;
  tb+='<tr><td>'+fmtd(c.date)+'</td><td>'+esc(c.shift)+'</td><td class="l">'+esc(c.incharge)+'</td><td>'+(t.Present||"")+'</td><td>'+(t.Absent||"")+'</td><td>'+(xRows(c.act&&c.act.inv)||"")+'</td><td>'+(xRows(c.act&&c.act.inc)||"")+'</td><td><button class="sm alt" data-xopen="'+k+'">Open</button> <select class="xps" data-xps="'+k+'"><option value="">Print\u2026</option><option value="all">Full report</option><option value="att">Attendance</option><option value="inv">Material request</option><option value="oth">Handover notes</option><option value="inc">Incident reports</option></select> <button class="sm alt" data-xdel="'+k+'">Delete</button></td></tr>'});
 document.querySelector("#xrt tbody").innerHTML=tb||'<tr><td colspan="8" style="padding:14px;color:#666">No saved activities sheets yet.</td></tr>'}
document.addEventListener("input",function(e){if(e.target.closest&&e.target.closest("#vAct")){xdirty=true;xSum();xMirror()}});
document.addEventListener("click",function(e){var t=e.target,o=t.getAttribute&&t.getAttribute("data-xopen"),d=t.getAttribute&&t.getAttribute("data-xdel");
 if(!o&&!d)return;var q=(o||d).split("|"),a=xLoad();
 if(o){var f=a.filter(function(x){return x.date==q[0]&&x.shift==q[1]})[0];if(f&&(!xdirty||confirm("You have UNSAVED entries on this sheet. Open another and lose them?"))){xSet(f);var L=$("xLink");if(L.checked&&($("date").value!=f.date||$("shift").value!=f.shift)){L.checked=false;xLinkUI();xSay("Opened "+fmtd(f.date)+" "+f.shift+". Sync unticked because the Shift Log is on a different date/shift.")}window.scrollTo(0,0)}}
 else if(confirm("PERMANENTLY delete the activities sheet for "+fmtd(q[0])+" ("+q[1]+")?\n\nThis cannot be undone. Use Backup first if you may need it again.")){xStore(a.filter(function(x){return !(x.date==q[0]&&x.shift==q[1])}));xRender()}});
$("xSave").onclick=function(){var c=xGet();delete c.live;
 if(!c.date||!c.shift){alert("Please select the date and the shift (Day or Night) before saving.");return}
 var a=xLoad();if(a.some(function(x){return x.date==c.date&&x.shift==c.shift})&&!confirm("An activities sheet for "+fmtd(c.date)+" ("+c.shift+" shift) is already saved. Replace it?"))return;
 a=a.filter(function(x){return !(x.date==c.date&&x.shift==c.shift)});a.push(c);if(!xStore(a))return;xdirty=false;xSay("Saved: "+fmtd(c.date)+" "+c.shift+" shift.");xRender()};
$("xNew").onclick=function(){if(!xdirty||confirm("You have UNSAVED entries on this sheet. Start a new blank sheet and lose them?"))xSet(xBlankHdr())};
$("xPrint").onclick=function(){xMirror();xSum();growAll();window.print()};
$("xBak").onclick=function(){var a=xLoad();if(!a.length){alert("There are no saved activities sheets to back up yet.");return}
 var b=new Blob([JSON.stringify({app:"mill-shift-activities",records:a},null,1)],{type:"application/json"}),u=URL.createObjectURL(b),l=document.createElement("a");
 l.href=u;l.download="Mill_Shift_Activities_Backup_"+iso(new Date())+".json";document.body.appendChild(l);l.click();l.remove();setTimeout(function(){URL.revokeObjectURL(u)},1000);xSay("Backup downloaded ("+a.length+" sheets).")};
$("xRes").onclick=function(){$("xFile").click()};
$("xFile").onchange=function(){var f=this.files[0],inp=this;if(!f)return;var rd=new FileReader();rd.onload=function(){try{var d=JSON.parse(rd.result),n=d.records||d;
 if(!Array.isArray(n)||n.some(function(x){return !x.date||!x.shift||!x.act}))throw 0;
 if(!confirm("Restore "+n.length+" activities sheets? Existing sheets with the same date and shift will be OVERWRITTEN."))return;
 var a=xLoad().filter(function(y){return !n.some(function(x){return y.date==x.date&&y.shift==x.shift})}).concat(n);
 if(xStore(a)){xSay("Restored "+n.length+" sheets.");xRender()}}catch(e){alert("That file is not a valid Shift Activities backup.")}inp.value=""};rd.readAsText(f)};
$("xDate").addEventListener("click",function(){try{this.showPicker()}catch(e){}});
$("tAct").onclick=function(){$("vForm").className="view";$("vRec").className="view";
 ["tForm","tRec"].forEach(function(i){$(i).className="tab";$(i).setAttribute("aria-selected","false")});
 document.body.setAttribute("data-v","act");window.scrollTo(0,0)};
new MutationObserver(function(){var on=document.body.getAttribute("data-v")=="act",t=$("tAct");
 xva.className="view"+(on?" on":"");t.className="tab"+(on?" on":"");t.setAttribute("aria-selected",on?"true":"false");if(on){xSync();xMirror();xSum();xRender();growAll()}}).observe(document.body,{attributes:true,attributeFilter:["data-v"]});
/* logo chooser: stores the logo in this browser and reloads */
$("bLogo").onclick=function(){$("fLogo").click()};
$("fLogo").onchange=function(){var f=this.files[0],inp=this;if(!f)return;
 var rd=new FileReader();rd.onload=function(){var im=new Image();im.onload=function(){
  var cv=document.createElement("canvas"),s=Math.min(1,256/Math.max(im.width,im.height));cv.width=Math.round(im.width*s);cv.height=Math.round(im.height*s);
  cv.getContext("2d").drawImage(im,0,0,cv.width,cv.height);
  if((dirty||xdirty)&&!confirm("You have UNSAVED entries. Changing the logo reloads the page and they will be lost. Continue?"))return;
  try{localStorage.setItem("mpsl.logo",cv.toDataURL("image/png").split(",")[1]);dirty=xdirty=false;location.reload()}catch(e){alert("Could not store the logo in this browser.")}};
  im.onerror=function(){alert("That file is not a usable image.")};im.src=rd.result};rd.readAsDataURL(f);inp.value=""};
/* Excel sheet for one activities record */
function xAddAct(wb,c){var a=c.act||{},
 ws=wb.addWorksheet(("Act "+(c.date||"")+" "+(c.shift||"")).replace(/[\\\/\?\*\[\]:]/g,"-").slice(0,31),{views:[{showGridLines:false}]}),r=5;
 [5,26,16,14,10,14,24,18,18].forEach(function(w,i){ws.getColumn(i+1).width=w});
 [[1,"MULJIBHAI MADHVANI & COMPANY LIMITED",16,28],[2,"STEEL DIVISION - ROLLING MILL",11,18],[3,"MILL SHIFT ACTIVITIES SHEET  -  "+fmtd(c.date)+"  -  "+(c.shift||"")+" SHIFT  -  "+(c.incharge||""),11,20]].forEach(function(t){put(ws,t[0],1,t[0],9,t[1],{sz:t[2],b:1,bd:false});ws.getRow(t[0]).height=t[3]});
 if(wb._lg){ws.addImage(wb._lg[0],{tl:{col:0.2,row:0.1},ext:{width:58,height:57}});ws.addImage(wb._lg[1],{tl:{col:8.3,row:0.1},ext:{width:58,height:57}})}
 put(ws,4,1,4,9,"Doc. ref: MMCO/WI/RM/018 (Supplement)  |  Shift hours: "+(c.shift=="NIGHT"?"19:00 - 07:00":c.shift=="DAY"?"07:00 - 19:00":"-"),{sz:9,bd:false});
 XACT.forEach(function(S){var n=S.c.length;if(S.id=="oth")ws.getRow(r-1).addPageBreak();
  put(ws,r,1,r,9,S.t,{b:1,fill:"h",h:"left",sz:10});r++;if(S.id=="inc"){r=xAddInc(ws,r,S,a.inc||[]);r++;return}
  put(ws,r,1,r,1,"#",{b:1,fill:"h"});S.c.forEach(function(x,k){put(ws,r,k+2,r,k==n-1?9:k+2,x[0],{b:1,fill:"h"})});ws.getRow(r).height=24;r++;
  (a[S.id]||[]).forEach(function(row,i){var L=0;put(ws,r,1,r,1,i+1,{});
   S.c.forEach(function(x,k){var v=row[k]||"",col=k+2,end=k==n-1?9:col;if(x[1]=="a")L=Math.max(L,Math.ceil(v.length/28));
    put(ws,r,col,r,end,x[1]=="n"?nv(v):v,{h:(x[1]=="a"||(x[1]=="t"&&k==0))?"left":"center",ind:x[1]=="a"?1:0,sz:10})});
   ws.getRow(r).height=Math.max(20,L*12+6);r++});
  if(S.id=="att"){var q=xCnt(a);put(ws,r,1,r,9,"Listed: "+q.n+"   |   Present: "+q.Present+"   |   Late: "+q.Late+"   |   Absent: "+q.Absent+"   |   Leave/Off: "+(q.Leave+q.Off),{b:1,h:"left",sz:10});r++}
  r++});
 r+=2;[[1,3,"PREPARED BY (SHIFT INCHARGE)"],[4,6,"VERIFIED BY (STORES / HSE)"],[7,9,"MILL INCHARGE"]].forEach(function(s){put(ws,r,s[0],r,s[1],s[2],{b:1,bd:false});for(var x=s[0];x<=s[1];x++)ws.getCell(r,x).border={top:T}});
 ws.pageSetup={paperSize:9,orientation:"landscape",fitToPage:true,fitToWidth:1,fitToHeight:0,horizontalCentered:true,margins:{left:0.3,right:0.3,top:0.3,bottom:0.3,header:0.2,footer:0.2}}}
$("xXls").onclick=function(){if(!need())return;var c=xGet();mkwb(function(wb){xAddAct(wb,c);save(wb,"Shift_Activities_"+(c.date||"blank")+"_"+(c.shift||"")+".xlsx")})};
$("xXlsAll").onclick=function(){if(!need())return;var a=xLoad().sort(function(p,q){return p.date<q.date?-1:p.date>q.date?1:(p.shift<q.shift?-1:1)});if(!a.length){alert("No saved activities sheets yet.");return}
 mkwb(function(wb){a.forEach(function(c){xAddAct(wb,c)});save(wb,"Shift_Activities_All_"+iso(new Date())+".xlsx")})};
/* ===== Professional independent print: Shift Activities Report ===== */
(function(){var st=document.createElement("style");st.textContent=[
'#xPrintArea{display:none}',
'@page xrep{size:A4 landscape;margin:9mm 9mm 13mm 9mm;@bottom-right{content:"Page " counter(page) " of " counter(pages);font:8pt Arial;color:#444}@bottom-left{content:"MMCO/WI/RM/018 - Shift Supplement";font:8pt Arial;color:#444}}',
'@media print{body.xprint{background:#fff!important}body.xprint .toolbar,body.xprint .scroll{display:none!important}body.xprint #xPrintArea{display:block;page:xrep}}',
'.xr{font-family:Arial,Helvetica,sans-serif;color:#111;font-size:10pt}',
'.xr .hd{display:flex;align-items:center;justify-content:center;gap:18px;padding-bottom:6px;border-bottom:3px solid #0f2a47;margin-bottom:8px}',
'.xr .hd .logo{width:60px;height:60px}.xr .hd h1{font-size:16pt;color:#0f2a47}.xr .hd h2{font-size:11pt;color:#0f2a47;margin-top:1px}.xr .hd h3{font-size:12pt;letter-spacing:1px;margin:3px 0 0;color:#111}',
'.xr table{width:100%;border-collapse:collapse}.xr td,.xr th{border:1px solid #444;padding:3px 5px;font-size:9pt;text-align:left;vertical-align:top}',
'.xr th{background:#dbe3ee;color:#0f2a47;font-weight:700;text-align:center;font-size:8.5pt}.xr thead{display:table-header-group}.xr tr{break-inside:avoid}',
'.xr .meta td{font-size:9.5pt;height:7mm;vertical-align:middle}.xr .meta td.k{background:#eef2f7;font-weight:700;color:#0f2a47;width:11%}',
'.xr .kpi{display:flex;gap:6px;margin:8px 0}.xr .kpi div{flex:1;border:1px solid #444;border-top:3px solid #0f2a47;text-align:center;padding:4px 2px}.xr .kpi b{display:block;font-size:15pt;color:#0f2a47}.xr .kpi span{font-size:7pt;text-transform:uppercase;letter-spacing:.3px;color:#333}',
'.xr .st{background:#0f2a47;color:#fff;font-weight:700;font-size:9.5pt;letter-spacing:.5px;padding:4px 7px;margin-top:10px;break-after:avoid}',
'.xr td.c{text-align:center}.xr td.n{width:3%;text-align:center}.xr td.pre{white-space:pre-wrap}',
'.xr tr.tc td{background:#fde7c8}.xr tr.tu td{background:#fff3d6}.xr tr.ti td{background:#fbdcdc}.xr tr.bl td{height:8mm}',
'.xr .none{text-align:center;color:#555;font-style:italic;padding:7px}',
'.xr .sg{display:grid;grid-template-columns:1fr 1fr 1fr;gap:40px;margin-top:22px;break-inside:avoid}.xr .sgl .nm{display:block;min-height:18px;text-align:center}.xr .sgl .lb{display:block;border-top:1px solid #111;padding-top:3px;text-align:center;font-weight:700;font-size:9pt}',
'.xr .ft{margin-top:8px;font-size:7.5pt;color:#444;display:flex;justify-content:space-between}',
'.xr .ib{margin-top:8px;break-inside:avoid}.xr .ib.pg+.ib.pg{break-before:page;margin-top:0}',
'.xr .gt{background:#dbe3ee;color:#0f2a47;font-weight:700;font-size:8.5pt;padding:2px 6px;border:1px solid #444;border-bottom:0;margin-top:4px}',
'.xr .ig{display:grid;grid-template-columns:repeat(12,1fr);border:1px solid #444;border-right:0;border-bottom:0}',
'.xr .if{border-right:1px solid #444;border-bottom:1px solid #444;padding:1px 4px 2px;min-width:0}.xr .if span{display:block;font-size:6.5pt;font-weight:700;color:#0f2a47;text-transform:uppercase}',
'.xr .if .v{font-size:9pt;min-height:5.5mm;white-space:pre-wrap;word-break:break-word}.xr .if .v.a{min-height:14mm}'].join("\n");
document.head.appendChild(st)})();
(function(){var st=document.createElement("style");st.textContent=[
'.ic{border:1px solid #c9d6e6;border-left:6px solid #94a3b8;border-radius:8px;overflow:hidden;box-shadow:0 3px 10px #0f2a4724;background:#fff;margin-top:16px}',
'.ic[data-sev="Minor"]{border-left-color:#2e7d32}.ic[data-sev="Moderate"]{border-left-color:#d4a017}.ic[data-sev="Major"]{border-left-color:#e8590c}.ic[data-sev="Critical"]{border-left-color:#b91c1c}',
'.ic .ich{background:linear-gradient(135deg,#0f2a47,#173d66);color:#fff;padding:8px 12px;font-size:13px;letter-spacing:.6px}',
'.sevp{background:#ffffff26;border:1px solid #ffffff55;border-radius:999px;padding:2px 12px;font-size:10.5px;font-weight:700;letter-spacing:.5px;margin-left:12px}',
'.ic[data-sev="Minor"] .sevp{background:#2e7d32;border-color:#2e7d32}.ic[data-sev="Moderate"] .sevp{background:#d4a017;border-color:#d4a017;color:#1b1300}.ic[data-sev="Major"] .sevp{background:#e8590c;border-color:#e8590c}.ic[data-sev="Critical"] .sevp{background:#b91c1c;border-color:#b91c1c}',
'.ic .igt{background:#eef3f9;color:#0f2a47;font-size:10.5px;letter-spacing:.7px;padding:5px 12px;border-top:1px solid #c9d6e6;border-bottom:1px solid #dbe5f0}',
'.ic .if{border-right:1px solid #e3eaf2;border-bottom:1px solid #e3eaf2;padding:5px 10px 6px}.ic .if span{font-size:9px;color:#51647a;letter-spacing:.5px}',
'.ic input,.ic select{height:28px;font-size:12.5px;border-bottom:1px dashed #b9c6d6;border-radius:0}.ic textarea{font-size:12px;border-bottom:1px dashed #b9c6d6}',
'@page xinc{size:A4 portrait;margin:9mm 10mm 13mm 10mm;@bottom-right{content:"Page " counter(page) " of " counter(pages);font:8pt Arial;color:#444}@bottom-left{content:"MMCO/WI/RM/018 - Incident / Accident Report";font:8pt Arial;color:#444}}',
'@media print{body.xprint.xprint-inc #xPrintArea{page:xinc}}',
'.xr .ib{border:1.5px solid #0f2a47;margin-top:8px}',
'.xr .ibh{display:flex;justify-content:space-between;align-items:center;background:#0f2a47;color:#fff;padding:5px 8px;font-weight:700;font-size:10pt;letter-spacing:.6px}',
'.xr .sv{padding:2px 10px;border-radius:3px;font-size:8.5pt;color:#fff;border:1px solid #fff}',
'.xr .gt{background:#e6edf6;color:#0f2a47;border:0;border-top:1px solid #0f2a47;border-bottom:1px solid #8a97a8;margin-top:0;padding:3px 8px;font-size:8.5pt;letter-spacing:.5px}',
'.xr .ib .ig{border:0;border-right:0}.xr .ib .if{border-right:1px solid #8a97a8;border-bottom:1px solid #8a97a8;padding:2px 6px 3px}.xr .ib .ig .if:nth-last-child(1){border-bottom:1px solid #8a97a8}',
'.xr .if span{font-size:6.5pt;letter-spacing:.3px;color:#34506f}',
'.xr .cb{display:flex;flex-wrap:wrap;gap:2px 12px;padding-top:2px}.xr .cbx{font-size:9pt;white-space:nowrap}',
'.xr.inc .if .v.a{min-height:22mm}.xr.inc .if .v{min-height:6mm}',
'.xr .isg{display:grid;grid-template-columns:repeat(3,1fr);gap:22px;padding:20px 10px 8px;break-inside:avoid}',
'.xr .isg .sgl .nm{display:block;min-height:16px;text-align:center;font-size:9pt}.xr .isg .lb{display:block;border-top:1px solid #111;padding-top:2px;text-align:center;font-weight:700;font-size:7.5pt}.xr .isg .dt{display:block;text-align:center;font-size:7.5pt;color:#444;margin-top:5px}',
'.xr.inc>.sg{display:none}'].join("\n");document.head.appendChild(st)})();
(function(){var st=document.createElement("style");st.textContent=[
'.xr .hd{display:grid;grid-template-columns:72px 1fr 72px;align-items:center;gap:10px;padding:0 0 7px;border-bottom:3px solid #f59e0b;margin-bottom:0}',
'.xr .hd .hl{display:flex;justify-content:center}.xr .hd .logo{width:64px;height:64px}.xr .hd .logo svg,.xr .hd .logo img{width:100%;height:100%;display:block}',
'.xr .hc{text-align:center}.xr .hc .co{font-size:15pt;font-weight:700;color:#0f2a47;letter-spacing:.4px}.xr .hc .dv{font-size:9.5pt;font-weight:700;color:#34506f;letter-spacing:1.4px;margin-top:2px}',
'.xr .tt{background:#0f2a47;color:#fff;text-align:center;font-weight:700;font-size:12.5pt;letter-spacing:1.6px;padding:6px 8px}',
'.xr .meta{margin-top:0}.xr .meta td{font-size:9pt;height:6.5mm;vertical-align:middle}.xr .meta td.k{width:14%}'].join("\n");document.head.appendChild(st)})();
/* black-and-white professional print layout (no colour fills, light ink) */
(function(){var st=document.createElement("style");st.textContent=[
'.xr{font-size:10pt;color:#000}',
'.xr .hd{border-bottom:2px solid #000;padding-bottom:6px}.xr .hd .logo{width:56px;height:56px}.xr .hd .logo svg,.xr .hd .logo img{filter:none}',
'.xr .hc .co{font-size:15pt;font-weight:700;color:#000;letter-spacing:.5px}.xr .hc .dv{font-size:9.5pt;font-weight:400;color:#000;letter-spacing:1.6px}',
'.xr .tt{background:#fff!important;color:#000!important;border-top:1.5px solid #000;border-bottom:1.5px solid #000;font-size:13pt;font-weight:700;letter-spacing:2px;padding:6px}',
'.xr .meta td{border:1px solid #000;font-size:9.5pt;font-weight:400;color:#000}.xr .meta td.k{background:#ececec!important;color:#000!important;font-size:7.5pt;font-weight:700;letter-spacing:.4px}',
'.xr .st{background:#e0e0e0!important;color:#000!important;border:1px solid #000;font-size:10pt;font-weight:700;letter-spacing:.6px;padding:3px 8px}',
'.xr th{background:#ececec!important;color:#000!important;border:1px solid #000;font-size:8pt;font-weight:700}',
'.xr td{border:1px solid #000;font-size:9.5pt;font-weight:400;color:#000}',
'.xr tr.tc td{background:#d9d9d9!important}.xr tr.tu td{background:#ececec!important}.xr tr.ti td{background:#e4e4e4!important}',
'.xr .kpi div{border:1px solid #000;border-top:2px solid #000}.xr .kpi b{font-size:15pt;font-weight:700;color:#000}.xr .kpi span{font-weight:400;color:#000}',
'.xr .ib{border:1.5px solid #000;margin-top:6px}',
'.xr .ibh{background:#fff!important;color:#000!important;border-bottom:1.5px solid #000;font-size:11pt;font-weight:700;padding:5px 8px;letter-spacing:.5px}',
'.xr .sv{background:#fff!important;color:#000!important;border:1px solid #000;border-radius:0;font-size:8.5pt;font-weight:700;padding:2px 9px}',
'.xr .gt{background:#e0e0e0!important;color:#000!important;border:0;border-top:1px solid #000;border-bottom:1px solid #000;font-size:8.5pt;font-weight:700;letter-spacing:.7px;padding:2px 8px}',
'.xr .ib .if{border-right:1px solid #000;border-bottom:1px solid #000;padding:2px 6px 3px}',
'.xr .if span{font-size:6.5pt;font-weight:700;color:#333;letter-spacing:.3px}',
'.xr .ib .if .v{font-size:10pt;font-weight:400;color:#000;min-height:6mm}',
'.xr .ib .if .v.a{min-height:16mm}.xr .ib.bl .if .v.a{min-height:30mm}',
'.xr .cbx{font-size:9pt;font-weight:400;padding:0;background:none!important;color:#000}.xr .cbx.on{font-weight:700;text-decoration:underline}',
'.xr .al{background:#f2f2f2!important;color:#000!important;border:1.5px solid #000;font-size:9pt;font-weight:700;padding:3px 8px}',
'.xr .isg{padding:18px 8px 4px;gap:28px}.xr .isg .lb,.xr .sgl .lb{border-top:1px solid #000;font-weight:700;font-size:8pt;color:#000}',
'.xr .sg{gap:46px}.xr .ft{border-top:1px solid #000;padding-top:3px;font-weight:400;color:#000}'].join("\n");document.head.appendChild(st)})();
/* print quality refinements: typography, rules, spacing, coloured logo */
(function(){var st=document.createElement("style");st.textContent=[
'@page xinc{margin:10mm 12mm 14mm 12mm}@page xrep{margin:9mm 10mm 14mm 10mm}',
'.xr{font-family:"Segoe UI",Calibri,Arial,Helvetica,sans-serif;line-height:1.3;text-rendering:geometricPrecision;-webkit-font-smoothing:antialiased}',
'.xr .hd{grid-template-columns:84px 1fr 84px;gap:12px;padding-bottom:8px;border-bottom:3px double #000}',
'.xr .hd .logo{width:62px;height:62px;-webkit-print-color-adjust:exact;print-color-adjust:exact}',
'.xr .hc .co{font-size:16pt;letter-spacing:.8px}.xr .hc .dv{font-size:9pt;letter-spacing:2.2px;margin-top:3px}',
'.xr .tt{margin-top:8px;font-size:13pt;letter-spacing:3px;padding:7px 6px}',
'.xr .meta{margin-top:7px}.xr .meta td{padding:4px 7px}',
'.xr td,.xr th{padding:4px 6px;vertical-align:middle}.xr td.pre{vertical-align:top}',
'.xr th{letter-spacing:.3px}',
'.xr .st{margin-top:12px;letter-spacing:.9px;padding:4px 9px}',
'.xr .ib{border:1.25pt solid #000;margin-top:8px}',
'.xr .ibh{padding:6px 10px}',
'.xr .gt{letter-spacing:.9px;padding:3px 10px}',
'.xr .ib .if{padding:3px 8px 5px}',
'.xr .if span{margin-bottom:2px;letter-spacing:.5px;color:#222}',
'.xr .ib .if .v{font-size:10.5pt;min-height:6.5mm;line-height:1.35}',
'.xr .cb{gap:3px 16px;padding-top:3px}.xr .cbx{font-size:9.5pt}',
'.xr .isg{padding:24px 10px 6px;gap:34px}.xr .isg .nm{min-height:24px}.xr .isg .dt{margin-top:6px;font-size:7.5pt;color:#222}',
'.xr .sg{margin-top:28px}',
'.xr .ft{margin-top:12px;font-size:7.5pt;color:#333}',
'.xr .kpi{gap:8px;margin:10px 0}.xr .kpi div{padding:5px 3px}'].join("\n");document.head.appendChild(st)})();
var xpa=document.createElement("div");xpa.id="xPrintArea";document.body.appendChild(xpa);
function xe(v){return String(v==null?"":v).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;")}
function xRepTbl(S,a,blank){var BL={att:16,inv:8,oth:4,inc:5},list=[];
 if(blank){for(var i=0;i<BL[S.id];i++)list.push(S.c.map(function(){return""}))}
 else list=(a[S.id]||[]).filter(function(r){return r.some(function(v){return(v||"").trim()})});
 var h='<div class="st">'+xe(S.t)+'</div><table><thead><tr><th class="n">#</th>'+S.c.map(function(c){return'<th'+(c[2]?' style="width:'+c[2]+'%"':'')+'>'+xe(c[0])+'</th>'}).join("")+'</tr></thead><tbody>';
 if(!list.length)h+='<tr><td class="none" colspan="'+(S.c.length+1)+'">No entries recorded for this shift.</td></tr>';
 list.forEach(function(r,i){var cl=blank?"bl":"";
  if(S.id=="inv"&&r[5]=="Critical")cl="tc";else if(S.id=="inv"&&r[5]=="Urgent")cl="tu";
  if(S.id=="inc"&&r[5]=="Yes")cl="ti";
  h+='<tr class="'+cl+'"><td class="n">'+(i+1)+'</td>'+S.c.map(function(c,k){var y=c[1];return'<td class="'+(y=="a"?"pre":(y=="n"||y.charAt(0)=="s"?"c":""))+'">'+xe(r[k])+'</td>'}).join("")+'</tr>'});
 return h+'</tbody></table>'}
function xRepNo(c,only){if(only=="inc"&&xIncOnly!=null){var q=(c.act&&c.act.inc||[])[xIncOnly];if(q&&q[8])return q[8]}var pf={att:"ATT",inv:"REQ",oth:"HOV",inc:"INC"}[only]||"SAR",dg=(c.date||"").replace(/-/g,"");return dg?pf+"-"+dg+"-"+(c.shift?c.shift.charAt(0):"X"):""}
function xReport(c,blank,only){var a=c.act||{},li=xLogOf(c),q=xCnt(a),hrs=c.shift=="NIGHT"?"19:00 - 07:00":c.shift=="DAY"?"07:00 - 19:00":"",
 inj=(a.inc||[]).filter(function(r){return r[5]=="Yes"}).length,
 K=function(n,l){return'<div><b>'+n+'</b><span>'+l+'</span></div>'},L='<span class="logo">'+logoImg()+'</span>';
 var h='<div class="xr'+(only=="inc"?" inc":"")+'"><div class="hd"><div class="hl">'+L+'</div><div class="hc"><div class="co">MULJIBHAI MADHVANI &amp; COMPANY LIMITED</div><div class="dv">STEEL DIVISION &middot; ROLLING MILL</div></div><div class="hl">'+L+'</div></div><div class="tt">'+(only?XMETA[only].rt:"SHIFT ACTIVITIES REPORT")+'</div>'+
 '<table class="meta"><tr><td class="k">DATE</td><td>'+(xe(fmtd(c.date))||"________")+'</td><td class="k">SHIFT</td><td>'+(xe(c.shift)?xe(c.shift)+' SHIFT'+(hrs?' ('+hrs+')':''):"________")+'</td><td class="k">SHIFT INCHARGE</td><td>'+(xe(c.incharge)||"________________")+'</td></tr>'+
 '<tr><td class="k">DOC. REF.</td><td>MMCO/WI/RM/018 (Supplement)</td><td class="k">REPORT NO.</td><td>'+(xe(xRepNo(c,only))||"________________")+'</td><td class="k">PRINTED</td><td>'+new Date().toLocaleString("en-GB")+'</td></tr></table>';
 if(!blank&&!only)h+='<div class="kpi">'+K(q.n,"Staff listed")+K(q.Present,"Present")+K(q.Late,"Late")+K(q.Absent,"Absent")+K(q.Leave+q.Off,"Leave / off")+K(xRows(a.inv),"Items requested")+K(xRows(a.inc),"Incidents")+K(inj,"Injuries")+'</div>';
 XACT.forEach(function(S){if(only&&S.id!=only)return;h+=S.id=="inc"?xIncRep(S,a,blank,!!only,c.incharge):xRepTbl(S,a,blank)});
 h+='<div class="sg">'+(only?XMETA[only].sg.map(function(t,i){return[t,i||blank?"":c.incharge]}):[["PREPARED BY (SHIFT INCHARGE)",blank?"":c.incharge],["VERIFIED BY (STORES / HSE)",""],["MILL INCHARGE",""]]).map(function(s){return'<div class="sgl"><span class="nm">'+xe(s[1])+'</span><span class="lb">'+s[0]+'</span></div>'}).join("")+'</div>'+
 '<div class="ft"><span>Printed: '+new Date().toLocaleString("en-GB")+'</span><span>MMCO/WI/RM/018 &middot; Shift Activities Report &middot; Internal use</span></div></div>';
 return h}
function xDoPrint(html){xpa.innerHTML=html;document.body.classList.add("xprint");document.body.classList.toggle("xprint-inc",html.indexOf('class="xr inc"')>-1);setTimeout(function(){window.print()},60)}
window.addEventListener("afterprint",function(){document.body.classList.remove("xprint");document.body.classList.remove("xprint-inc")});
$("xRep").onclick=function(){xDoPrint(xReport(xGet(),false))};
$("xBlank").onclick=function(){xDoPrint(xReport({date:"",shift:"",incharge:"",act:{}},true))};
/* independent printing of each activity section */
document.addEventListener("click",function(e){var t=e.target,p=t.getAttribute&&t.getAttribute("data-sp"),b=t.getAttribute&&t.getAttribute("data-sb");
 if(p){xMirror();xDoPrint(xReport(xGet(),false,p))}else if(b)xDoPrint(xReport({date:"",shift:"",incharge:"",act:{}},true,b))});
document.addEventListener("change",function(e){var t=e.target,k=t.getAttribute&&t.getAttribute("data-xps");if(!k||!t.value)return;
 var q=k.split("|"),v=t.value,f=xLoad().filter(function(x){return x.date==q[0]&&x.shift==q[1]})[0];t.value="";if(f)xDoPrint(xReport(f,false,v=="all"?undefined:v))});

xSet();

/* ===== Synchronise the activities documents with the Shift Log ===== */
function logInfo(r){var s=sums(r);return{speed:r.speed||"",bsize:r.bsize||"",blen:r.blen||"",target:s[0],actual:s[1],misroll:s[2],hotout:s[3],delay:s.slice(4).reduce(function(x,y){return x+y},0),hfo:hf(r)}}
function xLogFind(d,s){return load().filter(function(x){return x.date==d&&x.shift==s})[0]}
function xLogNow(){var d=$("xDate").value,s=$("xShift").value;if(!d||!s)return null;var lr=getRec();if(lr.date==d&&lr.shift==s)return logInfo(lr);var f=xLogFind(d,s);return f?logInfo(f):null}
function xLogOf(c){if(c.live&&c.log)return c.log;var f=c.date&&c.shift?xLogFind(c.date,c.shift):null;return f?logInfo(f):(c.log||{})}
function xLogRows(li){var f=function(v,u){return v==null||v===""?"":xe(v)+(u||"")},k=function(t){return'<td class="k">'+t+'</td>'};
 return'<tr>'+k("MILL SPEED")+'<td>'+f(li.speed)+'</td>'+k("BILLET SIZE")+'<td>'+f(li.bsize)+'</td>'+k("BILLET LENGTH")+'<td>'+f(li.blen)+'</td>'+k("BILLETS TGT / ACT")+'<td>'+(li.target!=null?li.target+" / "+li.actual:"")+'</td></tr><tr>'+k("TOTAL DELAY")+'<td>'+f(li.delay," min")+'</td>'+k("MISROLL")+'<td>'+f(li.misroll)+'</td>'+k("HOTOUT")+'<td>'+f(li.hotout)+'</td>'+k("HFO USED")+'<td>'+f(li.hfo," L")+'</td></tr>'}
function xSetInc(i){if(!i)return;var o=$("xInc");if(!Array.prototype.some.call(o.options,function(x){return x.value==i})){var e=document.createElement("option");e.textContent=i;o.appendChild(e)}o.value=i}
function xBlankHdr(){return $("xLink").checked&&$("date").value&&$("shift").value?{date:$("date").value,shift:$("shift").value,incharge:$("incharge").value}:undefined}
function xSync(force){var L=$("xLink");if(!force&&!L.checked)return;var d=$("date").value,s=$("shift").value,i=$("incharge").value;
 if(!d||!s){xSetInc(i);xMirror();xSum();return}
 var ch=$("xDate").value!=d||$("xShift").value!=s;
 if(ch&&xdirty){if(!force){xSay("Shift Log is now "+fmtd(d)+" "+s+"; unsaved activities kept on "+fmtd($("xDate").value)+" "+$("xShift").value+". Save them, then press Sync now.");return}
  if(!confirm("Switch the activities header to the Shift Log ("+fmtd(d)+" "+s+")? Entries on this sheet stay, but will be filed under this date and shift."))return}
 if(ch&&!xdirty){var f=xLoad().filter(function(x){return x.date==d&&x.shift==s})[0];xSet(f||{date:d,shift:s,incharge:i})}
 $("xDate").value=d;$("xShift").value=s;xSetInc(i);xMirror();xSum()}
function xLinkUI(){var on=$("xLink").checked;["xDate","xShift","xInc"].forEach(function(id){$(id).disabled=on})}
$("xLink").onchange=function(){xLinkUI();if(this.checked)xSync(true)};
$("xSyncNow").onclick=function(){xSync(true)};
["date","shift","incharge"].forEach(function(id){$(id).addEventListener("change",function(){xSync()})});
xLinkUI();xSync();

/* ---------- Excel export ---------- */
var T={style:"thin",color:{argb:"FF000000"}};
function box(ws,r1,c1,r2,c2){for(var r=r1;r<=r2;r++)for(var c=c1;c<=c2;c++)ws.getCell(r,c).border={left:c==c1?T:undefined,right:c==c2?T:undefined,top:r==r1?T:undefined,bottom:r==r2?T:undefined}}
function put(ws,r1,c1,r2,c2,v,o){o=o||{};if(r2>r1||c2>c1)ws.mergeCells(r1,c1,r2,c2);
  for(var r=r1;r<=r2;r++)for(var c=c1;c<=c2;c++){var x=ws.getCell(r,c);
    x.font={name:"Arial",size:o.sz||9,bold:!!o.b};
    x.alignment={horizontal:o.h||"center",vertical:"middle",wrapText:true,indent:o.ind||0};
    if(o.fill)x.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFE7E7E7"}}}
  var m=ws.getCell(r1,c1);m.value=v;if(o.fmt)m.numFmt=o.fmt;if(o.bd!==false)box(ws,r1,c1,r2,c2);return m}
function nv(v){var n=parseFloat(v);return(v===""||isNaN(n))?null:n}
function addForm(wb,c){
  var ws=wb.addWorksheet(((c.date||"blank")+" "+(c.shift||"")).replace(/[\\\/\?\*\[\]:]/g,"-").slice(0,31),{views:[{showGridLines:false}]});
  [11,9,8,8,8,8,6.5,6.5,6.5,6.5,6.5,6.5,6.5,7.5,7.5,9,8,28].forEach(function(w,i){ws.getColumn(i+1).width=w});
  [[1,"MULJIBHAI MADHVANI & COMPANY LIMITED",16,28],[2,"STEEL DIVISION",11,18],[3,"MILL SHIFT LOG SHEET",12,20]].forEach(function(t){put(ws,t[0],1,t[0],18,t[1],{sz:t[2],b:1,bd:false});ws.getRow(t[0]).height=t[3]});
  addLogos(wb,ws);ws.getRow(4).height=6;ws.getRow(5).height=22;ws.getRow(6).height=22;ws.getRow(7).height=6;
  put(ws,5,1,5,2,"SHIFT",{b:1,h:"left"});var sc=put(ws,5,3,5,4,c.shift,{sz:11,b:1});sc.dataValidation={type:"list",allowBlank:true,formulae:['"DAY,NIGHT"']};
  put(ws,6,1,6,2,"SHIFT INCHARGE",{b:1,h:"left"});put(ws,6,3,6,4,c.incharge,{sz:11,b:1});
  put(ws,5,5,6,5,"MILL SPEED",{b:1});put(ws,5,6,6,6,c.speed,{sz:11});
  put(ws,5,7,5,8,"BILLET SIZE",{b:1,h:"left"});put(ws,5,9,5,10,c.bsize,{sz:11});
  put(ws,6,7,6,8,"BILLET LENGTH",{b:1,h:"left"});put(ws,6,9,6,10,c.blen,{sz:11});
  put(ws,5,11,5,13,"MMCO/WI/RM/018",{sz:10,b:1,bd:false});put(ws,5,14,5,14,"DATE:",{b:1,h:"right",bd:false});
  var dp=c.date?c.date.split("-").map(Number):null;
  put(ws,5,15,5,18,dp?new Date(Date.UTC(dp[0],dp[1]-1,dp[2])):null,{sz:11,b:1,fmt:"dd/mm/yy",bd:false,h:"left"});
  put(ws,6,11,6,13,"Date of Issue: 16/02/24  |  Revision Date: 20/11/2023",{sz:7,bd:false});put(ws,6,14,6,18,"ISO 17025:2017  |  Revision No: 001",{sz:7,bd:false});
  ws.getRow(8).height=18;ws.getRow(9).height=20;
  put(ws,8,1,9,1,"HOURS",{b:1,fill:"h"});put(ws,8,2,9,2,"SECTION",{b:1,fill:"h"});put(ws,8,3,8,4,"BILLETS ROLLED",{b:1,fill:"h"});
  put(ws,9,3,9,3,"TARGET",{b:1,fill:"h"});put(ws,9,4,9,4,"ACTUAL",{b:1,fill:"h"});put(ws,8,5,9,5,"MISROLL",{b:1,fill:"h"});put(ws,8,6,9,6,"HOTOUT",{b:1,fill:"h"});
  put(ws,8,7,8,13,"AGENCY (DELAY IN MINS)",{b:1,fill:"h"});["OPER","MECH","ELEC","S/C","RHF","CL","OTHERS"].forEach(function(t,i){put(ws,9,7+i,9,7+i,t,{b:1,fill:"h"})});
  put(ws,8,14,8,15,"DELAY",{b:1,fill:"h"});put(ws,9,14,9,14,"FROM",{b:1,fill:"h"});put(ws,9,15,9,15,"TO",{b:1,fill:"h"});put(ws,8,16,9,16,"HFO USED (LITRES)",{b:1,fill:"h"});put(ws,8,17,9,17,"TEMP (\u00b0C)",{b:1,fill:"h"});put(ws,8,18,9,18,"REASON & CORRECTIVE ACTION TAKEN",{b:1,fill:"h"});
  var tot=new Array(17).fill(0),H=hoursFor(c.shift),nt=c.shift=="NIGHT",f=0;
  H.forEach(function(hr,i){var r=10+i;var rl=((c.rows[i]||[])[14]||"").split("\n").reduce(function(a,l){return a+Math.max(1,Math.ceil(l.length/30))},0);ws.getRow(r).height=Math.max(22,rl*12+4);put(ws,r,1,r,1,hr,{b:1,fmt:"@"});
    var row=c.rows[i]||[];
    for(var k=0;k<=16;k++){var v=row[k]||"",col=k==15?16:k==16?17:k==14?18:k+2,isN=(k>=1&&k<=11)||k==15||k==16;
      if(isN){var n=nv(v);if(n!==null)tot[k]+=n;put(ws,r,col,r,col,n,{sz:11,fmt:"0",fill:f})}
      else if(k==14)put(ws,r,col,r,col,v,{sz:9,h:"left",ind:1,fill:f});else put(ws,r,col,r,col,v,{sz:11,fill:f})}});
  ws.getRow(22).height=24;put(ws,22,1,22,2,"TOTAL",{sz:11,b:1,fill:"g"});
  for(var k=1;k<=11;k++){var L=String.fromCharCode(66+k);put(ws,22,k+2,22,k+2,{formula:"SUM("+L+"10:"+L+"21)",result:tot[k]},{sz:11,b:1,fill:"g",fmt:"0;-0;;@"})}
  put(ws,22,14,22,15,null,{fill:"g"});put(ws,22,16,22,16,{formula:"SUM(P10:P21)",result:tot[15]},{sz:11,b:1,fill:"g",fmt:"0;-0;;@"});put(ws,22,17,22,17,null,{fill:"g"});put(ws,22,18,22,18,c.totreason,{sz:9,h:"left",ind:1,fill:"g"});
  ws.getRow(23).height=34;ws.getRow(24).height=18;
  [[1,4,"CHECKED BY"],[7,11,"SHIFT INCHARGE"],[13,18,"MILL INCHARGE"]].forEach(function(s){put(ws,24,s[0],24,s[1],s[2],{b:1,bd:false});
    for(var x=s[0];x<=s[1];x++)ws.getCell(24,x).border={top:T}});
  ws.pageSetup={paperSize:9,orientation:"landscape",fitToPage:true,fitToWidth:1,fitToHeight:1,horizontalCentered:true,printArea:"A1:R24",margins:{left:0.3,right:0.3,top:0.3,bottom:0.3,header:0.2,footer:0.2}}}
function addSummary(wb,label,recs){
  var ws=wb.addWorksheet("Summary",{views:[{showGridLines:false}]}),H=["DATE","SHIFT","SHIFT INCHARGE","TARGET","ACTUAL","MISROLL","HOTOUT","OPER","MECH","ELEC","S/C","RHF","CL","OTHERS","TOTAL DELAY","HFO (L)"];
  [12,9,22,9,9,9,9,8,8,8,8,8,8,9,12,10].forEach(function(w,i){ws.getColumn(i+1).width=w});
  put(ws,1,1,1,16,"MULJIBHAI MADHVANI & COMPANY LIMITED - STEEL DIVISION",{sz:14,b:1,bd:false});
  put(ws,2,1,2,16,"MILL SHIFT LOG SUMMARY",{sz:12,b:1,bd:false});put(ws,3,1,3,16,label,{sz:11,b:1,bd:false});
  H.forEach(function(t,i){put(ws,5,i+1,5,i+1,t,{b:1,fill:"h"})});ws.getRow(5).height=22;
  recs.forEach(function(c,i){var r=6+i,s=sums(c);put(ws,r,1,r,1,c.date,{});put(ws,r,2,r,2,c.shift,{});put(ws,r,3,r,3,c.incharge,{h:"left"});
    s.forEach(function(v,j){put(ws,r,4+j,r,4+j,v||null,{fmt:"0"})});
    put(ws,r,15,r,15,{formula:"SUM(H"+r+":N"+r+")",result:s.slice(4).reduce(function(x,y){return x+y},0)},{fmt:"0;-0;;@"});put(ws,r,16,r,16,hf(c)||null,{fmt:"0"})});
  var e=6+recs.length;put(ws,e,1,e,3,"TOTAL ("+recs.length+" shifts)",{b:1,fill:"g"});
  for(var j=4;j<=16;j++){var L=String.fromCharCode(64+j);put(ws,e,j,e,j,{formula:"SUM("+L+"6:"+L+(e-1)+")",result:0},{b:1,fill:"g",fmt:"0;-0;;@"})}
  ws.pageSetup={paperSize:9,orientation:"landscape",fitToPage:true,fitToWidth:1,fitToHeight:0}}
function allRecs(x){var a=load();if(x&&x.date&&x.shift)a=a.filter(function(r){return !(r.date==x.date&&r.shift==x.shift)}).concat([x]);return a.sort(function(p,q){return p.date<q.date?-1:p.date>q.date?1:(p.shift<q.shift?-1:1)})}
function addAccum(wb,recs){
  var ws=wb.addWorksheet("Accumulated",{views:[{showGridLines:false,state:"frozen",ySplit:5}]}),H=["DATE","SHIFT","SHIFT INCHARGE","SECTION","TARGET","ACTUAL","MISROLL","HOTOUT","OPER","MECH","ELEC","S/C","RHF","CL","OTHERS","TOTAL DELAY","HFO (L)","CUM. ACTUAL","CUM. DELAY","CUM. HFO (L)"];
  [12,9,20,9,9,9,9,9,8,8,8,8,8,8,9,11,10,12,12,12].forEach(function(w,i){ws.getColumn(i+1).width=w});
  put(ws,1,1,1,20,"MULJIBHAI MADHVANI & COMPANY LIMITED - STEEL DIVISION",{sz:14,b:1,bd:false});
  put(ws,2,1,2,20,"MILL SHIFT LOG - ACCUMULATED RECORDS",{sz:12,b:1,bd:false});put(ws,3,1,3,20,"All saved shifts to date, with running totals",{sz:10,bd:false});
  H.forEach(function(t,i){put(ws,5,i+1,5,i+1,t,{b:1,fill:"h"})});ws.getRow(5).height=24;
  var ca=0,cd=0,ch=0;
  recs.forEach(function(c,i){var r=6+i,s=sums(c),d=s.slice(4).reduce(function(x,y){return x+y},0),hh=hf(c);ca+=s[1];cd+=d;ch+=hh;
    put(ws,r,1,r,1,c.date,{});put(ws,r,2,r,2,c.shift,{});put(ws,r,3,r,3,c.incharge,{h:"left"});put(ws,r,4,r,4,(c.rows&&c.rows[0]&&c.rows[0][0])||"",{});
    s.forEach(function(v,j){put(ws,r,5+j,r,5+j,v||null,{fmt:"0"})});
    put(ws,r,16,r,16,{formula:"SUM(I"+r+":O"+r+")",result:d},{fmt:"0;-0;;@"});put(ws,r,17,r,17,hh||null,{fmt:"0"});
    put(ws,r,18,r,18,{formula:"SUM(F$6:F"+r+")",result:ca},{b:1,fmt:"0"});put(ws,r,19,r,19,{formula:"SUM(P$6:P"+r+")",result:cd},{b:1,fmt:"0"});put(ws,r,20,r,20,{formula:"SUM(Q$6:Q"+r+")",result:ch},{b:1,fmt:"0"})});
  var e=6+recs.length;put(ws,e,1,e,4,"TOTAL ("+recs.length+" shifts)",{b:1,fill:"g"});
  for(var j=5;j<=17;j++){var L=String.fromCharCode(64+j);put(ws,e,j,e,j,{formula:recs.length?"SUM("+L+"6:"+L+(e-1)+")":"0",result:0},{b:1,fill:"g",fmt:"0;-0;;@"})}
  for(var j2=18;j2<=20;j2++)put(ws,e,j2,e,j2,null,{fill:"g"});
  ws.autoFilter="A5:T5";
  ws.pageSetup={paperSize:9,orientation:"landscape",fitToPage:true,fitToWidth:1,fitToHeight:0}}
function save(wb,name){wb.xlsx.writeBuffer().then(function(b){var a=document.createElement("a");a.href=URL.createObjectURL(new Blob([b],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));a.download=name;document.body.appendChild(a);a.click();setTimeout(function(){URL.revokeObjectURL(a.href);a.remove()},500)})}
function need(){if(typeof ExcelJS==="undefined"){alert("Excel export needs an internet connection to load its export library. Please connect and reload this page.");return false}return true}
$("bXls").onclick=function(){if(!need())return;var c=getRec();mkwb(function(wb){addForm(wb,c);addAccum(wb,allRecs(c));save(wb,"Shift_Log_"+(c.date||"blank")+"_"+(c.shift||"")+".xlsx")})};
$("bRepXls").onclick=function(){if(!need())return;var p=period();if(!p.recs.length){alert("No saved records in this period.");return}
  mkwb(function(wb){addSummary(wb,p.label,p.recs);addAccum(wb,allRecs());p.recs.forEach(function(c){addForm(wb,c)});save(wb,"Shift_Log_"+p.label.replace(/[^A-Za-z0-9]+/g,"_")+".xlsx")})};
$("bAllXls").onclick=function(){if(!need())return;var a=allRecs();if(!a.length){alert("No saved records yet.");return}
  mkwb(function(wb){addAccum(wb,a);a.forEach(function(c){addForm(wb,c)});save(wb,"Shift_Log_All_Records_"+iso(new Date())+".xlsx")})};
function fmtd(v){var p=(v||"").split("-");return p.length==3?p[2]+"/"+p[1]+"/"+p[0]:""}
$("bImg").onclick=function(){
  if(typeof html2canvas==="undefined"){alert("Image export needs an internet connection to load its library. Please connect and reload this page.");return}
  show("form");growAll();var c=getRec();
  html2canvas(document.querySelector(".sheet"),{scale:2,backgroundColor:"#ffffff",onclone:function(d){d.body.classList.add("plain");
    d.querySelectorAll(".sheet select,.sheet input[type=date]").forEach(function(e){var x=d.createElement("div"),b=e.id=="shift"||e.id=="incharge";
      x.textContent=e.tagName=="SELECT"?e.value:fmtd(e.value);x.style.cssText="text-align:center;line-height:27px;font-size:"+(b?14:13)+"px;font-weight:"+(b?700:400);e.parentNode.replaceChild(x,e)})}
  }).then(function(cv){cv.toBlob(function(b){var a=document.createElement("a");a.href=URL.createObjectURL(b);a.download="Shift_Log_"+(c.date||"blank")+"_"+(c.shift||"")+".png";document.body.appendChild(a);a.click();setTimeout(function(){URL.revokeObjectURL(a.href);a.remove()},500)})})};
totals();
})();
</script>
<!-- ===== APP SHELL PATCH: paste this whole block immediately BEFORE the closing </body> tag ===== -->
<style id="shellCss">
:root{--sb:#0f2a47;--sbink:#dbe7f5;--sbmut:#8fa7c4;--sbline:#ffffff26;--sbhov:#ffffff14;--shell:#e6ecf3;--card:#fff;--ink2:#14202e;--mut2:#5b6b7d;--line2:#d5dde7;--acc:#f59e0b;--accink:#1b1300;--ok:#1b7a3d;--warn:#b45309}
html[data-mode="dark"]{--sb:#0a0f15;--sbline:#ffffff1c;--shell:#10161d;--card:#18202a;--ink2:#e6edf5;--mut2:#98a6b6;--line2:#2c3744;--ok:#5fd08a;--warn:#f0b35a}
.app{display:flex;min-height:100vh;background:var(--shell);color:var(--ink2)}
.main{flex:1;min-width:0}
.side{width:244px;flex:none;position:sticky;top:0;height:100vh;overflow-y:auto;background:var(--sb);color:var(--sbink);padding:14px 12px;display:flex;flex-direction:column;gap:16px;z-index:30}
.app.sbhide .side{display:none}
.side .brand{margin:0;min-width:0;padding:4px 4px 10px;border-bottom:1px solid var(--sbline)}
.side .bt{color:#fff;font-size:17px;font-weight:700}.side .bs{color:var(--sbmut);font-size:11px;margin-top:2px}
.side h4{margin:0 0 6px 6px;font-size:10px;letter-spacing:1.2px;text-transform:uppercase;color:var(--sbmut)}
.side .grp{display:flex;flex-direction:column;gap:5px}
.side button{width:100%;text-align:left;background:transparent;color:var(--sbink);border:1px solid var(--sbline);border-radius:8px;padding:8px 10px;font-size:13px;box-shadow:none}
.side button:hover{background:var(--sbhov);filter:none}
.side #bSave{background:var(--acc);color:var(--accink);border-color:var(--acc);font-weight:700}
.side #bSave:hover{filter:brightness(1.08);background:var(--acc)}
.side .nav{display:flex;flex-direction:column;gap:4px}
.side .nav button.tab{display:flex;align-items:center;gap:10px;border:0;border-radius:8px;padding:10px 12px;font-size:14px;font-weight:600;color:var(--sbmut);border-bottom:0}
.side .nav button.tab::before{font-size:15px;width:18px;text-align:center}
#tForm::before{content:"\25A4"}#tRec::before{content:"\25A6"}#tAct::before{content:"\270E"}
.side .nav button.tab:hover{background:var(--sbhov);color:#fff}
.side .nav button.tab.on{background:var(--sbhov);color:#fff;box-shadow:inset 3px 0 var(--acc)}
.side .badge{margin-left:auto;background:var(--acc);color:var(--accink)}
.seg{display:grid;grid-template-columns:repeat(3,1fr);gap:4px}
.side .seg button{text-align:center;padding:7px 4px;font-size:12px}
.side .seg button.on{background:var(--acc);color:var(--accink);border-color:var(--acc);font-weight:700}
.sw{display:flex;gap:8px;padding:2px 4px}
.side .sw button{width:24px;height:24px;padding:0;border-radius:50%;border:2px solid transparent}
.side .sw button.on{border-color:#fff;box-shadow:0 0 0 2px var(--sb)}
.sbfoot{margin-top:auto;font-size:10.5px;color:var(--sbmut);padding:4px 6px}
.topbar{position:sticky;top:0;z-index:12;display:flex;align-items:center;gap:10px;padding:9px 16px;background:var(--card);border-bottom:1px solid var(--line2);box-shadow:0 2px 8px #0000001a}
.topbar h1{font-size:16px;margin:0 auto 0 0;text-align:left;color:var(--ink2)}
.topbar button.ib{background:transparent;color:var(--ink2);border:1px solid var(--line2);padding:6px 10px;border-radius:8px}
.topbar button.ib:hover{background:#8881;filter:none}
html body .topbar .chip{background:transparent!important;border-color:currentColor!important}
html body .topbar .chip.ok{color:var(--ok)!important}html body .topbar .chip.warn{color:var(--warn)!important}
.rp{width:268px;flex:none;position:sticky;top:0;height:100vh;overflow-y:auto;background:var(--card);border-left:1px solid var(--line2);padding:14px;z-index:20;display:flex;flex-direction:column;gap:14px}
.app.rphide .rp{display:none}
.rp h4{margin:0 0 6px;font-size:10px;letter-spacing:1.2px;text-transform:uppercase;color:var(--mut2);text-align:left}
.rp .kv{display:flex;justify-content:space-between;font-size:13px;padding:4px 0;border-bottom:1px dashed var(--line2)}.rp .kv b{color:var(--ink2)}
.tiles{display:grid;grid-template-columns:1fr 1fr;gap:8px}
.tile{border:1px solid var(--line2);border-top:3px solid var(--acc);border-radius:8px;padding:8px;text-align:center}
.tile b{display:block;font-size:20px}.tile span{font-size:10px;text-transform:uppercase;letter-spacing:.5px;color:var(--mut2)}
.bar{height:8px;border-radius:99px;background:var(--line2);overflow:hidden;margin:6px 0 2px}.bar i{display:block;height:100%;background:var(--acc);width:0;transition:width .3s}
.dl{display:grid;grid-template-columns:48px 1fr 30px;gap:6px;align-items:center;font-size:11px;margin:3px 0}.dl .bar{margin:0;height:6px}.dl em{font-style:normal;text-align:right;font-weight:700}
.scrim{display:none}
@media (max-width:1199px){.rp{position:fixed;right:0;top:0;box-shadow:-8px 0 24px #0005}}
@media (max-width:999px){.side{position:fixed;left:0;top:0;transform:translateX(-100%);transition:transform .2s}.app.sbhide .side{display:flex}.app.sbopen .side{transform:none}.app.sbopen .scrim{display:block;position:fixed;inset:0;background:#0007;z-index:25}}
@media print{.app{display:block!important;background:#fff}.side,.topbar,.rp,.scrim{display:none!important}}
body.xprint .app{display:none!important}
</style>
<script>
(function(){
var d=document,R=d.documentElement,$=function(i){return d.getElementById(i)};
function S(k,v){try{if(v===undefined)return localStorage.getItem(k);localStorage.setItem(k,v)}catch(e){return null}}
var tb=d.querySelector(".toolbar"),sc=d.querySelector(".scroll");if(!tb||!sc||d.querySelector(".app"))return;
var app=d.createElement("div");app.className="app";
app.innerHTML='<aside class="side" id="side"><div id="sBrand"></div><nav class="nav" id="sNav" aria-label="Sections"></nav>'+
'<div class="grp fo" id="gForm"><h4>Form actions</h4></div><div class="grp" id="gData"><h4>Data</h4></div>'+
'<div class="grp"><h4>Appearance</h4><div class="seg" id="segMode"><button data-m="light">Light</button><button data-m="dark">Dark</button><button data-m="auto">Auto</button></div>'+
'<div class="sw" id="swAcc" title="Accent colour"></div></div><div class="sbfoot">MMCO/WI/RM/018<br>Muljibhai Madhvani &amp; Co. Ltd</div></aside>'+
'<div class="main"><div class="topbar"><button class="ib" id="tgSide" title="Toggle menu">&#9776;</button><h1 id="ttl">Mill Shift Log</h1><span id="sChip"></span>'+
'<button class="ib" id="tgMode" title="Switch theme">&#9680;</button><button class="ib" id="tgRp" title="Shift summary panel">&#9636;</button></div></div>'+
'<aside class="rp" id="rp"><div><h4>This shift</h4><div class="kv"><span>Date</span><b id="rDate">-</b></div><div class="kv"><span>Shift</span><b id="rShift">-</b></div><div class="kv"><span>Incharge</span><b id="rInc">-</b></div><div class="kv"><span>Saved records</span><b id="rRec">0</b></div></div>'+
'<div><h4>Production</h4><div class="tiles"><div class="tile"><b id="rTgt">0</b><span>Target</span></div><div class="tile"><b id="rAct">0</b><span>Actual</span></div><div class="tile"><b id="rMis">0</b><span>Misroll</span></div><div class="tile"><b id="rHot">0</b><span>Hotout</span></div></div>'+
'<div class="bar"><i id="rBar"></i></div><div style="font-size:11px;color:var(--mut2)" id="rPct">Achievement: -</div></div>'+
'<div><h4>Delay by agency (min)</h4><div id="rDl"></div><div class="kv" style="margin-top:6px"><span>Total delay</span><b id="rDel">0</b></div><div class="kv"><span>HFO used (L)</span><b id="rHfo">0</b></div></div>'+
'<div><h4>Incidents</h4><div class="kv"><span>Logged this shift</span><b id="rInci">0</b></div></div></aside><div class="scrim" id="scrim"></div>';
d.body.insertBefore(app,tb);app.querySelector(".main").appendChild(sc);
function mv(box,ids){ids.forEach(function(i){var e=$(i);if(e)$(box).appendChild(e)})}
$("sBrand").appendChild(tb.querySelector(".brand"));
mv("sNav",["tForm","tRec","tAct"]);mv("gForm",["bSave","bNew","bPrint","bImg","bXls"]);mv("gData",["bBak","bRes","fRes","bLogo","fLogo"]);
$("sChip").appendChild($("stat"));tb.style.display="none";
/* theme */
var mq=window.matchMedia?matchMedia("(prefers-color-scheme:dark)"):null,ACC=[["#f59e0b","#1b1300","Amber"],["#14b8a6","#04201d","Teal"],["#38bdf8","#04202e","Sky"],["#8b5cf6","#ffffff","Violet"],["#f43f5e","#ffffff","Rose"]];
function applyMode(){var m=S("mpsl.mode")||"light",dk=m=="dark"||(m=="auto"&&mq&&mq.matches);R.setAttribute("data-mode",dk?"dark":"light");R.style.colorScheme=dk?"dark":"light";
 document.querySelectorAll("#segMode button").forEach(function(b){b.classList.toggle("on",b.getAttribute("data-m")==m)})}
function applyAcc(){var i=+(S("mpsl.acc")||0);if(!ACC[i])i=0;R.style.setProperty("--acc",ACC[i][0]);R.style.setProperty("--accink",ACC[i][1]);
 document.querySelectorAll("#swAcc button").forEach(function(b,j){b.classList.toggle("on",j==i)})}
$("swAcc").innerHTML=ACC.map(function(a,i){return'<button data-a="'+i+'" title="'+a[2]+'" style="background:'+a[0]+'"></button>'}).join("");
$("segMode").onclick=function(e){var m=e.target.getAttribute("data-m");if(m){S("mpsl.mode",m);applyMode()}};
$("swAcc").onclick=function(e){var a=e.target.getAttribute("data-a");if(a!==null){S("mpsl.acc",a);applyAcc()}};
$("tgMode").onclick=function(){S("mpsl.mode",R.getAttribute("data-mode")=="dark"?"light":"dark");applyMode()};
if(mq&&mq.addEventListener)mq.addEventListener("change",applyMode);
applyMode();applyAcc();
/* panels */
var narrow=function(){return innerWidth<1000};
if(narrow())app.classList.add("sbhide");if(innerWidth<1640)app.classList.add("rphide");
$("tgSide").onclick=function(){if(narrow()){app.classList.toggle("sbopen")}else app.classList.toggle("sbhide")};
$("tgRp").onclick=function(){app.classList.toggle("rphide")};
$("scrim").onclick=function(){app.classList.remove("sbopen")};
$("sNav").addEventListener("click",function(){app.classList.remove("sbopen")});
var T={form:"Mill Shift Log",rec:"Records & Reports",act:"Shift Activities"};
function title(){$("ttl").textContent=T[d.body.getAttribute("data-v")]||T.form}
new MutationObserver(title).observe(d.body,{attributes:true,attributeFilter:["data-v"]});title();
/* live summary */
function sum(k){var e=d.querySelector('[data-sum="'+k+'"]');return parseFloat(e&&e.textContent)||0}
var AG=["OPER","MECH","ELEC","S/C","RHF","CL","OTHERS"];
function fd(v){var p=(v||"").split("-");return p.length==3?p[2]+"/"+p[1]+"/"+p[0]:"-"}
function upd(){var t=sum(1),a=sum(2),dl=0,mx=1,v=[],i;
 for(i=5;i<=11;i++){v.push(sum(i));dl+=v[v.length-1];mx=Math.max(mx,v[v.length-1])}
 $("rDate").textContent=fd($("date").value);$("rShift").textContent=$("shift").value||"-";$("rInc").textContent=$("incharge").value||"-";$("rRec").textContent=($("nrec")||{}).textContent||"0";
 $("rTgt").textContent=t;$("rAct").textContent=a;$("rMis").textContent=sum(3);$("rHot").textContent=sum(4);$("rDel").textContent=dl;$("rHfo").textContent=sum(15);
 var p=t?Math.min(100,Math.round(a/t*100)):0;$("rBar").style.width=p+"%";$("rPct").textContent="Achievement: "+(t?Math.round(a/t*100)+"%":"-");
 $("rDl").innerHTML=AG.map(function(n,j){return'<div class="dl"><span>'+n+'</span><div class="bar"><i style="width:'+Math.round(v[j]/mx*100)+'%"></i></div><em>'+(v[j]||"")+'</em></div>'}).join("");
 $("rInci").textContent=d.querySelectorAll("#iReg tbody tr").length}
setInterval(upd,700);upd();
})();
</script>
<!-- ===== END APP SHELL PATCH ===== -->

<!-- ===== PATCH 2: Activities sub-tabs, richer design, installable app (PWA) ===== -->
<style id="p2css">
@media screen{
.sheet.act[data-pane="att"] [data-p]:not([data-p="att"]),.sheet.act[data-pane="inv"] [data-p]:not([data-p="inv"]),.sheet.act[data-pane="oth"] [data-p]:not([data-p="oth"]),.sheet.act[data-pane="inc"] [data-p]:not([data-p="inc"]){display:none}
.sheet.act .pb{margin:0;padding:0;border:0}.sheet.act .pb>.hdr,.sheet.act .pb>.ainfo,.sheet.act .pb>.sign{display:none}
.sheet.act{border-top-color:var(--acc,#f59e0b)}
.xtabs{margin:12px 0 4px}
.xk{display:grid;grid-template-columns:repeat(6,1fr);gap:8px;margin-bottom:12px}
.xk div{border:1px solid #d5e0ec;border-radius:10px;padding:8px 6px;text-align:center;background:linear-gradient(180deg,#fff,#f1f6fb)}
.xk b{display:block;font-size:22px;color:#0f2a47;line-height:1.1}.xk span{font-size:9.5px;text-transform:uppercase;letter-spacing:.7px;color:#51647a}
.xk div.al b{color:#b91c1c}.xk div.go b{color:#1b7a3d}
.xst{display:flex;gap:6px;border-bottom:2px solid #d5e0ec;overflow-x:auto}
.xst button{background:transparent;color:#51647a;border:0;border-radius:10px 10px 0 0;padding:10px 16px;font-size:13.5px;font-weight:700;display:flex;align-items:center;gap:8px;white-space:nowrap;margin-bottom:-2px;border-bottom:3px solid transparent}
.xst button:hover{background:#eaf1f9;color:#0f2a47;filter:none}
.xst button.on{background:#fff;color:#0f2a47;border-bottom-color:var(--acc,#f59e0b);box-shadow:0 -2px 8px #0f2a4712}
.xst .ico{width:24px;height:24px;border-radius:7px;background:#dbe7f3;color:#0f2a47;display:grid;place-items:center;font-size:13px}
.xst button.on .ico{background:var(--acc,#f59e0b);color:var(--accink,#1b1300)}
.xst .n{font-size:10.5px;min-width:20px;padding:1px 7px;border-radius:99px;background:#dbe7f3;color:#0f2a47;text-align:center}.xst .n.z{opacity:.45}
.xst button.on .n{background:#0f2a47;color:#fff}
.sheet.act .sec{border-radius:10px 10px 0 0;margin-top:14px;padding:8px 12px;font-size:12.5px}
.sheet.act table.at{border-collapse:separate;border-spacing:0;border:1px solid #c9d6e6;border-radius:0 0 10px 10px;overflow:hidden}
.sheet.act table.at th{background:#e6eef7!important;color:#0f2a47;border:0;border-bottom:1px solid #c9d6e6;border-right:1px solid #dbe5f0;padding:7px 4px;font-size:10px;letter-spacing:.5px}
.sheet.act table.at td{border:0;border-bottom:1px solid #e3eaf2;border-right:1px solid #edf1f6}
.sheet.act table.at tbody tr:nth-child(even) td{background:#f7fafd}.sheet.act table.at tbody tr:hover td{background:#eaf3ff}
.sheet.act table.at td.hr{background:#eef3f9!important;color:#51647a;font-size:10px}
.sheet.act .asum{border:1px solid #c9d6e6;border-radius:8px;margin-top:8px;background:#f1f6fb;color:#0f2a47}
.sheet.act .ctl{border-radius:10px}
.xinst{display:none}
}
@media (max-width:760px){.xk{grid-template-columns:repeat(3,1fr)}}
@media print{.xtabs{display:none!important}}
.side #bInstall{background:var(--acc);color:var(--accink);border-color:var(--acc);font-weight:700}
</style>
<script>
(function(){
var d=document,$=function(i){return d.getElementById(i)};
function S(k,v){try{if(v===undefined)return localStorage.getItem(k);localStorage.setItem(k,v)}catch(e){return null}}
var sh=d.querySelector("#vAct .sheet.act");if(!sh||$("p2css")&&d.querySelector(".xtabs"))return;
/* ---- tag sections into panes ---- */
function tag(e,p){if(e)e.setAttribute("data-p",p)}
var secs=sh.querySelectorAll(".sec"),ats=sh.querySelectorAll("table.at");
tag(secs[0],"att");tag(ats[0],"att");tag($("xSumBar"),"att");
tag(secs[1],"inv");tag(ats[1],"inv");tag(secs[2],"oth");tag(ats[2],"oth");
for(var e=secs[3];e&&!e.classList.contains("sign");e=e.nextElementSibling)tag(e,"inc");
/* ---- sub-tab bar + KPI strip ---- */
var P=[["att","\u263A","Attendance"],["inv","\u25A4","Inventory / Material"],["oth","\u270E","Handover Notes"],["inc","\u26A0","Incident Reports"]];
var bar=d.createElement("div");bar.className="xtabs noprint";
bar.innerHTML='<div class="xk" id="xk"></div><div class="xst" role="tablist" aria-label="Shift activity sections">'+P.map(function(p){return'<button role="tab" data-xp="'+p[0]+'"><span class="ico">'+p[1]+'</span>'+p[2]+' <span class="n" id="xn_'+p[0]+'">0</span></button>'}).join("")+'</div>';
var anchor=sh.querySelector(".ainfo");anchor.parentNode.insertBefore(bar,anchor.nextSibling);
function pane(id){sh.setAttribute("data-pane",id);S("mpsl.pane",id);bar.querySelectorAll("[data-xp]").forEach(function(b){var on=b.getAttribute("data-xp")==id;b.classList.toggle("on",on);b.setAttribute("aria-selected",on)})}
bar.addEventListener("click",function(e){var b=e.target.closest("[data-xp]");if(b){pane(b.getAttribute("data-xp"));if(window.growAll)try{growAll()}catch(x){}}});
pane(S("mpsl.pane")||"att");
function vals(sec,c){return[].slice.call(sh.querySelectorAll('[data-a="'+sec+'"][data-c="'+c+'"]')).map(function(x){return(x.value||"").trim()})}
function cnt(a){return a.filter(Boolean).length}
function stat(){var st=vals("att",2),nm=vals("att",0),it=vals("inv",0),ot=vals("oth",0),inc=sh.querySelectorAll("#iReg tbody tr[data-igo]").length,inj=vals("inc",5).filter(function(v){return v=="Yes"}).length;
 var pr=st.filter(function(v){return v=="Present"}).length,lt=st.filter(function(v){return v=="Late"}).length,ab=st.filter(function(v){return v=="Absent"}).length;
 var tiles=[["go",pr,"Present"],["",lt,"Late"],[ab?"al":"",ab,"Absent"],["",cnt(it),"Items requested"],[inc?"al":"",inc,"Incidents"],[inj?"al":"",inj,"Injuries"]];
 var h=tiles.map(function(t){return'<div class="'+t[0]+'"><b>'+t[1]+'</b><span>'+t[2]+'</span></div>'}).join("");if($("xk").getAttribute("data-h")!=h){$("xk").innerHTML=h;$("xk").setAttribute("data-h",h)}
 var n={att:cnt(nm),inv:cnt(it),oth:cnt(ot),inc:inc};for(var k in n){var s=$("xn_"+k);s.textContent=n[k];s.classList.toggle("z",!n[k])}}
setInterval(stat,600);stat();
/* ---- installable app (PWA) ---- */
var H=d.head,def=null;
function meta(n,c){var m=d.createElement("meta");m.name=n;m.content=c;H.appendChild(m)}
meta("theme-color","#0f2a47");meta("mobile-web-app-capable","yes");meta("apple-mobile-web-app-capable","yes");meta("apple-mobile-web-app-title","Shift Log");meta("apple-mobile-web-app-status-bar-style","black-translucent");
function icon(sz,cb){var src=(d.querySelector("#logoL img")||{}).src;
 if(!src){var sv=d.querySelector("#logoL svg");if(!sv)return cb(null);var c=sv.cloneNode(true);c.setAttribute("width",256);c.setAttribute("height",256);src="data:image/svg+xml;charset=utf-8,"+encodeURIComponent(new XMLSerializer().serializeToString(c))}
 var im=new Image();im.onload=function(){var cv=d.createElement("canvas");cv.width=cv.height=sz;var x=cv.getContext("2d");x.fillStyle="#0f2a47";x.fillRect(0,0,sz,sz);
  var w=sz*.72,s=Math.min(w/im.width,w/im.height),iw=im.width*s,ih=im.height*s;x.fillStyle="#fff";x.beginPath();x.arc(sz/2,sz/2,w/2+sz*.03,0,7);x.fill();x.drawImage(im,(sz-iw)/2,(sz-ih)/2,iw,ih);cb(cv.toDataURL("image/png"))};
 im.onerror=function(){cb(null)};im.src=src}
icon(192,function(a){icon(512,function(b){if(!a||!b)return;
 var l=d.createElement("link");l.rel="icon";l.href=a;H.appendChild(l);var t=d.createElement("link");t.rel="apple-touch-icon";t.href=b;H.appendChild(t);
 var u=location.href.split("#")[0],m={name:"Mill Shift Log",short_name:"Shift Log",description:"MMC Steel Division - Mill shift log, activities and incident reports",start_url:u,scope:u.slice(0,u.lastIndexOf("/")+1),display:"standalone",orientation:"any",background_color:"#0f2a47",theme_color:"#0f2a47",
  icons:[{src:a,sizes:"192x192",type:"image/png",purpose:"any"},{src:b,sizes:"512x512",type:"image/png",purpose:"any"},{src:b,sizes:"512x512",type:"image/png",purpose:"maskable"}]};
 var mf=d.createElement("link");mf.rel="manifest";function useBlob(){mf.href=URL.createObjectURL(new Blob([JSON.stringify(m)],{type:"application/manifest+json"}));H.appendChild(mf)}if(/^https?:$/.test(location.protocol)&&window.fetch){fetch("manifest.webmanifest",{cache:"no-store"}).then(function(r){if(!r.ok)throw 0;return r.json()}).then(function(){mf.href="manifest.webmanifest";H.appendChild(mf)}).catch(useBlob)}else useBlob()})});
if("serviceWorker" in navigator&&/^https?:$/.test(location.protocol))navigator.serviceWorker.register("sw.js").catch(function(){});
var ap=d.querySelector("#segMode"),g=d.createElement("div");g.className="grp";g.innerHTML='<h4>App</h4><button id="bInstall">Install app</button>';
if(ap)ap.parentNode.parentNode.insertBefore(g,ap.parentNode);
var standalone=matchMedia("(display-mode: standalone)").matches||navigator.standalone;if(standalone)g.style.display="none";
window.addEventListener("beforeinstallprompt",function(e){e.preventDefault();def=e});
window.addEventListener("appinstalled",function(){g.style.display="none"});
$("bInstall").onclick=function(){if(def){def.prompt();def.userChoice.finally(function(){def=null})}
 else alert("To install:\n\n\u2022 Open this page from a web address (https:// or http://localhost), not from a file on disk.\n\u2022 Chrome / Edge: use the install icon in the address bar, or menu > Install app.\n\u2022 iPhone / iPad (Safari): Share > Add to Home Screen.\n\u2022 Android (Chrome): menu > Install app / Add to Home screen.")};
})();
</script>
<!-- ===== END PATCH 2 ===== -->

<!-- ===== PATCH 3: themes, local storage, Wi-Fi sync, incident/handover organisation ===== -->
<style id="p3css">
.side .thg{display:grid;grid-template-columns:1fr 1fr;gap:5px}
.side .thg button{display:flex;align-items:center;gap:7px;padding:6px 8px;font-size:12px}
.side .thg i{width:14px;height:14px;border-radius:50%;border:1px solid #fff9;flex:none}
.side .thg button.on{border-color:var(--acc);box-shadow:inset 0 0 0 1px var(--acc);color:#fff;font-weight:700}
.side .stl{font-size:11px;color:var(--sbmut);padding:0 4px;line-height:1.4}
.side .srv{width:100%;background:#ffffff14;color:#fff;border:1px solid var(--sbline);border-radius:8px;padding:0 8px;height:32px;text-align:left;font-size:12px}
.side .chk{display:flex;gap:6px;font-size:12px;color:var(--sbmut);align-items:center;padding:0 4px}.side .chk input{width:auto;height:auto}
.side .rng{width:100%;height:20px;padding:0;accent-color:var(--acc)}
@media screen{
.itool{display:flex;gap:8px;align-items:center;margin:10px 0 0}.itool .hint{font-size:11px;color:#51647a;margin-left:auto}
.ireg tr[data-igo].sel td{background:#fde9c4!important;box-shadow:inset 0 0 0 1px var(--acc,#f59e0b)}
.sheet.act[data-pane="inc"] .ic:not(.selc){display:none}
.chips{display:flex;gap:6px;flex-wrap:wrap;padding:8px 2px 2px;align-items:center;font-size:11px;color:#51647a}
.chips button{background:#eaf1f9;color:#0f2a47;border:1px solid #c9d6e6;border-radius:99px;padding:3px 11px;font-size:11.5px;font-weight:600}
.chips button:hover{background:var(--acc,#f59e0b);color:var(--accink,#1b1300);filter:none}
.sheet.act table.at tr.fl-r td:first-child{box-shadow:inset 4px 0 #b91c1c}.sheet.act table.at tr.fl-a td:first-child{box-shadow:inset 4px 0 #d4a017}.sheet.act table.at tr.fl-g td:first-child{box-shadow:inset 4px 0 #2e7d32}
}
</style>
<script>
(function(){
var d=document,R=d.documentElement,$=function(i){return d.getElementById(i)},ls=window.localStorage;
function S(k,v){try{if(v===undefined)return ls.getItem(k);ls.setItem(k,v)}catch(e){return null}}
var sh=d.querySelector("#vAct .sheet.act");if(!sh||$("p3css").getAttribute("data-on"))return;$("p3css").setAttribute("data-on","1");
/* ===== 1. eye-friendly themes for the whole app, including the log sheet ===== */
var TH=[["light","Light","#ffffff"],["sepia","Sepia","#f5edd6"],["slate","Slate","#dde5ee"],["forest","Forest","#e2eede"],["dark","Dark","#19212b"],["auto","Auto","linear-gradient(90deg,#fff 50%,#19212b 50%)"]];
var PAL={
sepia:"--paper:#f5edd6;--ink:#3a2f1d;--head:#4a3a1c;--grid:#9a8a68;--line:#d8cba8;--th:#e5d6ab;--thc:#4a3a1c;--alt:#efe5c8;--hr:#e8dcb9;--hov:#f0e0a8;--tot:#dccb9b;--focus:#fff0b3;--mut:#6f5f40;--acc2:#b7791f;--shell:#e9dfc4;--card:#f5edd6;--ink2:#3a2f1d;--mut2:#6f5f40;--line2:#d3c49a;--sb:#4a3a22",
slate:"--paper:#dde5ee;--ink:#1c2733;--head:#17324f;--grid:#7b8da3;--line:#c0cbd8;--th:#c3d0df;--thc:#17324f;--alt:#d3dde8;--hr:#cbd7e4;--hov:#bfd3ea;--tot:#b3c4d8;--focus:#eaf3ff;--mut:#45566a;--acc2:#2b6cb0;--shell:#cfd8e3;--card:#e3eaf2;--ink2:#1c2733;--mut2:#4a5b6f;--line2:#b4c1d0;--sb:#1f3047",
forest:"--paper:#e2eede;--ink:#1d2d1f;--head:#1f4a2a;--grid:#7f9a80;--line:#bfd3bd;--th:#c5dcc1;--thc:#1f4a2a;--alt:#d8e8d3;--hr:#cfe2ca;--hov:#bfe0b8;--tot:#b5d0b0;--focus:#f1ffd8;--mut:#4a6350;--acc2:#2f855a;--shell:#d3e3cf;--card:#e2eede;--ink2:#1d2d1f;--mut2:#4a6350;--line2:#b6cdb3;--sb:#1d3a28",
dark:"--paper:#19212b;--ink:#e4ebf3;--head:#cfe0f5;--grid:#4b596a;--line:#2e3a48;--th:#26364a;--thc:#cfe0f5;--alt:#1e2833;--hr:#223044;--hov:#2a3d55;--tot:#2d4260;--focus:#2b4264;--mut:#9fb0c3;--acc2:#6aa7ff;--shell:#0f151c;--card:#18202a;--ink2:#e6edf5;--mut2:#98a6b6;--line2:#2c3744;--sb:#0a0f15"};
var RL=[
[".sheet,.rep","background:var(--paper);color:var(--ink);box-shadow:0 8px 28px #0006;"],
[".sheet h1,.sheet h2,.sheet h3,.rep h2,.sheet td.l,.sheet .sign div","color:var(--head);"],
[".sheet .sign div","border-top-color:var(--grid);"],
[".sheet td,.sheet th,.rep td,.rep th","border-color:var(--grid);"],
[".sheet th","background:var(--th);color:var(--thc);"],
[".sheet tbody tr:nth-child(even) td,.rep #rt tbody tr:nth-child(even) td","background:var(--alt);"],
[".sheet td.hr,.sheet tbody tr:nth-child(even) td.hr","background:var(--hr);color:var(--head);"],
[".sheet tbody tr:hover td,.rep #rt tbody tr:hover td","background:var(--hov);"],
[".sheet tr.tot td,.rep tr.tot td,.rep #rt tfoot td","background:var(--tot);color:var(--head);"],
[".sheet input,.sheet select,.sheet textarea,.rep input,.rep select,.rep textarea","color:var(--ink);"],
[".ctl select,.ctl input[type=date]","background:var(--paper);color:var(--ink);border-color:var(--grid);"],
[".sheet input:focus,.sheet select:focus,.sheet textarea:focus","background:var(--focus);box-shadow:inset 0 0 0 2px var(--acc2);"],
[".sheet select option,.rep select option","background:var(--paper);color:var(--ink);"],
[".ctl,.sheet .asum","background:var(--alt);border-color:var(--grid);color:var(--head);"],
[".ctl button.alt","background:var(--paper);color:var(--head);border-color:var(--grid);"],
[".xk div","background:var(--alt);border-color:var(--grid);"],[".xk b","color:var(--head);"],[".xk span,.injna,.itool .hint,.chips","color:var(--mut);"],
[".xst","border-bottom-color:var(--grid);"],[".xst button","color:var(--mut);"],[".xst button.on","background:var(--paper);color:var(--head);"],[".xst .ico,.xst .n","background:var(--th);color:var(--head);"],
[".sheet.act table.at th","background:var(--th);color:var(--thc);border-color:var(--grid);"],[".sheet.act table.at td","border-color:var(--line);"],
[".ic","background:var(--paper);border-color:var(--grid);"],[".ic .igt","background:var(--th);color:var(--thc);border-color:var(--grid);"],
[".ic .if","border-color:var(--line);"],[".ic .if span","color:var(--mut);"],[".ic input,.ic select,.ic textarea","border-bottom-color:var(--grid);color:var(--ink);"],
[".ic .qp,.chips button","background:var(--alt);color:var(--head);border-color:var(--grid);"],
[".ireg,.ireg .rb","background:var(--alt);color:var(--head);border-color:var(--grid);"],[".ireg td","color:var(--ink);"],[".ireg tr:hover td","background:var(--hov)!important;"],
[".ireg tr[data-igo].sel td","background:var(--hov)!important;"]];
var P='html[data-th]:not([data-th="light"]) ',css="";
Object.keys(PAL).forEach(function(t){css+='html[data-th="'+t+'"]{'+PAL[t]+'}'});
css+="@media screen{"+RL.map(function(r){return r[0].split(",").map(function(s){return P+s}).join(",")+"{"+r[1].replace(/;/g," !important;").replace(/!important !important/g,"!important")+"}"}).join("")+"}";
var st=d.createElement("style");st.textContent=css;d.head.appendChild(st);
var mq=window.matchMedia?matchMedia("(prefers-color-scheme:dark)"):null;
function setTheme(t,keep){if(!keep)S("mpsl.theme",t);var r=t=="auto"?(mq&&mq.matches?"dark":"light"):t;R.setAttribute("data-th",r);R.setAttribute("data-mode",r=="dark"?"dark":"light");R.style.colorScheme=r=="dark"?"dark":"light";
 S("mpsl.mode",t=="auto"?"auto":(r=="dark"?"dark":"light"));d.querySelectorAll("#thGrid button").forEach(function(b){b.classList.toggle("on",b.getAttribute("data-t")==t)})}
var sg=$("segMode");if(sg){sg.style.display="none";var g=d.createElement("div");g.className="thg";g.id="thGrid";
 g.innerHTML=TH.map(function(t){return'<button data-t="'+t[0]+'"><i style="background:'+t[2]+'"></i>'+t[1]+'</button>'}).join("");sg.parentNode.insertBefore(g,sg);
 var br=d.createElement("div");br.innerHTML='<div class="stl" style="margin-top:6px">Brightness</div><input type="range" class="rng" id="brSl" min="60" max="100" value="100" aria-label="Screen brightness">';sg.parentNode.appendChild(br);
 g.onclick=function(e){var b=e.target.closest("button");if(b)setTheme(b.getAttribute("data-t"))};
 $("brSl").oninput=function(){S("mpsl.bri",this.value);var v=+this.value;d.querySelector(".scroll").style.filter=v<100?"brightness("+v/100+")":""}}
var bv=S("mpsl.bri");if(bv&&$("brSl")){$("brSl").value=bv;$("brSl").oninput&&$("brSl").oninput.call($("brSl"))}
$("tgMode").onclick=function(){var o=["light","sepia","slate","forest","dark"],i=o.indexOf(S("mpsl.theme"));setTheme(o[(i+1)%o.length])};
if(mq&&mq.addEventListener)mq.addEventListener("change",function(){if((S("mpsl.theme")||"light")=="auto")setTheme("auto")});
setTheme(S("mpsl.theme")||(S("mpsl.mode")=="dark"?"dark":"light"),true);
/* ===== 2. local storage: change-stamping, deletions, IndexedDB mirror ===== */
var KEYS={log:"mpsl.records.v1",act:"mpsl.activities.v1"},SIG="mpsl.sig",TB="mpsl.tomb",busy=false,orig=Storage.prototype.setItem;
function J(k,def){try{return JSON.parse(ls.getItem(k)||"")||def}catch(e){return def}}
function hsh(o){var c={},k,h=5381,i,s;for(k in o)if(k!="_u")c[k]=o[k];s=JSON.stringify(c);for(i=0;i<s.length;i++)h=((h<<5)+h+s.charCodeAt(i))|0;return h}
function rk(r){return r.date+"|"+r.shift}
function raw(k,v){busy=true;try{orig.call(ls,k,v)}catch(e){}busy=false}
function stamp(type){var key=KEYS[type],arr=J(key,[]),sg=J(SIG,{}),sm=sg[type],first=!sm,now=Date.now(),tb=J(TB,[]),ch=false,cur={};sm=sm||{};
 arr.forEach(function(r){var k=rk(r),h=hsh(r);cur[k]=h;
  if(sm[k]===undefined){if(first){if(!r._u){r._u=1;ch=true}}else{r._u=now;ch=true}}else if(sm[k]!==h){r._u=now;ch=true}else if(!r._u){r._u=1;ch=true}
  tb=tb.filter(function(t){return !(t.t==type&&t.k==k&&t._u<=(r._u||0))})});
 Object.keys(sm).forEach(function(k){if(!(k in cur)){tb=tb.filter(function(t){return !(t.t==type&&t.k==k)});tb.push({t:type,k:k,_u:now})}});
 sg[type]=cur;if(ch)raw(key,JSON.stringify(arr));raw(SIG,JSON.stringify(sg));raw(TB,JSON.stringify(tb));mirror();lstat();pushSoon()}
Storage.prototype.setItem=function(k,v){orig.call(this,k,v);if(this===ls&&!busy)for(var t in KEYS)if(KEYS[t]==k)setTimeout(stamp.bind(null,t),0)};
function idb(cb){try{var q=indexedDB.open("mpsl",1);q.onupgradeneeded=function(){q.result.createObjectStore("kv")};q.onsuccess=function(){cb(q.result)};q.onerror=function(){cb(null)}}catch(e){cb(null)}}
function mirror(){idb(function(db){if(!db)return;var s=db.transaction("kv","readwrite").objectStore("kv");for(var t in KEYS)s.put(ls.getItem(KEYS[t])||"[]",KEYS[t]);s.put(ls.getItem(TB)||"[]",TB)})}
function refresh(){try{$("ptype").dispatchEvent(new Event("change"))}catch(e){}d.body.setAttribute("data-v",d.body.getAttribute("data-v"))}
function restore(){idb(function(db){if(!db)return;var tx=db.transaction("kv"),s=tx.objectStore("kv"),need=[];
 Object.keys(KEYS).forEach(function(t){var r=s.get(KEYS[t]);r.onsuccess=function(){try{if(r.result&&!J(KEYS[t],[]).length&&JSON.parse(r.result).length){raw(KEYS[t],r.result);need.push(t)}}catch(e){}}});
 tx.oncomplete=function(){if(need.length){need.forEach(stamp);refresh()}}})}
function lstat(){var a=J(KEYS.log,[]).length,b=J(KEYS.act,[]).length,e=$("stLocal");if(!e)return;e.textContent="\u25CF Saved on this device: "+a+" shift logs, "+b+" activity sheets";
 try{navigator.storage.persisted().then(function(p){if(p)e.textContent+=" (protected)"})}catch(x){}}
try{navigator.storage.persist()}catch(e){}
/* ===== 3. Wi-Fi sync with the local server (server.js) ===== */
var gn=d.createElement("div");gn.className="grp";gn.id="gNet";
gn.innerHTML='<h4>Storage &amp; Wi-Fi sync</h4><div class="stl" id="stLocal"></div><input class="srv" id="srvUrl" type="text" inputmode="url" placeholder="http://192.168.1.10:8080" aria-label="Server address"><label class="chk"><input type="checkbox" id="srvAuto"> Auto-sync</label><button id="bSync">Sync now</button><div class="stl" id="stNet">Not connected</div>';
$("gData").parentNode.insertBefore(gn,$("gData").nextSibling);
var srv=S("mpsl.srv")||(/^https?:$/.test(location.protocol)?location.origin:""),syncing=false,tmr=null;
$("srvUrl").value=srv;$("srvAuto").checked=S("mpsl.auto")!=="0";
$("srvAuto").onchange=function(){S("mpsl.auto",this.checked?"1":"0")};
$("srvUrl").onchange=function(){srv=this.value.trim().replace(/\/+$/,"");if(srv&&!/^https?:\/\//.test(srv))srv="http://"+srv;this.value=srv;S("mpsl.srv",srv);sync(true)};
$("bSync").onclick=function(){sync(true)};
function dev(){var v=S("mpsl.dev");if(!v){v=Math.random().toString(36).slice(2,8);S("mpsl.dev",v)}return v}
function net(t,c){var e=$("stNet");e.textContent=t;e.style.color=c||""}
function canon(a){return(a||[]).slice().sort(function(x,y){return rk(x)<rk(y)?-1:1}).map(function(r){return JSON.stringify(r)}).join("\n")}
function snap(){return[ls.getItem(KEYS.log),ls.getItem(KEYS.act),ls.getItem(TB)].join("|")}
function sync(manual){if(!srv){if(manual)net("Enter the server address first","#f0b35a");return}if(syncing)return;syncing=true;
 var s0=snap(),ac=window.AbortController?new AbortController():null,to=setTimeout(function(){if(ac)ac.abort()},7000);
 fetch(srv+"/api/sync",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({device:dev(),logs:J(KEYS.log,[]),acts:J(KEYS.act,[]),tombs:J(TB,[])}),signal:ac?ac.signal:undefined})
 .then(function(r){if(!r.ok)throw 0;return r.json()}).then(function(m){clearTimeout(to);
  if(snap()!==s0){syncing=false;setTimeout(sync,800);return}
  var ch=false;[["log",m.logs],["act",m.acts]].forEach(function(p){var k=KEYS[p[0]],loc=J(k,[]);if(canon(loc)!==canon(p[1])){ch=true;raw(k,JSON.stringify(p[1]||[]))}
   var sg=J(SIG,{}),c={};(p[1]||[]).forEach(function(r){c[rk(r)]=hsh(r)});sg[p[0]]=c;raw(SIG,JSON.stringify(sg))});
  raw(TB,JSON.stringify(m.tombs||[]));syncing=false;mirror();net("\u25CF Synced "+new Date().toLocaleTimeString("en-GB",{hour:"2-digit",minute:"2-digit"}),"#7ee2a8");if(ch)refresh();lstat()})
 .catch(function(){clearTimeout(to);syncing=false;net("\u25CB Server not reachable","#f0b35a")})}
function pushSoon(){if(!srv)return;clearTimeout(tmr);tmr=setTimeout(sync,1500)}
setInterval(function(){if(srv&&$("srvAuto").checked&&!d.hidden)sync()},8000);
window.addEventListener("online",function(){sync()});d.addEventListener("visibilitychange",function(){if(!d.hidden)sync()});
stamp("log");stamp("act");restore();lstat();if(srv)sync();
/* ===== 4. better organisation: incident master-detail, handover chips, row flags ===== */
var ics=[].slice.call(sh.querySelectorAll(".ic")),reg=$("iReg"),sel=0;
var it=d.createElement("div");it.className="itool noprint";it.setAttribute("data-p","inc");it.innerHTML='<button id="iNew">+ New incident report</button><button class="alt" id="iPrintSel">Print selected</button><span class="hint">Click a row in the register to open that report.</span>';
reg.parentNode.insertBefore(it,reg);
function vis(){return ics.filter(function(c){return !c.classList.contains("ihid")})}
function pick(i){var v=vis();if(!v.length)return;if(i>=v.length)i=v.length-1;sel=i;v.forEach(function(c,j){c.classList.toggle("selc",j==i)});v[i].classList.remove("collapsed");mark()}
function mark(){var c=vis()[sel];reg.querySelectorAll("tr[data-igo]").forEach(function(tr){tr.classList.toggle("sel",!!c&&tr.getAttribute("data-igo")==c.getAttribute("data-r"))})}
d.addEventListener("click",function(e){var t=e.target,tr=t.closest&&t.closest("tr[data-igo]");
 if(tr){var v=vis(),i=v.findIndex(function(c){return c.getAttribute("data-r")==tr.getAttribute("data-igo")});if(i>-1)pick(i)}
 if(t.id=="iNew"){var a=$("iAdd");if(a&&a.style.display!="none"){a.click();setTimeout(function(){pick(vis().length-1)},60)}else alert("All incident report slots for this shift are in use.")}
 if(t.closest&&t.closest("#iAdd"))setTimeout(function(){pick(vis().length-1)},60);
 if(t.id=="iPrintSel"){var c=vis()[sel],b=c&&c.querySelector("[data-ipr]");if(b)b.click()}});
var oth=sh.querySelectorAll("table.at")[2],ch=d.createElement("div");ch.className="chips noprint";ch.setAttribute("data-p","oth");
ch.innerHTML="<span>Quick tag:</span>"+["Production","Maintenance","Safety","Quality","Stores","Instruction","Pending / carry-over"].map(function(x){return'<button data-tag="'+x+'">'+x+'</button>'}).join("");
oth.parentNode.insertBefore(ch,oth);
ch.addEventListener("click",function(e){var b=e.target.closest("[data-tag]");if(!b)return;var tas=[].slice.call(oth.querySelectorAll("textarea")),f=d.activeElement&&tas.indexOf(d.activeElement)>-1?d.activeElement:tas.filter(function(x){return !x.value.trim()})[0]||tas[0];
 f.value=(f.value&&f.value.indexOf("[")!==0?"["+b.getAttribute("data-tag")+"] "+f.value:"["+b.getAttribute("data-tag")+"] ");f.focus();f.dispatchEvent(new Event("input",{bubbles:true}))});
function flags(){var T=sh.querySelectorAll("table.at");[[0,2,{Absent:"fl-r",Late:"fl-a",Present:"fl-g"}],[1,5,{Critical:"fl-r",Urgent:"fl-a"}]].forEach(function(c){T[c[0]].querySelectorAll("tbody tr").forEach(function(tr){var e=tr.querySelector('[data-c="'+c[1]+'"]'),k=c[2][e&&e.value]||"";tr.classList.remove("fl-r","fl-a","fl-g");if(k)tr.classList.add(k)})})}
setInterval(function(){var v=vis();if(v.length&&!v.some(function(c){return c.classList.contains("selc")}))pick(Math.min(sel,v.length-1));mark();flags()},600);
pick(0);
})();
</script>
<!-- ===== END PATCH 3 ===== -->

<!-- ===== PATCH 4: professional dashboard + install guide ===== -->
<style id="p4css">
#tDash::before{content:"\25D4"}
body[data-v="dash"] .fo{display:none!important}
.dash{--dcard:var(--paper,#fff);--dink:var(--ink,#14202e);--dmut:var(--mut,#5b6b7d);--dgrid:var(--line,#dde4ec);--dbd:var(--grid,#c9d6e6);--dhead:var(--head,#0f2a47);--c1:#2b6cb0;--c2:#f59e0b;--c3:#2e7d32;--c4:#b91c1c;--c5:#8b5cf6;--c6:#14b8a6;--c7:#64748b;--c8:#d9480f;max-width:1240px;margin:0 auto;color:var(--dink)}
html[data-th="dark"] .dash{--c1:#6aa7ff;--c3:#5fd08a;--c4:#ff7b7b;--c5:#b69cff;--c6:#4fd1c5;--c8:#ff9a5c}
.dhd{display:flex;align-items:center;gap:16px;background:linear-gradient(135deg,#0f2a47,#173d66);color:#fff;border-radius:14px;padding:14px 18px;border-bottom:4px solid var(--acc,#f59e0b)}
.dhd .logo{width:54px;height:54px;flex:none;background:#fff;border-radius:50%;padding:3px}.dhd h1{font-size:19px;text-align:left;margin:0;color:#fff}.dhd p{margin:2px 0 0;font-size:12px;color:#b4c7de}
.dhd .dctl{margin-left:auto;display:flex;gap:8px;align-items:center;flex-wrap:wrap}
.dhd select,.dhd input{width:auto;height:32px;background:#ffffff1f;color:#fff;border:1px solid #ffffff55;border-radius:8px;padding:0 8px;font-size:12.5px}
.dhd select option{color:#111;background:#fff}.dhd button{background:var(--acc,#f59e0b);color:var(--accink,#1b1300);font-weight:700}
.dsec{font-size:11px;letter-spacing:1.3px;text-transform:uppercase;font-weight:700;color:var(--dmut);margin:18px 4px 8px;display:flex;align-items:center;gap:10px}.dsec::after{content:"";flex:1;height:1px;background:var(--dbd)}
.dk{display:grid;grid-template-columns:repeat(auto-fit,minmax(168px,1fr));gap:10px}
.dt{background:var(--dcard);border:1px solid var(--dbd);border-left:4px solid var(--c1);border-radius:10px;padding:10px 12px;min-width:0}
.dt.p{border-left-color:var(--c1)}.dt.f{border-left-color:var(--c2)}.dt.h{border-left-color:var(--c3)}.dt.s{border-left-color:var(--c4)}
.dt small{display:block;font-size:10px;letter-spacing:.8px;text-transform:uppercase;color:var(--dmut);font-weight:700}
.dt b{display:block;font-size:24px;line-height:1.2;color:var(--dhead);margin:2px 0}.dt span{font-size:11px;color:var(--dmut)}
.dt em{font-style:normal;font-size:10.5px;font-weight:700;margin-left:6px;padding:1px 6px;border-radius:99px}.dt em.g{background:#2e7d3222;color:var(--c3)}.dt em.b{background:#b91c1c22;color:var(--c4)}.dt em.n{background:#8883;color:var(--dmut)}
.dg{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px}.dg .w{grid-column:1/-1}
.dc{background:var(--dcard);border:1px solid var(--dbd);border-radius:12px;padding:14px;box-shadow:0 2px 8px #0f2a4712;min-width:0}
.dc h3{font-size:13px;margin:0 0 2px;text-align:left;color:var(--dhead)}.dc .sub{font-size:11px;color:var(--dmut);margin-bottom:8px}
.dc svg{width:100%;height:auto;display:block}.dc svg text{fill:var(--dmut);font:10px Arial,sans-serif}
.dnone{padding:26px 8px;text-align:center;color:var(--dmut);font-size:12px;font-style:italic}
.dtb{width:100%;border-collapse:collapse;font-size:12px}.dtb th{background:var(--th,#e6eef7);color:var(--thc,#0f2a47);font-size:10px;letter-spacing:.6px;text-transform:uppercase;padding:6px;text-align:right;border:0;border-bottom:1px solid var(--dbd)}
.dtb td{padding:6px;text-align:right;border:0;border-bottom:1px solid var(--dgrid);color:var(--dink)}.dtb th:first-child,.dtb td:first-child{text-align:left}.dtb td.l{text-align:left}.dtb tr:last-child td{border-bottom:0}
.dtb .bad{color:var(--c4);font-weight:700}
.dlg{display:flex;gap:12px;flex-wrap:wrap;font-size:11px;color:var(--dmut);margin-top:6px}.dlg i{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:4px;vertical-align:-1px}
.ins{margin:0;padding:0;list-style:none;display:grid;gap:6px}.ins li{font-size:12.5px;padding:8px 10px 8px 12px;border-left:4px solid var(--c1);background:var(--alt,#f1f6fb);border-radius:0 8px 8px 0;color:var(--dink)}.ins li.w{border-left-color:var(--c2)}.ins li.x{border-left-color:var(--c4)}.ins li.g{border-left-color:var(--c3)}
.dfoot{font-size:10.5px;color:var(--dmut);text-align:center;margin:14px 0 4px}
.rp .mini{display:grid;grid-template-columns:1fr 1fr;gap:8px}
@media (max-width:900px){.dg{grid-template-columns:1fr}.dhd{flex-wrap:wrap}.dhd .dctl{margin-left:0}}
@media print{.dash{--dcard:#fff;--dink:#111;--dmut:#444;--dgrid:#ddd;--dbd:#999;--dhead:#0f2a47;--th:#e8e8e8;--thc:#000;--alt:#f3f3f3}.dhd .dctl{display:none}.dhd{background:#fff!important;color:#000;border:0;border-bottom:3px solid #000;border-radius:0}.dhd h1{color:#000}.dhd p{color:#333}.dc,.dt,.ins li{break-inside:avoid;box-shadow:none}}
/* ---- dashboard v2: look + print ---- */
.dhd{box-shadow:0 8px 22px #0f2a4740;background:linear-gradient(135deg,#0b2038,#173d66 60%,#1d4f82)}
.dnav{display:flex;gap:6px;overflow-x:auto;padding:10px 2px 0}.dnav a{cursor:pointer;font-size:11.5px;font-weight:600;padding:5px 13px;border-radius:99px;border:1px solid var(--dbd);background:var(--dcard);color:var(--dink);white-space:nowrap}.dnav a:hover{background:var(--c1);color:#fff;border-color:var(--c1)}
.dt{position:relative;overflow:hidden;transition:transform .15s,box-shadow .15s;background:linear-gradient(160deg,var(--dcard),var(--alt,#f1f6fb))}.dt:hover{transform:translateY(-2px);box-shadow:0 8px 18px #0f2a4724}
.dt .sp{position:absolute;right:8px;bottom:8px;width:42%;height:22px;opacity:.9}.dt.p .sp{color:var(--c1)}.dt.f .sp{color:var(--c2)}
.dc{border-top:3px solid var(--c1);transition:box-shadow .15s}.dc:hover{box-shadow:0 8px 20px #0f2a4726}
.hm td,.hm th{text-align:center;padding:5px 4px}.hm td:first-child{text-align:left;font-weight:700}
.two{display:grid;grid-template-columns:1fr 1fr;gap:14px}.two h4{margin:0 0 4px;font-size:11px;letter-spacing:.8px;text-transform:uppercase;color:var(--dmut)}
.sign{display:none}
@page dashp{size:A4 landscape;margin:10mm 10mm 14mm;@bottom-center{content:"Muljibhai Madhvani & Company Limited - Steel Division  |  Operations Dashboard  |  Page " counter(page) " of " counter(pages);font:8pt Arial,sans-serif;color:#555}}
@media print{
*{-webkit-print-color-adjust:exact;print-color-adjust:exact}
html,body{background:#fff!important}
body[data-v="dash"] .toolbar,body[data-v="dash"] .side,body[data-v="dash"] .topbar,body[data-v="dash"] .rp,body[data-v="dash"] .scrim,.dnav{display:none!important}
body[data-v="dash"] .scroll{padding:0;overflow:visible}
.dash{page:dashp;max-width:none;font-size:10pt}
.dk{grid-template-columns:repeat(6,minmax(0,1fr));gap:6px}
.dt{padding:6px 8px;background:#fff!important;transform:none}.dt b{font-size:15pt}.dt small{font-size:6.5pt}.dt span,.dt em{font-size:7pt}.dt .sp{height:16px}
.dg{gap:8px}.dc{padding:8px;border-radius:6px;border-top:2px solid #0f2a47}.dc h3{font-size:10pt}.dc .sub{font-size:7.5pt;margin-bottom:4px}
.dsec{break-after:avoid;margin:9px 2px 5px;font-size:8pt;color:#0f2a47}.dsec.pgbrk{break-before:page;margin-top:0}
.dtb{font-size:8pt}.dtb th{font-size:7pt;padding:4px}.dtb td{padding:3px 4px}.ins li{font-size:9pt;padding:4px 8px}
.dc,.dt,.dtb tr,.two>div{break-inside:avoid}
.dhd{padding:8px 4px}
.sign{display:grid;grid-template-columns:repeat(3,1fr);gap:30px;margin-top:26px;font-size:8.5pt;break-inside:avoid}.sign div{border-top:1px solid #000;padding-top:4px}
}
.dchip{font-size:11px;font-weight:600;padding:5px 11px;border-radius:99px;border:1px solid #ffffff66;color:#fff;white-space:nowrap}.dchip.ok{background:#2e7d3299}.dchip.off{background:#b91c1c88}
#instBox{display:none;position:fixed;inset:0;z-index:60;background:#000a;align-items:center;justify-content:center;padding:16px}#instBox.on{display:flex}
#instBox .in{background:var(--card,#fff);color:var(--ink2,#14202e);border-radius:14px;max-width:560px;width:100%;max-height:90vh;overflow:auto;padding:18px 20px;box-shadow:0 20px 60px #0008}
#instBox h2{text-align:left;font-size:18px;margin:0 0 8px}#instBox h4{margin:14px 0 4px;font-size:12px;letter-spacing:.8px;text-transform:uppercase;color:var(--mut2,#5b6b7d)}
#instBox ul{margin:0;padding-left:18px;font-size:13px;line-height:1.55}#instBox .ck{list-style:none;padding:0}#instBox .ck li{padding:3px 0}.ok{color:var(--ok)}.no{color:var(--warn)}
#instBox code{background:#8882;padding:1px 5px;border-radius:4px;font-size:12px}#instBox .row{display:flex;gap:8px;margin-top:14px;justify-content:flex-end}
</style>
<script>
(function(){
var d=document,$=function(i){return d.getElementById(i)},ls=window.localStorage;
if($("p4css").getAttribute("data-on"))return;$("p4css").setAttribute("data-on","1");
function J(k){try{return JSON.parse(ls.getItem(k)||"[]")||[]}catch(e){return[]}}
function num(v){var n=parseFloat(v);return isNaN(n)?0:n}
function isoD(x){var m=x.getMonth()+1,y=x.getDate();return x.getFullYear()+"-"+(m<10?"0":"")+m+"-"+(y<10?"0":"")+y}
function addD(s,n){var p=s.split("-").map(Number);return isoD(new Date(p[0],p[1]-1,p[2]+n))}
function fd(v){var p=(v||"").split("-");return p.length==3?p[2]+"/"+p[1]+"/"+p[0]:"-"}
function esc(s){return String(s==null?"":s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;")}
function f1(n){return Number(n).toLocaleString("en-GB",{maximumFractionDigits:1})}
function pct(a,b){return b?a/b*100:null}
function P(v){return v==null?"-":f1(v)+"%"}
var AG=["OPER","MECH","ELEC","S/C","RHF","CL","OTHERS"],AC=["var(--c1)","var(--c2)","var(--c5)","var(--c6)","var(--c4)","var(--c7)","var(--c3)"];
/* ---------- view + nav ---------- */
var sc=d.querySelector(".scroll"),vd=d.createElement("div");vd.id="vDash";vd.className="view";
vd.innerHTML='<div class="dash" id="dash"></div>';sc.appendChild(vd);
$("sNav").insertAdjacentHTML("afterbegin",'<button id="tDash" class="tab" role="tab" aria-selected="false">Dashboard</button>');
$("tDash").onclick=function(){$("vForm").className="view";$("vRec").className="view";["tForm","tRec"].forEach(function(i){$(i).className="tab";$(i).setAttribute("aria-selected","false")});d.body.setAttribute("data-v","dash");window.scrollTo(0,0)};
new MutationObserver(function(){var on=d.body.getAttribute("data-v")=="dash";vd.className="view"+(on?" on":"");$("tDash").className="tab"+(on?" on":"");$("tDash").setAttribute("aria-selected",on?"true":"false");if(on){$("ttl").textContent="Dashboard";render()}}).observe(d.body,{attributes:true,attributeFilter:["data-v"]});
/* ---------- data ---------- */
function rangeOf(off){var p=$("dPer")?$("dPer").value:"7",t=isoD(new Date()),y=+t.slice(0,4),m=+t.slice(5,7),n,a,b;
 if(p=="all")return off?null:{a:"0000",b:"9999",lb:"All time"};
 if(p=="month"||p=="lastm"){var mm=m-1-(p=="lastm"?1:0)-off,s=new Date(y,mm,1),e=new Date(y,mm+1,0);if(p=="month"&&!off&&e>new Date())e=new Date();return{a:isoD(s),b:isoD(e),lb:s.toLocaleString("en-GB",{month:"long",year:"numeric"})}}
 if(p=="custom"){a=$("dFrom").value;b=$("dTo").value;if(!a||!b||a>b)return off?null:{a:"9999",b:"9999",lb:"Choose dates"};n=Math.round((new Date(b)-new Date(a))/864e5)+1;if(off){var pb=addD(a,-1);return{a:addD(a,-n),b:pb,lb:""}}return{a:a,b:b,lb:fd(a)+" - "+fd(b)}}
 n=+p;if(off)return{a:addD(t,-(2*n-1)),b:addD(t,-n),lb:""};return{a:addD(t,-(n-1)),b:t,lb:"Last "+n+" days"}}
function pick(r){var f=function(x){return r&&x.date>=r.a&&x.date<=r.b};return{L:J("mpsl.records.v1").filter(f),A:J("mpsl.activities.v1").filter(f)}}
function incs(A){var o=[];A.forEach(function(c){((c.act&&c.act.inc)||[]).forEach(function(v){if(v.some(function(x,i){return i!=27&&i!=20&&(x||"").trim()}))o.push({v:v,c:c})})});return o}
function agg(D,today){var L=D.L,A=D.A,k={s:L.length,day:0,night:0,tgt:0,act:0,mis:0,hot:0,delay:0,hfo:0,ag:[0,0,0,0,0,0,0],att:{Present:0,Late:0,Absent:0,Leave:0,Off:0,n:0},items:0,crit:0,urg:0,wait:0,inc:0,inj:0,maj:0,open:0,acts:0,over:0,down:0,daily:{},slot:[],sec:{},inch:{},sh:{Day:{s:0,t:0,a:0,dl:0,h:0},Night:{s:0,t:0,a:0,dl:0,h:0}},ev:[]},i;
 for(i=0;i<12;i++)k.slot.push(0);
 L.forEach(function(r){var sd=k.sh[r.shift=="NIGHT"?"Night":"Day"],dd=k.daily[r.date]||(k.daily[r.date]={a:0,t:0,dl:0}),ic=k.inch[r.incharge||"(not set)"]||(k.inch[r.incharge||"(not set)"]={s:0,a:0,t:0,dl:0,m:0}),rd=0,rt=0,ra=0,rh=0;
  r.shift=="NIGHT"?k.night++:k.day++;sd.s++;ic.s++;
  (r.rows||[]).forEach(function(w,j){var t=num(w[1]),a=num(w[2]),dl=0,x;for(x=5;x<=11;x++){var q=num(w[x]);dl+=q;k.ag[x-5]+=q}
   rt+=t;ra+=a;rd+=dl;rh+=num(w[15]);k.mis+=num(w[3]);k.hot+=num(w[4]);ic.m+=num(w[3]);if(j<12)k.slot[j]+=a;if(w[0]&&a)k.sec[w[0]]=(k.sec[w[0]]||0)+a;
   if(dl>0)k.ev.push({d:r.date,sh:r.shift,h:j+1,dl:dl,w:w,why:w[14]})});
  k.tgt+=rt;k.act+=ra;k.delay+=rd;k.hfo+=rh;sd.t+=rt;sd.a+=ra;sd.dl+=rd;sd.h+=rh;dd.a+=ra;dd.t+=rt;dd.dl+=rd;ic.a+=ra;ic.t+=rt;ic.dl+=rd});
 k.abs={};
 A.forEach(function(c){var a=c.act||{};(a.att||[]).forEach(function(v){if((v[0]||"").trim()){k.att.n++;if(k.att.hasOwnProperty(v[2]))k.att[v[2]]++;if(v[2]=="Absent")k.abs[v[0].trim()]=(k.abs[v[0].trim()]||0)+1}});
  (a.inv||[]).forEach(function(v){if((v[0]||"").trim()){k.items++;if(v[5]=="Critical")k.crit++;if(v[5]=="Urgent")k.urg++;if(v[7]!="Issued")k.wait++}})});
 k.I=incs(A);k.I.forEach(function(o){var v=o.v;k.inc++;if(v[5]=="Yes")k.inj++;if(v[9]=="Major"||v[9]=="Critical")k.maj++;if(v[21]!="Closed")k.open++;k.down+=num(v[13]);
  if((v[18]||"").trim()&&v[21]!="Closed"){k.acts++;if(v[20]&&v[20]<today)k.over++}});
 k.ach=pct(k.act,k.tgt);k.misR=pct(k.mis,k.act);k.hfoB=k.act?k.hfo/k.act:null;k.avgD=k.s?k.delay/k.s:null;k.avgA=k.s?k.act/k.s:null;
 var pr=k.att.Present+k.att.Late,den=pr+k.att.Absent;k.attR=pct(pr,den);return k}
function lastInjury(){var best="";incs(J("mpsl.activities.v1")).forEach(function(o){if(o.v[5]=="Yes"){var dt=o.v[27]||o.c.date;if(dt>best)best=dt}});if(!best)return null;return Math.round((new Date(isoD(new Date()))-new Date(best))/864e5)}
/* ---------- svg helpers ---------- */
function nice(x){var p=Math.pow(10,Math.floor(Math.log10(x||1))),f=x/p;return(f<=1?1:f<=2?2:f<=5?5:10)*p}
function none(){return'<div class="dnone">No data recorded in this period</div>'}
function cols(it,o){o=o||{};if(!it.length)return none();var W=620,H=o.h||200,pl=40,pb=24,pt=12,n=it.length,mx=nice(Math.max.apply(null,it.map(function(x){return Math.max(x.v||0,x.t||0)}))||1),bw=(W-pl-6)/n,ph=H-pt-pb,s='',i,col=o.c||"var(--c1)";
 for(i=0;i<=4;i++){var yy=pt+ph-ph*i/4;s+='<line x1="'+pl+'" x2="'+W+'" y1="'+yy+'" y2="'+yy+'" stroke="var(--dgrid)"/><text x="'+(pl-5)+'" y="'+(yy+3)+'" text-anchor="end">'+f1(mx*i/4)+'</text>'}
 var step=Math.ceil(n/12);it.forEach(function(x,j){var h=(x.v||0)/mx*ph,bx=pl+j*bw+bw*.16,w=bw*.68;
  s+='<rect x="'+bx+'" y="'+(pt+ph-h)+'" width="'+w+'" height="'+h+'" rx="2" fill="'+(x.c||col)+'"><title>'+esc(x.l)+": "+f1(x.v||0)+(x.t!=null?" / target "+f1(x.t):"")+'</title></rect>';
  if(x.t)s+='<line x1="'+(bx-2)+'" x2="'+(bx+w+2)+'" y1="'+(pt+ph-x.t/mx*ph)+'" y2="'+(pt+ph-x.t/mx*ph)+'" stroke="var(--c2)" stroke-width="2.5"/>';
  if(n<=14&&x.v)s+='<text x="'+(bx+w/2)+'" y="'+(pt+ph-h-3)+'" text-anchor="middle">'+f1(x.v)+'</text>';
  if(j%step==0)s+='<text x="'+(bx+w/2)+'" y="'+(H-8)+'" text-anchor="middle">'+esc(x.s||x.l)+'</text>'});
 return'<svg viewBox="0 0 '+W+' '+H+'" role="img">'+s+'</svg>'}
function hb(it,o){o=o||{};it=it.filter(function(x){return x.v>0});if(!it.length)return none();var tot=it.reduce(function(a,x){return a+x.v},0),mx=Math.max.apply(null,it.map(function(x){return x.v})),W=620,rh=26,H=it.length*rh+4,s='';
 it.forEach(function(x,i){var y=i*rh+2,w=(W-210)*x.v/mx;s+='<text x="0" y="'+(y+16)+'">'+esc(x.l)+'</text><rect x="110" y="'+(y+3)+'" width="'+Math.max(2,w)+'" height="16" rx="3" fill="'+(x.c||"var(--c1)")+'"/><text x="'+(116+w)+'" y="'+(y+16)+'">'+f1(x.v)+(o.pc===false?"":"  ("+Math.round(x.v/tot*100)+"%)")+'</text>'});
 return'<svg viewBox="0 0 '+W+' '+H+'" role="img">'+s+'</svg>'}
function stack(it){it=it.filter(function(x){return x.v>0});if(!it.length)return none();var tot=it.reduce(function(a,x){return a+x.v},0),x0=0,s='';
 it.forEach(function(x){var w=620*x.v/tot;s+='<rect x="'+x0+'" y="0" width="'+w+'" height="26" fill="'+x.c+'"><title>'+esc(x.l)+": "+x.v+'</title></rect>';if(w>34)s+='<text x="'+(x0+w/2)+'" y="17" text-anchor="middle" style="fill:#fff;font-weight:700">'+x.v+'</text>';x0+=w});
 return'<svg viewBox="0 0 620 26" role="img">'+s+'</svg><div class="dlg">'+it.map(function(x){return'<span><i style="background:'+x.c+'"></i>'+esc(x.l)+" "+Math.round(x.v/tot*100)+'%</span>'}).join("")+'</div>'}
function dlt(cur,prev,up,pts){if(prev==null||cur==null)return"";var df=pts?cur-prev:(prev?(cur-prev)/prev*100:(cur?100:0));if(!isFinite(df)||Math.abs(df)<.05)return'<em class="n">= prev.</em>';var good=(df>0)==up;return'<em class="'+(good?"g":"b")+'">'+(df>0?"\u25B2 ":"\u25BC ")+f1(Math.abs(df))+(pts?" pts":"%")+'</em>'}
function spark(a){if(!a||a.length<2)return"";var mx=Math.max.apply(null,a),mn=Math.min.apply(null,a),r=(mx-mn)||1;return'<svg class="sp" viewBox="0 0 100 24" preserveAspectRatio="none"><polyline points="'+a.map(function(v,i){return(i*100/(a.length-1)).toFixed(1)+","+(22-(v-mn)/r*20).toFixed(1)}).join(" ")+'" fill="none" stroke="currentColor" stroke-width="1.6" vector-effect="non-scaling-stroke"/></svg>'}
function tile(c,l,v,sub,dl,sp){return'<div class="dt '+c+'"><small>'+l+'</small><b>'+v+(dl||"")+'</b><span>'+(sub||"&nbsp;")+'</span>'+spark(sp)+'</div>'}
function ext(k,D){var w=[],hm=[],md={},hrs=0,cl=0,sa=[],i;for(i=0;i<7;i++)w.push({s:0,a:0,t:0,dl:0});for(i=0;i<12;i++)hm.push([0,0,0,0,0,0,0]);
 D.L.forEach(function(r){var x=w[(new Date(r.date).getDay()+6)%7],ra=0,rt=0,m=md[r.date]||(md[r.date]={m:0,a:0,h:0});x.s++;
  (r.rows||[]).forEach(function(q,j){var t=num(q[1]),a=num(q[2]),dl=0,z;for(z=5;z<=11;z++){var v=num(q[z]);dl+=v;if(j<12)hm[j][z-5]+=v}
   if(t>0||a>0){hrs++;if(!dl)cl++}ra+=a;rt+=t;x.a+=a;x.t+=t;x.dl+=dl;m.m+=num(q[3]);m.a+=a;m.h+=num(q[15])});
  if(rt)sa.push({d:r.date,sh:r.shift,ic:r.incharge,v:ra/rt*100})});
 var dy=Object.keys(k.daily).sort(),da=dy.filter(function(x){return k.daily[x].t}).map(function(x){return k.daily[x].a/k.daily[x].t*100}),mean=da.length?da.reduce(function(a,b){return a+b},0)/da.length:0;
 k.X={w:w,hm:hm,md:md,hrs:hrs,cl:cl,sa:sa,avail:hrs?100-k.delay/(hrs*60)*100:null,rate:hrs?k.act/hrs:null,hit:sa.filter(function(x){return x.v>=100}).length,
  sd:da.length>1?Math.sqrt(da.reduce(function(a,b){return a+(b-mean)*(b-mean)},0)/da.length):null,sp:{a:dy.map(function(x){return k.daily[x].a}),p:da,dl:dy.map(function(x){return k.daily[x].dl})}}}
function line(a,o){o=o||{};if(a.length<2)return none();var W=620,H=190,pl=40,pb=22,pt=10,ph=H-pt-pb,pw=W-pl-8,rf=o.refs||[],vs=a.map(function(x){return x.v}).concat(rf.map(function(r){return r[0]})),mn=Math.min.apply(null,vs),mx=Math.max.apply(null,vs),sp=(mx-mn)||1,i;mn=Math.min.apply(null,vs)>=0?Math.max(0,mn-sp*.1):mn-sp*.1;mx=mx+sp*.1;
 var X=function(j){return pl+pw*j/(a.length-1)},Y=function(v){return pt+ph-(v-mn)/(mx-mn)*ph},s='';
 for(i=0;i<=4;i++){var v=mn+(mx-mn)*i/4,y=Y(v);s+='<line x1="'+pl+'" x2="'+W+'" y1="'+y+'" y2="'+y+'" stroke="var(--dgrid)"/><text x="'+(pl-5)+'" y="'+(y+3)+'" text-anchor="end">'+f1(v)+'</text>'}
 rf.forEach(function(r){var y=Y(r[0]);s+='<line x1="'+pl+'" x2="'+W+'" y1="'+y+'" y2="'+y+'" stroke="'+r[2]+'" stroke-dasharray="5 4" stroke-width="1.4"/><text x="'+(W-2)+'" y="'+(y-3)+'" text-anchor="end" style="fill:'+r[2]+'">'+r[1]+'</text>'});
 var pts=a.map(function(x,j){return X(j)+","+Y(x.v)}).join(" "),ma=a.map(function(x,j){var q=a.slice(Math.max(0,j-2),j+1);return X(j)+","+Y(q.reduce(function(t,z){return t+z.v},0)/q.length)}).join(" "),st=Math.ceil(a.length/12);
 s+='<polygon points="'+X(0)+","+(pt+ph)+" "+pts+" "+X(a.length-1)+","+(pt+ph)+'" fill="var(--c1)" opacity=".1"/><polyline points="'+pts+'" fill="none" stroke="var(--c1)" stroke-width="2"/><polyline points="'+ma+'" fill="none" stroke="var(--c5)" stroke-width="1.6" stroke-dasharray="3 3"/>';
 a.forEach(function(x,j){s+='<circle cx="'+X(j)+'" cy="'+Y(x.v)+'" r="2.8" fill="var(--c1)"><title>'+esc(x.s)+": "+f1(x.v)+'</title></circle>';if(j%st==0)s+='<text x="'+X(j)+'" y="'+(H-7)+'" text-anchor="middle">'+esc(x.s)+'</text>'});
 return'<svg viewBox="0 0 '+W+' '+H+'" role="img">'+s+'</svg><div class="dlg"><span><i style="background:var(--c1)"></i>Daily value</span><span><i style="background:var(--c5)"></i>3-day moving average</span></div>'}
function heat(m){var mx=Math.max.apply(null,[].concat.apply([],m));if(!(mx>0))return none();
 return'<table class="dtb hm"><thead><tr><th>Hour</th>'+AG.map(function(a){return'<th>'+a+'</th>'}).join("")+'<th>Total</th></tr></thead><tbody>'+m.map(function(r,i){return'<tr><td>Hour '+(i+1)+'</td>'+r.map(function(v){return'<td style="background:rgba(217,72,15,'+(v?(.12+.78*v/mx).toFixed(2):0)+');'+(v/mx>.55?"color:#fff;font-weight:700":"")+'">'+(v?f1(v):"")+'</td>'}).join("")+'<td><b>'+f1(r.reduce(function(a,b){return a+b},0))+'</b></td></tr>'}).join("")+'</tbody></table><div class="sub" style="margin:6px 0 0">Darker cell = more delay minutes in that hour from that agency.</div>'}
function cmpT(k,p){var R=[["Billets rolled",k.act,p.act,1,0],["Achievement",k.ach,p.ach,1,1],["Total delay (min)",k.delay,p.delay,0,0],["Delay per shift (min)",k.avgD,p.avgD,0,0],["Misrolls",k.mis,p.mis,0,0],["HFO per billet (L)",k.hfoB,p.hfoB,0,0],["Attendance rate",k.attR,p.attR,1,1],["Incidents",k.inc,p.inc,0,0]];
 return'<table class="dtb"><thead><tr><th>Indicator</th><th>This period</th><th>Previous</th><th>Change</th></tr></thead><tbody>'+R.map(function(r){var u=r[4]?"%":"";return'<tr><td>'+r[0]+'</td><td>'+(r[1]==null?"-":f1(r[1])+u)+'</td><td>'+(r[2]==null?"-":f1(r[2])+u)+'</td><td>'+(dlt(r[1],r[2],!!r[3],!!r[4])||"-")+'</td></tr>'}).join("")+'</tbody></table>'}
function adv(k,p){var X=k.X,DN=["Mon","Tue","Wed","Thu","Fri","Sat","Sun"],dy=Object.keys(k.daily).sort(),lb=function(x){return x.slice(8)+"/"+x.slice(5,7)},
 ach=dy.filter(function(x){return k.daily[x].t}).map(function(x){return{s:lb(x),v:k.daily[x].a/k.daily[x].t*100}}),
 ok=dy.filter(function(x){return X.md[x]&&X.md[x].a}),mis=ok.map(function(x){return{s:lb(x),v:X.md[x].m/X.md[x].a*100}}),hf=ok.map(function(x){return{s:lb(x),v:X.md[x].h/X.md[x].a}}),
 cum=(function(){var c=0;return dy.filter(function(x){return k.daily[x].t}).map(function(x){c+=k.daily[x].a-k.daily[x].t;return{s:lb(x),v:c}})})(),
 so=X.sa.slice().sort(function(a,b){return b.v-a.v}),row=function(x){return'<tr><td>'+fd(x.d)+' '+esc(x.sh||"")+'</td><td>'+esc(x.ic||"-")+'</td><td'+(x.v<90?' class="bad"':'')+'>'+P(x.v)+'</td></tr>'},
 tb=function(a){return a.length?'<table class="dtb"><thead><tr><th>Shift</th><th>Incharge</th><th>Achiev.</th></tr></thead><tbody>'+a.map(row).join("")+'</tbody></table>':none()};
 return'<div class="dsec pgbrk">Advanced analytics</div><div class="dk">'+
  tile("p","Availability",P(X.avail),"Running time vs delay")+tile("p","Billets / running hour",X.rate==null?"-":f1(X.rate),X.hrs+" hours logged")+tile("p","Clean hours",P(pct(X.cl,X.hrs)),"Hours with zero delay")+
  tile("p","Shifts at target",X.hit+" / "+X.sa.length,"100% or better")+tile("f","Consistency",X.sd==null?"-":f1(X.sd)+" pts","Spread of daily achievement")+tile("f","Delay / 1000 billets",k.act?f1(k.delay/k.act*1000):"-","Minutes lost")+'</div>'+
  '<div class="dg" style="margin-top:12px">'+card("Achievement trend","Daily achievement % with 3-day moving average",line(ach,{refs:[[100,"Target 100%","var(--c3)"],[90,"90% watch","var(--c2)"]]}),1)+
  card("Delay heat-map: hour of shift by agency","Where and when the minutes are lost",heat(X.hm),1)+
  card("Achievement by weekday","Which days run best",cols(X.w.map(function(x,j){return{l:DN[j],s:DN[j],v:x.t?Math.round(x.a/x.t*1000)/10:0,t:x.t?100:null}}),{h:170}))+
  card("Average delay per shift by weekday","Minutes",cols(X.w.map(function(x,j){return{l:DN[j],s:DN[j],v:x.s?Math.round(x.dl/x.s*10)/10:0,c:"var(--c2)"}}),{h:170}))+
  card("Misroll rate trend","% of billets rolled, 2% watch level",line(mis,{refs:[[2,"2% watch","var(--c4)"]]}))+card("HFO per billet trend","Litres per billet rolled",line(hf))+
  card("Shift achievement bands","How many shifts landed where",hb([{l:"Below 80%",v:X.sa.filter(function(x){return x.v<80}).length,c:"var(--c4)"},{l:"80 - 90%",v:X.sa.filter(function(x){return x.v>=80&&x.v<90}).length,c:"var(--c8)"},{l:"90 - 100%",v:X.sa.filter(function(x){return x.v>=90&&x.v<100}).length,c:"var(--c2)"},{l:"100% and above",v:X.sa.filter(function(x){return x.v>=100}).length,c:"var(--c3)"}]))+
  card("Cumulative surplus / shortfall","Running total of actual minus target billets",line(cum,{refs:[[0,"On target","var(--c3)"]]}))+
  (p?card("Period comparison","This period against the previous period of equal length",cmpT(k,p),1):"")+
  card("Best and weakest shifts","Ranked by achievement %",'<div class="two"><div><h4>Best 3</h4>'+tb(so.slice(0,3))+'</div><div><h4>Weakest 3</h4>'+tb(so.length>3?so.slice(-3).reverse():[])+'</div></div>',1)+'</div>'}
function card(t,s,b,w){return'<div class="dc'+(w?" w":"")+'"><h3>'+t+'</h3><div class="sub">'+s+'</div>'+b+'</div>'}
/* ---------- render ---------- */
var LOGO=function(){var e=d.querySelector("#logoL");return e?e.innerHTML:""};
var base='<div class="dhd"><span class="logo" id="dLogo"></span><div><h1>OPERATIONS DASHBOARD</h1><p id="dSub"></p></div><div class="dctl noprint"><select id="dPer"><option value="7">Last 7 days</option><option value="30">Last 30 days</option><option value="month">This month</option><option value="lastm">Last month</option><option value="all">All time</option><option value="custom">Custom range</option></select><span id="dCust" style="display:none"><input type="date" id="dFrom"> <input type="date" id="dTo"></span><span class="dchip" id="dNet">Server: checking</span><button id="dXls" style="background:#2e7d32;color:#fff;font-weight:700">Export Excel</button><button id="dCsv" style="background:#ffffff26;color:#fff;font-weight:600">Export CSV</button><button id="dPrint">Print / PDF</button></div></div><div class="dnav noprint" id="dNav"></div><div id="dBody"></div>';
$("dash").innerHTML=base;$("dPer").value=ls.getItem("mpsl.dper")||"7";
$("dPer").onchange=function(){try{ls.setItem("mpsl.dper",this.value)}catch(e){}$("dCust").style.display=this.value=="custom"?"":"none";render()};$("dFrom").onchange=$("dTo").onchange=render;
$("dPrint").onclick=function(){window.print()};$("dCust").style.display=$("dPer").value=="custom"?"":"none";
var lastK=null,lastD=null,lastP=null;
$("dCsv").onclick=function(){if(!lastK)return;var rows=[["Date","Billets target","Billets actual","Achievement %","Delay (min)"]];Object.keys(lastK.daily).sort().forEach(function(dt){var x=lastK.daily[dt];rows.push([dt,x.t,x.a,x.t?Math.round(x.a/x.t*1000)/10:"",x.dl])});
 var b=new Blob([rows.map(function(r){return r.join(",")}).join("\r\n")],{type:"text/csv"}),a=d.createElement("a");a.href=URL.createObjectURL(b);a.download="Dashboard_daily_"+isoD(new Date())+".csv";d.body.appendChild(a);a.click();setTimeout(function(){URL.revokeObjectURL(a.href);a.remove()},500)};
function render(){if(!vd.classList.contains("on"))return;var today=isoD(new Date()),r0=rangeOf(0),r1=rangeOf(1),k=agg(pick(r0),today),p=r1?agg(pick(r1),today):null,i;lastK=k;lastP=p;lastD=pick(r0);ext(k,lastD);
 $("dLogo").innerHTML=LOGO();$("dSub").textContent="Muljibhai Madhvani & Company Limited - Steel Division  |  "+r0.lb+"  |  "+k.s+" shift"+(k.s==1?"":"s")+" logged  |  Generated "+new Date().toLocaleString("en-GB");
 var hp=p&&(p.s||p.att.n||p.items||p.inc),h='',dl=function(a,b,up,pts){return hp?dlt(a,b,up,pts):""},dy=lastInjury();
 var topAg=k.ag.map(function(v,j){return{v:v,n:AG[j]}}).sort(function(a,b){return b.v-a.v})[0];
 h+='<div class="dsec">Key insights</div><div class="dc w"><ul class="ins">'+insights(k,p,topAg,today)+'</ul></div>';
 h+='<div class="dsec">Production</div><div class="dk">'+
  tile("p","Shifts logged",k.s,k.day+" day / "+k.night+" night",dl(k.s,p&&p.s,true))+tile("p","Billets rolled",f1(k.act),"Target "+f1(k.tgt),dl(k.act,p&&p.act,true),k.X.sp.a)+
  tile("p","Achievement",P(k.ach),"Actual vs target",dl(k.ach,p&&p.ach,true,true),k.X.sp.p)+tile("p","Avg billets / shift",k.avgA==null?"-":f1(k.avgA),"",dl(k.avgA,p&&p.avgA,true))+
  tile("p","Misrolls",f1(k.mis),"Rate "+P(k.misR),dl(k.mis,p&&p.mis,false))+tile("p","Hotouts",f1(k.hot),"",dl(k.hot,p&&p.hot,false))+'</div>';
 h+='<div class="dsec">Delays &amp; fuel</div><div class="dk">'+
  tile("f","Total delay (min)",f1(k.delay),"Avg "+(k.avgD==null?"-":f1(k.avgD))+" min / shift",dl(k.delay,p&&p.delay,false),k.X.sp.dl)+tile("f","Main delay agency",topAg&&topAg.v?topAg.n:"-",topAg&&topAg.v?f1(topAg.v)+" min ("+Math.round(topAg.v/k.delay*100)+"%)":"")+
  tile("f","HFO used (litres)",f1(k.hfo),"",dl(k.hfo,p&&p.hfo,false))+tile("f","HFO per billet (L)",k.hfoB==null?"-":f1(k.hfoB),"",dl(k.hfoB,p&&p.hfoB,false))+'</div>';
 h+='<div class="dsec">People &amp; material</div><div class="dk">'+
  tile("h","Attendance rate",P(k.attR),"Present + late / expected",dl(k.attR,p&&p.attR,true,true))+tile("h","Present",k.att.Present,"Late "+k.att.Late)+tile("h","Absent",k.att.Absent,"Leave / off "+(k.att.Leave+k.att.Off),dl(k.att.Absent,p&&p.att.Absent,false))+
  tile("h","Items requested",k.items,"Critical "+k.crit+" | Urgent "+k.urg,dl(k.items,p&&p.items,false))+tile("h","Awaiting store",k.wait,"Not yet issued")+'</div>';
 h+='<div class="dsec">Safety</div><div class="dk">'+
  tile("s","Incidents",k.inc,"Downtime "+f1(k.down)+" min",dl(k.inc,p&&p.inc,false))+tile("s","Injuries",k.inj,"",dl(k.inj,p&&p.inj,false))+tile("s","Major / critical",k.maj,"")+
  tile("s","Open incidents",k.open,"Not closed")+tile("s","Open actions",k.acts,k.over+" overdue")+tile("s","Days since last injury",dy==null?"-":dy,dy==null?"None on record":"All-time record")+'</div>';
 var dly=Object.keys(k.daily).sort(),ds=dly.map(function(x){var q=k.daily[x];return{l:fd(x),s:x.slice(8)+"/"+x.slice(5,7),v:q.a,t:q.t}}),dd=dly.map(function(x){return{l:fd(x),s:x.slice(8)+"/"+x.slice(5,7),v:k.daily[x].dl,c:"var(--c2)"}});
 h+='<div class="dsec pgbrk">Performance analysis</div><div class="dg">'+
  card("Daily output vs target","Bars = actual billets, orange tick = target",cols(ds),1)+card("Daily delay (minutes)","All agencies combined",cols(dd))+
  card("Delay by agency","Minutes lost, with share of total",hb(k.ag.map(function(v,j){return{l:AG[j],v:v,c:AC[j]}})))+
  card("Average output by hour of shift","Billets per hour slot, averaged across shifts",cols(k.slot.map(function(v,j){return{l:"Hour "+(j+1),s:"H"+(j+1),v:k.s?Math.round(v/k.s*10)/10:0}}),{c:"var(--c6)",h:170}))+
  card("Day vs night shift","Side-by-side comparison",shTbl(k))+card("Output by billet section","Billets rolled per section size",hb(Object.keys(k.sec).sort(function(a,b){return parseFloat(a)-parseFloat(b)}).map(function(s,j){return{l:s,v:k.sec[s],c:AC[j%7]}}),{pc:true}))+
  card("Shift incharge performance","Totals for the period",inchTbl(k),1)+card("Largest delay events","Top hourly delays with the reason recorded",evTbl(k),1)+'</div>';
 var sev=["Minor","Moderate","Major","Critical"],SC=["var(--c3)","var(--c2)","var(--c8)","var(--c4)"],cnt=function(f,key){var o={};k.I.forEach(function(x){var v=x.v[f]||"(not set)";o[v]=(o[v]||0)+1});return Object.keys(o).sort(function(a,b){return o[b]-o[a]}).map(function(q,j){return{l:q,v:o[q],c:AC[j%7]}})};
 h+=adv(k,hp?p:null)+'<div class="dsec pgbrk">Safety &amp; incidents</div><div class="dg">'+
  card("Incidents by severity","Plus open / closed status",hb(sev.map(function(s,j){return{l:s,v:k.I.filter(function(x){return x.v[9]==s}).length,c:SC[j]}}),{pc:false})+'<div style="height:10px"></div>'+stack([{l:"Open",v:k.I.filter(function(x){return x.v[21]!="Closed"&&x.v[21]!="In progress"}).length,c:"var(--c4)"},{l:"In progress",v:k.I.filter(function(x){return x.v[21]=="In progress"}).length,c:"var(--c2)"},{l:"Closed",v:k.I.filter(function(x){return x.v[21]=="Closed"}).length,c:"var(--c3)"}]))+
  card("Incidents by type","What is happening most",hb(cnt(1).slice(0,7)))+card("Cause category","Man / machine / method ...",hb(cnt(17)))+card("Mill area","Where incidents occur",hb(cnt(10).slice(0,7)))+
  card("Open corrective actions","Not yet closed, soonest target date first",actTbl(k,today),1)+'</div>';
 var st={};for(var m in {Pending:1,Issued:1,Partial:1,"Not in stock":1})st[m]=0;var ur={Normal:0,Urgent:0,Critical:0},it={};
 pick(r0).A.forEach(function(c){((c.act&&c.act.inv)||[]).forEach(function(v){if(!(v[0]||"").trim())return;st[v[7]||"Pending"]=(st[v[7]||"Pending"]||0)+1;ur[v[5]||"Normal"]=(ur[v[5]||"Normal"]||0)+1;it[v[0].trim()]=(it[v[0].trim()]||0)+1})});
 var top=Object.keys(it).sort(function(a,b){return it[b]-it[a]}).slice(0,6),SCOL={Pending:"var(--c2)",Issued:"var(--c3)",Partial:"var(--c1)","Not in stock":"var(--c4)"};
 h+='<div class="dsec">Material &amp; attendance</div><div class="dg">'+
  card("Material requests by store status","Is the store keeping up?",stack(Object.keys(st).map(function(s){return{l:s,v:st[s],c:SCOL[s]||"var(--c7)"}})))+
  card("Material requests by urgency","Normal / urgent / critical",hb([{l:"Normal",v:ur.Normal,c:"var(--c1)"},{l:"Urgent",v:ur.Urgent,c:"var(--c2)"},{l:"Critical",v:ur.Critical,c:"var(--c4)"}]))+
  card("Most requested items","Number of requests",hb(top.map(function(x){return{l:x,v:it[x],c:"var(--c5)"}}),{pc:false}))+
  card("Attendance mix","Share of all attendance entries",stack([{l:"Present",v:k.att.Present,c:"var(--c3)"},{l:"Late",v:k.att.Late,c:"var(--c2)"},{l:"Absent",v:k.att.Absent,c:"var(--c4)"},{l:"Leave",v:k.att.Leave,c:"var(--c1)"},{l:"Off",v:k.att.Off,c:"var(--c7)"}])+
   (Object.keys(k.abs).length?'<div class="sub" style="margin-top:10px">Most absences</div>'+hb(Object.keys(k.abs).sort(function(a,b){return k.abs[b]-k.abs[a]}).slice(0,5).map(function(n){return{l:n,v:k.abs[n],c:"var(--c4)"}}),{pc:false}):""))+'</div>'+
  '<div class="sign"><div>Prepared by (Shift Incharge)</div><div>Reviewed by (Production Manager)</div><div>Approved by (Plant Manager)</div></div><div class="dfoot">Figures come from saved shift logs and saved activity sheets only. Unsaved entries are not counted.</div>';
 $("dBody").innerHTML=h;var nv="";d.querySelectorAll("#dBody .dsec").forEach(function(e,j){e.id="ds"+j;nv+='<a data-t="ds'+j+'">'+e.textContent+'</a>'});$("dNav").innerHTML=nv}
$("dNav").onclick=function(e){var t=e.target.getAttribute&&e.target.getAttribute("data-t");if(t)$(t).scrollIntoView({behavior:"smooth",block:"start"})};

function dashXls(){if(typeof ExcelJS==="undefined"){alert("Excel export needs its export library. Connect once (or use the installed app) and reload.");return}
 var k=lastK,D=lastD,p=lastP,X=k&&k.X;if(!k||!D){alert("Open the dashboard first.");return}
 var r0=rangeOf(0),today=isoD(new Date()),NV="FF0F2A47",BL="FF1D4F82",AM="FFF59E0B",WH="FFFFFFFF",th={style:"thin",color:{argb:"FFC9D6E6"}},BD={top:th,left:th,bottom:th,right:th},
 fl=function(a){return{type:"pattern",pattern:"solid",fgColor:{argb:a}}},wb=new ExcelJS.Workbook(),DN=["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"],
 im=d.querySelector("#logoL img"),lg=im&&im.src.indexOf("base64,")>0?wb.addImage({base64:im.src.split("base64,")[1],extension:"png"}):null,
 dt=function(s){return s?new Date(s+"T00:00:00"):null};
 wb.creator="Mill Shift Log";wb.created=new Date();wb.calcProperties={fullCalcOnLoad:true};
 function mk(name,w,title,tab){var ws=wb.addWorksheet(name,{properties:{tabColor:{argb:tab}},views:[{showGridLines:false}],pageSetup:{paperSize:9,orientation:"landscape",fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.4,right:.4,top:.5,bottom:.6,header:.2,footer:.25}},headerFooter:{oddFooter:"&LMuljibhai Madhvani && Company Limited - Steel Division&CPage &P of &N&R&D"}}),n=w.length,c;
  ws.columns=w.map(function(x){return{width:x}});ws.mergeCells(1,1,1,n);c=ws.getCell(1,1);c.value=title;c.font={name:"Arial",size:16,bold:true,color:{argb:WH}};c.fill=fl(NV);c.alignment={vertical:"middle",indent:1};ws.getRow(1).height=38;
  ws.mergeCells(2,1,2,n);c=ws.getCell(2,1);c.value="Muljibhai Madhvani & Company Limited - Steel Division   |   "+r0.lb+"   |   Generated "+new Date().toLocaleString("en-GB");c.font={name:"Arial",size:9,italic:true,color:{argb:"FF5B6B7D"}};c.border={bottom:{style:"medium",color:{argb:AM}}};
  if(lg!==null)ws.addImage(lg,{tl:{col:n-.8,row:.12},ext:{width:34,height:34}});return ws}
 function hdr(ws,r,v){v.forEach(function(x,i){var c=ws.getCell(r,i+1);c.value=x;c.font={name:"Arial",size:9.5,bold:true,color:{argb:WH}};c.fill=fl(BL);c.alignment={horizontal:i?"center":"left",vertical:"middle",wrapText:true};c.border=BD});ws.getRow(r).height=26}
 function row(ws,r,v,f,alt,bold){v.forEach(function(x,i){var c=ws.getCell(r,i+1);c.value=x;c.font={name:"Arial",size:10,bold:!!bold};c.border=BD;if(f&&f[i])c.numFmt=f[i];c.alignment={horizontal:i?"center":"left",vertical:"middle"};if(bold)c.fill=fl("FFFDE9C0");else if(alt)c.fill=fl("FFF5F8FB")})}
 function sec(ws,r,t,n){ws.mergeCells(r,1,r,n);var c=ws.getCell(r,1);c.value=t;c.font={name:"Arial",size:11,bold:true,color:{argb:NV}};c.border={bottom:{style:"medium",color:{argb:AM}}}}
 var N0="#,##0",N1="#,##0.0",PC="0.0%",DF="dd/mm/yyyy",ws,r,i,L=D.L.slice().sort(function(a,b){return a.date<b.date?-1:a.date>b.date?1:(a.shift<b.shift?-1:1)});
 /* 1 Summary */
 ws=mk("Summary",[38,16,16,16],"OPERATIONS DASHBOARD - SUMMARY",NV);r=4;var pv=function(f){return p?f(p):null},c100=function(v){return v==null?null:v/100};
 var G=[["PRODUCTION",[["Shifts logged",k.s,pv(function(q){return q.s}),"0"],["Billets rolled",k.act,pv(function(q){return q.act}),N0],["Billets target",k.tgt,pv(function(q){return q.tgt}),N0],["Achievement",c100(k.ach),pv(function(q){return c100(q.ach)}),PC],["Average billets per shift",k.avgA,pv(function(q){return q.avgA}),N1],["Misrolls",k.mis,pv(function(q){return q.mis}),N0],["Misroll rate",c100(k.misR),pv(function(q){return c100(q.misR)}),"0.00%"],["Hotouts",k.hot,pv(function(q){return q.hot}),N0]]],
 ["DELAYS & FUEL",[["Total delay (min)",k.delay,pv(function(q){return q.delay}),N0],["Average delay per shift (min)",k.avgD,pv(function(q){return q.avgD}),N1],["Availability",c100(X.avail),null,PC],["Clean hours (no delay)",X.hrs?X.cl/X.hrs:null,null,PC],["Billets per running hour",X.rate,null,N1],["HFO used (litres)",k.hfo,pv(function(q){return q.hfo}),N0],["HFO per billet (L)",k.hfoB,pv(function(q){return q.hfoB}),"0.00"]]],
 ["PEOPLE & MATERIAL",[["Attendance rate",c100(k.attR),pv(function(q){return c100(q.attR)}),PC],["Present / Late",k.att.Present+" / "+k.att.Late,null,"@"],["Absent",k.att.Absent,pv(function(q){return q.att.Absent}),"0"],["Items requested",k.items,pv(function(q){return q.items}),"0"],["Critical / urgent requests",k.crit+" / "+k.urg,null,"@"],["Items awaiting store",k.wait,null,"0"]]],
 ["SAFETY",[["Incidents",k.inc,pv(function(q){return q.inc}),"0"],["Injuries",k.inj,pv(function(q){return q.inj}),"0"],["Major / critical",k.maj,null,"0"],["Open incidents",k.open,null,"0"],["Open corrective actions",k.acts,null,"0"],["Overdue actions",k.over,null,"0"],["Downtime (min)",k.down,null,N0]]]];
 G.forEach(function(g){sec(ws,r++,g[0],4);hdr(ws,r++,["Indicator","This period","Previous period","Change"]);g[1].forEach(function(x,j){row(ws,r,[x[0],x[1],x[2],(typeof x[1]==="number"&&x[2]!=null)?{formula:"B"+r+"-C"+r}:null],[0,x[3],x[3],x[3]],j%2);r++});r++});
 sec(ws,r++,"KEY INSIGHTS",4);var ta=k.ag.map(function(v,j){return{v:v,n:AG[j]}}).sort(function(a,b){return b.v-a.v})[0];
 insights(k,p,ta,today).split("</li>").forEach(function(t){t=t.replace(/<[^>]+>/g,"").replace(/&amp;/g,"&").trim();if(!t)return;ws.mergeCells(r,1,r,4);var c=ws.getCell(r,1);c.value=t;c.font={name:"Arial",size:10};c.alignment={wrapText:true,vertical:"middle",indent:1};c.border=BD;ws.getRow(r).height=32;r++});
 /* 2 Daily */
 ws=mk("Daily",[13,9,13,13,14,13,11,13,13],"DAILY PERFORMANCE",BL);hdr(ws,4,["Date","Shifts","Target (billets)","Actual (billets)","Achievement","Delay (min)","Misrolls","HFO (L)","HFO per billet"]);
 var dy=Object.keys(k.daily).sort(),sc={};D.L.forEach(function(q){sc[q.date]=(sc[q.date]||0)+1});r=5;
 dy.forEach(function(x,j){var q=k.daily[x],m=X.md[x]||{m:0,h:0};row(ws,r,[dt(x),sc[x]||0,q.t,q.a,{formula:"IF(C"+r+">0,D"+r+"/C"+r+",0)"},q.dl,m.m,m.h,{formula:"IF(D"+r+">0,H"+r+"/D"+r+",0)"}],[DF,"0",N0,N0,PC,N0,N0,N0,"0.00"],j%2);r++});
 if(dy.length){var e=r-1;row(ws,r,["TOTAL",{formula:"SUM(B5:B"+e+")"},{formula:"SUM(C5:C"+e+")"},{formula:"SUM(D5:D"+e+")"},{formula:"IF(C"+r+">0,D"+r+"/C"+r+",0)"},{formula:"SUM(F5:F"+e+")"},{formula:"SUM(G5:G"+e+")"},{formula:"SUM(H5:H"+e+")"},{formula:"IF(D"+r+">0,H"+r+"/D"+r+",0)"}],[0,"0",N0,N0,PC,N0,N0,N0,"0.00"],0,1);
  ws.addConditionalFormatting({ref:"E5:E"+e,rules:[{type:"colorScale",cfvo:[{type:"num",value:.8},{type:"num",value:.95},{type:"num",value:1}],color:[{argb:"FFF8B4B4"},{argb:"FFFDE68A"},{argb:"FFB7E4C7"}]}]});
  ws.addConditionalFormatting({ref:"F5:F"+e,rules:[{type:"dataBar",gradient:false,cfvo:[{type:"min"},{type:"max"}],color:{argb:"FFF59E0B"}}]})}
 ws.views=[{state:"frozen",ySplit:4,showGridLines:false}];ws.pageSetup.printTitlesRow="4:4";
 /* 3 Shifts */
 ws=mk("Shift Detail",[13,10,22,13,13,14,12,11,11,12],"SHIFT-BY-SHIFT DETAIL",BL);hdr(ws,4,["Date","Shift","Shift incharge","Target","Actual","Achievement","Delay (min)","Misrolls","Hotouts","HFO (L)"]);r=5;
 L.forEach(function(q,j){var t=0,a=0,dl=0,m=0,ho=0,h=0;(q.rows||[]).forEach(function(w){t+=num(w[1]);a+=num(w[2]);m+=num(w[3]);ho+=num(w[4]);h+=num(w[15]);for(var z=5;z<=11;z++)dl+=num(w[z])});
  row(ws,r,[dt(q.date),q.shift,q.incharge||"",t,a,{formula:"IF(D"+r+">0,E"+r+"/D"+r+",0)"},dl,m,ho,h],[DF,0,0,N0,N0,PC,N0,N0,N0,N0],j%2);ws.getCell(r,3).alignment={horizontal:"left"};r++});
 if(L.length){ws.addConditionalFormatting({ref:"F5:F"+(r-1),rules:[{type:"colorScale",cfvo:[{type:"num",value:.8},{type:"num",value:.95},{type:"num",value:1}],color:[{argb:"FFF8B4B4"},{argb:"FFFDE68A"},{argb:"FFB7E4C7"}]}]});ws.autoFilter="A4:J"+(r-1)}
 ws.views=[{state:"frozen",ySplit:4,showGridLines:false}];ws.pageSetup.printTitlesRow="4:4";
 /* 4 Delay analysis */
 ws=mk("Delay Analysis",[14,12,12,12,12,12,12,12,13],"DELAY ANALYSIS",AM);sec(ws,4,"DELAY MINUTES BY AGENCY",4);hdr(ws,5,["Agency","Minutes","Share","Rank"]);
 AG.forEach(function(a,j){row(ws,6+j,[a,k.ag[j],{formula:"IF(SUM($B$6:$B$12)>0,B"+(6+j)+"/SUM($B$6:$B$12),0)"},{formula:"RANK(B"+(6+j)+",$B$6:$B$12)"}],[0,N0,PC,"0"],j%2)});
 row(ws,13,["TOTAL",{formula:"SUM(B6:B12)"},{formula:"SUM(C6:C12)"},null],[0,N0,PC,0],0,1);
 ws.addConditionalFormatting({ref:"B6:B12",rules:[{type:"dataBar",gradient:false,cfvo:[{type:"min"},{type:"max"}],color:{argb:"FFE8590C"}}]});
 sec(ws,15,"HEAT-MAP: DELAY MINUTES BY HOUR OF SHIFT AND AGENCY",9);hdr(ws,16,["Hour"].concat(AG,["Total"]));
 X.hm.forEach(function(q,j){var rr=17+j;row(ws,rr,["Hour "+(j+1)].concat(q,[{formula:"SUM(B"+rr+":H"+rr+")"}]),[0,N0,N0,N0,N0,N0,N0,N0,N0],0)});
 row(ws,29,["TOTAL"].concat(AG.map(function(a,j){var L2=String.fromCharCode(66+j);return{formula:"SUM("+L2+"17:"+L2+"28)"}}),[{formula:"SUM(I17:I28)"}]),[0,N0,N0,N0,N0,N0,N0,N0,N0],0,1);
 ws.addConditionalFormatting({ref:"B17:H28",rules:[{type:"colorScale",cfvo:[{type:"min"},{type:"max"}],color:[{argb:"FFFFFFFF"},{argb:"FFE8590C"}]}]});
 /* 5 People and days */
 ws=mk("Teams & Weekdays",[26,11,13,13,14,13,13,12],"SHIFT INCHARGES, WEEKDAYS AND ATTENDANCE",NV);r=4;
 sec(ws,r++,"BY SHIFT INCHARGE",8);hdr(ws,r++,["Shift incharge","Shifts","Target","Actual","Achievement","Delay (min)","Delay per shift","Misrolls"]);
 Object.keys(k.inch).sort(function(a,b){return k.inch[b].a-k.inch[a].a}).forEach(function(n,j){var q=k.inch[n];row(ws,r,[n,q.s,q.t,q.a,{formula:"IF(C"+r+">0,D"+r+"/C"+r+",0)"},q.dl,{formula:"IF(B"+r+">0,F"+r+"/B"+r+",0)"},q.m],[0,"0",N0,N0,PC,N0,N1,N0],j%2);r++});r++;
 sec(ws,r++,"BY WEEKDAY",8);hdr(ws,r++,["Weekday","Shifts","Target","Actual","Achievement","Delay (min)","Delay per shift"]);
 X.w.forEach(function(q,j){row(ws,r,[DN[j],q.s,q.t,q.a,{formula:"IF(C"+r+">0,D"+r+"/C"+r+",0)"},q.dl,{formula:"IF(B"+r+">0,F"+r+"/B"+r+",0)"}],[0,"0",N0,N0,PC,N0,N1],j%2);r++});r++;
 sec(ws,r++,"DAY VS NIGHT",8);hdr(ws,r++,["Shift","Shifts","Target","Actual","Achievement","Delay (min)","HFO (L)"]);
 ["Day","Night"].forEach(function(n,j){var q=k.sh[n];row(ws,r,[n,q.s,q.t,q.a,{formula:"IF(C"+r+">0,D"+r+"/C"+r+",0)"},q.dl,q.h],[0,"0",N0,N0,PC,N0,N0],j%2);r++});r++;
 sec(ws,r++,"ATTENDANCE",8);hdr(ws,r++,["Status","Entries"]);["Present","Late","Absent","Leave","Off"].forEach(function(n,j){row(ws,r,[n,k.att[n]],[0,"0"],j%2);r++});
 Object.keys(k.abs).sort(function(a,b){return k.abs[b]-k.abs[a]}).forEach(function(n,j){if(!j){r++;hdr(ws,r++,["Most absences","Count"])}row(ws,r,[n,k.abs[n]],[0,"0"],j%2);r++});
 /* 6 Incidents */
 ws=mk("Incidents",[11,12,20,11,18,16,9,12,42,16,13,13],"INCIDENTS AND CORRECTIVE ACTIONS",AM);hdr(ws,4,["Ref.","Date","Type","Severity","Area","Cause","Injury","Downtime (min)","Corrective / preventive action","Owner","Target date","Status"]);r=5;
 var SV={Minor:"FFD9F2E0",Moderate:"FFFDE68A",Major:"FFFBC9A0",Critical:"FFF8B4B4"};
 k.I.slice().sort(function(a,b){return(b.v[27]||b.c.date)<(a.v[27]||a.c.date)?-1:1}).forEach(function(o,j){var v=o.v,od=v[20]&&v[20]<today&&v[21]!="Closed";
  row(ws,r,[v[8]||"",dt(v[27]||o.c.date),v[1]||"",v[9]||"",v[10]||"",v[17]||"",v[5]||"",num(v[13]),v[18]||"",v[19]||"",dt(v[20]),v[21]||"Open"],[0,DF,0,0,0,0,0,N0,0,0,DF,0],j%2);
  if(SV[v[9]])ws.getCell(r,4).fill=fl(SV[v[9]]);ws.getCell(r,9).alignment={wrapText:true,vertical:"middle"};if(od)ws.getCell(r,11).font={name:"Arial",size:10,bold:true,color:{argb:"FFB91C1C"}};if(v[21]=="Closed")ws.getCell(r,12).fill=fl("FFD9F2E0");r++});
 if(r==5){ws.mergeCells(5,1,5,12);ws.getCell(5,1).value="No incidents recorded in this period";ws.getCell(5,1).font={name:"Arial",italic:true}}else ws.autoFilter="A4:L"+(r-1);
 ws.views=[{state:"frozen",ySplit:4,showGridLines:false}];ws.pageSetup.printTitlesRow="4:4";
 wb.xlsx.writeBuffer().then(function(b){var a=d.createElement("a");a.href=URL.createObjectURL(new Blob([b],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));a.download="Operations_Dashboard_"+r0.lb.replace(/[^A-Za-z0-9]+/g,"_")+"_"+today+".xlsx";d.body.appendChild(a);a.click();setTimeout(function(){URL.revokeObjectURL(a.href);a.remove()},500)})}
function netChk(){var u=ls.getItem("mpsl.srv")||(/^https?:$/.test(location.protocol)?location.origin:""),e=$("dNet");if(!e)return;if(!u){e.textContent="Standalone - no server";return}
 fetch(u+"/api/status",{cache:"no-store"}).then(function(r){return r.json()}).then(function(s){e.textContent="\u25CF Server online - "+s.online+" device"+(s.online==1?"":"s")+" live";e.className="dchip ok"}).catch(function(){e.textContent="\u25CB Server offline";e.className="dchip off"})}
$("dXls").onclick=dashXls;setInterval(netChk,10000);netChk();
function shTbl(k){var a=k.sh.Day,b=k.sh.Night;if(!a.s&&!b.s)return none();var row=function(n,x){return'<tr><td>'+n+'</td><td>'+x.s+'</td><td>'+f1(x.a)+'</td><td>'+P(pct(x.a,x.t))+'</td><td>'+f1(x.dl)+'</td><td>'+(x.s?f1(x.dl/x.s):"-")+'</td><td>'+f1(x.h)+'</td></tr>'};
 return'<table class="dtb"><thead><tr><th>Shift</th><th>Shifts</th><th>Billets</th><th>Achiev.</th><th>Delay</th><th>Delay/shift</th><th>HFO (L)</th></tr></thead><tbody>'+row("Day",a)+row("Night",b)+'</tbody></table>'}
function inchTbl(k){var n=Object.keys(k.inch);if(!n.length)return none();n.sort(function(a,b){return k.inch[b].a-k.inch[a].a});
 return'<table class="dtb"><thead><tr><th>Shift incharge</th><th>Shifts</th><th>Billets</th><th>Achiev.</th><th>Delay (min)</th><th>Delay / shift</th><th>Misrolls</th></tr></thead><tbody>'+n.map(function(x){var q=k.inch[x];return'<tr><td>'+esc(x)+'</td><td>'+q.s+'</td><td>'+f1(q.a)+'</td><td>'+P(pct(q.a,q.t))+'</td><td>'+f1(q.dl)+'</td><td>'+f1(q.dl/q.s)+'</td><td>'+f1(q.m)+'</td></tr>'}).join("")+'</tbody></table>'}
function evTbl(k){if(!k.ev.length)return none();var e=k.ev.slice().sort(function(a,b){return b.dl-a.dl}).slice(0,6);
 return'<table class="dtb"><thead><tr><th>Date</th><th>Shift</th><th>Hour</th><th>Delay (min)</th><th>Agency</th><th style="text-align:left">Reason / corrective action</th></tr></thead><tbody>'+e.map(function(x){var j=0,mx=-1;for(var q=5;q<=11;q++)if(num(x.w[q])>mx){mx=num(x.w[q]);j=q-5}return'<tr><td>'+fd(x.d)+'</td><td>'+esc(x.sh)+'</td><td>'+x.h+'</td><td class="bad">'+f1(x.dl)+'</td><td>'+AG[j]+'</td><td class="l">'+esc((x.why||"").slice(0,110))+'</td></tr>'}).join("")+'</tbody></table>'}
function actTbl(k,today){var a=k.I.filter(function(o){return(o.v[18]||"").trim()&&o.v[21]!="Closed"}).sort(function(x,y){return(x.v[20]||"9")<(y.v[20]||"9")?-1:1}).slice(0,10);if(!a.length)return'<div class="dnone">No open corrective actions</div>';
 return'<table class="dtb"><thead><tr><th>Ref.</th><th>Date</th><th style="text-align:left">Corrective / preventive action</th><th>Owner</th><th>Target</th><th>Status</th></tr></thead><tbody>'+a.map(function(o){var v=o.v,od=v[20]&&v[20]<today;return'<tr><td>'+esc(v[8])+'</td><td>'+fd(v[27]||o.c.date)+'</td><td class="l">'+esc(v[18].slice(0,90))+'</td><td>'+esc(v[19])+'</td><td'+(od?' class="bad"':'')+'>'+fd(v[20])+(od?" (overdue)":"")+'</td><td>'+esc(v[21]||"Open")+'</td></tr>'}).join("")+'</tbody></table>'}
function insights(k,p,top,today){var o=[],add=function(c,t){o.push('<li class="'+c+'">'+t+'</li>')};
 if(!k.s&&!k.att.n&&!k.items&&!k.inc)return'<li>No saved records in this period. Save a shift log or an activities sheet to see figures here.</li>';
 if(k.s){var t='Production achievement is <b>'+P(k.ach)+'</b> ('+f1(k.act)+' of '+f1(k.tgt)+' billets over '+k.s+' shift'+(k.s>1?"s":"")+')';if(p&&p.ach!=null)t+=', '+(k.ach>=p.ach?"up ":"down ")+f1(Math.abs(k.ach-p.ach))+' pts on the previous period';add(k.ach!=null&&k.ach<90?"w":"g",t+".");
  var sh=Object.keys(k.daily),ar=[];Object.keys(k.daily).forEach(function(x){if(k.daily[x].t)ar.push([x,k.daily[x].a/k.daily[x].t*100])});if(ar.length>1){ar.sort(function(a,b){return a[1]-b[1]});add("","Best day <b>"+fd(ar[ar.length-1][0])+"</b> ("+f1(ar[ar.length-1][1])+"%), weakest day <b>"+fd(ar[0][0])+"</b> ("+f1(ar[0][1])+"%).")}
  if(top&&top.v)add("w","<b>"+top.n+"</b> caused the most delay: "+f1(top.v)+" min ("+Math.round(top.v/k.delay*100)+"% of "+f1(k.delay)+" min).");
  if(k.misR!=null&&k.misR>2)add("x","Misroll rate is "+P(k.misR)+" of billets rolled - above the 2% watch level.")}
 if(k.crit+k.urg)add("w","<b>"+(k.crit+k.urg)+"</b> material request"+(k.crit+k.urg>1?"s are":" is")+" marked critical or urgent ("+k.crit+" critical); "+k.wait+" item"+(k.wait==1?"":"s")+" not yet issued.");
 if(k.attR!=null&&k.attR<90)add("w","Attendance rate is "+P(k.attR)+" with "+k.att.Absent+" absence"+(k.att.Absent==1?"":"s")+" recorded.");
 if(k.inc)add(k.inj||k.maj?"x":"w","<b>"+k.inc+"</b> incident"+(k.inc>1?"s":"")+" recorded ("+k.inj+" with injury, "+k.maj+" major or critical); "+k.open+" not closed.");else if(k.s)add("g","No incidents recorded in this period.");
 if(k.over)add("x","<b>"+k.over+"</b> corrective action"+(k.over>1?"s are":" is")+" past its target date.");
 return o.join("")}
/* live week snapshot in the right-hand panel */
var rp=$("rp");if(rp){var bx=d.createElement("div");bx.innerHTML='<h4>Last 7 days</h4><div class="mini"><div class="tile"><b id="w1">-</b><span>Achievement</span></div><div class="tile"><b id="w2">0</b><span>Delay (min)</span></div><div class="tile"><b id="w3">0</b><span>Incidents</span></div><div class="tile"><b id="w4">-</b><span>HFO / billet</span></div></div><button id="rpDash" style="width:100%;margin-top:8px">Open dashboard</button>';rp.appendChild(bx);$("rpDash").onclick=function(){$("tDash").click()}}
function week(){if(!rp)return;var t=isoD(new Date()),k=agg(pick({a:addD(t,-6),b:t}),t);$("w1").textContent=P(k.ach);$("w2").textContent=f1(k.delay);$("w3").textContent=k.inc;$("w4").textContent=k.hfoB==null?"-":f1(k.hfoB)}
var sig="";setInterval(function(){var s=(ls.getItem("mpsl.records.v1")||"").length+"|"+(ls.getItem("mpsl.activities.v1")||"").length;if(s!=sig){sig=s;week();if(vd.classList.contains("on"))render()}},1500);week();
function hash(){var h=location.hash;if(h=="#dash")$("tDash").click();else if(h=="#activities")$("tAct").click()}window.addEventListener("hashchange",hash);hash();
/* ---------- install guide ---------- */
var def=null,box=d.createElement("div");box.id="instBox";d.body.appendChild(box);
window.addEventListener("beforeinstallprompt",function(e){e.preventDefault();def=e});
function guide(){var sw=navigator.serviceWorker&&navigator.serviceWorker.controller,st=matchMedia("(display-mode: standalone)").matches||navigator.standalone,ios=/iphone|ipad|ipod/i.test(navigator.userAgent),md=!!d.querySelector("link[rel=manifest]"),c=function(ok,t){return'<li class="'+(ok?"ok":"no")+'">'+(ok?"\u2714 ":"\u2716 ")+t+'</li>'};
 box.innerHTML='<div class="in"><h2>Install Mill Shift Log</h2><ul class="ck">'+c(/^https?:$/.test(location.protocol),"Opened from a web address (not a file on disk)")+c(window.isSecureContext,"Secure context (https:// or localhost)")+c(md,"App manifest and icon found")+c(!!sw,"Offline service worker active (appears after a second visit)")+c(st,"Running as an installed app")+'</ul>'+
 '<h4>PC (Windows / Mac / Linux)</h4><ul><li>Double-click <code>Install_Shortcuts.bat</code> once, then open <b>Mill Shift Log</b> from the desktop icon. (Or run <code>Start_Server.bat</code> and open <code>http://localhost:8080</code> in Chrome or Edge.)</li><li>Click the install icon at the right of the address bar, or menu &gt; Install Mill Shift Log.</li></ul>'+
 '<h4>Android phone</h4><ul><li>Join the PC\'s Wi-Fi and open the Wi-Fi address shown in the server window.</li><li>Chrome menu &gt; <b>Add to Home screen</b> (or Install app).</li><li>For the full install prompt on plain http, open <code>chrome://flags</code>, search "Insecure origins treated as secure", add the server address, restart Chrome.</li></ul>'+
 '<h4>iPhone / iPad</h4><ul><li>Open the address in <b>Safari</b>, tap Share &gt; <b>Add to Home Screen</b>.</li></ul>'+
 '<div class="row"><button class="alt" id="instCopy">Copy this address</button><button id="instClose">Close</button></div></div>';box.classList.add("on");
 $("instClose").onclick=function(){box.classList.remove("on")};$("instCopy").onclick=function(){try{navigator.clipboard.writeText(location.href.split("#")[0])}catch(e){}this.textContent="Copied"};box.onclick=function(e){if(e.target===box)box.classList.remove("on")}}
var bi=$("bInstall");if(bi){bi.onclick=function(){if(def){def.prompt();def.userChoice.finally(function(){def=null})}else guide()};var gb=d.createElement("button");gb.textContent="Install guide";gb.onclick=guide;bi.parentNode.appendChild(gb)}
})();
</script>
<!-- ===== END PATCH 4 ===== -->

</body>
</html>
