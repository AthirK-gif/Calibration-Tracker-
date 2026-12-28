# Calibration-Tracker-
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Calibration Due Tracker</title>
<meta name="claude:search" content="A free calibration due list for lab and workshop apparatus. Add instruments with last calibration date and interval, see due dates, overdue and due-soon status, search, sort, and back up or restore data as CSV. Works like a simple equipment calibration register or maintenance tracker.">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<style>
:root{box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px);
--bg:#f6f7f9;--surface:#fff;--text:#1b1f24;--muted:#626b76;--line:#dde1e6;--accent:#1e6fd9;--ok:#1a7f4b;--okbg:#e3f4ea;--warn:#9a5b00;--warnbg:#fff1d6;--bad:#b42318;--badbg:#fde5e3}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){color-scheme:dark;--bg:#14171b;--surface:#1d2127;--text:#e8ebef;--muted:#98a2ae;--line:#2d333b;--accent:#5aa2ff;--ok:#5fd394;--okbg:#17301f;--warn:#f0b04a;--warnbg:#3a2c10;--bad:#ff8a80;--badbg:#3d1a17}}
:root[data-theme="dark"]{color-scheme:dark;--bg:#14171b;--surface:#1d2127;--text:#e8ebef;--muted:#98a2ae;--line:#2d333b;--accent:#5aa2ff;--ok:#5fd394;--okbg:#17301f;--warn:#f0b04a;--warnbg:#3a2c10;--bad:#ff8a80;--badbg:#3d1a17}
html{scroll-padding-top:env(safe-area-inset-top,0px)}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--text);font:15px/1.45 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif}
main{max-width:900px;margin:0 auto;padding:16px}
h1{font-size:1.4rem;margin:4px 0 2px}
.sub{color:var(--muted);margin:0 0 14px}
.stats{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin-bottom:12px}
.stat{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:10px;text-align:center}
.stat b{display:block;font-size:1.5rem}
.stat.bad b{color:var(--bad)}.stat.warn b{color:var(--warn)}.stat.ok b{color:var(--ok)}
.bar{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px}
input,select,textarea,button{font:inherit;color:var(--text);background:var(--surface);border:1px solid var(--line);border-radius:8px;padding:8px 10px}
input,select{min-width:0}
.bar input{flex:1 1 160px}
button{cursor:pointer}
button.p{background:var(--accent);border-color:var(--accent);color:#fff}
button.d{color:var(--bad)}
.card{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:12px;margin-bottom:8px;display:grid;grid-template-columns:1fr auto;gap:6px 10px;align-items:center}
.card h3{margin:0;font-size:1rem}
.meta{color:var(--muted);font-size:.85rem}
.badge{font-size:.8rem;font-weight:600;padding:3px 9px;border-radius:99px;white-space:nowrap}
.badge.ok{background:var(--okbg);color:var(--ok)}.badge.warn{background:var(--warnbg);color:var(--warn)}.badge.bad{background:var(--badbg);color:var(--bad)}
.acts{grid-column:1/-1;display:flex;gap:6px;flex-wrap:wrap}
.acts button{padding:5px 10px;font-size:.85rem}
#form{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:12px;margin-bottom:12px;display:none}
#form.open{display:block}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px;margin-bottom:8px}
label{font-size:.8rem;color:var(--muted);display:block}
label input,label select{width:100%;color:var(--text)}
details{margin-top:16px}
textarea{width:100%;min-height:110px;font-family:ui-monospace,Menlo,monospace;font-size:.8rem}
.empty{text-align:center;color:var(--muted);padding:28px 0}
.note{font-size:.8rem;color:var(--muted)}
#xmsg{background:var(--surface);border:1px solid var(--line);border-radius:8px;padding:10px;margin-bottom:12px;display:none}
</style>
</head>
<body>
<main>
<h1>Calibration Due Tracker</h1>
<p class="sub">Keep a list of apparatus and see what’s overdue or coming up. Data stays in this browser.</p>

<div class="stats">
  <div class="stat bad"><b id="nBad">0</b>Overdue</div>
  <div class="stat warn"><b id="nWarn">0</b>Due soon</div>
  <div class="stat ok"><b id="nOk">0</b>In date</div>
</div>

<div class="bar">
  <input id="q" type="search" placeholder="Search name, ID, location…">
  <select id="flt"><option value="all">All</option><option value="bad">Overdue</option><option value="warn">Due soon</option><option value="ok">In date</option></select>
  <select id="soon" title="Due-soon window"><option value="14">Soon = 14 days</option><option value="30" selected>Soon = 30 days</option><option value="60">Soon = 60 days</option></select>
  <button class="p" id="addBtn">+ Add apparatus</button>
  <button id="xlBtn">Load Excel file</button><input id="xlFile" type="file" accept=".xlsx,.xls" hidden>
</div>
<div id="xmsg"></div>

<div id="form">
  <div class="grid">
    <label>Name<input id="fName" placeholder="e.g. Analytical balance"></label>
    <label>Asset / ID<input id="fTag" placeholder="e.g. BAL-004"></label>
    <label>Location<input id="fLoc" placeholder="e.g. Lab 2"></label>
    <label>Last calibrated<input id="fLast" type="date"></label>
    <label>Interval (months)<input id="fInt" type="number" min="1" value="12"></label>
  </div>
  <label>Notes<input id="fNote" placeholder="Optional: certificate no., vendor…"></label>
  <p class="note" id="fErr" style="color:var(--bad)"></p>
  <button class="p" id="saveBtn">Save</button> <button id="cancelBtn">Cancel</button>
</div>

<div id="list"></div>

<details>
  <summary>Backup / restore (CSV)</summary>
  <p class="note">Copy this text to save a backup. To restore or import, paste CSV below and press Import (replaces the current list).</p>
  <textarea id="csv" spellcheck="false"></textarea>
  <p><button id="impBtn">Import</button> <span class="note" id="impMsg"></span></p>
</details>
</main>

<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script>
(function(){
var SEED=[{"id": "x001", "name": "Balance – Balance MT1-501", "tag": "", "loc": "PROD", "last": "2026-10-27", "months": 12, "note": "S/N B-PH/22/09/78 · 60KG · ±0.011kg · Cert MCL/26/43-255089 · Microrep"}, {"id": "x002", "name": "Balance – Balance MT1-501", "tag": "", "loc": "PROD", "last": "2026-10-27", "months": 12, "note": "S/N B-PH/22/09/79 · 60KG · ±0.011kg · Cert MCL/26/43-255090 · Microrep"}, {"id": "x003", "name": "Balance – JADEVER SNUG III 600", "tag": "", "loc": "QA LAB", "last": "2026-10-27", "months": 12, "note": "S/N 220710109Q1916 · 600G · ±0.011G · Cert MCL/26/43-255094 · Microrep"}, {"id": "x004", "name": "Balance – JADEVER JWIN-15K", "tag": "", "loc": "STORE", "last": "2026-06-19", "months": 12, "note": "S/N 231013109S3244 · 15kg · ±0.01kg · Cert MCL/26/25-247550 · Microrep"}, {"id": "x005", "name": "Balance", "tag": "", "loc": "PROD", "last": "2026-06-19", "months": 12, "note": "S/N 150838 · 60kg · ±0.01kg · Cert MCL/26/25-247557 · Microrep"}, {"id": "x006", "name": "Colorimeter – LS173", "tag": "", "loc": "QA LAB", "last": "2026-11-14", "months": 12, "note": "S/N 173033985 · Linshang"}, {"id": "x007", "name": "Digimatic Caliper – STARRETT 799A-6/150", "tag": "DC-101", "loc": "QA LAB", "last": "2026-03-17", "months": 12, "note": "S/N 07/230427 · 0-150mm · ±0.01mm · Cert MCL/26/11-242610 · Microrep"}, {"id": "x008", "name": "Digimatic Caliper – MITUTOYO 500-196-30", "tag": "DC-102", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N A20082280 · 0-150mm · ±0.01mm · Cert MCL/26/44-255473 · Microrep"}, {"id": "x009", "name": "Digimatic Caliper – MITUTOYO 500-197-30", "tag": "DC-201", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N A19036215 · 0-200mm · ±0.01mm · Cert MCL/26/44-255474 · Microrep"}, {"id": "x010", "name": "Digimatic Caliper – STARRETT 799A-12/300", "tag": "DC-301", "loc": "QA LAB", "last": "2026-03-17", "months": 12, "note": "S/N 12/410065 · 0-300mm · ±0.05mm · Cert MCL/26/11-242611 · Microrep"}, {"id": "x011", "name": "Digimatic Caliper – PRECISE 110-103", "tag": "DC-302", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N 1705059 · 0-300mm · ±0.05mm · Cert MCL/26/44-255475 · Microrep"}, {"id": "x012", "name": "Digimatic Indicator – MITUTOYO ID-C125MXB", "tag": "", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N 18152070 · 0 - 25.4mm · ±0.002mm · Cert MCL/26/44-255471 · Microrep"}, {"id": "x013", "name": "Digimatic Indicator – MITUTOYO ID-S1012X", "tag": "", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N 17242824 · 0-12mm · ±0.01mm · Cert MCL/26/44-255472 · Microrep"}, {"id": "x014", "name": "Digital Caliper – MITUTOYO 500-197-30", "tag": "", "loc": "QA LAB", "last": "2026-12-02", "months": 12, "note": "S/N B25176346 · 0 - 200mm · ± 0.01mm · Cert MCL/26/48-257378 · Microrep"}, {"id": "x015", "name": "Digital Caliper – MITUTOYO 500-197-30", "tag": "", "loc": "QA LAB", "last": "2026-12-02", "months": 12, "note": "S/N B25176311 · 0 - 200mm · ± 0.01mm · Cert MCL/26/48-257376 · Microrep"}, {"id": "x016", "name": "Digital Caliper – MITUTOYO 500-197-30", "tag": "", "loc": "QA LAB", "last": "2026-12-02", "months": 12, "note": "S/N B25176316 · 0 - 200mm · ± 0.01mm · Cert MCL/26/48-257377 · Microrep"}, {"id": "x017", "name": "Digital Caliper – DASQUA", "tag": "QA LAB", "loc": "OFFICE", "last": "2026-03-17", "months": 12, "note": "S/N HD27445 · 0-150mm · ±0.01mm · Cert MCL/26/11-242609 · Microrep"}, {"id": "x018", "name": "Digital Force Gauge – IMADA DS2-200N", "tag": "DGF-101", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N 212750 · 0-20kgf · ±0.2%kgf · Cert MCL/26/44-255480 · Microrep"}, {"id": "x019", "name": "Digital Force Gauge – IMADA DS2-200N", "tag": "DFG-102", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N 235373 · 0-20kgfcm · ±0.2% · Cert MCL/26/44-255481 · Microrep"}, {"id": "x020", "name": "Digital Force Gauge – IMADA DST-200N", "tag": "", "loc": "QA LAB", "last": "2026-12-02", "months": 12, "note": "S/N 540157 · 200N · ± 0.1N · Cert MCL/26/48-257373 · Microrep"}, {"id": "x021", "name": "Digital Indicator – MITUTOYO ID-S1012 / 543-681", "tag": "", "loc": "QA LAB", "last": "2026-01-14", "months": 12, "note": "S/N 10119588 · 0 - 12.7mm · ± 0.01mm · Cert MCL/26/02-239216 · Microrep"}, {"id": "x022", "name": "Digital Inside Caliper – MITUTOYO 573-646-20", "tag": "", "loc": "QA LAB", "last": "2026-06-28", "months": 12, "note": "S/N 0010703 · 0 - 150 MM · ± 0.01mm · Cert MCL/26/22-246599 · Microrep"}, {"id": "x023", "name": "Digital Lux Meter – IMADA DS2-200N", "tag": "LM-01", "loc": "QA LAB", "last": "2026-07-02", "months": 12, "note": "S/N 170804254 · 0 - 2,500 lux(fc) · ±1.1% · Cert CTM 1482-26 · CT Services"}, {"id": "x024", "name": "Digital Stopwatch – SEIKO W073-4000", "tag": "DSW-101", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N 740558 · 60min · ±0.5sec · Cert MCL/26/44-255479 · Microrep"}, {"id": "x025", "name": "Digital Thermohygrometer – TFA 30.5002", "tag": "", "loc": "STORE", "last": "2026-11-03", "months": 12, "note": "S/N 20221669 · -10-60℃, 10 to 90% RH · ±1℃, ±5% · Cert MCL2644-255469 · Microrep"}, {"id": "x026", "name": "Digital Thermohygrometer – TFA 30.5002", "tag": "", "loc": "STORE", "last": "2026-11-03", "months": 12, "note": "S/N 20221670 · -10-60℃, 10 to 90% RH · ±1℃, ±5% · Cert MCL/26/44-255468 · Microrep"}, {"id": "x027", "name": "Digital Thermohygrometer – ZEAL", "tag": "DTH-001", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N GT-103 · 15-40℃, 35 to 85% RH · ±0.62℃,±3.9% · Cert MCL/26/44-255467 · Microrep"}, {"id": "x028", "name": "Digital Thermometer With Sensor – LUTRON PTM-816", "tag": "", "loc": "QA LAB", "last": "2026-06-23", "months": 12, "note": "S/N I.581928 · (0)- 230℃ · ±0.70℃ · Cert MCL/26/25-247839 · Microrep"}, {"id": "x029", "name": "Digital Thermometer With Sensor – BlueGizmo BG363", "tag": "", "loc": "QA LAB", "last": "2026-06-23", "months": 12, "note": "S/N 1023 · (-10)-200℃ · ±0.70℃ · Cert MCL/26/25-247838 · Microrep"}, {"id": "x030", "name": "Digital Thickness Gauge – MITUTOYO 547-401", "tag": "DTG-101", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N 10068017 · 0-12mm · ±0.003mm · Cert MCL/26/44-255470 · Microrep"}, {"id": "x031", "name": "Digital Torque Gauge – IMADA HTG2-200NC", "tag": "DGF-103", "loc": "QA LAB", "last": "2026-11-04", "months": 12, "note": "S/N 153598 · 0-20kgfcm · ±0.03% · Cert MCL/26/44-255482 · Microrep"}, {"id": "x032", "name": "Electronic Weighing Machine – JADEVER SNUG III 600", "tag": "ES-102", "loc": "QA LAB", "last": "2026-06-19", "months": 12, "note": "S/N 17091107Q0240 · 600g · ±0.1g · Cert MCL/26/25-247551 · Microrep"}, {"id": "x033", "name": "Electronic Weighing Machine – JADEVER JWI 1-3000W", "tag": "", "loc": "PROD", "last": "2026-10-27", "months": 12, "note": "S/N 170711084121 · 120kg · ±0.02kg · Cert MCL/26/38-252795 · Microrep"}, {"id": "x034", "name": "Electronic Weighing Machine – BALANCE BCS-X-3", "tag": "ES-201", "loc": "PAPER", "last": "2026-10-27", "months": 12, "note": "S/N C03100016 · 3kg · ±0.2g · Cert MCL2643-255093 · Microrep"}, {"id": "x035", "name": "Electronic Weighing Machine – BALANCE BCS-X-3", "tag": "ES-202", "loc": "PROD", "last": "2026-10-27", "months": 12, "note": "S/N C03100011 · 3kg · ±0.2g · Cert MCL/26/43-255096 · Microrep"}, {"id": "x036", "name": "Electronic Weighing Machine – BALANCE BC4-A-3", "tag": "ES-203", "loc": "PROD", "last": "2026-10-27", "months": 12, "note": "S/N C0310012 · 3kg · ±0.2g · Cert MCL/26/43-255097 · Microrep"}, {"id": "x037", "name": "Electronic Weighing Machine – AND FX-3000i", "tag": "ES-204", "loc": "QA LAB", "last": "2026-10-27", "months": 12, "note": "S/N 15635030 · 3200g · ±0.02g · Cert MCL/26/43-255098 · Microrep"}, {"id": "x038", "name": "Electronic Weighing Machine – TANITA KD-200", "tag": "ES-301", "loc": "QA LAB", "last": "2026-06-19", "months": 12, "note": "S/N 130303208 · 5000g · ±6g · Cert MCL/26/25-247553 · Microrep"}, {"id": "x039", "name": "Electronic Weighing Machine – BALANCE BCS-X-6", "tag": "ES-402", "loc": "PROD", "last": "2026-10-27", "months": 12, "note": "S/N C06100025 · 6kg · ±0.23g · Cert MCL/26/43-255099 · Microrep"}, {"id": "x040", "name": "Electronic Weighing Machine – BALANCE CA SERIES", "tag": "ES-403", "loc": "PAPER", "last": "2026-10-27", "months": 12, "note": "S/N CA600-7-2-3-0008 · 6kg · ±0.23g · Cert MCL/26/43-255100 · Microrep"}, {"id": "x041", "name": "Electronic Weighing Machine – BALANCE CA SERIES", "tag": "ES-404", "loc": "PROD", "last": "2026-10-27", "months": 12, "note": "S/N CA600-7-2-3-0020 · 6kg · ±0.23g · Cert MCL/26/43-255101 · Microrep"}, {"id": "x042", "name": "Electronic Weighing Machine – BALANCE CA SERIES", "tag": "ES-405", "loc": "QA LAB", "last": "2026-10-27", "months": 12, "note": "S/N CA600-7-2-3-0003 · 6kg · ±0.23g · Cert MCL/26/43-255102 · Microrep"}, {"id": "x043", "name": "Electronic Weighing Machine – BALANCE CA SERIES", "tag": "ES-406", "loc": "PROD", "last": "2026-10-27", "months": 12, "note": "S/N CA600-7-2-3-0017 · 6kg · ±0.23g · Cert MCL/26/43-255103 · Microrep"}, {"id": "x044", "name": "Electronic Weighing Machine – BALANCE CA SERIES", "tag": "ES-407", "loc": "PAPER", "last": "2026-01-08", "months": 12, "note": "S/N CA600-7-2-3-0006 · 6kg · ±0.23g · Cert MCL/26/02-238788 · Microrep"}, {"id": "x045", "name": "Electronic Weighing Machine – JADEVER JCN-6K", "tag": "250523-3", "loc": "PAPER", "last": "2026-06-19", "months": 12, "note": "S/N 210813202S4488 · 6000g · ±0.3g · Cert MCL/26/25-247554 · Microrep"}, {"id": "x046", "name": "Electronic Weighing Machine – JADEVER JCN-6K", "tag": "250523-3", "loc": "PAPER", "last": "2026-06-19", "months": 12, "note": "S/N 210813202S4500 · 6kg · ±0.3g · Cert MCL/26/25-247555 · Microrep"}, {"id": "x047", "name": "Electronic Weighing Machine – BALANCE BWS-T01", "tag": "250523-3", "loc": "STORE", "last": "2026-06-19", "months": 12, "note": "S/N W2011/07/049 · 30kg · ±0.01kg · Cert MCL/26/25-247556 · Microrep"}, {"id": "x048", "name": "Electronic Weighing Machine – BALANCE BWS-501", "tag": "ES-803", "loc": "PROD", "last": "2026-10-27", "months": 12, "note": "S/N 110841 · 60kg · ±0.011kg · Cert MCL/26/43-255091 · Microrep"}, {"id": "x049", "name": "Electronic Weighing Machine – BALANCE BWS-501", "tag": "ES-804", "loc": "PROD", "last": "2026-10-27", "months": 12, "note": "S/N 10080342 · 60kg · ±0.011kg · Cert MCL/26/43-255092 · Microrep"}, {"id": "x050", "name": "Electronic Weighing Machine – EXCELL UBCH", "tag": "ES-805", "loc": "PROD", "last": "2026-10-27", "months": 12, "note": "S/N MLW 10447 · 60kg · ±0.011kg · Cert MCL/26/43-255093 · Microrep"}, {"id": "x051", "name": "Electronic Weighing Machine – VIBRA AJ-3200E", "tag": "QA LAB", "loc": "OFFICE", "last": "2026-03-11", "months": 12, "note": "S/N 221008823 · 3200g · ±0.01g · Cert MCL/26/11-242620 · Microrep"}, {"id": "x052", "name": "Electronic Weighing Machine – SHB-J-0620", "tag": "", "loc": "QA LAB", "last": "2026-06-22", "months": 12, "note": "S/N 202311 10040 · 620g · ±0.01g · Cert OC501862-26 S · Obsnap"}, {"id": "x053", "name": "Electronic Weighing Machine – SHB-J-0620", "tag": "", "loc": "QA LAB", "last": "2026-06-22", "months": 12, "note": "S/N 20250417867 · 620g · ±0.01g · Cert OC501861-26 S · Obsnap"}, {"id": "x054", "name": "Electronic Weighing Machine – SMART WEIGH SHB-J", "tag": "", "loc": "QA LAB", "last": "2026-06-22", "months": 12, "note": "S/N 20250417867 · 620g · ±0.01 · Cert OC501861-26 S · Obsnap"}, {"id": "x055", "name": "Electronic Weighing Machine – SMART WEIGH SHB-J", "tag": "", "loc": "QA LAB", "last": "2026-06-22", "months": 12, "note": "S/N 20231110040 · 620g · ±0.01 · Cert OC501862-26 S · Obsnap"}, {"id": "x056", "name": "Gauss Meter – F.W. BELL 5170", "tag": "GM-01", "loc": "QA LAB", "last": "2026-07-02", "months": 12, "note": "S/N 0616130 · 2T · ±5% · Cert CTM 1484-26 · CT Services"}, {"id": "x057", "name": "Height Gauge – Insize", "tag": "", "loc": "QA LAB", "last": "2026-09-23", "months": 12, "note": "S/N 2301883 · 0 - 300mm · ±0.013mm · Cert MCL/26/38-253002 · Microrep"}, {"id": "x058", "name": "Liquid In Glass Thermometer", "tag": "250523-6", "loc": "QA LAB", "last": "2026-02-01", "months": 12, "note": "S/N 143103 · (10)-110℃ · ±0.8℃ · Cert PC262227L1 · Premier Calibration"}, {"id": "x059", "name": "Liquid In Glass Thermometer – G H ZEAL", "tag": "250523-6", "loc": "QA LAB", "last": "2026-02-01", "months": 12, "note": "S/N 6262-23 · 0-100℃ · ±0.77℃ · Cert PC262227L2 · Premier Calibration"}, {"id": "x060", "name": "Moisture Analyzer – ALGM 210", "tag": "", "loc": "QA LAB", "last": "2026-03-18", "months": 12, "note": "S/N 550 · 210g · ±0.001g · Cert HST/0424/2026 · Horizon Land"}, {"id": "x061", "name": "SETTING JIG, 80 mm", "tag": "", "loc": "QA LAB", "last": "2026-01-14", "months": 12, "note": "S/N 239214 · 80mm · ± 0.05 · Cert MCL/26/02-239214 · Microrep"}, {"id": "x062", "name": "SETTING JIG, 80mm", "tag": "", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N 215984 · 80.00mm · ±0.05mm · Cert MCL/26/44-255461 · Microrep"}, {"id": "x063", "name": "SETTING JIG, 86.4mm", "tag": "", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N 215985 · 86.40mm · ±0.05mm · Cert MCL/26/44-255462 · Microrep"}, {"id": "x064", "name": "SETTING JIG, 89mm", "tag": "", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N 215986 · 89.00mm · ±0.05mm · Cert MCL/26/44-255463 · Microrep"}, {"id": "x065", "name": "SETTING JIG, 90 mm", "tag": "", "loc": "QA LAB", "last": "2026-01-14", "months": 12, "note": "S/N 239215 · 90mm · ± 0.05 · Cert MCL/26/02-239215 · Microrep"}, {"id": "x066", "name": "Sharp Edge Tester – SAFQ ASTM F963", "tag": "SET-01", "loc": "QA LAB", "last": "2026-11-03", "months": 12, "note": "S/N 13879-23 · 2.0 in.lbf · ±0.17in.lbf · Cert MCL/26/44-255476A · Microrep"}, {"id": "x067", "name": "Sound Level Meter – SEDOZ-G", "tag": "250523-6", "loc": "PROD", "last": "2026-06-23", "months": 12, "note": "S/N 00459703 · 30 - 130dB · ± 0.3dB · Cert MCL/26/25-247844A · Microrep"}, {"id": "x068", "name": "Standard Weight – METTLER TOLEDO", "tag": "SW-101", "loc": "QA LAB", "last": "2026-03-16", "months": 12, "note": "S/N SW-001 · 1g · ±0.00003 · Cert MCL/26/11-242617 · Microrep"}, {"id": "x069", "name": "Standard Weight – METTLER TOLEDO", "tag": "SW-102", "loc": "QA LAB", "last": "2026-03-16", "months": 12, "note": "S/N SW-002 · 1g · ±0.00003 · Cert MCL/26/11-242618 · Microrep"}, {"id": "x070", "name": "Standard Weight – METTLER TOLEDO", "tag": "SW-201", "loc": "QA LAB", "last": "2026-03-16", "months": 12, "note": "S/N SW-003 · 1kg · ±0.000002 · Cert MCL/26/11-242619 · Microrep"}, {"id": "x071", "name": "Standard Weight – METTLER TOLEDO", "tag": "SW-301", "loc": "QA LAB", "last": "2026-03-16", "months": 12, "note": "S/N SW-004 · 2kg · ±0.000003 · Cert MCL/26/11-242620 · Microrep"}, {"id": "x072", "name": "Steel Measuring Tape – KDS", "tag": "SMT-101", "loc": "QA LAB", "last": "2026-03-16", "months": 12, "note": "S/N 185733 · 7.5m · ±1mm · Cert MCL/26/11-242607 · Microrep"}, {"id": "x073", "name": "Steel Metal Ruler – AIG JAPAN", "tag": "MR-101", "loc": "QA LAB", "last": "2026-03-16", "months": 12, "note": "S/N 37054 · 1000mm · ±0.5mm · Cert MCL/26/11-242608 · Microrep"}, {"id": "x074", "name": "Universal Tensile Machine – ETM 503A", "tag": "UTM-001", "loc": "QA LAB", "last": "2026-09-30", "months": 12, "note": "S/N 1809049 · 10N - 5kN · ≤±0.34% · Cert PSYP-26086873 · TRESCAL"}];
var KEY="calibration-items-v1",items=[],editing=null,pendingDel=null;
var $=function(id){return document.getElementById(id)};
function load(){try{var r=localStorage.getItem(KEY);items=r?JSON.parse(r):SEED.slice()}catch(e){items=SEED.slice()}if(!Array.isArray(items))items=[]}
function save(){try{localStorage.setItem(KEY,JSON.stringify(items))}catch(e){}}
function pd(s){var p=s.split("-");return new Date(+p[0],+p[1]-1,+p[2])}
function fmt(d){return d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0")}
function addM(s,m){var d=pd(s),day=d.getDate();d.setMonth(d.getMonth()+m);if(d.getDate()!==day)d.setDate(0);return d}
function today(){var d=new Date();return new Date(d.getFullYear(),d.getMonth(),d.getDate())}
function info(it){var due=addM(it.last,+it.months),days=Math.round((due-today())/864e5),w=+$("soon").value,st=days<0?"bad":days<=w?"warn":"ok";return{due:due,days:days,st:st}}
function esc(s){return String(s==null?"":s).replace(/[&<>"]/g,function(c){return{"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]})}
function label(i){if(i.days<0)return Math.abs(i.days)+" day"+(i.days===-1?"":"s")+" overdue";if(i.days===0)return"Due today";return"Due in "+i.days+" day"+(i.days===1?"":"s")}

function render(){
  var q=$("q").value.toLowerCase(),f=$("flt").value,c={bad:0,warn:0,ok:0};
  var rows=items.map(function(it){return{it:it,i:info(it)}});
  rows.forEach(function(r){c[r.i.st]++});
  $("nBad").textContent=c.bad;$("nWarn").textContent=c.warn;$("nOk").textContent=c.ok;
  rows=rows.filter(function(r){
    if(f!=="all"&&r.i.st!==f)return false;
    return !q||[r.it.name,r.it.tag,r.it.loc,r.it.note].join(" ").toLowerCase().indexOf(q)>-1;
  }).sort(function(a,b){return a.i.due-b.i.due});
  var h="";
  if(!rows.length)h='<div class="empty">'+(items.length?"Nothing matches.":"No apparatus yet. Press “+ Add apparatus” to start.")+'</div>';
  rows.forEach(function(r){
    var it=r.it,i=r.i;
    h+='<div class="card"><div><h3>'+esc(it.name)+(it.tag?' · '+esc(it.tag):'')+'</h3>'+
    '<div class="meta">'+(it.loc?esc(it.loc)+' · ':'')+'Last '+esc(it.last)+' · every '+esc(it.months)+' mo · due <b>'+fmt(i.due)+'</b></div>'+
    (it.note?'<div class="meta">'+esc(it.note)+'</div>':'')+'</div>'+
    '<span class="badge '+i.st+'">'+label(i)+'</span><div class="acts">'+
    '<button data-a="cal" data-id="'+it.id+'">Calibrated today</button>'+
    '<button data-a="edit" data-id="'+it.id+'">Edit</button>'+
    (pendingDel===it.id?'<button class="d" data-a="del2" data-id="'+it.id+'">Confirm delete</button><button data-a="no">Keep</button>':'<button class="d" data-a="del" data-id="'+it.id+'">Delete</button>')+
    '</div></div>';
  });
  $("list").innerHTML=h;
  $("csv").value=toCSV();
}

function toCSV(){
  var q=function(v){v=String(v==null?"":v);return /[",\n]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v};
  return ["name,tag,location,last_calibrated,interval_months,notes"].concat(items.map(function(i){return[i.name,i.tag,i.loc,i.last,i.months,i.note].map(q).join(",")})).join("\n");
}
function parseCSV(t){
  var rows=[],r=[],c="",inq=false;
  for(var k=0;k<t.length;k++){var ch=t[k];
    if(inq){if(ch==='"'){if(t[k+1]==='"'){c+='"';k++}else inq=false}else c+=ch}
    else if(ch==='"')inq=true;
    else if(ch===","){r.push(c);c=""}
    else if(ch==="\n"||ch==="\r"){if(ch==="\r"&&t[k+1]==="\n")k++;r.push(c);c="";rows.push(r);r=[]}
    else c+=ch;
  }
  if(c||r.length){r.push(c);rows.push(r)}
  return rows.filter(function(x){return x.join("").trim()});
}

function openForm(it){
  editing=it?it.id:null;
  $("fName").value=it?it.name:"";$("fTag").value=it?it.tag:"";$("fLoc").value=it?it.loc:"";
  $("fLast").value=it?it.last:fmt(today());$("fInt").value=it?it.months:12;$("fNote").value=it?it.note:"";
  $("fErr").textContent="";$("form").classList.add("open");$("fName").focus();
}
function closeForm(){$("form").classList.remove("open");editing=null}

$("addBtn").onclick=function(){openForm(null)};
$("cancelBtn").onclick=closeForm;
$("saveBtn").onclick=function(){
  var n=$("fName").value.trim(),l=$("fLast").value,m=parseInt($("fInt").value,10);
  if(!n||!l||!(m>0)){$("fErr").textContent="Name, last calibration date and a positive interval are required.";return}
  var o={name:n,tag:$("fTag").value.trim(),loc:$("fLoc").value.trim(),last:l,months:m,note:$("fNote").value.trim()};
  if(editing){items=items.map(function(x){return x.id===editing?Object.assign({id:x.id},o):x})}
  else{o.id="i"+Date.now().toString(36)+Math.random().toString(36).slice(2,5);items.push(o)}
  save();closeForm();render();
};
$("list").onclick=function(e){
  var b=e.target.closest("button");if(!b)return;
  var id=b.dataset.id,a=b.dataset.a;
  if(a==="cal"){items.forEach(function(x){if(x.id===id)x.last=fmt(today())});save()}
  else if(a==="edit"){openForm(items.filter(function(x){return x.id===id})[0]);window.scrollTo(0,0);return}
  else if(a==="del"){pendingDel=id}
  else if(a==="no"){pendingDel=null}
  else if(a==="del2"){items=items.filter(function(x){return x.id!==id});pendingDel=null;save()}
  render();
};
$("q").oninput=render;$("flt").onchange=render;$("soon").onchange=render;
$("impBtn").onclick=function(){
  var rows=parseCSV($("csv").value),out=[];
  if(rows.length&&/^name$/i.test(rows[0][0].trim()))rows.shift();
  rows.forEach(function(r,k){
    if(r[0]&&/^\d{4}-\d{2}-\d{2}$/.test((r[3]||"").trim())&&parseInt(r[4],10)>0)
      out.push({id:"i"+Date.now().toString(36)+k,name:r[0].trim(),tag:(r[1]||"").trim(),loc:(r[2]||"").trim(),last:r[3].trim(),months:parseInt(r[4],10),note:(r[5]||"").trim()});
  });
  if(!out.length){$("impMsg").textContent="No valid rows. Dates must be YYYY-MM-DD.";return}
  items=out;save();render();$("impMsg").textContent="Imported "+out.length+" item"+(out.length===1?"":"s")+".";
};

//XL-START
function parseD(v){v=String(v==null?"":v).trim();var m;
 if(m=v.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))return m[1]+"-"+("0"+m[2]).slice(-2)+"-"+("0"+m[3]).slice(-2);
 if(m=v.match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{2,4})$/)){var y=m[3].length===2?"20"+m[3]:m[3];return y+"-"+("0"+m[2]).slice(-2)+"-"+("0"+m[1]).slice(-2)}
 return null}
function tc(s){return s&&s===s.toUpperCase()?s.toLowerCase().replace(/(^|[\s(\/-])([a-z])/g,function(a,b,c){return b+c.toUpperCase()}):s}
function cl(v){v=v==null?"":String(v).replace(/\s+/g," ").trim();return v==="-"?"":v}
function readSheet(wb){
 var names=wb.SheetNames.slice().sort(function(a,b){return (/calibrated/i.test(b)?1:0)-(/calibrated/i.test(a)?1:0)});
 for(var s=0;s<names.length;s++){
  var rows=XLSX.utils.sheet_to_json(wb.Sheets[names[s]],{header:1,raw:false,dateNF:"yyyy-mm-dd",defval:""});
  for(var h=0;h<Math.min(rows.length,15);h++){
   var hd=rows[h].map(function(x){return String(x).trim().toUpperCase()});
   if(hd.indexOf("EQUIPMENT NAME")>-1&&hd.indexOf("CAL. DATE")>-1){
    var g=function(r,n){var i=hd.indexOf(n);return i<0?"":cl(r[i])};
    var out=[],skipped=0,stamp=Date.now().toString(36);
    rows.slice(h+1).forEach(function(r,k){
     var name=g(r,"EQUIPMENT NAME");if(!name)return;
     var last=parseD(g(r,"CAL. DATE")),nx=parseD(g(r,"NEXT CAL. DATE"));
     if(!last){skipped++;return}
     var mo=12;if(nx){mo=Math.round((new Date(nx)-new Date(last))/864e5/30.44);if(!(mo>0))mo=12}
     var model=g(r,"MODEL"),p=[],st=g(r,"STATUS");
     if(g(r,"SERIAL NUMBER"))p.push("S/N "+g(r,"SERIAL NUMBER"));
     if(g(r,"CAPACITY"))p.push(g(r,"CAPACITY"));
     if(g(r,"ACCEPTANCE CRITERIA"))p.push(g(r,"ACCEPTANCE CRITERIA"));
     if(g(r,"CERT NUMBER"))p.push("Cert "+g(r,"CERT NUMBER"));
     if(g(r,"CALIBRATED BY"))p.push(g(r,"CALIBRATED BY"));
     if(st&&st.toUpperCase()!=="ACCEPTED")p.push(st);
     out.push({id:"x"+stamp+k,name:tc(name)+(model?" – "+model:""),tag:g(r,"REF NUMBER"),loc:g(r,"LOCATION"),last:last,months:mo,note:p.join(" · ")});
    });
    return {items:out,skipped:skipped,sheet:names[s]};
   }
  }
 }
 return null}
//XL-END
var pendingX=null;
function say(t){var m=$("xmsg");m.style.display=t?"block":"none";m.innerHTML=t}
$("xlBtn").onclick=function(){$("xlFile").click()};
$("xlFile").onchange=function(){
 var f=this.files[0],inp=this;if(!f)return;
 if(typeof XLSX==="undefined"){say("The Excel reader didn’t load. Check your internet connection and reload the page.");return}
 var rd=new FileReader();
 rd.onload=function(){try{
  var res=readSheet(XLSX.read(rd.result,{type:"array"}));
  if(!res||!res.items.length){say("Couldn’t find the equipment table. It needs headings such as EQUIPMENT NAME and CAL. DATE.");return}
  pendingX=res.items;
  say("Found <b>"+res.items.length+"</b> items in sheet “"+esc(res.sheet)+"”"+(res.skipped?" ("+res.skipped+" rows skipped: no valid calibration date)":"")+". Replace the current list? <button class='p' id='xyes'>Replace list</button> <button id='xno'>Cancel</button>");
 }catch(e){say("Couldn’t read that file.")}};
 rd.readAsArrayBuffer(f);inp.value="";
};
$("xmsg").onclick=function(e){var id=e.target.id;
 if(id==="xyes"&&pendingX){items=pendingX;pendingX=null;save();render();say("List replaced with "+items.length+" items.")}
 else if(id==="xno"){pendingX=null;say("")}};
load();render();
})();
</script>
</body>
</html>
