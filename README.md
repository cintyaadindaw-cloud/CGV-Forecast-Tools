<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>CGV Forecast Lab — January 2027</title>
<link href="https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@700&family=Figtree:wght@400;600;700&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
  :root {
    --bg: #f3f5f9; --card: #ffffff; --soft: #eef1f7; --ink: #17204a;
    --mut: #5b6482; --line: #d5dae8; --on: #17204a; --onink: #ffffff;
    --mark: #f5c518; --red: #c4122f; --down: #c0392b; color-scheme: light;
  }
  @media (prefers-color-scheme: dark) {
    :root:not([data-theme="light"]) {
      --bg: #0f1430; --card: #181f42; --soft: #212a57; --ink: #eef0fa;
      --mut: #a5adcb; --line: #303a66; --on: #f5c518; --onink: #17204a;
      --down: #ff8578; color-scheme: dark;
    }
  }
  :root[data-theme="dark"] {
    --bg: #0f1430; --card: #181f42; --soft: #212a57; --ink: #eef0fa;
    --mut: #a5adcb; --line: #303a66; --on: #f5c518; --onink: #17204a;
    --down: #ff8578; color-scheme: dark;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0; background: var(--bg); color: var(--ink);
    font: 14px/1.45 "Figtree", system-ui, sans-serif;
    padding-top: env(safe-area-inset-top, 0); padding-bottom: env(safe-area-inset-bottom, 0);
  }
  main {
    max-width: 1220px; margin: auto; padding: 16px 16px 40px;
    display: grid; gap: 16px; grid-template-columns: repeat(auto-fit, minmax(min(100%, 420px), 1fr));
    align-items: start;
  }
  header {
    grid-column: 1 / -1; background: linear-gradient(105deg, #10173a 60%, #5c1230);
    color: #fff; border-radius: 14px; padding: 20px 24px 28px;
    display: flex; flex-wrap: wrap; gap: 8px; align-items: center;
    position: relative; overflow: hidden;
  }
  header::after {
    content: ""; position: absolute; left: 0; right: 0; bottom: 0; height: 9px;
    background: repeating-linear-gradient(90deg, #f5c518 0 14px, transparent 14px 24px);
  }
  .brand-wrap { margin-right: auto; }
  h1 { font: 700 34px/1.05 "Barlow Condensed", "Arial Narrow", sans-serif; margin: 0; letter-spacing: 0.01em; }
  h1 span { color: var(--mark); }
  .sub { font-size: 12px; color: #c7cde0; margin-top: 2px; }
  header select, header button, .filelabel {
    background: #fff; color: #17204a; border: 1px solid #d5dae8;
    border-radius: 7px; padding: 7px 10px; font: inherit; cursor: pointer;
  }
  header #add { background: var(--mark); border-color: var(--mark); font-weight: 700; }
  .filelabel input[type="file"] { display: none; }
  h2 { font: 700 20px/1.15 "Barlow Condensed", "Arial Narrow", sans-serif; margin: 0 0 10px; letter-spacing: 0.01em; }
  h2.sp { margin-top: 16px; }
  section, .res { background: var(--card); border: 1px solid var(--line); border-radius: 12px; padding: 16px; min-width: 0; }
  .wide { grid-column: 1 / -1; }
  input, select, textarea, button { font: inherit; color: inherit; background: var(--card); border: 1px solid var(--line); border-radius: 7px; padding: 6px 9px; min-width: 0; }
  textarea { width: 100%; resize: vertical; }
  button { cursor: pointer; }
  button[aria-pressed="true"], .tab[aria-selected="true"] { background: var(--on); color: var(--onink); border-color: var(--on); font-weight: 700; }
  button.armed { background: var(--down); color: #fff; border-color: var(--down); }
  :focus-visible { outline: 3px solid var(--mark); outline-offset: 1px; }
  #tot { grid-column: 1 / -1; display: grid; grid-template-columns: repeat(auto-fit, minmax(195px, 1fr)); gap: 12px; }
  .kpi { background: var(--card); border: 1px solid var(--line); border-top: 5px solid var(--mark); border-radius: 12px; padding: 12px 16px; }
  .kpi span { display: block; color: var(--mut); font-size: 12px; }
  .kpi b { display: block; font: 700 38px/1.1 "Barlow Condensed", "Arial Narrow", sans-serif; color: var(--ink); font-variant-numeric: tabular-nums; margin-top: 2px; }
  .kpi small { display: block; color: var(--mut); font-size: 12px; margin-top: 2px; }
  .vchart { display: flex; align-items: flex-end; gap: 12px; height: 170px; padding: 12px 6px 6px; border-bottom: 1px solid var(--line); }
  .vwrap { flex: 1; display: flex; flex-direction: column; justify-content: flex-end; align-items: center; height: 100%; gap: 4px; }
  .vbar { width: min(46px, 72%); background: var(--on); border-radius: 6px 6px 0 0; min-height: 3px; }
  .vbar.fc { background: var(--mark); }
  .vval { font-size: 12px; font-weight: 700; font-variant-numeric: tabular-nums; }
  .vlbl { font-size: 12px; color: var(--mut); }
  .mrow { display: flex; justify-content: space-between; padding: 7px 0; border-bottom: 1px solid var(--line); font-variant-numeric: tabular-nums; }
  .mrow:last-child { border: 0; }
  .hb { display: grid; grid-template-columns: minmax(90px, 38%) 1fr 56px; gap: 8px; align-items: center; margin: 7px 0; font-variant-numeric: tabular-nums; }
  .hb i { display: block; height: 13px; border-radius: 0 7px 7px 0; background: var(--on); min-width: 2px; }
  .hb:first-of-type i { background: var(--red); }
  .hb span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .hb b { text-align: right; }
  .toolbar { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; justify-content: space-between; margin-bottom: 10px; }
  .tabs { display: flex; flex-wrap: wrap; gap: 6px; }
  .row { display: flex; gap: 6px; flex-wrap: wrap; margin-bottom: 6px; align-items: center; }
  .row > input[type="text"] { flex: 1 1 130px; }
  .num { width: 102px; } .lbl { width: 88px; color: var(--mut); }
  .tbl-wrap { overflow: auto; max-height: 62vh; border: 1px solid var(--line); border-radius: 8px; }
  table { border-collapse: collapse; width: 100%; min-width: 820px; }
  th { position: sticky; top: 0; z-index: 1; background: var(--soft); text-align: left; color: var(--mut); font-size: 12px; padding: 7px 6px; border-bottom: 1px solid var(--line); }
  td { border-bottom: 1px solid var(--line); padding: 3px; }
  tr:nth-child(even) td { background: color-mix(in srgb, var(--line) 22%, transparent); }
  tr.active td { background: color-mix(in srgb, var(--mark) 18%, transparent); }
  td input { width: 100%; border-color: transparent; background: transparent; padding: 5px; }
  td input:hover, td input:focus { border-color: var(--line); background: var(--card); }
  .actions { white-space: nowrap; text-align: right; padding-right: 6px; }
  .num-td { text-align: right; font-variant-numeric: tabular-nums; padding: 6px 8px; }
  .big { font: 700 54px/1.05 "Barlow Condensed", "Arial Narrow", sans-serif; font-variant-numeric: tabular-nums; border-bottom: 6px solid var(--mark); display: inline-block; margin-bottom: 6px; }
  .step { display: grid; grid-template-columns: 1fr auto; margin: 10px 0; font-variant-numeric: tabular-nums; }
  .bar { grid-column: 1 / -1; height: 8px; border-radius: 4px; background: linear-gradient(90deg, var(--on), var(--mark)); margin-top: 3px; }
  .mut, small { color: var(--mut); }
  .badge { font-size: 11px; padding: 2px 7px; border-radius: 99px; background: var(--soft); color: var(--mut); font-weight: 600; }
  .note { background: var(--soft); border-radius: 8px; padding: 10px 12px; margin-top: 10px; font-size: 13px; }
  .status { font-size: 12px; color: var(--mut); margin-left: auto; }
  details { margin-top: 14px; } summary { cursor: pointer; font-weight: 600; color: var(--mut); }
  .empty { text-align: center; padding: 22px; color: var(--mut); }
  @media print {
    header select, header button, .filelabel, .toolbar, .in, details, .actions, th:last-child { display: none !important; }
    main { display: block; } .tbl-wrap { max-height: none; overflow: visible; border: none; }
    section, .res { break-inside: avoid; margin-bottom: 14px; }
  }
</style>
</head>
<body>
<main>
  <header>
    <div class="brand-wrap">
      <h1>CGV <span>FORECAST LAB</span></h1>
      <div class="sub">January 2027 · Live Shared Feed + Pre-Release Calculator + Optional REV9 Workbook</div>
    </div>
    <button id="syncBtn">Sync now</button>
    <label class="filelabel">Upload REV9 Excel <input id="xlsx" type="file" accept=".xlsx,.xls"></label>
    <select id="pick" aria-label="Select film"></select>
    <button id="add">+ Add film</button>
    <button id="export">Export CSV</button>
    <button id="exportDaily" hidden>Export Daily CSV</button>
    <button id="theme" aria-label="Toggle theme">Theme</button>
    <button id="reset">Reset</button>
  </header>

  <div id="tot"></div>

  <section>
    <h2>Monthly trend · Jan actual vs 2027F</h2>
    <div id="mchart" class="vchart"></div>
    <small class="mut">Actual 2024–2026 (REV9 reference) vs live 2027 forecast.</small>
    <h2 class="sp">Forecast composition</h2>
    <div id="comp"></div>
  </section>

  <section>
    <h2>Top 10 films (active tab)</h2>
    <div id="top"></div>
    <h2 class="sp">By genre</h2>
    <div id="gen"></div>
    <h2 class="sp">By release week</h2>
    <div id="wk"></div>
  </section>

  <section class="wide">
    <div class="toolbar">
      <div class="tabs" role="tablist" aria-label="Category tabs">
        <button class="tab" role="tab" data-tab="new" aria-selected="true">New Releases</button>
        <button class="tab" role="tab" data-tab="carry" aria-selected="false">Carryover (Dec)</button>
        <button class="tab" role="tab" data-tab="other" aria-selected="false">Others</button>
        <button class="tab" role="tab" data-tab="all" aria-selected="false">All Films</button>
      </div>
      <div class="row" style="margin:0">
        <input id="q" type="search" placeholder="Search film or distributor..." aria-label="Search film or distributor">
        <select id="fg" aria-label="Filter by genre"></select>
      </div>
    </div>
    <div class="tbl-wrap"><table id="tbl"></table></div>
    <div class="row" style="margin:8px 0 0"><span id="status" class="status">Pre-loaded: 36 films (ready to edit).</span></div>
  </section>

  <div class="res" id="out" aria-live="polite"></div>
  <section class="in" id="form"></section>

  <section class="wide" id="wbSection" hidden>
    <h2>Daily admissions comparison · 2024–2027 (from uploaded workbook)</h2>
    <div class="tbl-wrap"><table id="dailyTbl"></table></div>
    <h2 class="sp">Historical weekday average (Jan 2024–2026)</h2>
    <div id="weekday"></div>
  </section>
</main>

<script>
// GANTI URL DI BAWAH DENGAN LINK GOOGLE SHEETS "PUBLISH TO WEB" (.csv)
const LIVE_CSV_URL = '';
const POLL_MS = 30000;

const $ = id => document.getElementById(id);
const KEY = 'cgv-forecast-lab-jan27-v1';
const THEME_KEY = 'cgv-forecast-theme';

const HIST_REF = { y24: 991553, y25: 1080565, y26: 1190952 };
const LV = { High: 1.15, Medium: 1, Low: 0.9, Lowest: 0.85 };
const ML = ['Lowest','Lowest','Lowest','Medium','Medium','High','High','Low','Low','Low','Low','High'];
const MN = 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ');
const MK = [
  ['tix','Tix ID WL',0.4,3000,10000],
  ['tt','TikTok',0.25,5e5,2e6],
  ['yt','YouTube',0.2,3e5,1e6],
  ['ig','Instagram',0.15,15e4,5e5]
];

const blank = () => ({
  name:'New film', dist:'', genre:'', jan:0, date:'2027-01-14',
  c:[['','',''],['','',''],['','','']],
  comp:0, rival:'', tix:'', tt:0, yt:0, ig:0, rev:0, ovr:'', why:'', note:''
});

const DATA = [
  ["2026-12-16","Avengers: Doomsday","Omega","Action",100000,1250000],
  ["2026-12-16","Dune: Part Three","Omega","Sci-Fi",10000,62000],
  ["2026-12-24","Filosofi Teras","MD Entertainment","Drama",5000,30000],
  ["2026-12-24","Datang Akan Pergi","Starvision","Horror",45000,115000],
  ["2026-12-25","King","Multi Platinum Screen","Action",50000,120000],
  ["2026-12-30","Jumanji: Open World","Omega","Action",400000,450000],
  ["2027-01-06","Above The Below","Prima","Sci-Fi",2000,2000],
  ["2027-01-06","Werwulf","Omega","Horror",7000,7000],
  ["2027-01-07","Gak Masuk Akal","Leo Pictures","Comedy",140000,140000],
  ["2027-01-07","Ningsih","MVP Film - Tripar","Horror",20000,20000],
  ["2027-01-07","Ibra Menembus Langit","Menara Animasi","Animation",3000,3000],
  ["2027-01-08","Angry Birds 3","Omega","Animation",30000,30000],
  ["2027-01-13","The Beekeeper 2","Prima","Action",40000,40000],
  ["2027-01-13","Expelled from Paradise","CBI Pictures","Animation",3000,3000],
  ["2027-01-14","Masa Indah Lainnya","Falcon","Drama",60000,60000],
  ["2027-01-14","Zona Merah","Screenplay","Horror",150000,150000],
  ["2027-01-14","23 Detik","Dewa Film Production","Action",2000,2000],
  ["2027-01-14","Banyak Anak Banyak Rejeki","Black White Picture","Drama",2000,2000],
  ["2027-01-20","Children of Blood and Bone","Omega","Action",3000,3000],
  ["2027-01-20","Artificial","Falcon/Klik Film","Drama",8000,10000],
  ["2027-01-20","You Can See Everything","Omega","Drama",5000,5000],
  ["2027-01-20","Hajat Ali","CBI Pictures","Drama",3000,3000],
  ["2027-01-21","Fatima","MD Entertainment","Horror",20000,30000],
  ["2027-01-21","Harga Teman","Rekata Studio","Drama",15000,20000],
  ["2027-01-21","Berbagi Suami 2.0","Kalyana Shira","Drama",5000,8000],
  ["2027-01-21","Merah Sebelum Fajar","Atarui Alba","Drama",3000,3000],
  ["2027-01-22","River","Omega","Thriller",3000,4000],
  ["2027-01-27","Ode to My Father 2","CBI Pictures","Drama",12000,30000],
  ["2027-01-27","The Rescue","Omega","Action",2000,3000],
  ["2027-01-27","Wi-Fi Love in the Palace","Shen Entertainment","Drama",2000,3000],
  ["2027-01-28","Jerat","Starvision","Horror",15000,30000],
  ["2027-01-28","Sebelum Tiga Puluh","Haha Digital Pictures","Drama",25000,50000],
  ["2027-01-28","Rencana Besar Untuk Mati Tenang","Matta Cinema","Thriller",1000,2000],
  ["2027-01-28","Bara & Hutan Rahasia","Cipta Visual","Family",2000,4000],
  ["","Edu Movie","","",20000,20000],
  ["","Others","","",20000,20000]
];

const DET = {
  'Gak Masuk Akal': {
    c:[['Warga Rusun 609',74000,10],['Sekawan Limo 2',264000,5],['Sosok Ketiga 2: Lintrik',85000,11]],
    tix:9000, rev:3, why:'Sekawan Limo 2 and Warga Rusun 609: horror comedy. Lintrik: Leo Pictures title.',
    note:'Mixed reviews; comedy and horror elements are strong.'
  },
  'Zona Merah': {
    c:[['Waktu Maghrib 2',103000,5],['Waktu Maghrib',386000,2],['Sakaratul Maut',56000,8]],
    comp:1, rival:'Gak Masuk Akal', tix:11000, why:'Three Rapi Films titles directed by Sidharta Tata.',
    note:'Model is lifted by Waktu Maghrib (outlier). Adjusted down: 17+ rating, zombie genre untested.'
  }
};

const fresh = () => DATA.map(([date,name,dist,genre,jan,life]) => ({...blank(), date, name, dist, genre, jan, ovr:life, ...DET[name]}));
let films = fresh(), tab = 'new', dailyData = null, armed = null;

try {
  const s = JSON.parse(localStorage.getItem(KEY));
  if (Array.isArray(s) && s.length) films = s;
} catch (e) {}

const save = () => { try { localStorage.setItem(KEY, JSON.stringify(films)); } catch (e) {} };
const st = localStorage.getItem(THEME_KEY);
if (st === 'light' || st === 'dark') document.documentElement.setAttribute('data-theme', st);

const catOf = f => !f.date ? 'other' : f.date >= '2027-01-01' ? 'new' : 'carry';
let cur = Math.max(0, films.findIndex(f => catOf(f) === 'new'));

const k = n => n >= 1e6 ? (n/1e6).toFixed(2)+'M' : Math.round(n/1000).toLocaleString('en-US')+'K';
const fmt = n => Math.round(Number(n)||0).toLocaleString('en-US');
const pct = f => Math.round(f*100)+'%';
const esc = s => String(s??'').replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const level = d => d >= '2027-03-10' && d <= '2027-03-21' ? 'High' : ML[+d.slice(5,7)-1];

function calc(f) {
  const used = (f.c||[]).filter(c => +c[1] > 0);
  const ok = used.length && f.date && used.every(c => c[2]);
  if (!ok) {
    if (+f.ovr > 0) return { final: +f.ovr, manual: true };
    return { err: 'Enter a lifetime forecast, or a release date plus comparable films with their release month.' };
  }
  const s = LV[level(f.date)];
  const raw = used.reduce((a,c) => a + +c[1], 0) / used.length;
  const adj = used.map(c => c[1] / LV[ML[c[2]-1]]).sort((a,b) => a-b), n = adj.length;
  const base = adj.reduce((a,b) => a+b, 0) / n * s;
  const med = (adj[(n-1)>>1] + adj[n>>1]) / 2 * s;
  const comp = [1,0.9,0.8,0.75][f.comp||0];
  const mk = 1 + 0.2 * MK.reduce((a,[id,,w,lo,hi]) => a + w*(id==='tix' ? (f.tix===''?0:+f.tix>hi?1:+f.tix<lo?-1:0) : (f[id]||0)), 0);
  const rv = [1,0.85,0.9,1,1.1,1.15][f.rev||0];
  const model = base * comp * mk * rv;
  const final = +f.ovr > 0 ? +f.ovr : model;
  return { raw, base, s, comp, mk, rv, model, final, med: med*comp*mk*rv };
}
const life = f => calc(f).final || 0;

function activeFilms() {
  const q = $('q').value.trim().toLowerCase();
  const g = $('fg').value;
  return films.map((f,i) => ({f,i}))
    .filter(({f}) => tab === 'all' || catOf(f) === tab)
    .filter(({f}) => (!q || `${f.name} ${f.dist}`.toLowerCase().includes(q)) && (!g || f.genre === g));
}

function bars(id, rows) {
  const m = Math.max(1, ...rows.map(r => r[1]));
  $(id).innerHTML = rows.length
    ? rows.map(([n,v]) => `<div class="hb"><span title="${esc(n)}">${esc(n)}</span><div><i style="width:${(v/m*100).toFixed(1)}%"></i></div><b>${k(v)}</b></div>`).join('')
    : '<small class="mut">No data</small>';
}

function charts() {
  const sumCat = c => films.filter(f => catOf(f) === c).reduce((a,f) => a + (+f.jan||0), 0);
  const carry = sumCat('carry'), newr = sumCat('new'), oth = sumCat('other'), total = carry + newr + oth;
  const vs = [HIST_REF.y24, HIST_REF.y25, HIST_REF.y26, total], ls = ['2024','2025','2026','2027F'], mx = Math.max(...vs, 1);
  $('mchart').innerHTML = vs.map((v,i) => `<div class="vwrap"><div class="vval">${k(v)}</div><div class="vbar ${i===3?'fc':''}" style="height:${(v/mx*122).toFixed(1)}px"></div><div class="vlbl">${ls[i]}</div></div>`).join('');
  $('comp').innerHTML = [['Carry-over (Dec)', carry], ['New releases (Jan)', newr], ['Edu + Others', oth]]
    .map(([n,v]) => `<div class="mrow"><span>${n}</span><b>${fmt(v)} <small class="mut">(${total ? (v/total*100).toFixed(1) : '0.0'}%)</small></b></div>`).join('');

  const vis = films.filter(f => tab === 'all' || catOf(f) === tab);
  const by = fn => { const o = {}; vis.forEach(f => { const x = fn(f); o[x] = (o[x]||0) + (+f.jan||0); }); return Object.entries(o); };
  bars('top', vis.map(f => [f.name, +f.jan||0]).sort((a,b) => b[1]-a[1]).slice(0,10));
  bars('gen', by(f => f.genre || 'Other').sort((a,b) => b[1]-a[1]));
  const W = ['1–6 Jan','7–13 Jan','14–20 Jan','21–27 Jan','28–31 Jan','Dec / Carry','No date'];
  const wk = by(f => {
    if (!f.date) return 'No date';
    if (f.date < '2027-01-01') return 'Dec / Carry';
    const d = +f.date.slice(8);
    return W[d<7?0:d<14?1:d<21?2:d<28?3:4];
  });
  bars('wk', wk.sort((a,b) => W.indexOf(a[0]) - W.indexOf(b[0])));

  const yoy = ((total / HIST_REF.y26) - 1) * 100;
  $('tot').innerHTML = [
    ['Total Jan 2027F', k(total), `${yoy>=0?'+':''}${yoy.toFixed(1)}% vs Jan 2026 actual`],
    ['Carry-over Dec', k(carry), `${total?(carry/total*100).toFixed(1):0}% share`],
    ['New releases Jan', k(newr), `${total?(newr/total*100).toFixed(1):0}% share`],
    ['Daily average', k(total/31), `Across 31 days (${films.length} films)`]
  ].map(([a,v,s]) => `<div class="kpi"><span>${a}</span><b>${v}</b><small>${s}</small></div>`).join('');
}

function genres() {
  const v = $('fg').value;
  $('fg').innerHTML = '<option value="">All genres</option>' +
    [...new Set(films.map(f => f.genre).filter(Boolean))].sort()
      .map(g => `<option${g===v?' selected':''}>${esc(g)}</option>`).join('');
}

const COLS = [
  ['date','Release','date',135], ['name','Film','text',225], ['dist','Distributor','text',160],
  ['genre','Genre','text',95], ['jan','January adm','number',110], ['ovr','Lifetime adm','number',110]
];

function table() {
  genres();
  const rows = activeFilms();
  const head = '<tr>' + COLS.map(c => `<th style="width:${c[3]}px">${c[1]}</th>`).join('') + '<th style="width:104px"></th></tr>';
  const body = rows.length
    ? rows.map(({f,i}) => `<tr class="${i===cur?'active':''}">` +
        COLS.map(([key,label,type]) => `<td><input data-i="${i}" data-f="${key}" type="${type}" aria-label="${label}" value="${esc(f[key])}"${key==='ovr'?` placeholder="${Math.round(life(f))}"`:''}></td>`).join('') +
        `<td class="actions"><button data-open="${i}">Calc</button> <button data-del="${i}" aria-label="Delete film">✕</button></td></tr>`).join('')
    : `<tr><td colspan="${COLS.length+1}" class="empty">No matching films.</td></tr>`;
  $('tbl').innerHTML = head + body;
  charts();
}

function result() {
  const f = films[cur];
  if (!f) { $('out').innerHTML = ''; return; }
  const r = calc(f);
  const badge = {new:'New Release', carry:'Carryover', other:'Other'}[catOf(f)];
  if (r.manual) {
    $('out').innerHTML = `<div class="row" style="justify-content:space-between"><h2>${esc(f.name)}</h2><span class="badge">${badge}</span></div><div class="big">${k(r.final)}</div><p>Low ${k(r.final*0.8)} &ndash; High ${k(r.final*1.2)}</p><p class="mut">Manual / Excel lifetime forecast. Add comparable films with release months to see the model breakdown.</p>`;
    return;
  }
  if (r.err) { $('out').innerHTML = `<h2>${esc(f.name)}</h2><p>${r.err}</p>`; return; }
  const steps = [
    ['Average of comparables', r.raw, ''], ['Season '+level(f.date), r.base, pct(r.s)+' normalised'],
    ['Competition'+(f.rival?': '+esc(f.rival):''), r.base*r.comp, pct(r.comp)],
    ['Marketing', r.base*r.comp*r.mk, pct(r.mk)], ['Review', r.model, pct(r.rv)]
  ];
  const max = Math.max(...steps.map(x => x[1]), r.final, 1);
  const bar = ([t,v,p]) => `<div class="step"><span>${t} <small>${p}</small></span><b>${k(v)}</b><div class="bar" style="width:${(v/max*100).toFixed(1)}%"></div></div>`;
  $('out').innerHTML = `<div class="row" style="justify-content:space-between"><h2>${esc(f.name)}</h2><span class="badge">${badge}</span></div><div class="big">${k(r.final)}</div><p>Low ${k(r.final*0.8)} &ndash; High ${k(r.final*1.2)}${+f.ovr>0?`. <b>Management forecast</b> (model: ${k(r.model)})`:''}</p>` +
    steps.map(bar).join('') +
    `<p class="mut">Median cross-check: ${k(r.med)}</p><div class="note"><b>Comparables:</b> ${esc(f.c.filter(c=>+c[1]>0).map(c=>`${c[0]||'Untitled'} ${k(c[1])} (${MN[c[2]-1]})`).join(', '))}. ${esc(f.why)}${f.note?`<br><b>Note:</b> ${esc(f.note)}`:''}</div>`;
}

const btns = (key, opts, val) => opts.map(([v,t]) => `<button data-k="${key}" data-v="${v}" aria-pressed="${v==val}">${t}</button>`).join('');
const inp = (key, val, type, label, cls='') => `<input data-k="${key}" type="${type}" value="${esc(val)}" aria-label="${label}" placeholder="${label}" class="${cls}">`;
const renderPick = () => { $('pick').innerHTML = films.map((x,i) => `<option value="${i}"${i===cur?' selected':''}>${esc(x.name)}</option>`).join(''); };

function form() {
  renderPick();
  const f = films[cur];
  if (!f) { $('form').innerHTML = ''; return; }
  $('form').innerHTML = `<h2>Film</h2><div class="row">${inp('name',f.name,'text','Title')}${inp('date',f.date,'date','Release date')}</div>
    <h2 class="sp">Comparable films (CGV lifetime)</h2>` +
    f.c.map((c,i) => `<div class="row">${inp('c.'+i+'.0',c[0],'text','Comparable title')}${inp('c.'+i+'.1',c[1],'number','Adm','num')}<select data-k="c.${i}.2" aria-label="Release month"><option value="">Month</option>${MN.map((m,j)=>`<option value="${j+1}"${c[2]==j+1?' selected':''}>${m}</option>`).join('')}</select></div>`).join('') +
    `<h2 class="sp">Competition</h2><div class="row">${btns('comp',[[0,'None'],[1,'1'],[2,'2'],[3,'3+']],f.comp)}${inp('rival',f.rival,'text','Competitor name')}</div>
    <h2 class="sp">Marketing</h2><div class="row"><span class="lbl">Tix ID WL</span>${inp('tix',f.tix,'number','Watchlist','num')}</div>` +
    MK.slice(1).map(([id,n]) => `<div class="row"><span class="lbl">${n}</span>${btns(id,[[-1,'Low'],[0,'Base'],[1,'High']],f[id])}</div>`).join('') +
    `<h2 class="sp">Review score</h2><div class="row">${btns('rev',[[0,'Not yet'],[1,'<6'],[2,'6–6.9'],[3,'7–7.9'],[4,'8–8.9'],[5,'9+']],f.rev)}</div>
    <h2 class="sp">Decision</h2><div class="row">${inp('ovr',f.ovr,'number','Lifetime forecast (clear to use model)')}</div>
    <textarea data-k="why" rows="2" placeholder="Why these comparables">${esc(f.why)}</textarea>
    <textarea data-k="note" rows="2" placeholder="Override reason or notes" style="margin-top:6px">${esc(f.note)}</textarea>`;
}

function resetArmed() { if (armed) { armed.textContent = '✕'; armed.classList.remove('armed'); armed = null; } }
document.addEventListener('click', e => { if (armed && e.target !== armed) resetArmed(); });

$('tbl').addEventListener('input', e => {
  const t = e.target, d = t.dataset; if (d.i === undefined) return;
  const idx = +d.i;
  films[idx][d.f] = t.type === 'number' && t.value !== '' ? +t.value : t.value;
  save(); charts();
  if (idx === cur) { form(); result(); } else renderPick();
});

$('tbl').addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return;
  const d = b.dataset;
  if (d.open !== undefined) { resetArmed(); cur = +d.open; table(); form(); result(); $('out').scrollIntoView({ behavior: 'smooth', block: 'nearest' }); }
  else if (d.del !== undefined) {
    if (armed !== b) { resetArmed(); armed = b; b.textContent = 'Sure?'; b.classList.add('armed'); }
    else if (films.length > 1) { films.splice(+d.del, 1); if (cur >= films.length) cur = films.length - 1; resetArmed(); save(); table(); form(); result(); }
  }
});

document.querySelectorAll('.tab').forEach(btn => {
  btn.onclick = () => { tab = btn.dataset.tab; document.querySelectorAll('.tab').forEach(x => x.setAttribute('aria-selected', x === btn)); table(); };
});
$('q').oninput = table; $('fg').onchange = table;

function setField(key, v) { const p = key.split('.'), f = films[cur]; if (p.length > 1) f.c[p[1]][p[2]] = v; else f[key] = v; save(); result(); table(); }
$('form').addEventListener('input', e => { const t = e.target, key = t.dataset.k; if (!key) return; setField(key, t.type === 'number' && t.value !== '' ? +t.value : t.value); if (key === 'name' && $('pick').options[cur]) $('pick').options[cur].text = t.value; });
$('form').addEventListener('click', e => { const b = e.target.closest('button[data-k]'); if (!b) return; setField(b.dataset.k, +b.dataset.v); b.parentNode.querySelectorAll('button').forEach(x => x.setAttribute('aria-pressed', x === b)); });

$('pick').onchange = e => { cur = +e.target.value; table(); form(); result(); };
$('add').onclick = () => { const nf = blank(); if (tab === 'carry') nf.date = '2026-12-25'; if (tab === 'other') nf.date = ''; films.push(nf); cur = films.length - 1; save(); table(); form(); result(); };
$('reset').onclick = e => {
  const b = e.target;
  if (b.textContent !== 'Confirm?') { b.textContent = 'Confirm?'; setTimeout(() => { if (b.textContent === 'Confirm?') b.textContent = 'Reset'; }, 4000); return; }
  b.textContent = 'Reset'; films = fresh(); cur = Math.max(0, films.findIndex(f => catOf(f) === 'new'));
  save(); table(); form(); result(); $('status').textContent = 'Reset to built-in 36 films.';
};
$('theme').onclick = () => {
  const r = document.documentElement;
  const dark = r.getAttribute('data-theme') === 'dark' || (!r.getAttribute('data-theme') && matchMedia('(prefers-color-scheme: dark)').matches);
  const next = dark ? 'light' : 'dark';
  r.setAttribute('data-theme', next); try { localStorage.setItem(THEME_KEY, next); } catch (e) {}
};

$('export').onclick = () => {
  const cEsc = v => `"${String(v??'').replace(/"/g,'""')}"`;
  const lines = [['Category','Release','Film','Distributor','Genre','Jan Adm','Lifetime Forecast','Model Forecast','Note'].join(',')];
  films.forEach(f => { const r = calc(f); lines.push([catOf(f), f.date, f.name, f.dist, f.genre, f.jan||0, Math.round(life(f)), r.model?Math.round(r.model):'', f.note||''].map(cEsc).join(',')); });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([lines.join('\n')], {type:'text/csv;charset=utf-8;'}));
  a.download = 'CGV_Jan2027_Film_Forecast.csv'; a.click(); URL.revokeObjectURL(a.href);
};

function dateText(v) {
  if (v instanceof Date) return v.toISOString().slice(0,10);
  if (typeof v === 'number' && v > 30000) { const d = XLSX.SSF.parse_date_code(v); return `${d.y}-${String(d.m).padStart(2,'0')}-${String(d.d).padStart(2,'0')}`; }
  return String(v || '');
}

$('xlsx').onchange = async e => {
  const file = e.target.files[0]; if (!file) return;
  try {
    const wb = XLSX.read(await file.arrayBuffer(), { type:'array', cellDates:true });
    const get = n => wb.Sheets[n] ? XLSX.utils.sheet_to_json(wb.Sheets[n], { header:1, raw:true, defval:null }) : [];
    const jan = get('JAN 2027'), hist = get('HISTORI JAN'), daily = get('DAILY FILM');
    if (!jan.length || !hist.length || !daily.length) throw Error('Sheet wajib tidak lengkap.');
    const loadedFilms = [];
    for (let r = 4; r < jan.length; r++) {
      const x = jan[r]; if (!x || !x[2]) continue;
      const name = String(x[2]);
      loadedFilms.push({ ...blank(), date: dateText(x[1]), name, dist: x[3]||'', genre: x[6]||'', jan: Number(x[7])||0, ovr: Number(x[8])||0, ...DET[name] });
    }
    if (loadedFilms.length) { films = loadedFilms; cur = Math.max(0, films.findIndex(f => catOf(f) === 'new')); save(); table(); form(); result(); }
    const actual = [];
    for (let r = 1; r <= 31; r++) { const x = hist[r] || []; actual.push({ day:r, y24:Number(x[1])||0, y25:Number(x[2])||0, y26:Number(x[3])||0, y27:Number(x[4])||0 }); }
    $('dailyTbl').innerHTML = '<thead><tr><th>Day</th><th>2024</th><th>2025</th><th>2026</th><th>2027F</th><th>Avg 24–26</th></tr></thead><tbody>' +
      actual.map(x => `<tr><td class="num-td">${x.day}</td><td class="num-td">${fmt(x.y24)}</td><td class="num-td">${fmt(x.y25)}</td><td class="num-td">${fmt(x.y26)}</td><td class="num-td"><b>${fmt(x.y27)}</b></td><td class="num-td">${fmt((x.y24+x.y25+x.y26)/3)}</td></tr>`).join('') + '</tbody>';
    const days = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'], acc = days.map(() => []);
    for (const yr of [2024,2025,2026]) for (let d = 1; d <= 31; d++) { const x = actual[d-1]; acc[new Date(yr,0,d).getDay()].push(yr===2024?x.y24:yr===2025?x.y25:x.y26); }
    $('weekday').innerHTML = days.map((d,i) => `<div class="mrow"><span>${d}</span><b>${fmt(acc[i].reduce((s,v)=>s+v,0)/(acc[i].length||1))}</b></div>`).join('');
    dailyData = [];
    for (let r = 4; r < daily.length; r++) { const x = daily[r]; if (!x || !x[2]) continue; dailyData.push({ name:String(x[2]), values:(x.slice(8,39)||[]).map(v => Number(v)||0) }); }
    $('wbSection').hidden = false; $('exportDaily').hidden = false;
    $('status').textContent = `Loaded workbook: ${file.name} (${films.length} films).`;
  } catch (err) { $('status').textContent = 'Error: ' + err.message; }
};

$('exportDaily').onclick = () => {
  if (!dailyData) return;
  const rows = [['Date','Movie','Daily Admissions']];
  dailyData.forEach(f => f.values.forEach((v,i) => rows.push([`2027-01-${String(i+1).padStart(2,'0')}`, f.name, v])));
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([rows.map(r => r.map(x => `"${String(x).replace(/"/g,'""')}"`).join(',')).join('\n')], {type:'text/csv'}));
  a.download = 'CGV_Jan2027_Daily_Forecast.csv'; a.click(); URL.revokeObjectURL(a.href);
};

function parseCsvLine(line) {
  const out = []; let cur = '', q = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"' && line[i+1] === '"') { cur += '"'; i++; } else if (ch === '"') q = !q;
    else if (ch === ',' && !q) { out.push(cur); cur = ''; } else cur += ch;
  }
  out.push(cur); return out;
}

async function syncLive() {
  if (!LIVE_CSV_URL) { $('status').textContent = 'Local mode (isi LIVE_CSV_URL untuk live sync semua orang).'; return; }
  $('status').textContent = 'Syncing live data...';
  try {
    const res = await fetch(`${LIVE_CSV_URL}${LIVE_CSV_URL.includes('?') ? '&' : '?'}_t=${Date.now()}`, { cache: 'no-store' });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const lines = (await res.text()).trim().split(/\r?\n/).slice(1).map(parseCsvLine);
    const mapped = lines.filter(r => r[2]).map(r => ({
      ...blank(), date: r[1]||'', name: r[2]||'', dist: r[3]||'', genre: r[4]||'',
      jan: Number(r[5])||0, ovr: Number(r[6])||0, note: r[8]||'', ...DET[r[2]]
    }));
    if (!mapped.length) throw new Error('CSV kosong');
    films = mapped; cur = Math.min(cur, films.length - 1);
    save(); table(); form(); result();
    $('status').textContent = `Live synced (${new Date().toLocaleTimeString('id-ID')}) · ${films.length} films`;
  } catch (err) {
    $('status').textContent = `Sync gagal, pakai cache: ${err.message}`;
  }
}

$('syncBtn').onclick = syncLive;
table(); form(); result();
if (LIVE_CSV_URL) {
  syncLive();
  setInterval(syncLive, POLL_MS);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) syncLive(); });
}
</script>
</body>
</html>
