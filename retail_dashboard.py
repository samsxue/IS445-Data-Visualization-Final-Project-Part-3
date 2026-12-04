#!/usr/bin/env python3
"""
Online Retail - interactive country dashboard
=============================================

Original work: these charts were created by Thea for this project from the UCI Online Retail
dataset, using Python. Not copied from any chart found online.

Reads the UCI "Online Retail" Excel file, cleans it, aggregates it in pandas,
and writes ONE self-contained, interactive HTML dashboard (Plotly.js is embedded,
so it works offline - just double-click the .html file).

Usage
-----
    pip install pandas openpyxl plotly
    python retail_dashboard.py "Online Retail.xlsx" retail_dashboard.html

Central chart : countries (y-axis) vs. a metric you choose (x-axis), bars coloured by region.
Dashboard     : KPI tiles, monthly trend, top products, and a country x month heatmap.
Interactivity : metric switch, date range / quarter presets, region filter, hide-UK toggle,
                log scale, click a country to drill into it, light/dark theme, table view.
"""
import json
import sys
from pathlib import Path

import pandas as pd
from plotly.offline import get_plotlyjs

TEMPLATE = r'''<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Online Retail by Country</title>
<style>
:root{
  color-scheme: light;
  --page:#f4f5f7; --surface:#ffffff; --text:#191919; --text2:#666666; --grid:#ececec; --line:#d9d9d9;
  --accent:#257de0; --accent-ink:#ffffff; --hover:#f0f2f5;
  --r0:#257de0; --r1:#f47230; --r2:#00b894; --r3:#f2a600; --r4:#ee7fac;
  --neutral:#8a919c;
}
@media (prefers-color-scheme: dark){
  :root:where(:not([data-theme="light"])){
    color-scheme: dark;
    --page:#101010; --surface:#191919; --text:#efefef; --text2:#9c9c9c; --grid:#2a2a2a; --line:#3a3a3a;
    --accent:#338ced; --accent-ink:#0b0b0b; --hover:#242424;
    --r0:#338ced; --r1:#e76624; --r2:#00a888; --r3:#d28e05; --r4:#e24d8b;
    --neutral:#7b828d;
  }
}
:root[data-theme="dark"]{
  color-scheme: dark;
  --page:#101010; --surface:#191919; --text:#efefef; --text2:#9c9c9c; --grid:#2a2a2a; --line:#3a3a3a;
  --accent:#338ced; --accent-ink:#0b0b0b; --hover:#242424;
  --r0:#338ced; --r1:#e76624; --r2:#00a888; --r3:#d28e05; --r4:#e24d8b;
  --neutral:#7b828d;
}
*{box-sizing:border-box}
html,body{margin:0}
body{background:var(--page);color:var(--text);font:14px/1.45 system-ui,-apple-system,"Segoe UI",Roboto,Helvetica,Arial,sans-serif}
.wrap{max-width:1320px;margin:0 auto;padding:20px 16px 40px}
header{display:flex;gap:16px;align-items:flex-start;justify-content:space-between;flex-wrap:wrap;margin-bottom:14px}
h1{font-size:22px;margin:0 0 2px;letter-spacing:-.01em}
.sub{color:var(--text2);margin:0;max-width:760px}
button,select{font:inherit;color:var(--text)}
.btn{background:var(--surface);border:1px solid var(--line);border-radius:8px;padding:6px 12px;cursor:pointer}
.btn:hover{background:var(--hover)}
.btn:focus-visible,select:focus-visible,.seg button:focus-visible,.chip:focus-visible,input:focus-visible{outline:2px solid var(--accent);outline-offset:2px}

/* filter row */
.filters{background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:12px 14px;display:flex;flex-wrap:wrap;gap:14px 22px;align-items:flex-end;margin-bottom:14px}
.f{display:flex;flex-direction:column;gap:5px}
.f>label,.f>.lab{font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:var(--text2)}
.seg{display:inline-flex;border:1px solid var(--line);border-radius:8px;overflow:hidden}
.seg button{background:transparent;border:0;border-right:1px solid var(--line);padding:6px 11px;cursor:pointer}
.seg button:last-child{border-right:0}
.seg button:hover{background:var(--hover)}
.seg button[aria-pressed="true"]{background:var(--accent);color:var(--accent-ink);font-weight:600}
select{background:var(--surface);border:1px solid var(--line);border-radius:8px;padding:6px 8px}
.row{display:flex;gap:6px;align-items:center;flex-wrap:wrap}
.chip{display:inline-flex;align-items:center;gap:7px;border:1px solid var(--line);background:var(--surface);border-radius:999px;padding:4px 11px;cursor:pointer}
.chip:hover{background:var(--hover)}
.chip .sw{width:10px;height:10px;border-radius:3px;background:var(--c);flex:none}
.chip[aria-pressed="false"]{opacity:.5}
.chip:not(.pre)[aria-pressed="false"]{text-decoration:line-through}
.chip.pre[aria-pressed="true"]{background:var(--accent);color:var(--accent-ink);border-color:var(--accent);font-weight:600}
.chk{display:inline-flex;gap:7px;align-items:center;cursor:pointer;padding:5px 0}
.chk input{width:16px;height:16px;accent-color:var(--accent)}

/* kpis */
.kpis{display:grid;grid-template-columns:repeat(5,1fr);gap:12px;margin-bottom:14px}
.kpi{background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:12px 14px}
.kpi .k{font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:var(--text2)}
.kpi .v{font-size:26px;font-weight:650;letter-spacing:-.02em;margin-top:2px;font-variant-numeric:tabular-nums}
.kpi .n{font-size:12px;color:var(--text2);min-height:17px}

.scope{display:flex;gap:10px;align-items:center;flex-wrap:wrap;color:var(--text2);margin:0 2px 10px}
.scope b{color:var(--text)}
.tag{display:inline-flex;gap:6px;align-items:center;background:var(--surface);border:1px solid var(--line);border-radius:999px;padding:2px 4px 2px 10px;color:var(--text)}
.tag button{border:0;background:transparent;cursor:pointer;font-size:16px;line-height:1;color:var(--text2);padding:0 6px;border-radius:999px}
.tag button:hover{background:var(--hover)}

/* cards */
.card{background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:14px 14px 8px;margin-bottom:14px;min-width:0}
.card-h{display:flex;justify-content:space-between;gap:12px;align-items:flex-start;flex-wrap:wrap;margin-bottom:4px}
.card h2{font-size:16px;margin:0}
.card p.d{margin:2px 0 0;color:var(--text2);font-size:12.5px}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}
.grid2 .card{margin-bottom:0}
.grid2{margin-bottom:14px}
.plot{width:100%}
.empty{padding:50px 10px;text-align:center;color:var(--text2)}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}
th,td{padding:6px 10px;border-bottom:1px solid var(--grid);text-align:right;white-space:nowrap}
th:first-child,td:first-child,th:nth-child(2),td:nth-child(2){text-align:left}
th{font-size:11px;text-transform:uppercase;letter-spacing:.05em;color:var(--text2);position:sticky;top:0;background:var(--surface)}
.tablewrap{max-height:560px;overflow:auto;margin-bottom:8px}
.dot{display:inline-block;width:9px;height:9px;border-radius:3px;margin-right:7px;background:var(--c)}
footer{color:var(--text2);font-size:12px;margin-top:6px;max-width:980px}
.vh{position:absolute;left:-9999px}
.orig{color:var(--text);border-left:3px solid var(--accent);padding:6px 10px;margin:0 0 10px;background:var(--surface);border-radius:0 8px 8px 0}
footer p{margin:0 0 6px}

@media (max-width:980px){
  .kpis{grid-template-columns:repeat(2,1fr)}
  .grid2{grid-template-columns:1fr}
}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <div>
      <h1>Online Retail: sales by country</h1>
      <p class="sub" id="sub"></p>
    </div>
    <button class="btn" id="theme" type="button" aria-label="Toggle light and dark theme">Theme</button>
  </header>

  <section class="filters" aria-label="Filters">
    <div class="f"><span class="lab" id="lab-metric">Measure</span>
      <div class="seg" id="metric" role="group" aria-labelledby="lab-metric"></div></div>
    <div class="f"><span class="lab">Period</span>
      <div class="row">
        <span id="presets" class="row"></span>
        <select id="m0" aria-label="From month"></select><span aria-hidden="true">to</span><select id="m1" aria-label="To month"></select>
      </div></div>
    <div class="f"><span class="lab">Regions (click to hide / show)</span><div class="row" id="regions"></div></div>
    <div class="f"><span class="lab">Display</span>
      <div class="row">
        <label class="chk"><input type="checkbox" id="noUK"> Hide United Kingdom</label>
        <label class="chk"><input type="checkbox" id="log"> Log scale</label>
      </div></div>
  </section>

  <div class="scope" id="scope" aria-live="polite"></div>
  <section class="kpis" id="kpis" aria-label="Key figures"></section>

  <section class="card" aria-labelledby="mainTitle">
    <div class="card-h">
      <div><h2 id="mainTitle"></h2><p class="d" id="mainDesc"></p></div>
      <button class="btn" id="tbl" type="button" aria-pressed="false">View as table</button>
    </div>
    <div id="main" class="plot"></div>
    <div id="tablewrap" class="tablewrap" hidden></div>
  </section>

  <div class="grid2">
    <section class="card"><div class="card-h"><div><h2 id="trendTitle"></h2><p class="d" id="trendDesc"></p></div></div><div id="trend" class="plot"></div></section>
    <section class="card"><div class="card-h"><div><h2 id="prodTitle"></h2><p class="d" id="prodDesc"></p></div></div><div id="prod" class="plot"></div></section>
  </div>

  <section class="card">
    <div class="card-h"><div><h2 id="heatTitle"></h2><p class="d" id="heatDesc"></p></div></div>
    <div id="heat" class="plot"></div>
  </section>

  <footer><p class="orig" id="orig"></p><p id="foot"></p></footer>
</div>

<script>/*__PLOTLY__*/</script>
<script>
(function(){
"use strict";
const D = /*__DATA__*/null;
const NC = D.countries.length, NM = D.months.length;
const UK = D.countries.findIndex(c => c.name === "United Kingdom");

const METRICS = [
  {id:"rev",    label:"Revenue",         short:"revenue",         money:true,  add:true},
  {id:"orders", label:"Orders",          short:"orders",          money:false, add:true},
  {id:"cust",   label:"Customers",       short:"customers",       money:false, add:false},
  {id:"qty",    label:"Units sold",      short:"units",           money:false, add:true},
  {id:"aov",    label:"Avg order value", short:"avg order value", money:true,  add:false}
];
const PRESETS = [
  {label:"All time", a:0, b:NM-1},
  {label:"Q1 2011",  a:1, b:3},
  {label:"Q2 2011",  a:4, b:6},
  {label:"Q3 2011",  a:7, b:9},
  {label:"Q4 2011",  a:10, b:NM-1}
];
const st = {metric:"rev", m0:0, m1:NM-1, regions:new Set(D.regions.map((_,i)=>i)), noUK:true, log:false, sel:null, table:false};

const $ = id => document.getElementById(id);
const esc = s => String(s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));

/* ---------- formatting ---------- */
function money(v, dec){
  if (v >= 1e6) return "£" + (v/1e6).toFixed(2) + "M";
  if (v >= 1e4) return "£" + (v/1e3).toFixed(0) + "K";
  if (v >= 1e3) return "£" + (v/1e3).toFixed(1) + "K";
  return "£" + v.toFixed(dec === undefined ? 0 : dec);
}
function count(v){
  if (v >= 1e6) return (v/1e6).toFixed(2) + "M";
  if (v >= 1e4) return (v/1e3).toFixed(0) + "K";
  if (v >= 1e3) return (v/1e3).toFixed(1) + "K";
  return String(Math.round(v));
}
const M = id => METRICS.find(m => m.id === id);
function fmt(id, v){ return id === "aov" ? money(v, 2) : (M(id).money ? money(v) : count(v)); }
function full(id, v){ return (M(id).money ? "£" : "") + v.toLocaleString("en-GB", {maximumFractionDigits: id === "aov" ? 2 : 0}); }

/* ---------- theme / colours ---------- */
function css(n){ return getComputedStyle(document.documentElement).getPropertyValue(n).trim(); }
function dark(){
  const t = document.documentElement.dataset.theme;
  return t ? t === "dark" : matchMedia("(prefers-color-scheme: dark)").matches;
}
function pal(){
  return {
    reg: [css("--r0"), css("--r1"), css("--r2"), css("--r3"), css("--r4")],
    text: css("--text"), text2: css("--text2"), grid: css("--grid"), surface: css("--surface"),
    line: css("--line"), neutral: css("--neutral"), dark: dark()
  };
}
function baseLayout(p){
  return {
    paper_bgcolor:"rgba(0,0,0,0)", plot_bgcolor:"rgba(0,0,0,0)",
    font:{family:"system-ui,-apple-system,Segoe UI,Roboto,Helvetica,Arial,sans-serif", size:12, color:p.text2},
    hoverlabel:{bgcolor:p.surface, bordercolor:p.line, font:{color:p.text, size:12}, align:"left"},
    margin:{t:8, r:20, b:44, l:60}
  };
}
const CFG = {displayModeBar:false, responsive:true};

/* ---------- compute ---------- */
function visible(c){
  const r = D.countries[c].region;
  return st.regions.has(r) && !(st.noUK && c === UK);
}
function compute(){
  const mk = () => ({rev:0, qty:0, orders:0, cust:new Set(),
    mRev:new Float64Array(NM), mQty:new Float64Array(NM), mOrd:new Float64Array(NM), mCust:new Float64Array(NM)});
  const S = D.countries.map(mk);
  for (const [c, m, cu, rev, q, o] of D.cm){
    if (m < st.m0 || m > st.m1 || !visible(c)) continue;
    const s = S[c];
    s.rev += rev; s.qty += q; s.orders += o;
    s.mRev[m] += rev; s.mQty[m] += q; s.mOrd[m] += o;
    if (cu >= 0){ s.cust.add(cu); s.mCust[m] += 1; }
  }
  const val = (s, id) => id === "rev" ? s.rev : id === "orders" ? s.orders : id === "cust" ? s.cust.size
                       : id === "qty" ? s.qty : (s.orders ? s.rev / s.orders : 0);
  const rows = [];
  for (let c = 0; c < NC; c++){
    if (!visible(c) || S[c].orders === 0) continue;
    rows.push({c, name:D.countries[c].name, region:D.countries[c].region, s:S[c], v:val(S[c], st.metric)});
  }
  rows.sort((a, b) => b.v - a.v);
  if (st.sel !== null && !rows.some(r => r.c === st.sel)) st.sel = null;
  return {S, rows, val};
}

/* monthly series for a group of countries; returns arrays over st.m0..st.m1 */
function monthly(S, group, id){
  const out = [];
  for (let m = st.m0; m <= st.m1; m++){
    let rev = 0, qty = 0, ord = 0, cu = 0;
    for (const c of group){ rev += S[c].mRev[m]; qty += S[c].mQty[m]; ord += S[c].mOrd[m]; cu += S[c].mCust[m]; }
    out.push(id === "rev" ? rev : id === "orders" ? ord : id === "cust" ? cu : id === "qty" ? qty : (ord ? rev / ord : 0));
  }
  return out;
}

/* ---------- render: controls ---------- */
function buildControls(){
  const seg = $("metric");
  METRICS.forEach(m => {
    const b = document.createElement("button");
    b.type = "button"; b.textContent = m.label; b.dataset.id = m.id;
    b.onclick = () => { st.metric = m.id; update(); };
    seg.appendChild(b);
  });
  const pre = $("presets");
  PRESETS.forEach((p, i) => {
    const b = document.createElement("button");
    b.type = "button"; b.className = "chip pre"; b.textContent = p.label; b.dataset.i = i;
    b.onclick = () => { st.m0 = p.a; st.m1 = p.b; update(); };
    pre.appendChild(b);
  });
  [$("m0"), $("m1")].forEach(sel => D.months.forEach((l, i) => {
    const o = document.createElement("option"); o.value = i; o.textContent = l; sel.appendChild(o);
  }));
  $("m0").onchange = e => { st.m0 = +e.target.value; if (st.m0 > st.m1) st.m1 = st.m0; update(); };
  $("m1").onchange = e => { st.m1 = +e.target.value; if (st.m1 < st.m0) st.m0 = st.m1; update(); };
  const rg = $("regions");
  D.regions.forEach((r, i) => {
    const b = document.createElement("button");
    b.type = "button"; b.className = "chip"; b.dataset.i = i;
    const sw = document.createElement("span"); sw.className = "sw"; sw.style.setProperty("--c", `var(--r${i})`);
    b.appendChild(sw); b.appendChild(document.createTextNode(r));
    b.onclick = () => { st.regions.has(i) ? st.regions.delete(i) : st.regions.add(i); update(); };
    rg.appendChild(b);
  });
  $("noUK").onchange = e => { st.noUK = e.target.checked; update(); };
  $("log").onchange = e => { st.log = e.target.checked; update(); };
  $("tbl").onclick = () => { st.table = !st.table; update(); };
  $("theme").onclick = () => {
    document.documentElement.dataset.theme = dark() ? "light" : "dark"; update();
  };
  matchMedia("(prefers-color-scheme: dark)").addEventListener("change", () => update());
}
function syncControls(){
  document.querySelectorAll("#metric button").forEach(b => b.setAttribute("aria-pressed", String(b.dataset.id === st.metric)));
  document.querySelectorAll("#presets .chip").forEach(b => {
    const p = PRESETS[+b.dataset.i];
    b.setAttribute("aria-pressed", String(p.a === st.m0 && p.b === st.m1));
  });
  document.querySelectorAll("#regions .chip").forEach(b => b.setAttribute("aria-pressed", String(st.regions.has(+b.dataset.i))));
  $("m0").value = st.m0; $("m1").value = st.m1;
  $("noUK").checked = st.noUK; $("log").checked = st.log;
  $("tbl").setAttribute("aria-pressed", String(st.table));
  $("tbl").textContent = st.table ? "View as chart" : "View as table";
  $("theme").textContent = dark() ? "Light theme" : "Dark theme";
}

/* ---------- render: KPIs + scope ---------- */
function renderKpis(R){
  let rev = 0, ord = 0, qty = 0; const cu = new Set();
  const src = st.sel !== null ? R.rows.filter(r => r.c === st.sel) : R.rows;
  for (const r of src){ rev += r.s.rev; ord += r.s.orders; qty += r.s.qty; r.s.cust.forEach(x => cu.add(x)); }
  const items = [
    ["Revenue", money(rev), full("rev", rev)],
    ["Orders", count(ord), ord.toLocaleString("en-GB") + " invoices"],
    ["Customers", count(cu.size), "identified customers"],
    ["Avg order value", ord ? money(rev / ord, 2) : "–", "revenue / order"],
    [st.sel !== null ? "Units sold" : "Countries", st.sel !== null ? count(qty) : String(R.rows.length),
     st.sel !== null ? "items sold" : "with sales in this view"]
  ];
  const box = $("kpis"); box.textContent = "";
  items.forEach(([k, v, n]) => {
    const d = document.createElement("div"); d.className = "kpi";
    [["k", k], ["v", v], ["n", n]].forEach(([c, t]) => {
      const e = document.createElement("div"); e.className = c; e.textContent = t; d.appendChild(e);
    });
    box.appendChild(d);
  });
}
function renderScope(R){
  const sc = $("scope"); sc.textContent = "";
  const t = document.createElement("span");
  const ra = D.months[st.m0], rb = D.months[st.m1];
  t.append("Showing ");
  const b = document.createElement("b"); b.textContent = R.rows.length + " countries"; t.appendChild(b);
  t.append(" · " + (st.m0 === st.m1 ? ra : ra + " – " + rb) + (st.noUK ? " · United Kingdom hidden" : ""));
  sc.appendChild(t);
  if (st.sel !== null){
    const tag = document.createElement("span"); tag.className = "tag";
    tag.append("Drill-down: " + D.countries[st.sel].name);
    const x = document.createElement("button"); x.type = "button"; x.setAttribute("aria-label", "Clear selected country"); x.textContent = "×";
    x.onclick = () => { st.sel = null; update(); };
    tag.appendChild(x); sc.appendChild(tag);
  } else {
    const h = document.createElement("span"); h.textContent = "Tip: click any bar to drill into that country."; sc.appendChild(h);
  }
}

/* ---------- render: central chart ---------- */
function renderMain(R, p){
  const m = M(st.metric), rows = R.rows;
  $("mainTitle").textContent = m.label + " by country";
  $("mainDesc").textContent = "Each bar is a country, coloured by region. Click a bar to drill into it" +
    (st.noUK ? " · the UK (≈" + D.meta.uk_share + "% of revenue) is hidden so the other markets are comparable." : ".");
  const plot = $("main"), tw = $("tablewrap");
  plot.hidden = st.table; tw.hidden = !st.table;

  if (!rows.length){
    Plotly.purge(plot); plot.innerHTML = '<div class="empty">No countries match these filters. Turn a region back on.</div>'; return;
  }
  if (st.table){ renderTable(rows, p); return; }

  const total = rows.reduce((a, r) => a + r.v, 0);
  const sel = st.sel;
  const hover = rows.map(r => {
    const share = m.add ? `<br>${(100 * r.v / total).toFixed(1)}% of countries shown` : "";
    return `<b>${esc(full(st.metric, r.v))}</b> ${m.short}<br>${esc(r.name)} · ${esc(D.regions[r.region])}${share}` +
           `<br>${esc(full("orders", r.s.orders))} orders · ${esc(full("cust", r.s.cust.size))} customers`;
  });
  const trace = {
    type:"bar", orientation:"h",
    x: rows.map(r => r.v), y: rows.map(r => r.name),
    marker:{color: rows.map(r => p.reg[r.region]), line:{width:0}},
    opacity: 1,
    text: rows.map(r => fmt(st.metric, r.v)), textposition:"outside", cliponaxis:false,
    textfont:{color:p.text, size:11},
    hovertext: hover, hovertemplate:"%{hovertext}<extra></extra>", hoverinfo:"text"
  };
  if (sel !== null) trace.marker.opacity = rows.map(r => r.c === sel ? 1 : 0.28);
  const maxV = Math.max(...rows.map(r => r.v)), minV = Math.min(...rows.map(r => r.v).filter(v => v > 0));
  const xa = {gridcolor:p.grid, zeroline:false, tickfont:{color:p.text2}, fixedrange:true,
    tickformat:"~s", tickprefix: m.money ? "£" : "", title:{text:m.label + (m.money ? " (£)" : ""), standoff:8}};
  if (st.log){
    const lo = Math.floor(Math.log10(Math.max(minV, 1))), hi = Math.ceil(Math.log10(maxV));
    const tv = []; for (let e = lo; e <= hi; e++) tv.push(Math.pow(10, e));
    xa.type = "log"; xa.range = [Math.log10(Math.max(minV, 1) * 0.5), Math.log10(maxV * 2.2)];
    xa.tickmode = "array"; xa.tickvals = tv; xa.ticktext = tv.map(v => (m.money ? "£" : "") + count(v)); xa.minor = {showgrid:false};
  }
  else { xa.range = [0, maxV * 1.16]; }
  const layout = Object.assign(baseLayout(p), {
    height: Math.max(300, rows.length * 25 + 80),
    margin:{t:6, r:30, b:50, l:128},
    xaxis: xa,
    yaxis:{autorange:"reversed", automargin:true, tickfont:{color:p.text, size:12}, fixedrange:true, gridcolor:"rgba(0,0,0,0)"},
    bargap:0.28, hovermode:"y", showlegend:false
  });
  Plotly.react(plot, [trace], layout, CFG);
  if (!plot._wired){
    plot._wired = true;
    plot.on("plotly_click", ev => {
      const name = ev.points && ev.points[0] && ev.points[0].y;
      const c = D.countries.findIndex(x => x.name === name);
      if (c >= 0){ st.sel = (st.sel === c) ? null : c; update(); }
    });
  }
}
function renderTable(rows, p){
  const tw = $("tablewrap"); tw.textContent = "";
  const t = document.createElement("table");
  const hr = t.createTHead().insertRow();
  ["Country", "Region", "Revenue", "Orders", "Customers", "Units", "Avg order"].forEach(h => {
    const th = document.createElement("th"); th.textContent = h; hr.appendChild(th);
  });
  const tb = t.createTBody();
  rows.forEach(r => {
    const tr = tb.insertRow();
    const c0 = tr.insertCell();
    const dot = document.createElement("span"); dot.className = "dot"; dot.style.setProperty("--c", p.reg[r.region]);
    c0.appendChild(dot); c0.appendChild(document.createTextNode(r.name));
    tr.insertCell().textContent = D.regions[r.region];
    tr.insertCell().textContent = full("rev", r.s.rev);
    tr.insertCell().textContent = full("orders", r.s.orders);
    tr.insertCell().textContent = full("cust", r.s.cust.size);
    tr.insertCell().textContent = full("qty", r.s.qty);
    tr.insertCell().textContent = full("aov", r.s.orders ? r.s.rev / r.s.orders : 0);
  });
  tw.appendChild(t);
}

/* ---------- render: trend ---------- */
function renderTrend(R, p){
  const m = M(st.metric), labels = D.months.slice(st.m0, st.m1 + 1);
  const el = $("trend");
  const traces = [];
  if (st.sel !== null){
    const c = st.sel, reg = D.countries[c].region;
    $("trendTitle").textContent = m.label + " by month · " + D.countries[c].name;
    $("trendDesc").textContent = "Monthly " + m.short + " for the selected country.";
    traces.push(line(D.countries[c].name, labels, monthly(R.S, [c], st.metric), p.reg[reg]));
  } else {
    $("trendTitle").textContent = m.label + " by month · by region";
    $("trendDesc").textContent = "One line per region (colours match the bars above).";
    D.regions.forEach((rn, ri) => {
      if (!st.regions.has(ri)) return;
      const grp = R.rows.filter(r => r.region === ri).map(r => r.c);
      if (!grp.length) return;
      traces.push(line(rn, labels, monthly(R.S, grp, st.metric), p.reg[ri]));
    });
  }
  if (!traces.length){ Plotly.purge(el); el.innerHTML = '<div class="empty">Nothing to show.</div>'; return; }
  function line(name, x, y, color){
    return {type:"scatter", mode:"lines+markers", name, x, y, line:{color, width:2}, marker:{size:7, color, line:{color:p.surface, width:2}},
      hovertemplate: (m.money ? "£" : "") + "%{y:,." + (st.metric === "aov" ? "2" : "0") + "f}<extra>" + esc(name) + "</extra>"};
  }
  const layout = Object.assign(baseLayout(p), {
    height: 360, margin:{t:8, r:16, b:48, l:62},
    xaxis:{gridcolor:"rgba(0,0,0,0)", linecolor:p.line, tickfont:{color:p.text2}, fixedrange:true, tickangle:-35},
    yaxis:{gridcolor:p.grid, zeroline:false, rangemode:"tozero", tickformat:"~s", tickprefix:m.money ? "£" : "", fixedrange:true,
           title:{text:m.label, standoff:6}},
    hovermode:"x unified", showlegend:traces.length > 1, legend:{orientation:"h", y:-0.28, font:{color:p.text2}}
  });
  Plotly.react(el, traces, layout, CFG);
}

/* ---------- render: top products ---------- */
function renderProducts(R, p){
  const el = $("prod");
  const allowed = new Set(R.rows.map(r => r.c));
  const agg = new Map();
  for (const [c, m, pi, rev, qty] of D.pm){
    if (m < st.m0 || m > st.m1 || !allowed.has(c)) continue;
    if (st.sel !== null && c !== st.sel) continue;
    const a = agg.get(pi) || {rev:0, qty:0}; a.rev += rev; a.qty += qty; agg.set(pi, a);
  }
  const top = [...agg.entries()].sort((a, b) => b[1].rev - a[1].rev).slice(0, 10);
  $("prodTitle").textContent = "Top 10 products by revenue" + (st.sel !== null ? " · " + D.countries[st.sel].name : "");
  $("prodDesc").textContent = st.sel !== null ? "Best-selling items in the selected country." : "Best-selling items across the countries shown.";
  if (!top.length){ Plotly.purge(el); el.innerHTML = '<div class="empty">No product data for this view.</div>'; return; }
  const color = st.sel !== null ? p.reg[D.countries[st.sel].region] : p.neutral;
  const trace = {
    type:"bar", orientation:"h",
    x: top.map(t => t[1].rev),
    y: top.map(t => { const n = D.products[t[0]]; return n.length > 30 ? n.slice(0, 29) + "…" : n; }),
    marker:{color}, text: top.map(t => money(t[1].rev)), textposition:"outside", cliponaxis:false, textfont:{color:p.text, size:11},
    hovertext: top.map(t => `<b>${esc(full("rev", t[1].rev))}</b> revenue<br>${esc(D.products[t[0]])}<br>${esc(full("qty", t[1].qty))} units`),
    hovertemplate:"%{hovertext}<extra></extra>"
  };
  const mx = Math.max(...top.map(t => t[1].rev));
  const layout = Object.assign(baseLayout(p), {
    height: 360, margin:{t:8, r:40, b:48, l:215},
    xaxis:{gridcolor:p.grid, zeroline:false, tickformat:"~s", tickprefix:"£", range:[0, mx * 1.2], fixedrange:true, title:{text:"Revenue (£)", standoff:8}},
    yaxis:{autorange:"reversed", automargin:true, tickfont:{color:p.text, size:11.5}, fixedrange:true},
    bargap:0.3, hovermode:"y"
  });
  Plotly.react(el, [trace], layout, CFG);
}

/* ---------- render: heatmap ---------- */
function renderHeat(R, p){
  const m = M(st.metric), el = $("heat");
  const rows = R.rows.slice(0, 15);
  $("heatTitle").textContent = "When each country buys";
  $("heatDesc").textContent = "Top " + rows.length + " countries by " + m.short + ", month by month. Each row is scaled to its own peak: darker = closer to that country’s best month.";
  if (!rows.length || st.m1 === st.m0){
    Plotly.purge(el); el.innerHTML = '<div class="empty">' + (rows.length ? "Pick a period of two or more months to see this view." : "Nothing to show.") + "</div>"; return; }
  const labels = D.months.slice(st.m0, st.m1 + 1);
  const raw = rows.map(r => monthly(R.S, [r.c], st.metric));
  const z = raw.map(a => { const mx = Math.max(...a); return a.map(v => mx > 0 ? v / mx : 0); });
  const text = raw.map((a, i) => a.map((v, j) => `<b>${esc(full(st.metric, v))}</b> ${m.short}<br>${esc(rows[i].name)} · ${esc(labels[j])}`));
  const scale = p.dark
    ? [[0, "#0e3d7e"], [0.5, "#2370cd"], [1, "#9dc8f7"]]
    : [[0, "#cce3fd"], [0.5, "#519ced"], [1, "#0e3d7e"]];
  const trace = {type:"heatmap", x:labels, y:rows.map(r => r.name), z, text, hovertemplate:"%{text}<extra></extra>",
    colorscale:scale, zmin:0, zmax:1, xgap:2, ygap:2, showscale:true,
    colorbar:{thickness:10, len:0.7, outlinewidth:0, tickvals:[0, 1], ticktext:["low", "peak"], tickfont:{color:p.text2}}};
  const layout = Object.assign(baseLayout(p), {
    height: Math.max(260, rows.length * 26 + 90), margin:{t:6, r:20, b:60, l:128},
    xaxis:{tickangle:-35, tickfont:{color:p.text2}, fixedrange:true, showgrid:false},
    yaxis:{autorange:"reversed", automargin:true, tickfont:{color:p.text, size:12}, fixedrange:true, showgrid:false}
  });
  Plotly.react(el, [trace], layout, CFG);
}

/* ---------- orchestrate ---------- */
function update(){
  syncControls();
  const R = compute(), p = pal();
  $("sub").textContent = "A UK-based online gift retailer · " + D.meta.first + " to " + D.meta.last +
    " · " + D.meta.rows_clean.toLocaleString("en-GB") + " order lines. Use the filters, then click a bar to drill into a country.";
  renderKpis(R); renderScope(R); renderMain(R, p); renderTrend(R, p); renderProducts(R, p); renderHeat(R, p);
  $("orig").textContent = "Original work: these charts were created by Thea for this project, from the UCI Online Retail dataset, using Python. They were not copied or adapted from any chart found online.";
  $("foot").textContent = "Cleaned data: cancellations/returns, zero-price lines and non-product codes (postage, fees, manual adjustments) are excluded. " +
    "Customers counts only identified customers (" + D.meta.no_customer_pct + "% of raw lines have no customer ID, but they still count toward revenue and orders). " +
    D.months[NM - 1] + " is a partial month (data ends " + D.meta.last + "). Region groupings are approximate. " +
    "Top-products panel uses each country’s 25 best-selling products overall.";
}
buildControls();
update();
})();
</script>
</body>
</html>
'''

SRC = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("Online Retail.xlsx")
OUT = Path(sys.argv[2]) if len(sys.argv) > 2 else Path("retail_dashboard.html")

# --------------------------------------------------------------------------
# 1. Load + clean
# --------------------------------------------------------------------------
raw = pd.read_excel(SRC, dtype={"InvoiceNo": str, "StockCode": str})
n_raw = len(raw)

df = raw.copy()
df = df[~df["InvoiceNo"].str.startswith("C")]            # cancellations / returns
df = df[(df["Quantity"] > 0) & (df["UnitPrice"] > 0)]    # junk / adjustment rows
df = df[df["StockCode"].str.match(r"^\d{5}")]            # real products only (drops POST, DOT, M, fees ...)
df["Revenue"] = df["Quantity"] * df["UnitPrice"]
df["Month"] = df["InvoiceDate"].dt.to_period("M")
print(f"rows: {n_raw:,} raw -> {len(df):,} after cleaning")

# --------------------------------------------------------------------------
# 2. Region grouping (my own grouping - 5 groups so colour stays readable)
# --------------------------------------------------------------------------
REGIONS = ["Europe", "Asia-Pacific", "Middle East", "Americas", "Africa & other"]
REGION_OF = {
    **{c: "Europe" for c in [
        "United Kingdom", "France", "Netherlands", "Germany", "Norway", "EIRE", "Switzerland", "Spain",
        "Poland", "Portugal", "Italy", "Belgium", "Lithuania", "Iceland", "Channel Islands", "Denmark",
        "Cyprus", "Sweden", "Austria", "Finland", "Greece", "Czech Republic", "European Community", "Malta"]},
    **{c: "Asia-Pacific" for c in ["Australia", "Japan", "Hong Kong", "Singapore"]},
    **{c: "Middle East" for c in ["Israel", "Bahrain", "Lebanon", "United Arab Emirates", "Saudi Arabia"]},
    **{c: "Americas" for c in ["Canada", "Brazil", "USA"]},
    **{c: "Africa & other" for c in ["RSA", "Unspecified"]},
}
countries = sorted(df["Country"].unique())
missing = [c for c in countries if c not in REGION_OF]
if missing:
    print("WARNING - unmapped countries put in 'Africa & other':", missing)
c_idx = {c: i for i, c in enumerate(countries)}

months = sorted(df["Month"].unique())
m_idx = {m: i for i, m in enumerate(months)}
month_labels = [m.strftime("%b %Y") for m in months]

# --------------------------------------------------------------------------
# 3. Aggregates that get embedded in the page
#    country x month x customer  (lets the page recompute orders/customers for ANY date range)
# --------------------------------------------------------------------------
df["ci"] = df["Country"].map(c_idx)
df["mi"] = df["Month"].map(m_idx)
df["cust"] = df["CustomerID"].fillna(-1).astype(int)

cm = (df.groupby(["ci", "mi", "cust"])
        .agg(rev=("Revenue", "sum"), qty=("Quantity", "sum"), orders=("InvoiceNo", "nunique"))
        .reset_index())
cm["rev"] = cm["rev"].round(2)

# products: top 25 per country (by revenue) x month
names = (df.dropna(subset=["Description"]).groupby("StockCode")["Description"]
           .agg(lambda s: s.mode().iat[0]).str.strip().str.title())
top = (df.groupby(["ci", "StockCode"])["Revenue"].sum().reset_index()
         .sort_values(["ci", "Revenue"], ascending=[True, False]).groupby("ci").head(25))
keep = df.merge(top[["ci", "StockCode"]], on=["ci", "StockCode"])
prod_list = sorted(keep["StockCode"].unique())
p_idx = {p: i for i, p in enumerate(prod_list)}
keep["pi"] = keep["StockCode"].map(p_idx)
pm = (keep.groupby(["ci", "mi", "pi"]).agg(rev=("Revenue", "sum"), qty=("Quantity", "sum")).reset_index())
pm["rev"] = pm["rev"].round(2)

data = {
    "countries": [{"name": c, "region": REGIONS.index(REGION_OF.get(c, "Africa & other"))} for c in countries],
    "regions": REGIONS,
    "months": month_labels,
    "products": [names.get(p, p)[:60] for p in prod_list],
    "cm": cm[["ci", "mi", "cust", "rev", "qty", "orders"]].values.tolist(),
    "pm": pm[["ci", "mi", "pi", "rev", "qty"]].values.tolist(),
    "meta": {
        "first": df["InvoiceDate"].min().strftime("%d %b %Y"),
        "last": df["InvoiceDate"].max().strftime("%d %b %Y"),
        "rows_raw": int(n_raw), "rows_clean": int(len(df)),
        "no_customer_pct": round(float(raw["CustomerID"].isna().mean() * 100)),
        "uk_share": round(float(df.loc[df["Country"] == "United Kingdom", "Revenue"].sum() / df["Revenue"].sum() * 100)),
    },
}
payload = json.dumps(data, separators=(",", ":")).replace("</", "<\\/")

# quick console summary
rev = df.groupby("Country")["Revenue"].sum().sort_values(ascending=False)
print(f"UK share of revenue: {rev['United Kingdom'] / rev.sum():.1%}")
print("Top 6 non-UK markets:\n", rev.drop("United Kingdom").head(6).round(0).to_string())

# --------------------------------------------------------------------------
# 4. Build the HTML (page template is embedded at the bottom of this file)
# --------------------------------------------------------------------------
html = (TEMPLATE
        .replace("/*__PLOTLY__*/", get_plotlyjs())
        .replace("/*__DATA__*/null", payload))
OUT.write_text(html, encoding="utf-8")
print(f"wrote {OUT}  ({OUT.stat().st_size / 1e6:.1f} MB)")