#!/usr/bin/env python3
"""
Generates the self-contained interactive HTML dashboard for the Australia
food distribution market model: central version + all named variants, every
scenario, charts, matrix, assumptions and sources — no external requests.

    python3 build_dashboard.py         -> output/dashboard.html

Refresh workflow: update assumptions/variants in build_model.py, rerun this
script, redeploy the HTML to the same link.
"""

import json
from datetime import date
from pathlib import Path

import build_model as m

OUT_HTML = Path(__file__).parent / "output" / "dashboard.html"


# ---------------------------------------------------------------------------
# Compute payload for central + every variant (restoring state between runs)
# ---------------------------------------------------------------------------
def snapshot():
    return {a.code: (a.low, a.base, a.high, a.source) for a in m.ASSUMPTIONS}


def restore(snap):
    for a in m.ASSUMPTIONS:
        a.low, a.base, a.high, a.source = snap[a.code]


def scenario_payload(scen):
    rows, residual, ch_totals = m.market_share_matrix(scen)
    return {
        "demandIncl": m.demand_total(scen, True),
        "demandExcl": m.demand_total(scen, False),
        "supplyIncl": m.supply_total(scen, True),
        "supplyExcl": m.supply_total(scen, False),
        "midIncl": (m.demand_total(scen, True) + m.supply_total(scen, True)) / 2,
        "midExcl": (m.demand_total(scen, False) + m.supply_total(scen, False)) / 2,
        "mcd": m.demand_channels(scen)[m.MCD_CHANNEL_IDX],
        "addressable": m.addressable_total(scen),
        "channels": m.demand_channels(scen),
        "shares": [{"name": n, "vals": v, "total": sum(v)} for n, v in rows],
        "residual": residual,
        "chTotals": ch_totals,
    }


def version_payload(vid, name, title, narrative, overrides):
    return {
        "id": vid, "name": name, "title": title, "narrative": narrative,
        "overrides": overrides,
        "scen": {s: scenario_payload(s) for s in ("low", "base", "high")},
        "assumptions": [
            {"code": a.code, "label": a.label, "unit": a.unit, "low": a.low,
             "base": a.base, "high": a.high, "source": a.source,
             "section": a.section, "over": a.code in overrides}
            for a in m.ASSUMPTIONS
        ],
    }


def build_payload():
    snap = snapshot()
    versions = [version_payload(
        "central", "Central", "Central model",
        "The base reconciliation of the demand- and supply-side builds — the reference version. "
        "Variants test specific structural hypotheses against it.", [])]
    for vid, spec in m.VARIANTS.items():
        m.apply_variant(vid)
        versions.append(version_payload(
            vid, vid.replace("-", " ").title().replace("Pfd", "PFD").replace("Ibisworld", "IBISWorld"),
            spec["title"], spec["narrative"], list(spec["overrides"].keys())))
        restore(snap)
    ch_short = ["Restaurants & cafés", "Takeaway & QSR (ex-McD)", "McDonald's (Martin Brower)",
                "Pubs & bars", "Licensed & sporting clubs", "Hotels & accommodation",
                "Catering, stadiums & events", "Institutional & government", "Petrol & convenience"]
    return {
        "generated": date.today().strftime("%-d %B %Y"),
        "fy": "FY2026 (year ended 30 June 2026)",
        "chShort": ch_short,
        "chCols": ["Rest/cafés", "QSR ex-McD", "McD", "Pubs", "Clubs", "Hotels", "Catering", "Instit.", "P&C"],
        "mcdIdx": m.MCD_CHANNEL_IDX,
        "segGroups": [{"name": g, "idxs": idxs} for g, idxs in
                      [("Restaurants & cafés", [0]), ("QSR incl. McDonald's", [1, 2]),
                       ("Pubs, clubs & hotels", [3, 4, 5]), ("Catering & institutional", [6, 7]),
                       ("Petrol & convenience", [8])]],
        "distNotes": [{"name": n, "note": note} for n, _, _, note in m.DISTRIBUTORS],
        "versions": versions,
    }


TEMPLATE = r"""<title>AU Food Distribution Market</title>
<style>
:root{
  --page:#f9f9f7; --card:#fcfcfb; --ink:#0b0b0b; --ink2:#52514e; --muted:#898781;
  --grid:#e1e0d9; --line:#c3c2b7; --hairline:rgba(11,11,11,.10); --wash:#f1f0ec;
  --accent:#2a78d6; --accent-ink:#1c5cab;
  --s1:#2a78d6; --s2:#1baf7a; --s3:#eda100; --s4:#008300; --s5:#4a3aa7; --mcd:#eb6834;
  --other:#c3c2b7; --tile:#f4f3f0;
}
@media (prefers-color-scheme: dark){:root{
  --page:#0d0d0d; --card:#1a1a19; --ink:#ffffff; --ink2:#c3c2b7; --muted:#898781;
  --grid:#2c2c2a; --line:#383835; --hairline:rgba(255,255,255,.12); --wash:#242422;
  --accent:#3987e5; --accent-ink:#86b6ef;
  --s1:#3987e5; --s2:#199e70; --s3:#c98500; --s4:#008300; --s5:#9085e9; --mcd:#d95926;
  --other:#4a4a46; --tile:#242422;
}}
:root[data-theme="light"]{
  --page:#f9f9f7; --card:#fcfcfb; --ink:#0b0b0b; --ink2:#52514e; --muted:#898781;
  --grid:#e1e0d9; --line:#c3c2b7; --hairline:rgba(11,11,11,.10); --wash:#f1f0ec;
  --accent:#2a78d6; --accent-ink:#1c5cab;
  --s1:#2a78d6; --s2:#1baf7a; --s3:#eda100; --s4:#008300; --s5:#4a3aa7; --mcd:#eb6834;
  --other:#c3c2b7; --tile:#f4f3f0;
}
:root[data-theme="dark"]{
  --page:#0d0d0d; --card:#1a1a19; --ink:#ffffff; --ink2:#c3c2b7; --muted:#898781;
  --grid:#2c2c2a; --line:#383835; --hairline:rgba(255,255,255,.12); --wash:#242422;
  --accent:#3987e5; --accent-ink:#86b6ef;
  --s1:#3987e5; --s2:#199e70; --s3:#c98500; --s4:#008300; --s5:#9085e9; --mcd:#d95926;
  --other:#4a4a46; --tile:#242422;
}
*{box-sizing:border-box}
body{margin:0;background:var(--page);color:var(--ink);
  font:15px/1.5 system-ui,-apple-system,"Segoe UI",sans-serif;}
.wrap{max-width:1180px;margin:0 auto;padding:0 20px 64px}
header.top{position:sticky;top:0;z-index:20;background:var(--page);
  border-bottom:1px solid var(--grid);padding:14px 0 12px;margin-bottom:22px}
.top-inner{max-width:1180px;margin:0 auto;padding:0 20px;display:flex;flex-wrap:wrap;
  gap:12px 24px;align-items:center;justify-content:space-between}
.eyebrow{font-size:11px;letter-spacing:.14em;text-transform:uppercase;color:var(--muted);margin:0}
h1{font-size:21px;margin:2px 0 0;letter-spacing:-.01em}
h2{font-size:16px;margin:0 0 2px;letter-spacing:-.005em}
.sub{color:var(--ink2);font-size:13px;margin:2px 0 0}
.seg{display:inline-flex;background:var(--wash);border:1px solid var(--grid);
  border-radius:9px;padding:3px;gap:2px;flex-wrap:wrap}
.seg button{border:0;background:transparent;color:var(--ink2);font:600 12.5px/1 system-ui,sans-serif;
  padding:7px 13px;border-radius:6px;cursor:pointer;white-space:nowrap}
.seg button:hover{color:var(--ink)}
.seg button:focus-visible{outline:2px solid var(--accent);outline-offset:1px}
.seg button.on{background:var(--card);color:var(--ink);box-shadow:0 1px 2px rgba(0,0,0,.12)}
.controls{display:flex;gap:14px;flex-wrap:wrap;align-items:center}
.ctl-label{font-size:11px;letter-spacing:.1em;text-transform:uppercase;color:var(--muted);margin-right:6px}
.narrative{background:var(--wash);border:1px solid var(--grid);border-left:3px solid var(--accent);
  border-radius:8px;padding:12px 16px;margin:0 0 20px;color:var(--ink2);font-size:13.5px}
.narrative b{color:var(--ink)}
.tiles{display:grid;grid-template-columns:repeat(auto-fit,minmax(215px,1fr));gap:14px;margin-bottom:22px}
.tile{background:var(--tile);border:1px solid var(--grid);border-radius:10px;padding:16px 18px 14px}
.tile .v{font-size:30px;font-weight:700;letter-spacing:-.02em;color:var(--accent-ink)}
.tile.mcd .v{color:var(--mcd)}
.tile .l{font-size:12.5px;font-weight:600;margin-top:2px}
.tile .n{font-size:11.5px;color:var(--muted);margin-top:2px;font-variant-numeric:tabular-nums}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-bottom:16px}
@media(max-width:880px){.grid2{grid-template-columns:1fr}}
.card{background:var(--card);border:1px solid var(--grid);border-radius:12px;padding:18px 20px 14px}
.card .hd{margin-bottom:10px}
svg text{font:12px system-ui,sans-serif;fill:var(--ink)}
svg .lab{fill:var(--ink2)}
svg .val{font-variant-numeric:tabular-nums}
svg .mut{fill:var(--muted);font-size:11px}
svg .gline{stroke:var(--grid);stroke-width:1}
svg .base{stroke:var(--line)}
.legend{display:flex;flex-wrap:wrap;gap:6px 16px;margin:2px 0 10px}
.legend span{display:inline-flex;align-items:center;gap:6px;font-size:12px;color:var(--ink2)}
.legend i{width:11px;height:11px;border-radius:3px;display:inline-block}
table{border-collapse:collapse;width:100%;font-size:13px;font-variant-numeric:tabular-nums}
th{font-size:11px;letter-spacing:.07em;text-transform:uppercase;color:var(--muted);
  text-align:right;padding:7px 10px;border-bottom:1px solid var(--line);font-weight:600}
th:first-child,td:first-child{text-align:left}
td{padding:7px 10px;border-bottom:1px solid var(--grid);text-align:right;color:var(--ink)}
tr.tot td{font-weight:700;border-top:2px solid var(--line)}
tr.cur td{background:var(--wash)}
.scroll{overflow-x:auto}
details{border:1px solid var(--grid);border-radius:12px;background:var(--card);
  padding:0;margin-bottom:16px}
details summary{cursor:pointer;padding:14px 20px;font-weight:600;font-size:14px;list-style:none;
  display:flex;justify-content:space-between;align-items:center}
details summary::after{content:"+";color:var(--muted);font-size:18px}
details[open] summary::after{content:"–"}
details .body{padding:0 20px 16px}
details summary:focus-visible{outline:2px solid var(--accent);outline-offset:-2px}
td.over{border-left:3px solid var(--accent)}
.src{font-size:11.5px;color:var(--muted);max-width:560px;text-align:left}
.foot{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:20px;
  border-top:1px solid var(--grid);padding-top:20px;color:var(--ink2);font-size:13px}
.foot h3{font-size:12px;letter-spacing:.1em;text-transform:uppercase;color:var(--muted);margin:0 0 8px}
.foot ul{margin:0;padding-left:18px}
.foot li{margin-bottom:5px}
.foot a{color:var(--accent-ink)}
.stamp{color:var(--muted);font-size:12px;margin:26px 0 0}
#tip{position:fixed;pointer-events:none;background:var(--ink);color:var(--page);
  font:12px/1.4 system-ui,sans-serif;padding:7px 10px;border-radius:7px;display:none;z-index:50;
  max-width:260px}
#tip b{display:block}
@media (prefers-reduced-motion: no-preference){
  .seg button, .tile{transition:background .12s ease}
}
</style>

<header class="top"><div class="top-inner">
  <div>
    <p class="eyebrow">Market sizing · ex-alcohol · AUD billions</p>
    <h1>Australian Food Distribution Market</h1>
    <p class="sub" id="fyline"></p>
  </div>
  <div class="controls">
    <span><span class="ctl-label">Version</span><span class="seg" id="verseg" role="tablist"></span></span>
    <span><span class="ctl-label">Scenario</span><span class="seg" id="scenseg" role="tablist"></span></span>
  </div>
</div></header>

<div class="wrap">
  <div class="narrative" id="narrative"></div>
  <div class="tiles" id="tiles"></div>

  <div class="grid2">
    <div class="card"><div class="hd"><h2>Market size by channel</h2>
      <p class="sub">Demand-side build — distributor revenue per channel</p></div>
      <div id="chChannels"></div></div>
    <div class="card"><div class="hd"><h2>Scenario range</h2>
      <p class="sub">Midpoint of demand &amp; supply builds — bear / base / bull</p></div>
      <div id="chScen"></div>
      <div class="hd" style="margin-top:14px"><h2>Version comparison</h2>
      <p class="sub">Base-case midpoints across all versions</p></div>
      <div class="scroll" id="cmpTable"></div></div>
    <div class="card"><div class="hd"><h2>Estimated market shares</h2>
      <p class="sub">Share of the demand-side build incl. McDonald's</p></div>
      <div id="chShares"></div></div>
    <div class="card"><div class="hd"><h2>Distributor mix by segment</h2>
      <p class="sub">Estimated revenue by segment group</p></div>
      <div class="legend" id="segLegend"></div>
      <div id="chSegs"></div></div>
  </div>

  <div class="card" style="margin-bottom:16px"><div class="hd">
    <h2>Distributor × segment matrix</h2>
    <p class="sub">AUD bn — segment mixes are estimates; buying groups counted as one network each</p></div>
    <div class="scroll" id="matrix"></div></div>

  <details><summary>Assumptions — every input with source &amp; rationale</summary>
    <div class="body scroll" id="assump"></div></details>

  <details><summary>Method, scope &amp; caveats</summary><div class="body">
    <div class="foot" style="border:0;padding-top:4px">
      <div><h3>Method</h3><p>Two independent builds, triangulated. <b>Demand side:</b> nine channels — spend → strip GST &amp; alcohol → food COGS % → % purchased via distributors. <b>Supply side:</b> distributor revenue roll-up plus the unaligned long tail, less overlap. The headline is the midpoint. McDonald's is a closed channel (100% Martin Brower); the excluding-McDonald's figure removes it from both builds.</p></div>
      <div><h3>Scope</h3><p><b>In:</b> distribution of food &amp; non-alcoholic beverages to cafés, restaurants, QSR incl. McDonald's, pubs, clubs, hotels, petrol &amp; convenience, catering/stadiums, hospitals, aged care, prisons, defence, schools, government. <b>Out:</b> alcohol; supermarket retail supply; fuel &amp; tobacco; vertically integrated self-supply.</p></div>
      <div><h3>Caveats</h3><p>FY26 full-year accounts were unpublished at build — anchors are FY25 actuals rolled forward on partial-year data. Private-company revenues are estimates; PFD ($3.4bn) is owner market intelligence. Bear/bull move all assumptions together — scenario bounds, not confidence intervals.</p></div>
    </div></div></details>

  <div class="foot">
    <div><h3>Key sources</h3><ul>
      <li><a href="https://www.rca.asn.au/homepage-news-gallery/australians-still-dining-out-what-the-latest-abs-data-tells-us-about-hospitality-spend">ABS hospitality turnover (via R&amp;CA)</a> · <a href="https://qsrmedia.com/news/australian-retail-spending-rises-51-in-april-despite-inflation-pressures">FY26 spend growth</a></li>
      <li><a href="https://www.ibisworld.com/australia/company/bidfood-australia-limited/1619/">IBISWorld company &amp; industry profiles</a></li>
      <li><a href="https://www.metcash.com/wp-content/uploads/2024/02/Metcash-announcement-Strategic-Acquisitions-and-Equity-Raise.pdf">Metcash ASX announcements / FY26 results</a></li>
      <li><a href="https://www.bidcorp-reports.com/results/interim-results-2026/financials.php">Bid Corp reporting</a> · <a href="https://www.accc.gov.au/media-release/accc-will-not-oppose-woolworths-acquiring-65-share-of-pfd">ACCC merger reviews</a></li>
      <li>IFDA member turnover (2020) · Statista · owner market intelligence (PFD/GYG, Bidfood QSR exit)</li>
    </ul></div>
    <div><h3>Versions</h3><ul id="verList"></ul></div>
    <div><h3>Updating this page</h3>
      <p>Generated from <code>build_model.py</code> in the Market-Sizing repository. When new data lands, assumptions are updated in the model, the dashboard is regenerated and redeployed — this link stays the same. The Excel workbook and PowerPoint report are produced from the identical model.</p></div>
  </div>
  <p class="stamp" id="stamp"></p>
</div>
<div id="tip"></div>

<script>
const D = __DATA__;
const state = { v: 0, s: "base" };
const $ = id => document.getElementById(id);
const fmt1 = v => "$" + v.toFixed(1) + "bn";
const fmt2 = v => v.toFixed(2);
const pct = (v, t) => (100 * v / t).toFixed(1) + "%";
const esc = s => s.replace(/&/g, "&amp;").replace(/</g, "&lt;");
const shortName = n => n.replace(" member distributors", " members").replace(" member warehouses", " members");
const SEGC = ["var(--s1)", "var(--s2)", "var(--s3)", "var(--s4)", "var(--s5)"];
const SCEN_LABEL = { low: "Bear", base: "Base", high: "Bull" };

function segButtons(elId, items, cur, onpick){
  $(elId).innerHTML = items.map((it,i) =>
    `<button role="tab" aria-selected="${i===cur}" class="${i===cur?"on":""}" data-i="${i}">${esc(it)}</button>`).join("");
  $(elId).querySelectorAll("button").forEach(b =>
    b.addEventListener("click", () => onpick(+b.dataset.i)));
}

// ---- generic horizontal bar SVG ----
function hbars(rows, {labelW=205, W=560, rowH=30, right=86, tipHead=""}={}){
  const max = Math.max(...rows.map(r=>r.v)) * 1.02;
  const bw = W - labelW - right, H = rows.length*rowH + 26;
  let g = "";
  [0.25,0.5,0.75,1].forEach(f=>{
    g += `<line class="gline" x1="${labelW+bw*f}" y1="4" x2="${labelW+bw*f}" y2="${H-22}"/>`;});
  rows.forEach((r,i)=>{
    const y = i*rowH+6, w = Math.max(2, bw*r.v/max);
    g += `<text class="lab" x="${labelW-8}" y="${y+13}" text-anchor="end">${esc(r.label)}</text>`
      + `<rect x="${labelW}" y="${y}" width="${w}" height="18" rx="3" fill="${r.c}"
           data-tip="<b>${esc(tipHead||r.label)}</b>${esc(r.tip||"")}"/>`
      + `<text class="val" x="${labelW+w+7}" y="${y+13.5}" font-size="12">${esc(r.vl)}</text>`;
  });
  g += `<line class="base" x1="${labelW}" y1="${H-20}" x2="${labelW+bw}" y2="${H-20}"/>`;
  return `<svg viewBox="0 0 ${W} ${H}" width="100%" role="img">${g}</svg>`;
}

function renderTiles(sc){
  $("tiles").innerHTML = `
  <div class="tile"><div class="v">${fmt1(sc.midIncl)}</div><div class="l">Market incl. McDonald's</div>
    <div class="n">demand ${fmt1(sc.demandIncl)} · supply ${fmt1(sc.supplyIncl)}</div></div>
  <div class="tile"><div class="v">${fmt1(sc.midExcl)}</div><div class="l">Market excl. McDonald's</div>
    <div class="n">demand ${fmt1(sc.demandExcl)} · supply ${fmt1(sc.supplyExcl)}</div></div>
  <div class="tile mcd"><div class="v">${fmt1(sc.mcd)}</div><div class="l">McDonald's carve-out</div>
    <div class="n">= Martin Brower throughput</div></div>
  <div class="tile"><div class="v">${fmt1(sc.addressable)}</div><div class="l">Addressable B2B pool</div>
    <div class="n">pre-distributor-share · PFD deck: $33.7bn F25</div></div>
  <div class="tile"><div class="v">${pct(sc.residual.reduce((a,b)=>a+b,0), sc.demandIncl)}</div>
    <div class="l">Unattributed long tail</div>
    <div class="n">600+ specialty &amp; regional providers</div></div>`;
}

function renderChannels(sc){
  const idx = sc.channels.map((v,i)=>i).sort((a,b)=>sc.channels[b]-sc.channels[a]);
  $("chChannels").innerHTML = hbars(idx.map(i=>({
    label: D.chShort[i], v: sc.channels[i], vl: fmt1(sc.channels[i]),
    c: i===D.mcdIdx ? "var(--mcd)" : "var(--s1)",
    tip: ` — ${fmt1(sc.channels[i])} (${pct(sc.channels[i], sc.demandIncl)} of demand build)`+
         (i===D.mcdIdx ? " · dedicated channel" : "")
  })), {rowH:31});
}

function renderScen(ver){
  const rows = [["Including McDonald's","midIncl"],["Excluding McDonald's","midExcl"]];
  const lo=17, hi=35, W=560, bx=190, bw=W-bx-30;
  const x = v => bx + bw*(v-lo)/(hi-lo);
  let g = "";
  [18,22,26,30,34].forEach(t=>{
    g += `<line class="gline" x1="${x(t)}" y1="6" x2="${x(t)}" y2="118"/>
          <text class="mut" x="${x(t)}" y="132" text-anchor="middle">${t}</text>`;});
  rows.forEach((r,i)=>{
    const y = 34+i*52;
    const l = ver.scen.low[r[1]], b = ver.scen.base[r[1]], h = ver.scen.high[r[1]];
    g += `<text class="lab" x="${bx-10}" y="${y+4}" text-anchor="end">${r[0]}</text>
      <line x1="${x(l)}" y1="${y}" x2="${x(h)}" y2="${y}" stroke="var(--s1)" stroke-width="6" opacity="0.35"/>
      <line x1="${x(l)}" y1="${y-7}" x2="${x(l)}" y2="${y+7}" stroke="var(--s1)" stroke-width="2.5"/>
      <line x1="${x(h)}" y1="${y-7}" x2="${x(h)}" y2="${y+7}" stroke="var(--s1)" stroke-width="2.5"/>
      <circle cx="${x(b)}" cy="${y}" r="7" fill="var(--s1)" stroke="var(--card)" stroke-width="2"
        data-tip="<b>${r[0]}</b>bear ${fmt1(l)} · base ${fmt1(b)} · bull ${fmt1(h)}"/>
      <text class="val" x="${x(l)-8}" y="${y+4}" text-anchor="end" font-size="11.5">${l.toFixed(1)}</text>
      <text class="val" x="${x(h)+8}" y="${y+4}" font-size="11.5">${h.toFixed(1)}</text>
      <text class="val" x="${x(b)}" y="${y-14}" text-anchor="middle" font-weight="700">${fmt1(b)}</text>`;
  });
  $("chScen").innerHTML = `<svg viewBox="0 0 ${W} 140" width="100%" role="img">${g}</svg>`;
}

function renderShares(sc){
  const rows = sc.shares.map(s=>({label: shortName(s.name), v: s.total, other:false}));
  rows.push({label:"All other distributors", v: sc.residual.reduce((a,b)=>a+b,0), other:true});
  rows.sort((a,b)=>b.v-a.v);
  $("chShares").innerHTML = hbars(rows.map(r=>({
    label:r.label, v:r.v, vl:`${fmt1(r.v)} · ${pct(r.v, sc.demandIncl)}`,
    c: r.other ? "var(--other)" : "var(--s1)",
    tip:` — ${fmt1(r.v)} (${pct(r.v, sc.demandIncl)})`
  })), {rowH:31, right:118});
}

function renderSegs(sc){
  $("segLegend").innerHTML = D.segGroups.map((g,i)=>
    `<span><i style="background:${SEGC[i]}"></i>${esc(g.name)}</span>`).join("");
  const dist = sc.shares.slice().sort((a,b)=>b.total-a.total);
  const labelW=205, W=560, rowH=31, bw=W-labelW-72;
  const max = Math.max(...dist.map(d=>d.total))*1.02;
  let g = "", H = dist.length*rowH+8;
  dist.forEach((d,i)=>{
    const y=i*rowH+6; let xx=labelW;
    g += `<text class="lab" x="${labelW-8}" y="${y+13}" text-anchor="end">${esc(shortName(d.name))}</text>`;
    D.segGroups.forEach((sg,si)=>{
      const v = sg.idxs.reduce((a,ix)=>a+d.vals[ix],0);
      if(v<=0.001) return;
      const w = bw*v/max;
      g += `<rect x="${xx}" y="${y}" width="${Math.max(w-1.5,1)}" height="18" rx="2.5" fill="${SEGC[si]}"
        data-tip="<b>${esc(shortName(d.name))}</b>${esc(sg.name)}: ${fmt1(v)} of ${fmt1(d.total)}"/>`;
      xx += w;
    });
    g += `<text class="val" x="${xx+6}" y="${y+13.5}" font-size="12">${fmt1(d.total)}</text>`;
  });
  $("chSegs").innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="100%" role="img">${g}</svg>`;
}

function renderCmp(){
  const rows = D.versions.map((v,i)=>{
    const b=v.scen.base, c=D.versions[0].scen.base;
    const d = b.midIncl - c.midIncl;
    return `<tr class="${i===state.v?"cur":""}"><td>${esc(v.name)}</td>
      <td>${fmt1(b.midIncl)}</td><td>${fmt1(b.midExcl)}</td>
      <td>${i? (d>=0?"+":"")+d.toFixed(1) : "—"}</td></tr>`;}).join("");
  $("cmpTable").innerHTML = `<table><thead><tr><th>Version</th><th>Incl. McD</th>
    <th>Excl. McD</th><th>Δ vs central</th></tr></thead><tbody>${rows}</tbody></table>`;
}

function renderMatrix(sc){
  const head = `<tr><th>Distributor</th>${D.chCols.map(c=>`<th>${c}</th>`).join("")}
    <th>Total</th><th>Share</th></tr>`;
  let rows = sc.shares.map(s=>`<tr><td>${esc(shortName(s.name))}</td>
    ${s.vals.map(v=>`<td>${v>0.004?fmt2(v):"–"}</td>`).join("")}
    <td><b>${fmt2(s.total)}</b></td><td>${pct(s.total, sc.demandIncl)}</td></tr>`).join("");
  const resT = sc.residual.reduce((a,b)=>a+b,0);
  rows += `<tr><td>All other distributors</td>${sc.residual.map(v=>`<td>${fmt2(v)}</td>`).join("")}
    <td><b>${fmt2(resT)}</b></td><td>${pct(resT, sc.demandIncl)}</td></tr>`;
  rows += `<tr class="tot"><td>Total market</td>${sc.chTotals.map(v=>`<td>${fmt2(v)}</td>`).join("")}
    <td>${fmt2(sc.demandIncl)}</td><td>100%</td></tr>`;
  $("matrix").innerHTML = `<table>${head}${rows}</table>`;
}

function renderAssump(ver){
  let last="", out=`<table><thead><tr><th>Assumption</th><th>Unit</th><th>Bear</th>
    <th>Base</th><th>Bull</th><th class="src" style="text-transform:none;letter-spacing:0">Source / rationale</th></tr></thead><tbody>`;
  ver.assumptions.forEach(a=>{
    if(a.section!==last){ last=a.section;
      out+=`<tr><td colspan="6" style="font-weight:700;background:var(--wash)">${esc(a.section)}</td></tr>`;}
    const f = v => a.unit==="%" ? (100*v).toFixed(0)+"%" : v.toFixed(2);
    out+=`<tr><td class="${a.over?"over":""}">${esc(a.label)}${a.over?" <b style='color:var(--accent-ink)'>· variant override</b>":""}</td>
      <td>${a.unit}</td><td>${f(a.low)}</td><td>${f(a.base)}</td><td>${f(a.high)}</td>
      <td class="src">${esc(a.source)}</td></tr>`;
  });
  $("assump").innerHTML = out + "</tbody></table>";
}

function render(){
  const ver = D.versions[state.v], sc = ver.scen[state.s];
  $("fyline").textContent = D.fy + " · " + SCEN_LABEL[state.s] + " scenario";
  $("narrative").innerHTML = `<b>${esc(ver.title)}.</b> ${esc(ver.narrative)}`;
  segButtons("verseg", D.versions.map(v=>v.name), state.v, i=>{state.v=i; render();});
  segButtons("scenseg", ["Bear","Base","Bull"], ["low","base","high"].indexOf(state.s),
    i=>{state.s=["low","base","high"][i]; render();});
  renderTiles(sc); renderChannels(sc); renderScen(ver); renderShares(sc);
  renderSegs(sc); renderCmp(); renderMatrix(sc); renderAssump(ver);
  $("verList").innerHTML = D.versions.map(v=>`<li><b>${esc(v.name)}</b> — ${esc(v.title)}</li>`).join("");
  $("stamp").textContent = `Data generated ${D.generated} from the market model · ` +
    `figures are estimates — see assumptions for provenance.`;
}

// tooltip
const tip = $("tip");
document.addEventListener("mousemove", e=>{
  const t = e.target.closest("[data-tip]");
  if(t){ tip.innerHTML = t.dataset.tip; tip.style.display="block";
    const w = tip.offsetWidth;
    tip.style.left = Math.min(e.clientX+14, innerWidth-w-10)+"px";
    tip.style.top = (e.clientY+16)+"px";
  } else tip.style.display="none";
});

render();
</script>
"""


if __name__ == "__main__":
    payload = build_payload()
    html = TEMPLATE.replace("__DATA__", json.dumps(payload))
    OUT_HTML.parent.mkdir(exist_ok=True)
    OUT_HTML.write_text(html)
    kb = OUT_HTML.stat().st_size / 1024
    print(f"Dashboard written to {OUT_HTML} ({kb:.0f} KB, "
          f"{len(payload['versions'])} versions)")
