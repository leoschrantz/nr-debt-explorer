const MODE = "__MODE__";            // "file" = standalone HTML file, "hosted" = Claude-hosted page, "web" = ordinary website (GitHub Pages)
const STORE = MODE==="hosted" || MODE==="web";   // these two may keep "saved in this browser" scenarios
const INIT = __STATE__;             // a scenario baked in by "Save as a file" (or null)
const TPLB64 = "__TPLB64__";
const YEARS = DATA.existing.years;
const NY = YEARS.length;
const $ = id => document.getElementById(id);
let A, PROJS;
function reset(){ A = JSON.parse(JSON.stringify(DATA.assumptions)); PROJS = JSON.parse(JSON.stringify(DATA.projects)); }
reset();

const esc = s => String(s==null?'':s).replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/'/g,'&#39;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const fmt$ = v => (v<0?"-$":"$") + Math.round(Math.abs(v)).toLocaleString("en-US");
const fmtM = v => (v<0?"-$":"$") + (Math.abs(v)/1e6).toFixed(Math.abs(v)>=9.95e6?0:1) + "M";
const fmtPct = v => (v*100).toFixed(1) + "%";
const signed = (v, f) => (v>0?"+":(v<0?"−":"±")) + f(Math.abs(v));

// ---------- engine (mirrors the Excel workbook) ----------
function projCalc(p){
  const yrs = Math.max(0, (p.start-1) - p.basis);
  const escL = Math.round(p.land * Math.pow(1+A.landEsc, yrs));
  const escB = Math.round(p.bldg * Math.pow(1+A.bldgEsc, yrs));
  const escT = escL + escB;
  const borrowed = Math.max(0, Math.round(escT*(1-(p.grants||0))) - (p.cash||0) - (p.landSale||0));
  return {yrs, escL, escB, escT, borrowed};
}
function amortize(p, borrowed){
  const ds = new Array(NY).fill(0), pr = new Array(NY).fill(0), iv = new Array(NY).fill(0);
  const term = Math.round(p.term||0);
  if (!p.on || borrowed <= 0 || term < 1) return {ds, pr, iv, totI: 0};
  const defer = Math.min(Math.max(0, Math.round(p.defer||0)), term-1);
  const n = term - defer;
  let bal = 0, pay = 0;
  if (p.structure === "LPay"){
    const r = p.rate;
    pay = r > 0 ? Math.round(borrowed * r / (1 - Math.pow(1+r, -n))) : Math.round(borrowed / n);
  }
  if (p.start < YEARS[0]) return {ds, pr, iv, totI: 0};      // same as the workbook: the grid starts at FY2026
  bal = borrowed; let totI = 0;
  for (let t=0;t<term;t++){                                   // walk the whole life, even past the last year shown
    const y = p.start + t, i = y - YEARS[0];
    const interest = Math.round(bal * p.rate);
    let principal;
    if (t < defer) principal = 0;
    else if (t === term - 1) principal = bal;
    else if (p.structure === "LPay") principal = pay - interest;
    else principal = Math.round(borrowed / n);
    totI += interest;
    if (i < NY){ pr[i]=principal; iv[i]=interest; ds[i]=principal+interest; }
    bal -= principal;
  }
  return {ds, pr, iv, totI};
}
function cashPosition(totCash, totLand){
  const fcFloor = Math.round(A.fcFloorPct*A.gfRev), stFloor = Math.round(A.stabFloorPct*A.netRev), ciFloor = Math.round(A.cisfFloorPct*A.netRev);
  const fcAvail = Math.max(0, A.freeCash - fcFloor);
  const stAvail = Math.min(Math.max(0, A.stab - stFloor), Math.round(A.stab/3));
  const ciAvail = Math.max(0, A.cisf - ciFloor);
  const avail = fcAvail + stAvail + ciAvail;
  return {fcFloor, stFloor, ciFloor, fcAvail, stAvail, ciAvail, avail, headroom: avail - totCash, landLeft: A.landFund - totLand};
}
function scenario(){
  const ex = DATA.existing;
  const exExcl = YEARS.map((y,i)=> ex.exempt[i]+ex.ladder[i]+ex.burroughs[i]+ex.voke[i]);
  const exWL = ex.nonexempt.slice();
  const newExcl = new Array(NY).fill(0), newWL = new Array(NY).fill(0), cashUse = new Array(NY).fill(0);
  const per = [];
  let totBorrowed=0, totInterest=0, totCash=0, totLand=0;
  for (const p of PROJS){
    const c = projCalc(p);
    const am = amortize(p, c.borrowed);
    per.push({p, c, am});
    if (!p.on) continue;
    totBorrowed += c.borrowed; totInterest += am.totI; totCash += (p.cash||0); totLand += (p.landSale||0);
    for (let i=0;i<NY;i++){
      if (p.funding === "Excluded") newExcl[i]+=am.ds[i]; else newWL[i]+=am.ds[i];
      if (YEARS[i] >= p.start-1) cashUse[i]+= (p.cash||0) + (p.landSale||0);
    }
  }
  const rows = YEARS.map((y,i)=>{
    const totExcl = exExcl[i]+newExcl[i], totWLv = exWL[i]+newWL[i];
    const cap = Math.max(0, A.capBase - totExcl);
    return { y, exExcl:exExcl[i], exWL:exWL[i], newExcl:newExcl[i], newWL:newWL[i],
      totExcl, totWL:totWLv, total: totExcl+totWLv,
      taxRate: Math.round(totExcl/(A.av/1000)*100)/100,
      home: Math.round(totExcl/A.av*A.avgHome),            // unrounded rate × average home
      addRate: Math.round(newExcl[i]/(A.av/1000)*100)/100,
      addHome: Math.round(newExcl[i]/A.av*A.avgHome),
      pctRev: (totExcl+totWLv)/A.gfRev,
      wlPct: totWLv/A.netRev,
      capacity: cap,
      supportable: Math.round(cap/(1/A.capTerm + A.capRate)),
      cash: cashUse[i], foregone: Math.round(cashUse[i]*A.earnRate) };
  });
  return {rows, per, totBorrowed, totInterest, totCash, totLand, cashPos: cashPosition(totCash, totLand)};
}

// ---------- scenario codes: only what differs from the town defaults ----------
const NUMF = ['basis','land','bldg','grants','cash','landSale','start','term','rate','defer'];
const FIELDS = ['name','option','funding','structure','on'].concat(NUMF);
const CODE_PREFIX = "NR5-";
function cleanProj(o, base){
  const p = base ? JSON.parse(JSON.stringify(base)) :
    {name:"Custom project", option:"", basis:2026, land:0, bldg:0, grants:0, cash:0, landSale:0, funding:"Excluded", start:2029, term:25, rate:0.045, structure:"LP", on:false, src:"custom", defer:0};
  if (o && typeof o === 'object'){
    for (const f of NUMF) if (f in o){ const v = Number(o[f]); if (isFinite(v)) p[f] = v; }
    if ('name' in o) p.name = String(o.name).slice(0,80);
    if ('option' in o) p.option = String(o.option).slice(0,140);
    if (o.funding==="Excluded" || o.funding==="WithinLevy") p.funding = o.funding;
    if (o.structure==="LP" || o.structure==="LPay") p.structure = o.structure;
    if ('on' in o) p.on = !!o.on;
  }
  return p;
}
function stateDiff(){
  const d = {v:DATA.version, n:($('scenName').value||'').trim().slice(0,60), a:{}, p:{}, x:[], h:[]};
  for (const k in DATA.assumptions) if (A[k] !== DATA.assumptions[k]) d.a[k] = A[k];
  PROJS.forEach((p,i)=>{
    if (i < DATA.projects.length){
      const base = DATA.projects[i], o = {};
      for (const f of FIELDS) if ((p[f]||0) !== (base[f]||0)) o[f] = p[f];
      if (Object.keys(o).length) d.p[i] = o;
    } else { const o = {}; for (const f of FIELDS) o[f] = p[f]; d.x.push(o); }
  });
  d.h = Object.keys(SERIES_VIS).filter(k=>SERIES_VIS[k]===false);
  return d;
}
function applyDiff(d){
  if (!d || typeof d !== 'object') throw new Error('empty');
  reset();
  if (String(d.v) === '5.0'){ PROJS[1].on = true; PROJS[1].cash = 2000000; }   // version 5.0 opened with the Flush example switched on
  if (d.a && typeof d.a === 'object') for (const k in DATA.assumptions) if (k in d.a){ const v = Number(d.a[k]); if (isFinite(v)) A[k] = v; }
  if (d.p && typeof d.p === 'object') for (const i in d.p){ const idx = Number(i); if (Number.isInteger(idx) && idx>=0 && idx<PROJS.length) PROJS[idx] = cleanProj(d.p[i], PROJS[idx]); }
  if (Array.isArray(d.x)) d.x.slice(0,20).forEach(o=> PROJS.push(cleanProj(o, null)));
  for (const k in SERIES_VIS) delete SERIES_VIS[k];
  if (Array.isArray(d.h)) d.h.slice(0,60).forEach(k=>{ SERIES_VIS[String(k)] = false; });
  $('scenName').value = d.n ? String(d.n).slice(0,60) : '';
  return d;
}
const b64e = s => btoa(unescape(encodeURIComponent(s))).replace(/\+/g,'-').replace(/\//g,'_').replace(/=+$/,'');
const b64d = s => { s = s.replace(/-/g,'+').replace(/_/g,'/'); while (s.length%4) s += '='; return decodeURIComponent(escape(atob(s))); };
const makeCode = () => CODE_PREFIX + b64e(JSON.stringify(stateDiff())) + ".";   // the final dot marks the end of the code
function readCode(txt){
  const t = String(txt||'');
  // preferred: NR5-....  ending in a dot (line breaks inside the code are fine); fallback: no dot, take the unbroken run
  const m = t.match(/NR5-([A-Za-z0-9_\-\s]+)\./) || t.match(/NR5-([A-Za-z0-9_\-]+)/);
  if (!m) throw new Error('nocode');
  return JSON.parse(b64d(m[1].replace(/\s+/g,'')));
}

// ---------- rendering ----------
const SERIES_VIS = {};

// ---------- committee scenarios (scenarios.json) ----------
let COMMITTEE = [];
function specToDiff(s){
  if (s && typeof s.code === 'string') return readCode(s.code);
  const want = new Set((s && Array.isArray(s.projects) ? s.projects : []).map(Number));
  const d = {v: DATA.version, p: {}};
  DATA.projects.forEach((b,i)=>{ const on = want.has(i+1); if (on !== !!b.on) d.p[i] = {on}; });
  return d;
}
const sigOf = d => JSON.stringify([d.a, d.p, d.x]);
function withState(diff, fn){        // run fn against a scenario without disturbing what is on screen
  const keep = {A, PROJS, name: $('scenName').value, vis: Object.assign({}, SERIES_VIS)};
  try { applyDiff(diff); return fn(); }
  finally { A = keep.A; PROJS = keep.PROJS; $('scenName').value = keep.name; for (const k in SERIES_VIS) delete SERIES_VIS[k]; Object.assign(SERIES_VIS, keep.vis); }
}
function setCommittee(list){
  COMMITTEE = [];
  (Array.isArray(list) ? list : []).slice(0, 12).forEach(s=>{
    try {
      const diff = specToDiff(s);
      const r = withState(diff, ()=>{
        const S = scenario();
        const pk = S.rows.reduce((m,x)=> x.addHome>m.addHome?x:m, S.rows[0]);
        const pt = S.rows.reduce((m,x)=> x.total>m.total?x:m, S.rows[0]);
        return {sig: sigOf(stateDiff()), borrowed: S.totBorrowed, interest: S.totInterest, peakAdd: pk.addHome, peakY: pk.y, peakTotal: pt.total, peakTotalY: pt.y};
      });
      COMMITTEE.push(Object.assign({name: String(s.name||'Scenario').slice(0,60), note: String(s.note||'').slice(0,240), diff}, r));
    } catch(e){}
  });
  renderCommittee();
}
const m1 = v => '$' + (v/1e6).toFixed(1) + 'M';
function renderCommittee(){
  $('committeeBox').hidden = !COMMITTEE.length;
  if (!COMMITTEE.length) return;
  const now = sigOf(stateDiff());
  const act = COMMITTEE.findIndex(c=>c.sig===now);
  $('csTable').innerHTML = `<tr><th>Scenario</th><th>New borrowing</th><th>Peak added tax, avg home</th><th>Total interest</th><th>Peak total debt service</th></tr>` +
    COMMITTEE.map((c,i)=>`<tr class="${i===act?'act':''}"><td><button type="button" class="btn${i===act?' on':''}" data-cs="${i}" aria-pressed="${i===act}">${esc(c.name)}</button>${i===act?' <span class="pill">showing</span>':''}</td>
      <td>${c.borrowed?m1(c.borrowed):'—'}</td><td>${c.peakAdd?fmt$(c.peakAdd)+'/yr (FY'+c.peakY+')':'—'}</td><td>${c.interest?m1(c.interest):'—'}</td><td>${m1(c.peakTotal)} (FY${c.peakTotalY})</td></tr>`).join('');
  $('csNote').textContent = act>=0 ? COMMITTEE[act].note : 'You are looking at your own mix of projects or settings. Pick a committee scenario to go back to it.';
}
$('csTable').addEventListener('click', ev=>{
  const b = ev.target.closest('button[data-cs]'); if (!b) return;
  const c = COMMITTEE[+b.dataset.cs]; if (!c) return;
  applyDiff(c.diff); $('scenName').value = c.name;
  fillAssumptions(); update();
});
let PIN = null;
function shade(hex, t){ // t<0 mix toward black, t>0 toward white
  const h = hex.replace('#',''); const n = parseInt(h.length===3 ? h.split('').map(c=>c+c).join('') : h, 16);
  let r=(n>>16)&255, g=(n>>8)&255, b=n&255;
  const tgt = t<0 ? 0 : 255, a = Math.abs(t);
  r=Math.round(r+(tgt-r)*a); g=Math.round(g+(tgt-g)*a); b=Math.round(b+(tgt-b)*a);
  return '#'+((1<<24)+(r<<16)+(g<<8)+b).toString(16).slice(1);
}
const EX_COMPONENTS = [
  {k:'exMSHS', label:'MS/HS school (2015), excluded', arr:'mshs', t:-0.28},
  {k:'exChest', label:'Chestnut Bridge, excluded', arr:'chestnut', t:0},
  {k:'exOther', label:'Other exempt, excluded', arr:'otherEx', t:0.28},
  {k:'exLad', label:'Ladder truck (est.), excluded', arr:'ladder', t:0.46},
  {k:'exBur', label:'Burroughs Bridge (est.), excluded', arr:'burroughs', t:0.6},
  {k:'exVoke', label:'Voke share (est.), excluded', arr:'voke', t:0.72},
];
const WL_COMPONENTS = [
  {k:'wlDPW', label:'DPW, within levy', arr:'neDPW', t:-0.28},
  {k:'wlSCH', label:'Schools, within levy', arr:'neSCH', t:0},
  {k:'wlGG', label:'General govt, within levy', arr:'neGG', t:0.3},
  {k:'wlPS', label:'Public safety, within levy', arr:'nePS', t:0.52},
];
const PROJ_SLOT_VARS = ["--s3","--s4","--s5","--s6","--s7","--s8"];
function assignSlots(){
  const used = new Set(PROJS.filter(p=>p._slot!=null).map(p=>p._slot));
  for (const p of PROJS){
    if (p.on && p._slot==null){
      let s = -1;
      for (let i=0;i<PROJ_SLOT_VARS.length;i++){ if(!used.has(i)){ s=i; break; } }
      if (s===-1){ const v = PROJS.find(q=>!q.on && q._slot!=null); if (v){ s=v._slot; v._slot=null; used.delete(s);} }
      if (s!==-1){ p._slot=s; used.add(s); }
    }
  }
}
const cssv = name => getComputedStyle(document.documentElement).getPropertyValue(name).trim();
function buildSeries(S){
  assignSlots();
  const ex = DATA.existing;
  const b1 = cssv('--s1'), b2 = cssv('--s2');
  const ser = [];
  EX_COMPONENTS.forEach(c=> ser.push({k:c.k, label:c.label, fam:'exc', color:shade(b1,c.t), get:(ri)=>ex[c.arr][ri]||0}));
  WL_COMPONENTS.forEach(c=> ser.push({k:c.k, label:c.label, fam:'wl', color:shade(b2,c.t), get:(ri)=>ex[c.arr][ri]||0}));
  const on = PROJS.map((p,i)=>({p,i})).filter(x=>x.p.on);
  on.sort((a,b)=> a.p.funding===b.p.funding ? 0 : (a.p.funding==="Excluded" ? -1 : 1));
  const withSlot = on.filter(x=>x.p._slot!=null), noSlot = on.filter(x=>x.p._slot==null);
  for (const x of withSlot){
    const ds = S.per[x.i].am.ds;
    ser.push({k:"p"+x.i, label:x.p.name + (x.p.funding==="Excluded" ? "" : " (levy)"), fam:'new', color:cssv(PROJ_SLOT_VARS[x.p._slot]), get:(ri)=>ds[ri]});
  }
  if (noSlot.length){
    const arrs = noSlot.map(x=>S.per[x.i].am.ds);
    ser.push({k:"otherNew", label:"Other new projects ("+noSlot.length+")", fam:'new', color:cssv("--text-muted"), get:(ri)=>arrs.reduce((a,d)=>a+d[ri],0)});
  }
  return ser;
}
const tip = $("tip");
function showTip(html, ev){ tip.innerHTML=html; tip.style.display="block";
  const w = tip.offsetWidth, h = tip.offsetHeight;
  let x = ev.clientX+14, y = ev.clientY-h-10;
  if (x+w > innerWidth-8) x = Math.max(8, ev.clientX-w-14);
  if (y < 8) y = ev.clientY+16;
  tip.style.left=x+"px"; tip.style.top=y+"px"; }
function hideTip(){ tip.style.display="none"; }
const chartW = el => Math.max(el.clientWidth||860, 560);

function renderBar(rows){
  const S = LAST_S;
  const series = buildSeries(S);
  const vis = k => SERIES_VIS[k] !== false;
  const el = $("barChart");
  const W = chartW(el), H = 300, mL=52, mR=8, mT=10, mB=26;
  const pw = W-mL-mR, ph = H-mT-mB;
  const visTotal = ri => series.reduce((a,s)=> a + (vis(s.k) ? s.get(ri) : 0), 0);
  const maxV = Math.max(...rows.map((r,ri)=>visTotal(ri)), 1) * 1.06;
  const bw = pw/NY;
  let g = "";
  for (let s=0;s<=4;s++){
    const v = maxV*s/4, y = mT+ph - ph*s/4;
    g += `<line x1="${mL}" y1="${y}" x2="${W-mR}" y2="${y}" stroke="${cssv('--grid')}" stroke-width="1"/>`;
    g += `<text x="${mL-6}" y="${y+4}" font-size="10" text-anchor="end">${fmtM(v)}</text>`;
  }
  rows.forEach((r,ri)=>{
    const x = mL + ri*bw + bw*0.15, w = bw*0.7;
    let yCur = mT+ph, segs = "", topIdx = -1;
    series.forEach((s,si)=>{ if (vis(s.k) && s.get(ri)>0) topIdx = si; });
    series.forEach((s,si)=>{
      if (!vis(s.k)) return;
      const v = s.get(ri); if (v<=0) return;
      const hgt = ph * v/maxV;
      yCur -= hgt;
      segs += (si===topIdx && hgt>3)
        ? `<path d="M${x} ${yCur+hgt} L${x} ${yCur+3} Q${x} ${yCur} ${x+3} ${yCur} L${x+w-3} ${yCur} Q${x+w} ${yCur} ${x+w} ${yCur+3} L${x+w} ${yCur+hgt} Z" fill="${s.color}"/>`
        : `<rect x="${x}" y="${yCur}" width="${w}" height="${Math.max(hgt-(si===topIdx?0:1.5),0.5)}" fill="${s.color}"/>`;
    });
    g += `<g class="barg" data-i="${ri}">${segs}<rect x="${mL+ri*bw}" y="${mT}" width="${bw}" height="${ph}" fill="transparent"/></g>`;
    if (r.y % 5 === 0) g += `<text x="${mL+ri*bw+bw/2}" y="${H-8}" font-size="10" text-anchor="middle">${r.y}</text>`;
  });
  g += `<line x1="${mL}" y1="${mT+ph}" x2="${W-mR}" y2="${mT+ph}" stroke="${cssv('--border')}" stroke-width="1"/>`;
  el.innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="Stacked annual debt service by fiscal year">${g}</svg>`;
  el.querySelectorAll(".barg").forEach(n=>{
    n.addEventListener("mousemove", ev=>{
      const ri = +n.dataset.i, r = rows[ri];
      const rowsHtml = series.map(s=> (vis(s.k) && s.get(ri)>0)
        ? `<div class="r"><span class="k"><span class="swch" style="background:${s.color};width:9px;height:9px;border-radius:2px;display:inline-block"></span>${esc(s.label)}</span><b>${fmt$(s.get(ri))}</b></div>` : "").join("");
      const allOn = series.every(s=>vis(s.k));
      showTip(`<div class="t">FY${r.y}: ${allOn?"total":"shown"} ${fmt$(visTotal(ri))}${allOn?"":" · all-in "+fmt$(r.total)}</div>${rowsHtml}
        <div class="r" style="margin-top:4px"><span class="k">Tax rate impact (excluded)</span><b>$${r.taxRate.toFixed(2)}/1,000</b></div>
        <div class="r"><span class="k">Avg home, all excluded debt</span><b>${fmt$(r.home)}/yr</b></div>
        <div class="r"><span class="k">Avg home, added by new</span><b>${fmt$(r.addHome)}/yr</b></div>
        ${r.foregone?`<div class="r"><span class="k">Lost earnings on cash used</span><b>${fmt$(r.foregone)}/yr</b></div>`:""}`, ev);
    });
    n.addEventListener("mouseleave", hideTip);
  });
  const lg = $("barLegend");
  const famChip = (fam, label, color) => {
    const keys = series.filter(s=>s.fam===fam).map(s=>s.k);
    if (!keys.length) return '';
    const anyVis = keys.some(k=>vis(k));
    return `<button type="button" class="it${anyVis?'':' off'}" data-fam="${fam}" title="Hide or show the whole group" style="font-weight:600"><span class="swch" style="background:${color}"></span>${label}</button>`;
  };
  lg.innerHTML =
    famChip('exc','All existing excluded', cssv('--s1')) +
    famChip('wl','All existing within-levy', cssv('--s2')) +
    series.map(s=> `<button type="button" class="it${vis(s.k)?"":" off"}" data-k="${esc(s.k)}" title="Hide or show"><span class="swch" style="background:${s.color}"></span>${esc(s.label)}</button>`).join("");
  lg.querySelectorAll(".it").forEach(n=>{
    n.addEventListener("click", ()=>{
      if (n.dataset.fam){
        const keys = series.filter(s=>s.fam===n.dataset.fam).map(s=>s.k);
        const anyVis = keys.some(k=>vis(k));
        keys.forEach(k=>{ SERIES_VIS[k] = anyVis ? false : true; });
        if (!series.some(s=>vis(s.k))) keys.forEach(k=>{ SERIES_VIS[k] = true; });
        renderBar(rows); refreshCode(); return;
      }
      const k = n.dataset.k;
      if (vis(k) && series.filter(s=>vis(s.k)).length === 1) return;
      SERIES_VIS[k] = SERIES_VIS[k] === false ? true : false;
      renderBar(rows); refreshCode();
    });
  });
}

function renderLine(rows){
  const el = $('lineChart');
  const W = chartW(el), H = 220, mL=52, mR=8, mT=22, mB=26;
  const pw = W-mL-mR, ph = H-mT-mB;
  const maxV = Math.max(...rows.map(r=>r.addHome), ...(PIN?PIN.rows.map(r=>r.addHome):[0]), 10) * 1.15;
  const X = i => mL + pw*(i+0.5)/NY, Y = v => mT+ph - ph*v/maxV;
  let g = '';
  for (let s=0;s<=3;s++){
    const v = maxV*s/3, y = Y(v);
    g += `<line x1="${mL}" y1="${y}" x2="${W-mR}" y2="${y}" stroke="${cssv('--grid')}"/>`;
    g += `<text x="${mL-6}" y="${y+4}" font-size="10" text-anchor="end">$${Math.round(v).toLocaleString("en-US")}</text>`;
  }
  if (PIN) g += `<polyline points="${PIN.rows.map((r,i)=>`${X(i)},${Y(r.addHome)}`).join(' ')}" fill="none" stroke="${cssv('--text-muted')}" stroke-width="1.5" stroke-dasharray="5 4"/>`;
  const pts = rows.map((r,i)=>`${X(i)},${Y(r.addHome)}`).join(' ');
  g += `<polygon points="${X(0)},${Y(0)} ${pts} ${X(NY-1)},${Y(0)}" fill="${cssv('--s1')}" fill-opacity="0.10"/>`;
  g += `<polyline points="${pts}" fill="none" stroke="${cssv('--s1')}" stroke-width="2"/>`;
  rows.forEach((r,i)=>{
    if (r.y % 5 === 0) g += `<text x="${X(i)}" y="${H-8}" font-size="10" text-anchor="middle">${r.y}</text>`;
    g += `<rect class="pt" data-i="${i}" x="${X(i)-pw/NY/2}" y="${mT}" width="${pw/NY}" height="${ph}" fill="transparent"/>`;
  });
  const peak = rows.reduce((m,r)=> r.addHome>m.addHome?r:m, rows[0]);
  if (peak.addHome>0){
    const px = X(rows.indexOf(peak));
    const anchor = px < mL+90 ? 'start' : (px > W-mR-90 ? 'end' : 'middle');
    g += `<circle cx="${px}" cy="${Y(peak.addHome)}" r="4" fill="${cssv('--s1')}" stroke="${cssv('--card')}" stroke-width="2"/>`;
    g += `<text x="${px}" y="${Y(peak.addHome)-10}" font-size="11" text-anchor="${anchor}" font-weight="bold" style="fill:${cssv('--text-primary')}">peak ${fmt$(peak.addHome)} (FY${peak.y})</text>`;
  }
  g += `<line x1="${mL}" y1="${mT+ph}" x2="${W-mR}" y2="${mT+ph}" stroke="${cssv('--border')}"/>`;
  el.innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="Added annual tax on the average home by fiscal year">${g}</svg>`;
  $('lineLegend').innerHTML = PIN
    ? `<span class="it static"><span class="ln"></span>Current scenario</span><span class="it static"><span class="ln dash"></span>Pinned: ${esc(PIN.name)}</span>` : '';
  el.querySelectorAll('.pt').forEach(n=>{
    n.addEventListener('mousemove', ev=>{
      const i = +n.dataset.i, r = rows[i];
      showTip(`<div class="t">FY${r.y}</div>
        <div class="r"><span class="k">Added tax, avg home</span><b>${fmt$(r.addHome)}/yr</b></div>
        ${PIN?`<div class="r"><span class="k">Pinned scenario</span><b>${fmt$(PIN.rows[i].addHome)}/yr</b></div>`:''}
        <div class="r"><span class="k">Added rate</span><b>$${r.addRate.toFixed(2)}/1,000</b></div>
        <div class="r"><span class="k">New excluded debt service</span><b>${fmt$(r.newExcl)}</b></div>`, ev);
    });
    n.addEventListener('mouseleave', hideTip);
  });
}

function renderCliff(rows){
  const el = $('cliffChart');
  const W = chartW(el), H = 230, mL=52, mR=8, mT=14, mB=24;
  const pw=W-mL-mR, ph=H-mT-mB;
  const maxV = Math.max(...rows.map(r=>r.totExcl), ...(PIN?PIN.rows.map(r=>r.totExcl):[0]), A.capBase)*1.1;
  const X=i=>mL+pw*(i+0.5)/NY, Y=v=>mT+ph-ph*v/maxV;
  let g='';
  for(let s=0;s<=3;s++){ const v=maxV*s/3, y=Y(v);
    g+=`<line x1="${mL}" y1="${y}" x2="${W-mR}" y2="${y}" stroke="${cssv('--grid')}"/><text x="${mL-6}" y="${y+4}" font-size="10" text-anchor="end">${fmtM(v)}</text>`; }
  g+=`<line x1="${mL}" y1="${Y(A.capBase)}" x2="${W-mR}" y2="${Y(A.capBase)}" stroke="${cssv('--text-muted')}" stroke-width="1.5" stroke-dasharray="6 4"/>`;
  g+=`<text x="${W-mR-4}" y="${Y(A.capBase)-6}" font-size="10.5" text-anchor="end" font-weight="bold">baseline ${fmtM(A.capBase)}</text>`;
  if (PIN) g+=`<polyline points="${PIN.rows.map((r,i)=>`${X(i)},${Y(r.totExcl)}`).join(' ')}" fill="none" stroke="${cssv('--text-muted')}" stroke-width="1.5" stroke-dasharray="2 3"/>`;
  g+=`<polyline points="${rows.map((r,i)=>`${X(i)},${Y(r.totExcl)}`).join(' ')}" fill="none" stroke="${cssv('--s1')}" stroke-width="2"/>`;
  rows.forEach((r,i)=>{ if(r.y%5===0) g+=`<text x="${X(i)}" y="${H-6}" font-size="10" text-anchor="middle">${r.y}</text>`;
    g+=`<rect class="cpt" data-i="${i}" x="${X(i)-pw/NY/2}" y="${mT}" width="${pw/NY}" height="${ph}" fill="transparent"/>`; });
  g+=`<line x1="${mL}" y1="${mT+ph}" x2="${W-mR}" y2="${mT+ph}" stroke="${cssv('--border')}"/>`;
  el.innerHTML=`<svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="Excluded debt service against the baseline">${g}</svg>`;
  el.querySelectorAll('.cpt').forEach(n=>{
    n.addEventListener('mousemove',ev=>{ const i=+n.dataset.i, r=rows[i];
      showTip(`<div class="t">FY${r.y}</div>
        <div class="r"><span class="k">Total excluded debt service</span><b>${fmt$(r.totExcl)}</b></div>
        ${PIN?`<div class="r"><span class="k">Pinned scenario</span><b>${fmt$(PIN.rows[i].totExcl)}</b></div>`:''}
        <div class="r"><span class="k">Room under the baseline</span><b>${fmt$(r.capacity)}/yr</b></div>`,ev); });
    n.addEventListener('mouseleave',hideTip); });
}
function renderSeq(rows){
  const el = $('seqChart');
  $('seqNote').innerHTML =
    `If new debt <b>starts</b> in a given year, this is roughly how much the Town could borrow (level principal, ${A.capTerm} years at ${(A.capRate*100).toFixed(2)}%) while keeping total excluded debt service at or below the baseline, <b>after</b> the projects currently switched on. Planning approximation: the start year is the binding year while existing debt declines.`;
  const W = chartW(el), H = 210, mL=52, mR=8, mT=12, mB=24;
  const pw=W-mL-mR, ph=H-mT-mB;
  const maxV=Math.max(...rows.map(r=>r.supportable),1)*1.12;
  const bw=pw/NY;
  let g='';
  for(let s=0;s<=3;s++){ const v=maxV*s/3, y=mT+ph-ph*s/3;
    g+=`<line x1="${mL}" y1="${y}" x2="${W-mR}" y2="${y}" stroke="${cssv('--grid')}"/><text x="${mL-6}" y="${y+4}" font-size="10" text-anchor="end">${fmtM(v)}</text>`; }
  rows.forEach((r,i)=>{ const x=mL+i*bw+bw*0.18, w=bw*0.64;
    if(r.supportable>0){ const h=Math.max(ph*r.supportable/maxV, 3), y=mT+ph-h;
      g+=`<path d="M${x} ${y+h} L${x} ${y+2.5} Q${x} ${y} ${x+2.5} ${y} L${x+w-2.5} ${y} Q${x+w} ${y} ${x+w} ${y+2.5} L${x+w} ${y+h} Z" fill="${cssv('--s3')}"/>`; }
    g+=`<rect class="sq" data-i="${i}" x="${mL+i*bw}" y="${mT}" width="${bw}" height="${ph}" fill="transparent"/>`;
    if(r.y%5===0) g+=`<text x="${mL+i*bw+bw/2}" y="${H-6}" font-size="10" text-anchor="middle">${r.y}</text>`; });
  g+=`<line x1="${mL}" y1="${mT+ph}" x2="${W-mR}" y2="${mT+ph}" stroke="${cssv('--border')}"/>`;
  el.innerHTML=`<svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="Supportable borrowing by debt-start year">${g}</svg>`;
  el.querySelectorAll('.sq').forEach(n=>{
    n.addEventListener('mousemove',ev=>{ const r=rows[+n.dataset.i];
      showTip(`<div class="t">Debt starting FY${r.y}</div>
        <div class="r"><span class="k">Room under the baseline</span><b>${fmt$(r.capacity)}/yr</b></div>
        <div class="r"><span class="k">Supportable borrowing</span><b>${fmt$(r.supportable)}</b></div>`,ev); });
    n.addEventListener('mouseleave',hideTip); });
}
function summarize(S){
  const rows = S.rows;
  return { name: ($('scenName').value||'').trim() || 'earlier scenario',
    rows: rows.map(r=>({addHome:r.addHome, totExcl:r.totExcl})),
    totBorrowed:S.totBorrowed, totInterest:S.totInterest, peakAdd: Math.max(...rows.map(r=>r.addHome)) };
}
function renderTiles(S){
  const rows = S.rows, cp = S.cashPos;
  const peak = rows.reduce((m,r)=> r.addHome>m.addHome?r:m, rows[0]);
  const first = rows.find(r=>r.addHome>0);
  const peakPct = rows.reduce((m,r)=> r.pctRev>m.pctRev?r:m, rows[0]);
  const peakWL = rows.reduce((m,r)=> r.wlPct>m.wlPct?r:m, rows[0]);
  const pctCls = peakPct.pctRev>=0.10?'bad':(peakPct.pctRev>=0.08?'':'good');
  const vs = (cur, pin, f) => PIN ? ` · ${signed(cur-pin, f)} vs pinned` : '';
  const tiles = [
    {lab:"New borrowing (projects on)", val: fmtM(S.totBorrowed),
      det: ((S.totLand||S.totCash) ? [S.totCash?fmtM(S.totCash)+" cash":"", S.totLand?fmtM(S.totLand)+" land-sale fund":""].filter(Boolean).join(" + ")+" applied" : "no cash applied") + vs(S.totBorrowed, PIN&&PIN.totBorrowed, fmtM)},
    {lab:"Peak added tax, avg home", val: peak.addHome>0?fmt$(peak.addHome)+"/yr":"—",
      det: (peak.addHome>0?("FY"+peak.y+(first?", starts FY"+first.y:"")):"no excluded projects on") + vs(peak.addHome, PIN&&PIN.peakAdd, fmt$)},
    {lab:"Total interest, new debt", val: S.totInterest? fmtM(S.totInterest):"—", det:"over the life of the bonds" + vs(S.totInterest, PIN&&PIN.totInterest, fmtM)},
    {lab:"Peak debt service, % of revenues", val: fmtPct(peakPct.pctRev), det:"FY"+peakPct.y+" · common target 5–8%, ceiling 10%", cls:pctCls},
    {lab:"Within-levy debt vs 2.5% policy cap", val: (peakWL.wlPct*100).toFixed(2)+"%", det:"peak FY"+peakWL.y+" · cap "+fmt$(0.025*A.netRev)+"/yr", cls: peakWL.wlPct>0.025?'bad':'good'},
    {lab:"Cash left within policy", val: fmt$(cp.headroom), det: fmtM(cp.avail)+" available above the floors − "+fmtM(S.totCash)+" applied", cls: cp.headroom<0?'bad':'good'},
    {lab:"Land-sale fund left", val: fmt$(cp.landLeft), det: fmtM(A.landFund)+" balance − "+fmtM(S.totLand)+" applied", cls: cp.landLeft<0?'bad':''},
    {lab:"Lost earnings on cash used (peak)", val: fmt$(Math.max(...rows.map(r=>r.foregone)))+"/yr", det:"operating-budget cost of spending cash"},
    (()=>{ const c = rows.find(r=>r.y>=2036 && r.supportable>1000000);
      return c ? {lab:"Debt-cliff capacity opens", val: fmtM(c.supportable), det:"borrowable from FY"+c.y+" with no increase over the baseline ("+fmt$(c.capacity)+"/yr room)", cls:'good'}
               : {lab:"Debt-cliff capacity", val:"—", det:"no room under the baseline in FY2036 or later with this scenario"}; })(),
  ];
  $('tiles').innerHTML = tiles.map(t=>
    `<div class="tile ${t.cls||''}"><div class="lab">${t.lab}</div><div class="val">${t.val}</div><div class="det">${t.det||''}</div></div>`).join('');
  const warns = [];
  if (cp.headroom < 0) warns.push(`The projects switched on use ${fmt$(S.totCash)} of cash, which is ${fmt$(-cp.headroom)} more than the Town’s reserve policies leave available. Reduce the cash applied or revisit the floors in the cash section.`);
  if (cp.landLeft < 0) warns.push(`The projects switched on use ${fmt$(S.totLand)} from the land-sale fund, which is ${fmt$(-cp.landLeft)} more than its balance.`);
  const groups = {};
  PROJS.filter(p=>p.on).forEach(p=>{ (groups[p.name]=groups[p.name]||[]).push(p); });
  Object.entries(groups).forEach(([n,l])=>{ if(l.length>1) warns.push(`${l.length} options of “${esc(n)}” are on at once. They are alternatives, so switch on only one.`); });
  const breach = rows.filter(r=>r.wlPct > 0.025);
  if (breach.length){
    const pk = breach.reduce((m,r)=>r.wlPct>m.wlPct?r:m, breach[0]);
    warns.push(`Town policy: within-levy (non-exempt) debt service exceeds the adopted cap of 2.5% of Net Revenue (§5.10A) in ${breach.length} year${breach.length>1?'s':''}, peaking at ${(pk.wlPct*100).toFixed(2)}% (${fmt$(pk.totWL)}) in FY${pk.y}. The cap is about ${fmt$(0.025*A.netRev)} a year.`);
  }
  PROJS.filter(p=>p.on && (p.defer||0)>2).forEach(p=>warns.push(`“${esc(p.name)}”: ${p.defer} interest-only years is more than one bond issue allows (MGL c.44 §19 limits deferral to about 1–2 years). Treat it as an illustration of a note-financing runway, which is legal only with principal paydowns from year 3.`));
  PROJS.filter(p=>p.on && (p.start<YEARS[0] || p.start>YEARS[NY-1])).forEach(p=>warns.push(`“${esc(p.name)}”: debt start FY${p.start} is outside FY${YEARS[0]}–FY${YEARS[NY-1]}, so its payments are not counted.`));
  PROJS.filter(p=>p.on && p.start+Math.round(p.term||0)-1>YEARS[NY-1] && p.start<=YEARS[NY-1]).forEach(p=>warns.push(`“${esc(p.name)}”: payments run past FY${YEARS[NY-1]}, so the last years are not shown on the charts or table. Total interest still covers the full life.`));
  $('warns').innerHTML = warns.map(w=>`<div class="warnbox">${w}</div>`).join('');
  $('cashCalc').innerHTML = `<table class="cash">
    <tr><th>Source</th><th>Balance</th><th>Keep</th><th>Available</th></tr>
    <tr><td>Free cash</td><td>${fmt$(A.freeCash)}</td><td>${fmt$(cp.fcFloor)}</td><td>${fmt$(cp.fcAvail)}</td></tr>
    <tr><td>Stabilization</td><td>${fmt$(A.stab)}</td><td>${fmt$(cp.stFloor)}</td><td>${fmt$(cp.stAvail)}</td></tr>
    <tr><td>CISF</td><td>${fmt$(A.cisf)}</td><td>${fmt$(cp.ciFloor)}</td><td>${fmt$(cp.ciAvail)}</td></tr>
    <tr><td colspan="3">Cash available within policy</td><td>${fmt$(cp.avail)}</td></tr>
    <tr><td colspan="3">Cash applied on projects</td><td>${fmt$(S.totCash)}</td></tr>
    <tr class="tot"><td colspan="3">Cash left within policy</td><td style="color:${cp.headroom<0?'var(--bad)':'var(--good)'}">${fmt$(cp.headroom)}</td></tr>
    <tr><td colspan="3">Land-sale fund balance</td><td>${fmt$(A.landFund)}</td></tr>
    <tr><td colspan="3">Land-sale fund applied on projects</td><td>${fmt$(S.totLand)}</td></tr>
    <tr class="tot"><td colspan="3">Land-sale fund left</td><td style="color:${cp.landLeft<0?'var(--bad)':'var(--good)'}">${fmt$(cp.landLeft)}</td></tr></table>`;
}

function renderTable(rows){
  $('tvTable').innerHTML = `<tr><th>FY</th><th>Existing excluded</th><th>New excluded</th><th>Existing within-levy</th><th>New within-levy</th><th>Total debt service</th><th>Tax rate /$1,000</th><th>Avg home $/yr</th><th>Added $/yr (new)</th><th>% of revenues</th><th>Within-levy % of Net Revenue (cap 2.5%)</th><th>Cash &amp; land fund spent to date</th><th>Lost earnings</th><th>Room under baseline</th><th>Supportable borrowing</th></tr>` +
    rows.map(r=>`<tr><td>${r.y}</td><td>${fmt$(r.exExcl)}</td><td>${fmt$(r.newExcl)}</td><td>${fmt$(r.exWL)}</td><td>${fmt$(r.newWL)}</td><td><b>${fmt$(r.total)}</b></td><td>$${r.taxRate.toFixed(2)}</td><td>${fmt$(r.home)}</td><td>${fmt$(r.addHome)}</td><td>${(r.pctRev*100).toFixed(1)}%</td><td style="${r.wlPct>0.025?'color:var(--bad);font-weight:bold':''}">${(r.wlPct*100).toFixed(2)}%</td><td>${r.cash?fmt$(r.cash):"–"}</td><td>${r.foregone?fmt$(r.foregone):"–"}</td><td>${fmt$(r.capacity)}</td><td>${r.supportable?fmt$(r.supportable):"–"}</td></tr>`).join('');
}

function renderProjects(){
  const el = $('plist');
  el.innerHTML = '';
  PROJS.forEach((p,idx)=>{
    const c = projCalc(p);
    const am = amortize({...p, on:true}, c.borrowed);
    const firstDS = am.ds.find(v=>v>0)||0;
    const d = document.createElement('div');
    d.className = 'proj' + (p.on?' on':'') + (p._open?' open':'');
    const id = 'p'+idx+'_';
    d.innerHTML = `
      <div class="prow">
        <button type="button" class="sw" data-act="toggle" role="switch" aria-checked="${p.on?'true':'false'}" aria-label="Include ${esc(p.name)}, ${esc(p.option)}"></button>
        <button type="button" class="pname" data-act="open" aria-expanded="${p._open?'true':'false'}"><b>${esc(p.name)}</b><span>#${idx+1} · ${esc(p.option)}</span></button>
        <div class="chip">${fmtM(c.borrowed)}<br>${p.funding==="Excluded"?"excluded":"in levy"}</div>
      </div>
      <div class="pdetail">
        <div class="pgrid">
          <div style="grid-column:1/-1"><label for="${id}name">Project name</label><input id="${id}name" data-f="name" data-text="1" maxlength="80" value="${esc(p.name)}"></div>
          <div style="grid-column:1/-1"><label for="${id}option">Location / option description</label><input id="${id}option" data-f="option" data-text="1" maxlength="140" value="${esc(p.option)}"></div>
          <div><label for="${id}funding">Funding</label><select id="${id}funding" data-f="funding"><option value="Excluded"${p.funding==="Excluded"?" selected":""}>Excluded (2½ vote)</option><option value="WithinLevy"${p.funding==="WithinLevy"?" selected":""}>Within levy</option></select></div>
          <div><label for="${id}structure">Structure</label><select id="${id}structure" data-f="structure"><option value="LP"${p.structure==="LP"?" selected":""}>Level principal</option><option value="LPay"${p.structure==="LPay"?" selected":""}>Level payment</option></select></div>
          <div><label for="${id}start">Debt start FY</label><input id="${id}start" type="number" data-f="start" value="${p.start}"></div>
          <div><label for="${id}term">Term (yrs)</label><input id="${id}term" type="number" min="1" data-f="term" value="${p.term}"></div>
          <div><label for="${id}rate">Rate (%)</label><input id="${id}rate" type="number" step="0.05" data-f="rate" data-pct="1" value="${(p.rate*100).toFixed(2)}"></div>
          <div><label for="${id}defer">Interest-only years first</label><input id="${id}defer" type="number" min="0" data-f="defer" value="${p.defer||0}"></div>
          <div><label for="${id}grants">Grants (%)</label><input id="${id}grants" type="number" step="0.5" data-f="grants" data-pct="1" value="${((p.grants||0)*100).toFixed(1)}"></div>
          <div><label for="${id}basis">Cost basis year</label><input id="${id}basis" type="number" data-f="basis" value="${p.basis}"></div>
          <div><label for="${id}land">Land cost (basis $)</label><input id="${id}land" type="number" step="100000" data-f="land" value="${p.land}"></div>
          <div><label for="${id}bldg">Building cost (basis $)</label><input id="${id}bldg" type="number" step="100000" data-f="bldg" value="${p.bldg}"></div>
          <div><label for="${id}cash">Cash applied ($)</label><input id="${id}cash" type="number" step="100000" data-f="cash" value="${p.cash||0}"></div>
          <div><label for="${id}landSale">Land-sale fund applied ($)</label><input id="${id}landSale" type="number" step="100000" data-f="landSale" value="${p.landSale||0}"></div>
        </div>
        <div class="pcalc">Escalated ${c.yrs} yr${c.yrs===1?"":"s"} to <b>${fmt$(c.escT)}</b> · borrow <b>${fmt$(c.borrowed)}</b> · first-year payment <b>${fmt$(firstDS)}</b> · total interest <b>${fmt$(am.totI)}</b> · source [${esc(p.src||"custom")}]</div>
      </div>`;
    d.querySelector('[data-act="toggle"]').addEventListener('click', ()=>{ p.on=!p.on; update(); });
    d.querySelector('[data-act="open"]').addEventListener('click', ()=>{ p._open=!p._open; renderProjects(); });
    d.querySelectorAll('[data-f]').forEach(inp=>{
      inp.addEventListener('change', ()=>{
        const f = inp.dataset.f;
        let v;
        if (inp.tagName==="SELECT" || inp.dataset.text) v = inp.value;
        else { v = parseFloat(inp.value); if (inp.dataset.pct) v = v/100; if (!isFinite(v)) v = 0; if (f!=='rate' && f!=='grants') v = Math.max(0, v); }
        p[f] = v; update();
      });
    });
    el.appendChild(d);
  });
}

const fmtA = (inp, k) => inp.dataset.pct ? (A[k]*100).toFixed(2).replace(/\.00$/,'') : A[k].toLocaleString("en-US");
function fillAssumptions(){ document.querySelectorAll('[data-a]').forEach(inp=>{ inp.value = fmtA(inp, inp.dataset.a); }); }
function bindAssumptions(){
  document.querySelectorAll('[data-a]').forEach(inp=>{
    const k = inp.dataset.a;
    inp.addEventListener('change', ()=>{
      let v = parseFloat(String(inp.value).replace(/[,$%\s]/g,''));
      if (!isFinite(v)) v = DATA.assumptions[k] * (inp.dataset.pct?100:1);
      A[k] = inp.dataset.pct ? v/100 : v;
      if ((k==='av' || k==='gfRev' || k==='netRev' || k==='avgHome') && !(A[k] > 0)) A[k] = DATA.assumptions[k];
      inp.value = fmtA(inp, k);
      update();
    });
  });
}

let LAST_S = null;
function refreshCode(){ if (!$('sharePanel').hidden) $('codeOut').value = makeCode(); }
function update(keepProjects){
  const S = scenario();
  LAST_S = S;
  renderTiles(S);
  renderBar(S.rows);
  renderLine(S.rows);
  renderCliff(S.rows);
  renderSeq(S.rows);
  renderTable(S.rows);
  if (!keepProjects) renderProjects();
  renderCommittee();
  refreshCode();
}

// ---------- share, save, load ----------
function note(id, txt){ $(id).textContent = txt; }
$('shareBtn').addEventListener('click', ()=>{
  const pnl = $('sharePanel'); pnl.hidden = !pnl.hidden;
  $('shareBtn').setAttribute('aria-expanded', String(!pnl.hidden));
  $('shareBtn').classList.toggle('on', !pnl.hidden);
  note('copyMsg',''); note('loadMsg','');
  refreshCode(); renderSaves();
});
$('scenName').addEventListener('input', refreshCode);
$('copyBtn').addEventListener('click', ()=>{
  const ta = $('codeOut'); ta.value = makeCode();
  const fallback = ()=>{ ta.focus(); ta.select(); note('copyMsg','Code selected. Press Ctrl+C (or ⌘C) to copy it.'); };
  try { navigator.clipboard.writeText(ta.value).then(()=>note('copyMsg','Copied. Paste it into an email or text.'), fallback); }
  catch(e){ fallback(); }
});
function loadFromText(txt, msgId){
  try {
    const d = applyDiff(readCode(txt));
    fillAssumptions(); update();
    note(msgId, 'Loaded' + (d.n ? ' “'+String(d.n).slice(0,60)+'”' : '') + '.' + (String(d.v)!==String(DATA.version) ? ' Note: it was made with data version '+String(d.v).slice(0,8)+'; this page is version '+DATA.version+', so numbers may differ slightly.' : ''));
    return true;
  } catch(e){ note(msgId, 'That does not look like a scenario code. Codes start with NR5- and end with a dot; paste the whole thing.'); return false; }
}
$('loadBtn').addEventListener('click', ()=>{ if (loadFromText($('codeIn').value, 'loadMsg')) $('codeIn').value=''; });
/*FILE-ONLY*/
function saveScenarioFile(){
  const name = ($('scenName').value || 'untitled').trim();
  const json = JSON.stringify(stateDiff()).replace(/</g,'\\u003c');
  const tpl = decodeURIComponent(escape(atob(TPLB64)));
  const tS = '__ST' + 'ATE__', tT = '__TPL' + 'B64__';
  const out = tpl.split(tS).join(json).split(tT).join(TPLB64);
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([out], {type:'text/html'}));
  a.download = 'NR Debt Scenario - ' + (name.replace(/[^\w\- ]/g,'') || 'untitled') + '.html';
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(()=>URL.revokeObjectURL(a.href), 5000);
  note('copyMsg','File saved to your downloads. Email it to anyone; it opens with this scenario.');
}
$('saveBtn').addEventListener('click', saveScenarioFile);
/*END-FILE-ONLY*/
const SAVE_KEY = 'nr-debt-explorer-saves';
function readSaves(){ if (!STORE) return []; try { const v = JSON.parse(window.localStorage.getItem(SAVE_KEY)||'[]'); return Array.isArray(v) ? v.filter(s=>s && typeof s.code==='string').slice(0,30) : []; } catch(e){ return []; } }
function writeSaves(list){ try { window.localStorage.setItem(SAVE_KEY, JSON.stringify(list)); return true; } catch(e){ return false; } }
function renderSaves(){
  if (!STORE) return;
  const list = readSaves();
  $('savesBox').hidden = !list.length;
  $('saveList').innerHTML = list.map((s,i)=>`<li><span>${esc(s.name||'untitled')} · ${esc(s.at||'')}</span><button type="button" class="btn" data-load="${i}">Load</button><button type="button" class="btn" data-del="${i}">Remove</button></li>`).join('');
}
$('saveList').addEventListener('click', ev=>{
  const b = ev.target.closest('button'); if (!b) return;
  const list = readSaves();
  if (b.dataset.load != null){ const s = list[+b.dataset.load]; if (s) loadFromText(s.code, 'loadMsg'); }
  if (b.dataset.del != null){ list.splice(+b.dataset.del, 1); writeSaves(list); renderSaves(); }
});
$('browserSaveBtn').addEventListener('click', ()=>{
  const name = ($('scenName').value||'').trim() || 'untitled';
  const list = readSaves().filter(s=>s.name!==name);
  list.unshift({name, code: makeCode(), at: new Date().toLocaleDateString('en-US')});
  note('copyMsg', writeSaves(list.slice(0,30)) ? 'Saved in this browser as “'+name+'”. Only you can see it, on this device.' : 'This browser would not store it. Copy the code instead.');
  renderSaves();
});
$('saveBtn').hidden = MODE==='hosted';
$('browserSaveBtn').hidden = !STORE;
$('themeBtn').hidden = MODE==='hosted';

// ---- website only: the scenario travels inside the link itself ----
const makeLink = () => location.href.split('#')[0] + '#' + makeCode().replace(/\.$/, '');   // no final dot: email programs drop it from links
$('linkBtn').hidden = MODE!=='web';
$('dlBox').hidden = MODE!=='web';
if (MODE==='web'){
  $('copyBtn').classList.remove('primary');
  $('shareIntro').textContent = 'Name it, then copy the link and paste it into an email or text. Whoever opens the link sees exactly what you see. (The code does the same job if a link gets mangled.)';
  $('linkBtn').addEventListener('click', ()=>{
    const url = makeLink(), ta = $('codeOut');
    const fallback = ()=>{ ta.value = url; ta.focus(); ta.select(); note('copyMsg','Link selected. Press Ctrl+C (or ⌘C) to copy it.'); };
    try { navigator.clipboard.writeText(url).then(()=>note('copyMsg','Link copied. Paste it into an email or text.'), fallback); }
    catch(e){ fallback(); }
  });
}
function loadFromHash(){
  if (MODE!=='web' || !/NR5-/.test(location.hash)) return false;
  let h = location.hash.slice(1); try { h = decodeURIComponent(h); } catch(e){}
  const ok = loadFromText(h, 'loadMsg');
  const sub = $('subline'), old = $('hashNote'); if (old) old.remove();
  const b = document.createElement('b'); b.id = 'hashNote';
  b.textContent = ok ? 'Opened from a shared link' + ($('scenName').value ? ': “' + $('scenName').value + '”. ' : '. ') : 'The shared link was incomplete, so the town defaults are shown. ';
  sub.insertBefore(b, sub.firstChild);
  try { history.replaceState(null, '', location.href.split('#')[0]); } catch(e){}
  return ok;
}
window.addEventListener('hashchange', loadFromHash);

$('pinBtn').addEventListener('click', ()=>{
  PIN = PIN ? null : summarize(LAST_S);
  $('pinBtn').textContent = PIN ? 'Unpin comparison' : 'Pin to compare';
  $('pinBtn').classList.toggle('on', !!PIN);
  update(true);
});
$('themeBtn').addEventListener('click', ()=>{
  const r = document.documentElement;
  const dark = r.dataset.theme ? r.dataset.theme==='dark' : matchMedia('(prefers-color-scheme: dark)').matches;
  r.dataset.theme = dark ? 'light' : 'dark';
  update(true);
});
$('resetBtn').addEventListener('click', ()=>{
  reset(); for (const k in SERIES_VIS) delete SERIES_VIS[k];
  $('scenName').value = ''; note('copyMsg',''); note('loadMsg','');
  fillAssumptions(); update();
});
$('tableBtn').addEventListener('click', ()=>{
  const tv = $('tableView'), cv = $('chartsView');
  const show = tv.hidden;
  tv.hidden = !show; cv.hidden = show;
  $('tableBtn').textContent = show ? 'Chart view' : 'Table view';
  if (!show) update(true);
});
$('addBtn').addEventListener('click', ()=>{
  const p = cleanProj({name:"Custom project", option:"describe it", bldg:10000000, on:true}, null); p._open = true;
  PROJS.push(p); update();
});
let rz = 0;
window.addEventListener('resize', ()=>{ clearTimeout(rz); rz = setTimeout(()=>update(true), 120); });
try { matchMedia('(prefers-color-scheme: dark)').addEventListener('change', ()=>update(true)); } catch(e){}
try { new MutationObserver(()=>update(true)).observe(document.documentElement, {attributes:true, attributeFilter:['data-theme']}); } catch(e){}

bindAssumptions();
if (INIT){
  try {
    const d = applyDiff(INIT);
    const sub = $('subline'), b = document.createElement('b');
    b.textContent = 'Loaded scenario: “' + (d.n||'untitled') + '”. ';
    sub.insertBefore(b, sub.firstChild);
    sub.appendChild(document.createTextNode(' · “Reset all” returns to the Baseline (no new projects), not to this scenario.'));
  } catch(e){ reset(); }
}
fillAssumptions();
setCommittee(DATA.committee);
update();
loadFromHash();
if (MODE==='web'){     // the website reads the live list, so scenarios can be added on GitHub without rebuilding the page
  fetch('scenarios.json', {cache:'no-store'}).then(r=> r.ok ? r.json() : null)
    .then(j=>{ if (j && Array.isArray(j.scenarios)) setCommittee(j.scenarios); }).catch(()=>{});
}
