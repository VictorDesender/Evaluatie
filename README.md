[index.html](https://github.com/user-attachments/files/36315225/index.html)
# Evaluatie<!DOCTYPE html>
<html lang="nl">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Zwemgroei – groeirapporten LO</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
<style>
  :root{
    --navy:#0b3d5c; --blue:#1f7fb8; --sky:#e8f3fa; --ink:#1d2a33; --muted:#5d6f7b;
    --line:#d6e2ea; --bg:#f6f9fb; --ok:#1b7f5a; --warn:#b8550f; --radius:12px;
  }
  *{box-sizing:border-box}
  body{margin:0;font-family:system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;color:var(--ink);background:var(--bg);line-height:1.45}
  header.top{background:linear-gradient(120deg,var(--navy),var(--blue));color:#fff;padding:28px 20px 34px}
  header.top .wrap{max-width:1040px;margin:0 auto}
  header.top h1{margin:0 0 6px;font-size:28px;letter-spacing:-.3px}
  header.top p{margin:0;opacity:.9;max-width:720px}
  .privacy{display:inline-block;margin-top:12px;background:rgba(255,255,255,.15);padding:5px 11px;border-radius:999px;font-size:13px}
  main{max-width:1040px;margin:-18px auto 60px;padding:0 16px}
  section.card{background:#fff;border:1px solid var(--line);border-radius:var(--radius);padding:20px 22px;margin-bottom:16px;box-shadow:0 1px 2px rgba(11,61,92,.05)}
  h2{margin:0 0 4px;font-size:18px;display:flex;align-items:center;gap:10px}
  h2 .n{display:inline-grid;place-items:center;width:26px;height:26px;border-radius:50%;background:var(--sky);color:var(--navy);font-size:14px;font-weight:700}
  .sub{color:var(--muted);margin:0 0 14px;font-size:14px}
  .drop{border:2px dashed #9cc3db;border-radius:var(--radius);padding:26px;text-align:center;background:var(--sky);cursor:pointer;transition:.15s}
  .drop.over{background:#d4eaf7;border-color:var(--blue)}
  .drop strong{color:var(--navy)}
  .drop small{display:block;color:var(--muted);margin-top:4px}
  table{width:100%;border-collapse:collapse;font-size:14px}
  th,td{text-align:left;padding:8px 8px;border-bottom:1px solid var(--line);vertical-align:middle}
  th{font-size:12px;text-transform:uppercase;letter-spacing:.04em;color:var(--muted);font-weight:600}
  input[type=text],textarea,select{font:inherit;border:1px solid var(--line);border-radius:8px;padding:6px 8px;background:#fff;color:var(--ink);width:100%}
  textarea{min-height:64px;resize:vertical}
  input.sm{max-width:130px}
  label.f{display:block;font-size:13px;color:var(--muted);margin-bottom:4px}
  .grid{display:grid;grid-template-columns:1fr 1fr;gap:14px}
  .grid .full{grid-column:1/-1}
  @media (max-width:720px){.grid{grid-template-columns:1fr}}
  button{font:inherit;border:0;border-radius:9px;padding:9px 16px;cursor:pointer;background:var(--sky);color:var(--navy);font-weight:600}
  button.primary{background:var(--blue);color:#fff}
  button.primary:hover{background:var(--navy)}
  button.ghost{background:none;color:var(--muted);padding:4px 8px;font-weight:500}
  button.ghost:hover{color:#b3261e}
  button:disabled{opacity:.45;cursor:not-allowed}
  .row{display:flex;gap:10px;flex-wrap:wrap;align-items:center}
  .pill{display:inline-block;padding:2px 9px;border-radius:999px;font-size:12px;background:var(--sky);color:var(--navy);margin:1px 2px}
  .pill.warn{background:#fdeee3;color:var(--warn)}
  .pill.ok{background:#e3f4ec;color:var(--ok)}
  .msg{font-size:14px;padding:10px 12px;border-radius:9px;margin-top:12px}
  .msg.err{background:#fdecea;color:#8c1d18}
  .msg.info{background:#e3f4ec;color:#145c41}
  .empty{color:var(--muted);font-size:14px;padding:8px 0}
  .muted{color:var(--muted)}
  iframe#preview{width:100%;height:80vh;border:1px solid var(--line);border-radius:var(--radius);background:#eee;margin-top:14px;display:none}
  details summary{cursor:pointer;color:var(--navy);font-weight:600}
  details{margin-top:10px;font-size:14px}
  code{background:var(--sky);padding:1px 5px;border-radius:4px;font-size:13px}
  .students td.name{font-weight:600}
  .students input[type=text]{min-width:180px}
  .chk{width:18px;height:18px}
  footer{max-width:1040px;margin:0 auto 30px;padding:0 16px;color:var(--muted);font-size:13px}
</style>
</head>
<body>
<header class="top"><div class="wrap">
  <h1>🏊 Zwemgroei – groeirapporten</h1>
  <p>Laad de rubriek en de resultatenbestanden van één of meerdere schooljaren op. Je krijgt per leerling een groeirapport op één A4-pagina, klaar om af te drukken en mee te geven.</p>
  <span class="privacy">🔒 Alles gebeurt in je eigen browser. Er worden geen leerlinggegevens verstuurd.</span>
</div></header>

<main>
  <section class="card">
    <h2><span class="n">1</span>Bestanden opladen</h2>
    <p class="sub">Sleep hier de rubriek (bv. <code>LO-rubrics.xlsx</code>) en de resultaten van elk jaar (bv. <code>2026-12-14_Evaluatiesessie_resultaten.xlsx</code>). Je mag alles tegelijk opladen; de pagina herkent zelf welk bestand wat is.</p>
    <div class="drop" id="drop">
      <strong>Klik of sleep Excel-bestanden hierheen</strong>
      <small>.xlsx – meerdere bestanden tegelijk mag</small>
      <input type="file" id="fileInput" accept=".xlsx,.xls" multiple hidden>
    </div>
    <div id="loadMsg"></div>

    <h3 style="margin:20px 0 6px;font-size:15px">Rubrieken</h3>
    <div id="rubricList"></div>

    <h3 style="margin:20px 0 6px;font-size:15px">Resultaten per evaluatiemoment</h3>
    <p class="sub" style="margin-bottom:6px">Controleer het schooljaar en vul de klas in (bv. <em>3de leerjaar</em>). Het schooljaar wordt afgeleid uit de datum in de bestandsnaam.</p>
    <div id="datasetList"></div>
  </section>

  <section class="card">
    <h2><span class="n">2</span>Gegevens op het rapport</h2>
    <p class="sub">Deze gegevens komen bovenaan of onderaan elk rapport.</p>
    <div class="grid">
      <div><label class="f" for="school">Naam van de school</label><input type="text" id="school" placeholder="bv. VBS De Regenboog"></div>
      <div><label class="f" for="teacher">Leerkracht LO</label><input type="text" id="teacher" placeholder="bv. meester Pieter"></div>
      <div class="full"><label class="f" for="message">Boodschap voor alle leerlingen (optioneel)</label>
        <textarea id="message" placeholder="bv. Proficiat met je inzet tijdens de zwemlessen! Oefen gerust verder tijdens een vrije zwembeurt met je ouders."></textarea></div>
      <div class="full row">
        <label class="row" style="gap:6px"><input type="checkbox" id="showNext" class="chk" checked> Toon „Volgende stap” (beschrijving van het volgende niveau)</label>
        <label class="row" style="gap:6px"><input type="checkbox" id="showNoteBox" class="chk" checked> Toon vak voor opmerking</label>
      </div>
    </div>
  </section>

  <section class="card">
    <h2><span class="n">3</span>Leerlingen</h2>
    <p class="sub">Leerlingen worden over de jaren heen gekoppeld op naam. Staat een naam anders geschreven in een ander jaar (tikfout), koppel ze dan hieronder via „Zelfde leerling als…”. Een persoonlijke opmerking komt in het opmerkingsvak van het rapport.</p>
    <div class="row" style="margin-bottom:8px">
      <button id="selAll">Alles aanvinken</button><button id="selNone">Niets aanvinken</button>
      <span class="muted" id="studentCount"></span>
    </div>
    <div id="studentList"></div>
  </section>

  <section class="card">
    <h2><span class="n">4</span>PDF maken</h2>
    <p class="sub">Eén pagina per aangevinkte leerling, A4 staand. Bekijk eerst het voorbeeld, download daarna en druk af.</p>
    <div class="row">
      <button class="primary" id="btnPreview">👁 Voorbeeld</button>
      <button class="primary" id="btnDownload">⬇ Download PDF</button>
      <button id="btnClear" class="ghost" style="margin-left:auto">Alles wissen</button>
    </div>
    <iframe id="preview" title="Voorbeeld van de PDF"></iframe>

    <details>
      <summary>Hoe moeten de Excel-bestanden eruitzien?</summary>
      <p><b>Resultaten:</b> een blad met in de eerste kolom <code>Leerling</code>, optioneel een kolom <code>Afwezig</code> (Ja/Nee), en daarna één kolom per criterium met als titel <code>&lt;naam rubriek&gt; – &lt;criterium&gt;</code>. De score is een getal volgens de score-instellingen (standaard 3 = Uitstekend … 0 = Nog niet) of de naam van het niveau.</p>
      <p><b>Rubriek:</b> één blad per rubriek (de bladnaam is de naam van de rubriek). Eerste rij: de niveaus (Uitstekend, Goed, Voldoende, Nog niet). Daarna per rij een criterium met de beschrijving per niveau. Een blad <code>_Score-instellingen</code> bepaalt welke punten bij welk niveau horen.</p>
      <p>De gegevens worden bewaard in deze browser zodat je ze volgende keer terugvindt. Wil je de evolutie over meerdere jaren tonen op een andere computer, laad dan gewoon de resultatenbestanden van de vorige jaren opnieuw op.</p>
    </details>
  </section>
</main>
<footer>Zwemgroei • werkt volledig offline na het laden van de pagina • gegevens blijven op dit toestel</footer>

<script>
"use strict";
/* ---------------- Ingebouwde standaardrubriek ---------------- */
const BUILTIN_RUBRICS = {
  "evaluatie zwemmen": {
    builtin: true,
    levels: ["Uitstekend","Goed","Voldoende","Nog niet"],
    criteria: [
      {name:"Beentechniek schoolslag", desc:[
        "– Hielen naar de billen, voeten naar buiten gedraaid.\n– Beide benen tegelijk, trap rond en sluit de benen.\n– Gaat vlot en krachtig vooruit.",
        "– Juiste beweging met beide benen tegelijk.\n– Voeten niet altijd gedraaid of benen niet helemaal gesloten.\n– Gaat goed vooruit.",
        "– Beweging is herkenbaar, maar soms ongelijk (schaar) of knieën te ver onder de buik.\n– Gaat traag vooruit.",
        "– Geen schoolslagbeweging: fietst, trappelt of maakt een schaar.\n– Gaat amper vooruit."]},
      {name:"Uitblazen onder water tijdens schoolslag", desc:[
        "– Blaast bij elke slag rustig uit onder water (veel bellen).\n– Ademt kort in boven water.\n– Zwemt in een vlot ritme.",
        "– Blaast meestal uit onder water.\n– Hoofd blijft soms te lang boven water.",
        "– Gezicht gaat in het water, maar houdt vaak de adem in.\n– Blaast maar af en toe uit.",
        "– Houdt het hoofd boven water of durft het gezicht niet in het water.\n– Geen bellen."]},
      {name:"Pedalen op de rug (benen crawl)", desc:[
        "– Ligt plat met oren in het water en buik omhoog.\n– Benen bijna gestrekt, trap vanuit de heup, water ‘borrelt’ aan de voeten.\n– Rustig en gelijkmatig.",
        "– Ligt goed plat en trapt vanuit de heup.\n– Knieën komen soms boven water (fietsen).",
        "– Billen zakken, veel kniebuiging.\n– Komt wel vooruit, maar traag.",
        "– Kan niet plat liggen of zinkt weg.\n– Fietst onder water, komt niet vooruit."]}
    ],
    points: {0:{0:3,1:2,2:1,3:0},1:{0:3,1:2,2:1,3:0},2:{0:3,1:2,2:1,3:0}}
  }
};

/* ---------------- Toestand ---------------- */
const STORE_KEY = "zwemgroei_v1";
let state = { rubrics:{}, datasets:[], settings:{school:"",teacher:"",message:"",showNext:true,showNoteBox:true}, notes:{}, aliases:{}, deselected:{} };

function save(){ try{ localStorage.setItem(STORE_KEY, JSON.stringify(state)); }catch(e){} }
function load(){
  try{ const s = JSON.parse(localStorage.getItem(STORE_KEY)||"null"); if(s){ state = Object.assign(state, s); state.settings = Object.assign({school:"",teacher:"",message:"",showNext:true,showNoteBox:true}, s.settings||{}); } }catch(e){}
}
function allRubrics(){ return Object.assign({}, BUILTIN_RUBRICS, state.rubrics); }

/* ---------------- Hulpfuncties ---------------- */
const $ = s => document.querySelector(s);
const esc = s => String(s??"").replace(/[&<>"']/g, c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const norm = s => String(s??"").normalize("NFD").replace(/[̀-ͯ]/g,"").toLowerCase().replace(/\s+/g," ").trim();
const clean = s => String(s??"").replace(/\r/g,"").trim();
function uid(){ return Math.random().toString(36).slice(2,10); }

function schoolYearFromDate(d){
  const y = d.getFullYear(), m = d.getMonth(); // 0-based; schooljaar start 1 september
  return m >= 8 ? `${y}-${y+1}` : `${y-1}-${y}`;
}
function fmtDate(iso){
  if(!iso) return ""; const [y,m,d] = iso.split("-"); return `${+d}/${+m}/${y}`;
}
function splitHeader(h){
  const parts = String(h).split(/\s+[–—-]\s+/);
  if(parts.length >= 2) return { rubric: clean(parts[0]), criterion: clean(parts.slice(1).join(" – ")) };
  return { rubric: "", criterion: clean(h) };
}

/* ---------------- Excel inlezen ---------------- */
function readFile(file){
  return new Promise((res,rej)=>{ const r=new FileReader(); r.onload=e=>res(new Uint8Array(e.target.result)); r.onerror=rej; r.readAsArrayBuffer(file); });
}
function sheetRows(ws){ return XLSX.utils.sheet_to_json(ws,{header:1,defval:null,blankrows:false}); }

function looksLikeRubricSheet(rows){
  if(!rows.length) return false;
  const head = rows[0].slice(1).filter(v=>v!=null).map(norm);
  return head.length>=2 && (head.includes("uitstekend")||head.includes("nog niet")||head.includes("goed"));
}
function findResultsHeader(rows){
  for(let i=0;i<Math.min(rows.length,10);i++){
    const r = rows[i]||[];
    const idx = r.findIndex(v => norm(v)==="leerling" || norm(v)==="naam" || norm(v)==="leerlingen");
    if(idx>=0) return {row:i, nameCol:idx};
  }
  return null;
}

function parseRubricWorkbook(wb){
  const out = {};
  let scoreRows = null;
  wb.SheetNames.forEach(sn=>{
    const rows = sheetRows(wb.Sheets[sn]);
    if(norm(sn).startsWith("_score")){ scoreRows = rows; return; }
    if(!looksLikeRubricSheet(rows)) return;
    const levels = rows[0].slice(1).filter(v=>v!=null).map(clean);
    const criteria = [];
    rows.slice(1).forEach(r=>{
      if(!r || r[0]==null || clean(r[0])==="") return;
      criteria.push({ name: clean(r[0]), desc: levels.map((_,i)=>clean(r[i+1])) });
    });
    // standaardpunten: hoogste niveau = (n-1) ... laagste = 0
    const points = {};
    criteria.forEach((_,ci)=>{ points[ci]={}; levels.forEach((_,li)=>points[ci][li]=levels.length-1-li); });
    out[clean(sn)] = { levels, criteria, points };
  });
  if(scoreRows){
    scoreRows.slice(1).forEach(r=>{
      const name = clean(r[0]); const rub = out[name]; if(!rub) return;
      if(r[3]!=null && r[4]!=null && r[5]!=null){
        const ci=+r[3], li=+r[4]; if(!rub.points[ci]) rub.points[ci]={}; rub.points[ci][li]=+r[5];
      }
    });
  }
  return out;
}

function parseResultsWorkbook(wb, fileName, lastModified){
  for(const sn of wb.SheetNames){
    const rows = sheetRows(wb.Sheets[sn]);
    const h = findResultsHeader(rows); if(!h) continue;
    const header = rows[h.row];
    let absentCol = header.findIndex(v=>norm(v)==="afwezig");
    const columns = [];
    header.forEach((v,ci)=>{
      if(ci===h.nameCol || ci===absentCol || v==null || clean(v)==="") return;
      const {rubric, criterion} = splitHeader(v);
      columns.push({col:ci, rubric, criterion, key: norm(rubric)+"||"+norm(criterion)});
    });
    const students = [];
    rows.slice(h.row+1).forEach(r=>{
      const name = clean(r[h.nameCol]); if(!name) return;
      const absent = absentCol>=0 && ["ja","j","yes","x","1","true","afwezig"].includes(norm(r[absentCol]));
      const scores = {};
      columns.forEach(c=>{ const v=r[c.col]; if(v!=null && clean(v)!=="") scores[c.key]=v; });
      students.push({name, absent, scores});
    });
    const m = fileName.match(/(\d{4})[-_.](\d{2})[-_.](\d{2})/);
    let iso;
    if(m) iso = `${m[1]}-${m[2]}-${m[3]}`;
    else { const d=new Date(lastModified||Date.now()); iso = d.toISOString().slice(0,10); }
    const d = new Date(iso+"T12:00:00");
    return { id:uid(), fileName, date:iso, schoolYear: schoolYearFromDate(d), klas:"", columns:columns.map(({col,...c})=>c), students };
  }
  return null;
}

async function handleFiles(files){
  const msgs = [], errs = [];
  for(const f of files){
    try{
      const wb = XLSX.read(await readFile(f), {type:"array"});
      const isRubric = wb.SheetNames.some(sn=>norm(sn).startsWith("_score")) ||
        (wb.SheetNames.every(sn=>!findResultsHeader(sheetRows(wb.Sheets[sn]))) && wb.SheetNames.some(sn=>looksLikeRubricSheet(sheetRows(wb.Sheets[sn]))));
      if(isRubric){
        const rubs = parseRubricWorkbook(wb);
        const names = Object.keys(rubs);
        if(!names.length){ errs.push(`${f.name}: geen rubriek gevonden.`); continue; }
        Object.assign(state.rubrics, rubs);
        msgs.push(`Rubriek geladen: ${names.join(", ")}`);
      } else {
        const ds = parseResultsWorkbook(wb, f.name, f.lastModified);
        if(!ds){ errs.push(`${f.name}: geen kolom „Leerling” gevonden.`); continue; }
        // vervang bestand met dezelfde naam
        const prev = state.datasets.find(x=>x.fileName===f.name);
        if(prev){ ds.klas = prev.klas; ds.schoolYear = prev.schoolYear; state.datasets = state.datasets.filter(x=>x!==prev); }
        state.datasets.push(ds);
        msgs.push(`Resultaten geladen: ${f.name} (${ds.students.length} leerlingen)`);
      }
    }catch(e){ console.error(e); errs.push(`${f.name}: kon het bestand niet lezen.`); }
  }
  state.datasets.sort((a,b)=>a.date.localeCompare(b.date));
  save(); renderAll();
  $("#loadMsg").innerHTML = (msgs.length?`<div class="msg info">${msgs.map(esc).join("<br>")}</div>`:"") + (errs.length?`<div class="msg err">${errs.map(esc).join("<br>")}</div>`:"");
}

/* ---------------- Rubriek koppelen & niveau bepalen ---------------- */
function findCriterion(rubricName, critName){
  const rubs = allRubrics();
  const nr = norm(rubricName), nc = norm(critName);
  let rkey = Object.keys(rubs).find(k=>norm(k)===nr);
  const tryIn = k => { const ci = rubs[k].criteria.findIndex(c=>norm(c.name)===nc); return ci>=0 ? {rubric:rubs[k], rubricName:k, ci} : null; };
  if(rkey){ const r = tryIn(rkey); if(r) return r; }
  for(const k of Object.keys(rubs)){ const r=tryIn(k); if(r) return r; }
  return null;
}
const DEFAULT_LEVELS = ["Uitstekend","Goed","Voldoende","Nog niet"];
function levelIndex(raw, match){
  const levels = match ? match.rubric.levels : DEFAULT_LEVELS;
  if(typeof raw === "string" && isNaN(parseFloat(raw.replace(",", ".")))){
    const li = levels.findIndex(l=>norm(l)===norm(raw)); return li>=0?li:null;
  }
  const v = typeof raw==="number" ? raw : parseFloat(String(raw).replace(",", "."));
  if(isNaN(v)) return null;
  if(match){
    const pts = match.rubric.points[match.ci] || {};
    for(const li in pts) if(+pts[li]===v) return +li;
    // dichtstbijzijnde puntenwaarde
    let best=null, bd=1e9; for(const li in pts){ const d=Math.abs(pts[li]-v); if(d<bd){bd=d;best=+li;} }
    if(best!=null) return best;
  }
  const li = levels.length-1-Math.round(v); return (li>=0 && li<levels.length)? li : null;
}

/* ---------------- Leerlingen samenvoegen over jaren ---------------- */
function canonical(key){ let k=key, guard=0; while(state.aliases[k] && guard++<20) k=state.aliases[k]; return k; }

function buildStudents(){
  const map = new Map();
  for(const ds of state.datasets){
    for(const s of ds.students){
      const raw = norm(s.name), key = canonical(raw);
      if(!map.has(key)) map.set(key,{key, names:new Set(), byYear:{}, rawKeys:new Set()});
      const st = map.get(key); st.names.add(s.name); st.rawKeys.add(raw);
      const y = st.byYear[ds.schoolYear] || (st.byYear[ds.schoolYear] = {schoolYear:ds.schoolYear, klas:"", date:"", absentAll:true, crit:{}});
      if(ds.klas) y.klas = ds.klas;
      if(ds.date > y.date) y.date = ds.date;
      if(!s.absent) y.absentAll = false;
      for(const c of ds.columns){
        const raw = s.scores[c.key];
        const prev = y.crit[c.key];
        if(s.absent && raw==null){ if(!prev) y.crit[c.key]={absent:true, date:ds.date, col:c}; continue; }
        if(raw==null) continue;
        const match = findCriterion(c.rubric, c.criterion);
        const li = levelIndex(raw, match);
        if(li==null) continue;
        if(!prev || prev.absent || ds.date >= prev.date) y.crit[c.key] = {li, date:ds.date, col:c, match};
      }
    }
  }
  const list = [...map.values()].map(st=>{
    // weergavenaam: meest recente schrijfwijze
    let display = [...st.names][st.names.size-1];
    for(const ds of [...state.datasets].reverse()){ const f = ds.students.find(s=>canonical(norm(s.name))===st.key); if(f){ display=f.name; break; } }
    st.display = display;
    st.years = Object.keys(st.byYear).sort();
    return st;
  });
  list.sort((a,b)=>a.display.localeCompare(b.display,"nl"));
  return list;
}

/* ---------------- Weergave ---------------- */
function renderRubrics(){
  const rubs = allRubrics();
  const rows = Object.entries(rubs).map(([name,r])=>`<tr><td><b>${esc(name)}</b> ${r.builtin && !state.rubrics[name]?'<span class="pill">ingebouwd</span>':'<span class="pill ok">opgeladen</span>'}</td>
    <td>${r.criteria.map(c=>`<span class="pill">${esc(c.name)}</span>`).join(" ")}</td>
    <td style="width:40px">${state.rubrics[name]?`<button class="ghost" data-delrub="${esc(name)}" title="Verwijderen">✕</button>`:""}</td></tr>`).join("");
  $("#rubricList").innerHTML = `<table><thead><tr><th>Rubriek</th><th>Criteria</th><th></th></tr></thead><tbody>${rows}</tbody></table>`;
}
function renderDatasets(){
  if(!state.datasets.length){ $("#datasetList").innerHTML = `<div class="empty">Nog geen resultaten opgeladen.</div>`; return; }
  const rows = state.datasets.map(ds=>{
    const unknown = ds.columns.filter(c=>!findCriterion(c.rubric,c.criterion));
    return `<tr>
      <td>${esc(ds.fileName)}<br><span class="muted" style="font-size:12px">${ds.students.length} leerlingen • ${ds.columns.length} criteria
        ${unknown.length?`<span class="pill warn" title="${esc(unknown.map(c=>c.criterion).join(", "))}">${unknown.length} criterium/criteria niet in rubriek</span>`:""}</span></td>
      <td>${fmtDate(ds.date)}</td>
      <td><input type="text" class="sm" data-ds="${ds.id}" data-f="schoolYear" value="${esc(ds.schoolYear)}"></td>
      <td><input type="text" class="sm" data-ds="${ds.id}" data-f="klas" value="${esc(ds.klas)}" placeholder="bv. 3de lj"></td>
      <td style="width:40px"><button class="ghost" data-delds="${ds.id}" title="Verwijderen">✕</button></td></tr>`;
  }).join("");
  $("#datasetList").innerHTML = `<table><thead><tr><th>Bestand</th><th>Datum</th><th>Schooljaar</th><th>Klas</th><th></th></tr></thead><tbody>${rows}</tbody></table>`;
}
let STUDENTS = [];
function renderStudents(){
  STUDENTS = buildStudents();
  if(!STUDENTS.length){ $("#studentList").innerHTML = `<div class="empty">Laad resultaten op om de leerlingen te zien.</div>`; $("#studentCount").textContent=""; updateButtons(); return; }
  const opts = STUDENTS.map(s=>`<option value="${esc(s.key)}">${esc(s.display)}</option>`).join("");
  const rows = STUDENTS.map(s=>{
    const merged = [...s.rawKeys].filter(k=>k!==s.key);
    return `<tr>
      <td style="width:34px"><input type="checkbox" class="chk" data-sel="${esc(s.key)}" ${state.deselected[s.key]?"":"checked"}></td>
      <td class="name">${esc(s.display)}${s.names.size>1?`<br><span class="muted" style="font-size:12px;font-weight:400">ook: ${esc([...s.names].filter(n=>n!==s.display).join(", "))}</span>`:""}</td>
      <td>${s.years.map(y=>`<span class="pill">${esc(y)}</span>`).join("")}</td>
      <td><input type="text" data-note="${esc(s.key)}" value="${esc(state.notes[s.key]||"")}" placeholder="Persoonlijke opmerking…"></td>
      <td style="min-width:170px">${merged.length
          ? `<button class="ghost" data-unmerge="${esc(s.key)}">Koppeling ongedaan maken</button>`
          : `<select data-merge="${esc(s.key)}"><option value="">Zelfde leerling als…</option>${opts.replace(`value="${esc(s.key)}"`,`value="${esc(s.key)}" disabled`)}</select>`}</td></tr>`;
  }).join("");
  $("#studentList").innerHTML = `<table class="students"><thead><tr><th></th><th>Leerling</th><th>Schooljaren</th><th>Opmerking</th><th>Koppelen</th></tr></thead><tbody>${rows}</tbody></table>`;
  updateCount();
}
function selectedStudents(){ return STUDENTS.filter(s=>!state.deselected[s.key]); }
function updateCount(){ $("#studentCount").textContent = `${selectedStudents().length} van ${STUDENTS.length} leerlingen geselecteerd`; updateButtons(); }
function updateButtons(){ const n = selectedStudents().length; $("#btnPreview").disabled = !n; $("#btnDownload").disabled = !n; }
function renderSettings(){
  $("#school").value = state.settings.school; $("#teacher").value = state.settings.teacher;
  $("#message").value = state.settings.message; $("#showNext").checked = state.settings.showNext; $("#showNoteBox").checked = state.settings.showNoteBox;
}
function renderAll(){ renderRubrics(); renderDatasets(); renderStudents(); }

/* ---------------- PDF ---------------- */
const LEVEL_COLORS = ["#1b7f5a","#5aa85f","#e0a526","#d9614c"];
function levelColor(li, n){
  if(n===4) return LEVEL_COLORS[li];
  const t = n<=1?0:li/(n-1); // 0 = best
  const a=[27,127,90], b=[217,97,76];
  const c=a.map((v,i)=>Math.round(v+(b[i]-v)*t)); return "#"+c.map(v=>v.toString(16).padStart(2,"0")).join("");
}
function tint(hex, f){ const c=[1,3,5].map(i=>parseInt(hex.slice(i,i+2),16)); return c.map(v=>Math.round(v+(255-v)*f)); }
function pdfText(s){
  return String(s??"").replace(/[‘’‚]/g,"'").replace(/[“”„]/g,'"').replace(/[–—]/g,"-").replace(/…/g,"...").replace(/ /g," ");
}
function descLines(desc){
  return pdfText(desc).split(/\n+/).map(l=>l.replace(/^\s*[-•*]\s*/,"").trim()).filter(Boolean);
}

function makePdf(students){
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({unit:"mm", format:"a4", orientation:"portrait"});
  const W=210, H=297, M=14;
  const S = state.settings;
  const navy=[11,61,92], blue=[31,127,184], ink=[29,42,51], muted=[93,111,123], line=[214,226,234];

  students.forEach((st, pi)=>{
    if(pi>0) doc.addPage();
    const years = st.years;
    const latestYear = years[years.length-1];
    const latest = st.byYear[latestYear];

    // --- criteria in volgorde (rubriekvolgorde)
    const critMap = new Map();
    years.forEach(y=>{ for(const [k,v] of Object.entries(st.byYear[y].crit)) if(!critMap.has(k)) critMap.set(k, v.col); });
    const crits = [...critMap.entries()].map(([key,col])=>{
      const match = findCriterion(col.rubric, col.criterion);
      return {key, col, match, order: match ? (Object.keys(allRubrics()).indexOf(match.rubricName)*100 + match.ci) : 9999};
    }).sort((a,b)=>a.order-b.order);

    // --- kop
    doc.setFillColor(...navy); doc.rect(0,0,W,36,"F");
    doc.setFillColor(...blue); doc.rect(0,36,W,1.6,"F");
    // golfjes
    doc.setDrawColor(255,255,255); doc.setLineWidth(0.5);
    for(let k=0;k<3;k++){ const yy=10+k*5, x0=W-M-34; let px=x0, py=yy;
      for(let x=0;x<=34;x+=1){ const ny=yy+Math.sin(x/34*Math.PI*3)*1.3; if(x>0) doc.line(px,py,x0+x,ny); px=x0+x; py=ny; } }
    doc.setTextColor(190,222,240); doc.setFont("helvetica","bold"); doc.setFontSize(9.5);
    doc.text("GROEIRAPPORT ZWEMMEN", M, 11);
    doc.setTextColor(255,255,255); doc.setFontSize(22);
    doc.text(pdfText(st.display), M, 21, {maxWidth: W-2*M-40});
    doc.setFont("helvetica","normal"); doc.setFontSize(10); doc.setTextColor(214,234,246);
    const sub = [S.school, latest.klas, latestYear ? "schooljaar "+latestYear : "", S.teacher ? "LO: "+S.teacher : ""].filter(Boolean).map(pdfText).join("   •   ");
    doc.text(sub, M, 30);

    // --- legende
    const levels = (crits.find(c=>c.match)?.match.rubric.levels) || DEFAULT_LEVELS;
    let y = 45;
    doc.setFontSize(8.5); doc.setTextColor(...muted);
    doc.text("Niveaus:", M, y);
    let lx = M+15;
    levels.forEach((l,li)=>{ doc.setFillColor(levelColor(li,levels.length)); doc.circle(lx+1.6,y-1.1,1.6,"F"); doc.setTextColor(...ink); doc.text(pdfText(l), lx+4.5, y); lx += doc.getTextWidth(pdfText(l))+11; });
    doc.setTextColor(...muted);
    const yrsTxt = years.length>1 ? `Evolutie over ${years.length} schooljaren` : "Eerste meting";
    doc.text(yrsTxt, W-M, y, {align:"right"});

    // --- ruimte voor blokken
    const hasMsg = !!S.message.trim(), note = (state.notes[st.key]||"").trim();
    const footerH = (S.showNoteBox || note || hasMsg) ? 38 : 8;
    const top = 51, bottom = H - M - footerH;
    const n = Math.max(crits.length,1);
    const gap = 4;
    const blockH = Math.min(68, (bottom-top - gap*(n-1))/n);
    const compact = blockH < 44;

    crits.forEach((c, i)=>{
      const by = top + i*(blockH+gap);
      const lv = c.match ? c.match.rubric.levels : DEFAULT_LEVELS;
      const L = lv.length;
      // kader
      doc.setDrawColor(...line); doc.setLineWidth(0.3); doc.setFillColor(255,255,255);
      doc.roundedRect(M, by, W-2*M, blockH, 2.5, 2.5, "S");
      // titel
      doc.setFont("helvetica","bold"); doc.setFontSize(compact?10:11.5); doc.setTextColor(...navy);
      doc.text(pdfText(c.col.criterion || c.match?.ci), M+4, by+(compact?5.5:7));

      // grafiek
      const gx = M+4, gw = 84, gy = by + (compact?8:11), gh = blockH - (compact?10.5:15.5);
      const labelW = 19, px0 = gx+labelW, pw = gw-labelW;
      const rowH = gh / L;
      lv.forEach((l,li)=>{
        const ry = gy + li*rowH;
        doc.setFillColor(...tint(levelColor(li,L), li%2?0.9:0.86)); doc.rect(px0, ry, pw, rowH, "F");
        doc.setFont("helvetica","normal"); doc.setFontSize(compact?6.3:7.3); doc.setTextColor(...muted);
        doc.text(pdfText(l), px0-1.5, ry+rowH/2+1.1, {align:"right"});
      });
      // kolommen jaren
      const colW = pw / years.length;
      const pts = [];
      years.forEach((yr, yi)=>{
        const cx = px0 + colW*(yi+0.5);
        const e = st.byYear[yr].crit[c.key];
        if(yi>0){ doc.setDrawColor(255,255,255); doc.setLineWidth(0.4); doc.line(px0+colW*yi, gy, px0+colW*yi, gy+gh); }
        if(e && !e.absent){ pts.push({x:cx, y: gy + rowH*(e.li+0.5), li:e.li, yi}); }
        else if(e && e.absent){ doc.setFillColor(255,255,255); doc.roundedRect(cx-6.5, gy+gh-4.6, 13, 3.6, 1, 1, "F");
          doc.setFont("helvetica","italic"); doc.setFontSize(6.3); doc.setTextColor(...muted); doc.text("afwezig", cx, gy+gh-2, {align:"center"}); }
      });
      if(pts.length>1){ doc.setDrawColor(...navy); doc.setLineWidth(0.7); for(let k=1;k<pts.length;k++){ doc.setLineDashPattern(pts[k].yi-pts[k-1].yi>1?[1.2,1]:[],0); doc.line(pts[k-1].x,pts[k-1].y,pts[k].x,pts[k].y); } doc.setLineDashPattern([],0); }
      const r = Math.min(compact?2.1:2.8, rowH*0.38);
      pts.forEach((p,k)=>{ doc.setFillColor(levelColor(p.li,L)); doc.setDrawColor(255,255,255); doc.setLineWidth(0.6);
        doc.circle(p.x,p.y, k===pts.length-1 ? r*1.15 : r*0.9, "FD"); });
      // jaartallen onder grafiek
      doc.setFont("helvetica","normal"); doc.setFontSize(compact?6:6.8); doc.setTextColor(...muted);
      years.forEach((yr, yi)=>{
        const cx = px0 + colW*(yi+0.5);
        const k = st.byYear[yr].klas;
        const short = yr.replace(/^(\d{2})(\d{2})-(\d{2})(\d{2})$/,"$2-$4");
        const cands = k ? [`${yr} (${k})`, `${short} (${k})`, `${short} ${k}`, short] : [yr, short];
        const lbl = pdfText(cands.find(t=>doc.getTextWidth(pdfText(t)) <= colW-1) || short);
        doc.text(lbl, cx, gy+gh+(compact?2.6:3.4), {align:"center"});
      });

      // rechterkant: nu + volgende stap
      const tx = M + 4 + gw + 6, tw = W - M - 4 - tx;
      // laatste gekend niveau
      let cur = null, curYear=null, prev=null;
      for(let k=years.length-1;k>=0;k--){ const e=st.byYear[years[k]].crit[c.key]; if(e && !e.absent){ if(!cur){cur=e;curYear=years[k];} else {prev=e;break;} } }
      let ty = by + (compact?5.5:7);
      if(cur){
        const col = levelColor(cur.li, L);
        // badge
        doc.setFont("helvetica","bold"); doc.setFontSize(compact?7.5:8.5);
        const badge = pdfText(lv[cur.li]).toUpperCase(); const bw = doc.getTextWidth(badge)+5;
        doc.setFillColor(col); doc.roundedRect(W-M-4-bw, ty-3.6, bw, 5, 1.2, 1.2, "F");
        doc.setTextColor(255,255,255); doc.text(badge, W-M-4-bw/2, ty, {align:"center"});
        // groei-indicator
        if(prev){
          const diff = prev.li - cur.li; // >0 = gegroeid
          const gxI = W-M-4-bw-3; doc.setFont("helvetica","normal"); doc.setFontSize(compact?6.8:7.5);
          let txt, rgb;
          if(diff>0){ txt="gegroeid"; rgb=[27,127,90]; doc.setFillColor(...rgb); doc.triangle(gxI-2.2,ty-0.2,gxI+0.2,ty-0.2,gxI-1,ty-3.2,"F"); }
          else if(diff===0){ txt= cur.li===0 ? "blijft top" : "stabiel"; rgb=muted; doc.setFillColor(...rgb); doc.rect(gxI-2.2,ty-1.9,2.4,0.9,"F"); }
          else { txt="opletten"; rgb=[184,85,15]; doc.setFillColor(...rgb); doc.triangle(gxI-2.2,ty-3.2,gxI+0.2,ty-3.2,gxI-1,ty-0.2,"F"); }
          doc.setTextColor(...rgb); doc.text(txt, gxI-3.4, ty, {align:"right"});
        }
        // tekstblokken
        const desc = c.match ? descLines(c.match.rubric.criteria[c.match.ci].desc[cur.li]) : [];
        const nextDesc = (S.showNext && c.match && cur.li>0) ? descLines(c.match.rubric.criteria[c.match.ci].desc[cur.li-1]) : [];
        const availH = by + blockH - 3 - (ty+3);
        const fits = fs => {
          doc.setFontSize(fs); const lh = fs*0.42;
          const a = desc.flatMap(d=>doc.splitTextToSize(d, tw-4));
          const b = nextDesc.flatMap(d=>doc.splitTextToSize(d, tw-4));
          const h = (desc.length? lh*1.25 + a.length*lh : 0) + (nextDesc.length? 1.5 + lh*1.25 + b.length*lh : 0) + (cur.li===0 && S.showNext ? lh*2.4 : 0);
          return {h, a, b, lh};
        };
        let fs = compact?7.6:8.6, F = fits(fs);
        while(F.h > availH && fs > 5.8){ fs -= 0.3; F = fits(fs); }
        let yy = ty + 4.2;
        const drawList = (title, lines, rawItems, titleRgb) => {
          doc.setFont("helvetica","bold"); doc.setFontSize(fs); doc.setTextColor(...titleRgb);
          doc.text(title, tx, yy); yy += F.lh*1.25;
          doc.setFont("helvetica","normal"); doc.setTextColor(...ink);
          rawItems.forEach(item=>{
            const ls = doc.splitTextToSize(item, tw-4);
            ls.forEach((l,li2)=>{ if(yy > by+blockH-2.2) return; if(li2===0){ doc.setFillColor(...titleRgb); doc.circle(tx+0.9, yy-F.lh*0.32, 0.45, "F"); } doc.text(l, tx+3, yy); yy += F.lh; });
          });
        };
        if(desc.length) drawList("Wat ik nu kan:", F.a, desc, navy);
        if(nextDesc.length && yy < by+blockH-6){ yy += 1.5; drawList("Mijn volgende stap:", F.b, nextDesc, blue); }
        if(cur.li===0 && S.showNext && yy < by+blockH-4){ yy += 1.2; doc.setFont("helvetica","bold"); doc.setFontSize(fs); doc.setTextColor(27,127,90); doc.text("Topniveau bereikt - proficiat!", tx, yy); }
      } else {
        doc.setFont("helvetica","italic"); doc.setFontSize(8); doc.setTextColor(...muted);
        doc.text("Geen score beschikbaar.", tx, ty+5);
      }
    });

    // --- voettekst: boodschap + opmerking
    if(S.showNoteBox || note || hasMsg){
      const fy = H - M - footerH + 4;
      const boxH = footerH - 6;
      doc.setFillColor(232,243,250); doc.roundedRect(M, fy, W-2*M, boxH, 2.5, 2.5, "F");
      doc.setFont("helvetica","bold"); doc.setFontSize(9); doc.setTextColor(...navy);
      doc.text("Boodschap van je leerkracht", M+4, fy+6);
      doc.setFont("helvetica","normal"); doc.setFontSize(8.8); doc.setTextColor(...ink);
      const txt = [S.message.trim(), note].filter(Boolean).map(pdfText).join("\n");
      let ly = fy+11;
      if(txt){ const ls = doc.splitTextToSize(txt, W-2*M-8); ls.slice(0,5).forEach(l=>{ doc.text(l, M+4, ly); ly+=4; }); }
      if(S.showNoteBox){
        doc.setDrawColor(170,195,212); doc.setLineWidth(0.25); doc.setLineDashPattern([0.8,0.9],0);
        for(let ry=Math.max(ly+1, fy+13); ry < fy+boxH-2; ry+=6.2) doc.line(M+4, ry, W-M-4, ry);
        doc.setLineDashPattern([],0);
      }
    }
    // paginavoet
    doc.setFont("helvetica","normal"); doc.setFontSize(7); doc.setTextColor(150,165,175);
    const lastDate = latest.date ? "evaluatie van "+fmtDate(latest.date) : "";
    doc.text(pdfText([lastDate, "Groeirapport zwemmen"].filter(Boolean).join("  •  ")), M, H-6);
    doc.text(`${pi+1}/${students.length}`, W-M, H-6, {align:"right"});
  });
  return doc;
}

function pdfName(){
  const ys = [...new Set(state.datasets.map(d=>d.schoolYear))].sort();
  return `Groeirapporten zwemmen ${ys[ys.length-1]||""}.pdf`.replace(/\s+\.pdf$/,".pdf");
}

/* ---------------- Events ---------------- */
function wire(){
  const drop = $("#drop"), fi = $("#fileInput");
  drop.addEventListener("click", ()=>fi.click());
  fi.addEventListener("change", e=>{ handleFiles([...e.target.files]); fi.value=""; });
  ["dragenter","dragover"].forEach(ev=>drop.addEventListener(ev, e=>{ e.preventDefault(); drop.classList.add("over"); }));
  ["dragleave","drop"].forEach(ev=>drop.addEventListener(ev, e=>{ e.preventDefault(); drop.classList.remove("over"); }));
  drop.addEventListener("drop", e=>handleFiles([...e.dataTransfer.files]));

  document.addEventListener("click", e=>{
    const t = e.target;
    if(t.dataset.delrub){ delete state.rubrics[t.dataset.delrub]; save(); renderAll(); }
    if(t.dataset.delds){ state.datasets = state.datasets.filter(d=>d.id!==t.dataset.delds); save(); renderAll(); }
    if(t.dataset.unmerge){ const key=t.dataset.unmerge; for(const k of Object.keys(state.aliases)) if(canonical(k)===key) delete state.aliases[k]; save(); renderStudents(); }
  });
  document.addEventListener("change", e=>{
    const t = e.target;
    if(t.dataset.ds){ const ds = state.datasets.find(d=>d.id===t.dataset.ds); ds[t.dataset.f] = t.value.trim(); save(); renderStudents(); }
    if(t.dataset.sel){ if(t.checked) delete state.deselected[t.dataset.sel]; else state.deselected[t.dataset.sel]=true; save(); updateCount(); }
    if(t.dataset.merge !== undefined && t.value){
      const from = t.dataset.merge, to = t.value;
      const st = STUDENTS.find(s=>s.key===from);
      st.rawKeys.forEach(k=>{ if(k!==to) state.aliases[k]=to; });
      if(state.notes[from] && !state.notes[to]) state.notes[to]=state.notes[from];
      save(); renderStudents();
    }
  });
  document.addEventListener("input", e=>{
    const t = e.target;
    if(t.dataset.note){ state.notes[t.dataset.note] = t.value; save(); }
  });
  [["school","school"],["teacher","teacher"],["message","message"]].forEach(([id,k])=>$("#"+id).addEventListener("input", e=>{ state.settings[k]=e.target.value; save(); }));
  [["showNext","showNext"],["showNoteBox","showNoteBox"]].forEach(([id,k])=>$("#"+id).addEventListener("change", e=>{ state.settings[k]=e.target.checked; save(); }));

  $("#selAll").onclick = ()=>{ state.deselected={}; save(); renderStudents(); };
  $("#selNone").onclick = ()=>{ STUDENTS.forEach(s=>state.deselected[s.key]=true); save(); renderStudents(); };

  let lastUrl = null;
  $("#btnPreview").onclick = ()=>{
    const doc = makePdf(selectedStudents());
    if(lastUrl) URL.revokeObjectURL(lastUrl);
    lastUrl = URL.createObjectURL(doc.output("blob"));
    const f = $("#preview"); f.src = lastUrl; f.style.display="block"; f.scrollIntoView({behavior:"smooth"});
  };
  $("#btnDownload").onclick = ()=>{ makePdf(selectedStudents()).save(pdfName()); };
  $("#btnClear").onclick = ()=>{
    if(!confirm("Alle opgeladen bestanden, opmerkingen en koppelingen wissen uit deze browser?")) return;
    state = { rubrics:{}, datasets:[], settings:state.settings, notes:{}, aliases:{}, deselected:{} };
    save(); renderAll(); $("#preview").style.display="none"; $("#loadMsg").innerHTML="";
  };
}

load(); renderSettings(); renderAll(); wire();

</script>
</body>
</html>
