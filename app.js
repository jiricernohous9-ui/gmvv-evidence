// Logika stránky (dřív inline v index.html; vyčleněno kvůli CSP, která inline skripty zakazuje).
import CFG from "./config.js?v=eb26609";
import { prihlas } from "./prihlaseni.js?v=eb26609";
import { otevri, nacti, uloz, muzeZapisovat, datumIso, Chyba, rozdelJmeno, slozJmenoZ } from "./evidence.js?v=eb26609";
let DATA = null;
let API = null;                     // po přihlášení: {ev, uzivatel, zapis}
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const bezDiakritiky = s => String(s).normalize("NFD").replace(/[̀-ͯ]/g,"").toLowerCase();
const klic = (zak, trida) => String(trida).trim().replace(/\s+/g," ") + "|" + String(zak).replace(/\s+/g," ").trim().toUpperCase();
const dnes = new Date(); dnes.setHours(0,0,0,0);
const dnesTxt = dnes.toLocaleDateString("cs-CZ");
const KONEC_ROKU = "2027-08-31";
const stav = { zak:"", budova:"", trida:"", druhy:new Set(), vybrani:new Set(), jenVybrani:false, zalozka:"prehled" };
let popisDruhu = {}, pouziteDruhy = [], podleId = new Map();

function razeniTridy(t){ const m=/^(\d+)\.?\s*([A-Z]*)/.exec(t||""); return m? [ +m[1], m[2] ] : [99, t]; }
function cmpTrida(a,b){ const x=razeniTridy(a), y=razeniTridy(b); return x[0]-y[0] || String(x[1]).localeCompare(String(y[1])); }
function dnuDo(iso){ return Math.round((new Date(iso+"T00:00:00") - dnes)/86400000); }
function posudekStav(z){ return z.posudky.length ? Math.min(...z.posudky.map(dnuDo)) : null; }
const datumCz = iso => `${+iso.slice(8,10)}. ${+iso.slice(5,7)}. ${iso.slice(0,4)}`;
const zaku = n => n===1 ? "žák" : (n>1 && n<5 ? "žáci" : "žáků");
const dni = n => n===1 ? "den" : (n>1 && n<5 ? "dny" : "dní");
const dniPred = n => n===1 ? "dnem" : "dny";   // „před 1 dnem“, „před 5 dny“
function toast(t){ const e=$("toast"); e.textContent=t; e.hidden=false; clearTimeout(toast.t); toast.t=setTimeout(()=>e.hidden=true, 3200); }

// ---------- data ----------
function nastavData(d){
  DATA = d;
  popisDruhu = Object.fromEntries(DATA.druhy.map(x => [x.kod, x.popis]));
  const vyskyt = new Set(DATA.zaci.flatMap(z => z.druhy));
  pouziteDruhy = DATA.druhy.filter(x => vyskyt.has(x.kod));
  podleId = new Map();
  DATA.zaci.forEach(z => { z.id = klic(z.zak, z.trida); podleId.set(z.id, z); });
  stav.vybrani.forEach(id => { if(!podleId.has(id)) stav.vybrani.delete(id); });
  $("meta").textContent = `${DATA.zaci.length} ${zaku(DATA.zaci.length)}. Data z evidence výchovné poradkyně, ${DATA.zdroje.map(z=>"změněno "+z.zmeneno).join(", ")}.`;
  $("zdroje").textContent = "Zdroj: " + DATA.zdroje.map(z=>`${z.nazev}, změněno ${z.zmeneno}`).join("; ") + ". Obsahuje osobní údaje žáků, nesdílet mimo školu.";
  $("rezim").textContent = CFG.rezim === "test"
    ? "TESTOVACÍ režim: vymyšlená data, úpravy jdou do testovací kopie evidence."
    : "Úpravy se zapisují rovnou do evidence na SharePointu školy. Předchozí verze souboru jsou v historii verzí SharePointu.";
  if(API?.zapis === false) $("rezim").textContent = "Evidence je jen ke čtení. Data můžeš prohlížet a tisknout.";
  const fb = $("fBudova"), akt = fb.value; fb.length = 1;
  [...new Set(DATA.zaci.map(z=>z.budova))].filter(Boolean).sort().forEach(b => fb.add(new Option(b,b)));
  fb.value = [...fb.options].some(o=>o.value===akt) ? akt : ""; stav.budova = fb.value;
  naplnTridy();
  $("fDruhy").innerHTML = "";
  pouziteDruhy.forEach(x => {
    const b=document.createElement("button"); b.className="chip"; b.type="button"; b.textContent=x.kod; b.title=x.popis;
    b.setAttribute("aria-pressed", String(stav.druhy.has(x.kod)));
    b.onclick=()=>{ stav.jenVybrani=false; stav.druhy.has(x.kod)?stav.druhy.delete(x.kod):stav.druhy.add(x.kod); b.setAttribute("aria-pressed", String(stav.druhy.has(x.kod))); vykresli(); };
    $("fDruhy").appendChild(b);
  });
}
function naplnTridy(){
  const sel=$("fTrida"), akt=stav.trida; sel.length=1;
  [...new Set(DATA.zaci.filter(z=>!stav.budova||z.budova===stav.budova).map(z=>z.trida))].sort(cmpTrida).forEach(t => sel.add(new Option(t,t)));
  sel.value = [...sel.options].some(o=>o.value===akt) ? akt : ""; stav.trida = sel.value;
}

// ---------- filtr ----------
function vyber(){
  if(stav.jenVybrani) return DATA.zaci.filter(z=>stav.vybrani.has(z.id));
  const q=bezDiakritiky(stav.zak.trim());
  return DATA.zaci.filter(z =>
    (!q || bezDiakritiky(z.zak).includes(q)) &&
    (!stav.budova || z.budova===stav.budova) &&
    (!stav.trida || z.trida===stav.trida) &&
    (!stav.druhy.size || z.druhy.some(d=>stav.druhy.has(d))));
}
function popisFiltru(){
  if(stav.jenVybrani) return `Vybraní žáci (${stav.vybrani.size}).`;
  const p=[stav.trida ? "Třída "+stav.trida : (stav.budova || "Obě budovy")];
  if(stav.druhy.size) p.push("opatření "+[...stav.druhy].join(", "));
  if(stav.zak) p.push(`hledání „${stav.zak}“`);
  return p.join(", ") + ".";
}

// ---------- vykreslení ----------
function souhrnHtml(zaci, proTisk){
  const sloupce = stav.druhy.size && !stav.jenVybrani ? pouziteDruhy.filter(d=>stav.druhy.has(d.kod)) : pouziteDruhy;
  const radek = (nazev, sada, cls, trida) => {
    const bunky = sloupce.map(d => { const n=sada.filter(z=>z.druhy.includes(d.kod)).length; return `<td class="${n?"":"nula"}">${n||"·"}</td>`; }).join("");
    return `<tr class="${cls}" ${trida&&!proTisk?`data-trida="${esc(trida)}" tabindex="0"`:""}><td>${esc(nazev)}</td>${bunky}<td>${sada.length}</td></tr>`;
  };
  let h = `<thead><tr><th>Třída</th>${sloupce.map(d=>`<th title="${esc(d.popis)}">${esc(d.kod)}</th>`).join("")}<th>Žáků</th></tr></thead><tbody>`;
  const bud = [...new Set(zaci.map(z=>z.budova))].sort();
  bud.forEach(b => {
    const vb = zaci.filter(z=>z.budova===b);
    [...new Set(vb.map(z=>z.trida))].sort(cmpTrida).forEach(t => { h += radek(t, vb.filter(z=>z.trida===t), "trida", t); });
    h += radek((b||"Bez budovy")+" celkem", vb, "mezisoucet");
  });
  if(bud.length>1) h += radek("Celá škola", zaci, "celkem");
  return h + "</tbody>";
}
function vykresliSouhrn(zaci){
  $("souhrn").innerHTML = zaci.length ? souhrnHtml(zaci) : `<tbody><tr><td class="prazdne">Filtru neodpovídá žádný žák.<button class="ved male" type="button" id="zrusFiltr">Zrušit filtr</button></td></tr></tbody>`;
  if ($("zrusFiltr")) $("zrusFiltr").onclick = () => $("reset").click();
  document.querySelectorAll("#souhrn tr.trida").forEach(tr => {
    const jdi = () => {
      const b = DATA.zaci.find(z=>z.trida===tr.dataset.trida)?.budova || "";
      stav.jenVybrani=false; stav.budova = b; $("fBudova").value = b; naplnTridy();
      stav.trida = tr.dataset.trida; $("fTrida").value = stav.trida; vykresli(); $("seznamNadpis").scrollIntoView({behavior:"smooth"});
    };
    tr.onclick = jdi; tr.onkeydown = e => { if(e.key==="Enter") jdi(); };
  });
}
function tagy(z){ return z.druhy.map(d=>`<span class="tag ${esc(d)}" title="${esc(popisDruhu[d]||"")}">${esc(d)}</span>`).join(""); }
function posudekHtml(z, sPoznamkou=true){
  const texty = [...new Set(z.zaznamy.filter(r=>!r.druhy.includes("ZAH")).map(r=>r.posudek.text).filter(Boolean))];
  if(!texty.length) return "";
  const s = posudekStav(z); const cls = s===null?"":(s<0?"prosle":(s<=60?"konci":""));
  const pozn = !sPoznamkou||s===null ? "" : (s<0?" (prošlý)":(s<=60?` (za ${s} ${dni(s)})`:""));
  return `<span class="pos ${cls}">${texty.map(esc).join("<br>")}${pozn}</span>`;
}
function uvolneniText(z){
  if(!z.uvolneni.length) return "";
  const od = z.zaznamy.find(r=>!r.druhy.includes("ZAH") && r.plati_od)?.plati_od;
  const odTxt = !od ? "" : (/^\d{4}-/.test(od) ? ` od ${+od.slice(8,10)}. ${+od.slice(5,7)}.` : ` (${esc(od)})`);
  return `<b>Uvolnění${odTxt}:</b> ${z.uvolneni.map(u=>esc([u.den,u.hodiny].filter(Boolean).join(" "))).join("; ")}`;
}
function zahraniciText(r){
  const od = r.plati_od ? ` od ${datumIso(r.plati_od) ? datumCz(r.plati_od) : r.plati_od}` : "";
  const doTxt = r.posudek.text ? ` do ${r.posudek.text}` : "";
  const kde = r.pole["Upřesnění"];
  return `v zahraničí${od}${doTxt}${kde ? ", " + kde : ""}`;
}
function textHtml(z, sKontrolou=true){
  const casti = [];
  z.zaznamy.forEach(r => {
    if(r.druhy.includes("ZAH")){
      casti.push(esc(zahraniciText(r)) + (r.opatreni ? `<br>${esc(r.opatreni)}` : ""));
      return;
    }
    const upr = r.upresneni.length ? ` <span class="upr">(${esc(r.upresneni.join(", "))})</span>` : "";
    if(r.opatreni) casti.push(esc(r.opatreni) + upr); else if(upr) casti.push(upr);
  });
  if(z.uvolneni.length) casti.push(`<div class="uv">${uvolneniText(z)}</div>`);
  if(z.poznamky.length) casti.push(`<div class="uv">Poznámka: ${esc([...new Set(z.poznamky)].join(", "))}</div>`);
  if(sKontrolou && z.nesoulad.length) casti.push(`<div class="nesoulad">Ke kontrole v evidenci: ${esc(z.nesoulad.join("; "))}</div>`);
  return casti.join("<br>");
}
function vykresliSeznam(zaci){
  $("seznamNadpis").textContent = `Seznam žáků (${zaci.length})`;
  if(!zaci.length){ $("seznam").innerHTML=""; return; }
  const vsechny = zaci.every(z=>stav.vybrani.has(z.id));
  let h = `<colgroup><col class="c-vyb"><col class="c-trida"><col class="c-zak"><col class="c-op"><col><col class="c-pos"><col class="c-zdroj"></colgroup><thead><tr><th class="vyb"><input type="checkbox" id="vybratVse" ${vsechny?"checked":""} aria-label="Vybrat všechny zobrazené" title="Vybrat všechny zobrazené"></th><th>Třída</th><th>Žák</th><th>Opatření</th><th>Co zohlednit, uvolnění</th><th>Posudek do</th><th>Řádek v evidenci</th></tr></thead><tbody>`;
  zaci.forEach(z => {
    const v = stav.vybrani.has(z.id);
    h += `<tr class="${v?"vybrany":""}"><td class="vyb"><input type="checkbox" data-id="${esc(z.id)}" ${v?"checked":""} aria-label="Vybrat ${esc(z.zak)}"></td><td>${esc(z.trida)}</td><td><button type="button" class="jmeno" data-id="${esc(z.id)}">${esc(z.zak)}</button></td><td>${tagy(z)}</td><td class="text">${textHtml(z)}</td><td>${posudekHtml(z)}</td><td class="zdroj">${esc([...new Set(z.zaznamy.map(r=>r.zdroj.replace("Opatření, ","")))].join(", "))}</td></tr>`;
  });
  $("seznam").innerHTML = h + "</tbody>";
  napojVyber($("seznam"));
  $("vybratVse").onchange = e => { zaci.forEach(z => e.target.checked ? stav.vybrani.add(z.id) : stav.vybrani.delete(z.id)); vykresli(); };
}
function napojVyber(koren){
  koren.querySelectorAll("input[data-id]").forEach(ch => ch.onchange = () => { ch.checked ? stav.vybrani.add(ch.dataset.id) : stav.vybrani.delete(ch.dataset.id); vykresli(); });
  koren.querySelectorAll("button.jmeno").forEach(b => b.onclick = () => otevriKartu(podleId.get(b.dataset.id)));
}

// končící posudky
function posudkyVOkne(){
  const okno = $("okno").value;
  const limit = okno==="rok" ? dnuDo(KONEC_ROKU) : (okno==="vse" ? Infinity : +okno);
  const radky = [];
  DATA.zaci.forEach(z => z.zaznamy.forEach(r => { if(!r.druhy.includes("ZAH") && r.posudek.datum){ const n=dnuDo(r.posudek.datum); if(n<=limit) radky.push({z, r, n}); } }));
  return radky.sort((a,b)=>a.n-b.n || cmpTrida(a.z.trida,b.z.trida));
}
function vykresliPosudky(){
  const radky = posudkyVOkne();
  if(!radky.length){ $("posudky").innerHTML = `<tbody><tr><td class="prazdne">V tomhle období žádný posudek nekončí. Zkus delší období.</td></tr></tbody>`; return; }
  const skupina = n => n<0 ? "Prošlé" : (n<=30 ? "Do 30 dnů" : (n<=60 ? "Za 31 až 60 dnů" : (n<=90 ? "Za 61 až 90 dnů" : "Později")));
  let h = `<thead><tr><th style="width:34px"></th><th style="width:100px">Konec</th><th style="width:110px">Zbývá</th><th style="width:56px">Třída</th><th>Žák</th><th>Opatření</th><th>Posudek</th></tr></thead><tbody>`, posl="";
  radky.forEach(({z,r,n}) => {
    const sk = skupina(n);
    if(sk!==posl){ h += `<tr class="skupina"><td colspan="7">${sk}</td></tr>`; posl=sk; }
    const v = stav.vybrani.has(z.id);
    h += `<tr class="${n<0?"prosle":(n<=60?"konci":"")} ${v?"vybrany":""}"><td><input type="checkbox" data-id="${esc(z.id)}" ${v?"checked":""} aria-label="Vybrat ${esc(z.zak)}"></td><td class="datum">${datumCz(r.posudek.datum)}</td><td class="zbyva">${n<0?`prošlý před ${-n} ${dniPred(-n)}`:(n===0?"končí dnes":`za ${n} ${dni(n)}`)}</td><td>${esc(z.trida)}</td><td><button type="button" class="jmeno" data-id="${esc(z.id)}">${esc(z.zak)}</button></td><td>${r.druhy.map(d=>`<span class="tag ${esc(d)}" title="${esc(popisDruhu[d]||"")}">${esc(d)}</span>`).join("")}${r.upresneni.length?` <span class="upr">(${esc(r.upresneni.join(", "))})</span>`:""}</td><td>${esc(r.posudek.text)}</td></tr>`;
  });
  $("posudky").innerHTML = h + "</tbody>";
  napojVyber($("posudky"));
}
function pocetNalehavych(){ return DATA.zaci.filter(z => { const s=posudekStav(z); return s!==null && s<=60; }).length; }

// panel vybraných
function vykresliVyber(){
  const n = stav.vybrani.size;
  if(!n) stav.jenVybrani = false;
  document.body.classList.toggle("s-vyberem", n>0);
  $("vybraniNadpis").textContent = `Vybraní (${n})`;
  const zaci = [...stav.vybrani].map(id=>podleId.get(id)).filter(Boolean).sort((a,b)=>cmpTrida(a.trida,b.trida)||a.zak.localeCompare(b.zak,"cs"));
  $("vybraniSeznam").innerHTML = zaci.map(z => `<li><div class="kdo"><button type="button" class="jmeno" data-id="${esc(z.id)}">${esc(z.zak)}</button><small>${esc(z.trida)}, ${z.druhy.map(esc).join(", ")}</small></div><button type="button" class="pryc" data-pryc="${esc(z.id)}" aria-label="Odebrat ${esc(z.zak)} z výběru" title="Odebrat z výběru">×</button></li>`).join("");
  $("vybraniSeznam").querySelectorAll("[data-pryc]").forEach(b => b.onclick = () => { stav.vybrani.delete(b.dataset.pryc); vykresli(); });
  $("vybraniSeznam").querySelectorAll("button.jmeno").forEach(b => b.onclick = () => otevriKartu(podleId.get(b.dataset.id)));
  $("jenVybrani").setAttribute("aria-pressed", String(stav.jenVybrani));
  $("jenVybrani").textContent = stav.jenVybrani ? "Zpět na filtr" : "Ukázat jen vybrané";
  $("tiskVybranych").textContent = n===1 ? "Tisk karty" : `Tisk karet (${n})`;
  $("tKarty").disabled = !n;
  $("pdfKarty").disabled = !n;
  $("tKartyPopis").textContent = n ? `${n} ${zaku(n)}, karty jdou za sebou, kolik se vejde na stranu.` : "Nejdřív zaškrtni žáky v seznamu.";
}

function vykresli(){
  vykresliVyber();
  const zaci = vyber();
  vykresliSouhrn(zaci);
  vykresliSeznam(zaci);
  $("tSeznamPopis").textContent = `${zaci.length} ${zaku(zaci.length)}, tabulka na šířku. ${popisFiltru()}`;
  const nal = pocetNalehavych(); $("pocPosudku").hidden = !nal; $("pocPosudku").textContent = nal;
  $("pocPosudku").title = `${nal} ${zaku(nal)} s posudkem prošlým nebo končícím do 60 dnů`;
  if(stav.zalozka==="posudky") vykresliPosudky();
  document.querySelector(".filtry").style.opacity = stav.jenVybrani ? ".55" : "";
}

// ---------- karta žáka ----------
function kartaHtml(z, proTisk){
  const radky = z.zaznamy.map(r => r.druhy.includes("ZAH") ? `<div class="zaznam"><dl>
      <dt>Studium</dt><dd><span class="tag ZAH" title="${esc(popisDruhu.ZAH)}">ZAH</span> ${esc(zahraniciText(r))}</dd>
      ${r.opatreni?`<dt>Co zohlednit</dt><dd>${esc(r.opatreni)}</dd>`:""}
    </dl></div>` : `<div class="zaznam"><dl>
      <dt>Opatření</dt><dd>${r.druhy.map(d=>`<span class="tag ${esc(d)}">${esc(d)}</span> ${esc(popisDruhu[d]||"")}`).join("<br>")}${r.upresneni.length?` <span class="upr">(${esc(r.upresneni.join(", "))})</span>`:""}</dd>
      ${r.opatreni?`<dt>Co zohlednit</dt><dd>${esc(r.opatreni)}</dd>`:""}
      ${r.posudek.text?`<dt>Posudek do</dt><dd>${esc(r.posudek.text)}</dd>`:""}
      ${r.plati_od?`<dt>Platí od</dt><dd>${/^\d{4}-/.test(r.plati_od)?datumCz(r.plati_od):esc(r.plati_od)}</dd>`:""}
    </dl></div>`).join("");
  const uv = z.uvolneni.length ? `<div class="zaznam"><dl><dt>Uvolnění z výuky</dt><dd>${z.uvolneni.map(u=>esc([u.den,u.hodiny].filter(Boolean).join(": "))).join("<br>")}</dd></dl></div>` : "";
  const pozn = z.poznamky.length ? `<div class="zaznam"><dl><dt>Poznámka</dt><dd>${esc([...new Set(z.poznamky)].join(", "))}</dd></dl></div>` : "";
  const nes = !proTisk && z.nesoulad.length ? `<div class="zaznam nesoulad">Ke kontrole v evidenci: ${esc(z.nesoulad.join("; "))}</div>` : "";
  const zdroj = proTisk ? "" : `<div class="kzdroj">Řádek v evidenci: ${esc([...new Set(z.zaznamy.map(r=>r.zdroj))].join(", "))}</div>`;
  return `<article class="karta"><h3>${esc(z.zak)}</h3><div class="kmeta">Třída ${esc(z.trida)}, ${esc(z.budova)}</div>${radky}${uv}${pozn}${nes}${zdroj}</article>`;
}
let kartaZak = null;
function otevriKartu(z){
  if(!z) return; kartaZak = z;
  $("kartaObsah").innerHTML = kartaHtml(z, false);
  aktualizujKartaVybrat();
  $("kartaUpravit").hidden = !API?.zapis;
  otevriOkno("oknoKarta"); $("kartaZavrit").focus();
}
function aktualizujKartaVybrat(){ $("kartaVybrat").textContent = stav.vybrani.has(kartaZak.id) ? "Odebrat z výběru" : "Přidat do výběru"; }
$("kartaVybrat").onclick = () => { stav.vybrani.has(kartaZak.id) ? stav.vybrani.delete(kartaZak.id) : stav.vybrani.add(kartaZak.id); aktualizujKartaVybrat(); vykresli(); };
$("kartaTisk").onclick = () => tiskni("karty", [kartaZak]);
$("kartaPdf").onclick = () => stahniPdf("karty", [kartaZak]);
$("kartaZavrit").onclick = () => zavriOkno("oknoKarta");
$("kartaUpravit").onclick = () => { zavriOkno("oknoKarta"); otevriFormular(kartaZak); };

let posledniFokus = null;
function otevriOkno(id){ posledniFokus = document.activeElement; $(id).classList.add("otevrene"); }
function zavriOkno(id){ $(id).classList.remove("otevrene"); posledniFokus?.focus?.(); }
document.querySelectorAll(".okno").forEach(o => o.addEventListener("mousedown", e => { if(e.target===o && o.id!=="oknoForm") zavriOkno(o.id); }));
document.addEventListener("keydown", e => {
  if(e.key!=="Escape") return;
  if($("tiskMenu").hidden===false){ zavriMenu(); return; }
  if($("oknoForm").classList.contains("otevrene")){ zrusFormular(); return; }
  if($("oknoKarta").classList.contains("otevrene")) zavriOkno("oknoKarta");
});

// ---------- tisk ----------
let titulPredTiskem = null;
function nastavTitulTisku(typ, zaci){
  if(titulPredTiskem === null) titulPredTiskem = document.title;
  document.title = nazevTisku(typ, zaci);
}
function nazevTisku(typ, zaci){
  const vsechny = [...new Set(zaci.map(z=>z.trida))].filter(Boolean).sort(cmpTrida);
  const tridy = (vsechny.length > 3 ? (stav.budova || "celá škola") : vsechny.join(", ")) + ({karty:" karty", seznam:" seznam", pocty:" počty"}[typ] || "");
  const datum = new Date();
  const iso = `${datum.getFullYear()}-${String(datum.getMonth()+1).padStart(2,"0")}-${String(datum.getDate()).padStart(2,"0")}`;
  return `Podpůrná opatření${tridy ? " " + tridy : ""} ${iso}`;
}
function tiskni(typ, zaci){
  pripravTisk(typ, zaci); zavriMenu();
  setTimeout(() => window.print(), 30);
}

// ---------- stažení PDF (bez okna tisku) ----------
// PDF skládá knihovna pdfmake (vendor/, načte se až při prvním stažení). Obsah se bere z týchž HTML
// jako tisk (kartaHtml, textHtml, souhrnHtml), aby PDF a tisk říkaly totéž.
function nactiSkript(src){ return new Promise((ok, chyba) => { const s=document.createElement("script"); s.src=src; s.onload=ok; s.onerror=()=>chyba(new Error("nepodařilo se načíst "+src)); document.head.appendChild(s); }); }
let pdfmakeNacteny = null;
function pdfMake(){
  pdfmakeNacteny ??= nactiSkript("vendor/pdfmake.min.js").then(() => nactiSkript("vendor/vfs_fonts.js")).then(() => window.pdfMake)
    .catch(e => { pdfmakeNacteny = null; throw e; });
  return pdfmakeNacteny;
}
// HTML na prostý text: <br> → nový řádek, značky a entity pryč
function text(html){ const d=document.createElement("div"); d.innerHTML=String(html||"").replace(/<br\s*\/?>/gi,"\n"); return d.textContent.replace(/[ \t]+\n/g,"\n").trim(); }
function pdfKarty(zaci){
  return zaci.map((z, i) => {
    const d=document.createElement("div"); d.innerHTML=kartaHtml(z, true);
    const radky=[];
    d.querySelectorAll("dl").forEach(dl => {
      const dt=[...dl.children].filter(e=>e.tagName==="DT"), dd=[...dl.children].filter(e=>e.tagName==="DD");
      dt.forEach((t,k) => radky.push([{text:t.textContent, color:"#555"}, text(dd[k]?.innerHTML)]));
    });
    return { unbreakable:true, margin:[0, i?10:0, 0, 0], stack:[
      i ? {canvas:[{type:"line", x1:0, y1:0, x2:515, y2:0, lineWidth:0.5, lineColor:"#bbbbbb"}], margin:[0,0,0,8]} : {text:""},
      {text:z.zak, bold:true, fontSize:13},
      {text:`Třída ${z.trida}, ${z.budova}`, color:"#555555", margin:[0,1,0,6]},
      radky.length ? {table:{widths:[95,"*"], body:radky}, layout:"noBorders"} : {text:""}
    ]};
  });
}
function pdfSeznam(zaci){
  const hl = ["Třída","Žák","Opatření","Co zohlednit, uvolnění","Posudek do"].map(t=>({text:t, bold:true}));
  return [{table:{headerRows:1, widths:[32,120,70,"*",90],
      body:[hl, ...zaci.map(z=>[z.trida, {text:z.zak, bold:true}, z.druhy.join(", "), text(textHtml(z,false)), text(posudekHtml(z,false))])]},
    layout:{hLineWidth:i=>i<=1?0.8:0.3, vLineWidth:()=>0, hLineColor:()=>"#999999", paddingTop:()=>3, paddingBottom:()=>3}}];
}
function pdfPocty(zaci){
  const t=document.createElement("table"); t.innerHTML=souhrnHtml(zaci, true);
  const body=[...t.rows].map(r => [...r.cells].map((c,k) => {
    const b = {text:c.textContent, bold:r.parentElement.tagName==="THEAD" || !r.classList.contains("trida"), alignment:k?"center":"left"};
    if(c.classList.contains("nula")) b.color="#aaaaaa";
    return b;
  }));
  return [{table:{headerRows:1, widths:body[0].map((_,k)=>k?"*":80), body}, layout:{hLineWidth:()=>0.3, vLineWidth:()=>0, hLineColor:()=>"#999999"}}];
}
async function stahniPdf(typ, zaci){
  zavriMenu();
  if(!zaci.length){ toast(typ==="karty" ? "Nejdřív zaškrtni žáky v seznamu." : "Filtru neodpovídá žádný žák."); return; }
  toast("Připravuji PDF…");
  try {
    const pm = await pdfMake();
    const pocty = typ==="pocty";
    const nadpis = typ==="karty" ? (zaci.length===1 ? "" : `Karty žáků (${zaci.length})`) : (pocty ? "Počty žáků podle opatření" : `Seznam žáků s podpůrnými opatřeními (${zaci.length})`);
    const popis = typ==="karty" ? "" : popisFiltru() + (pocty ? " Žák s víc opatřeními se počítá v každém z nich, sloupec Žáků je počet různých žáků." : "");
    const obsah = typ==="karty" ? pdfKarty(zaci) : typ==="seznam" ? pdfSeznam(zaci) : pdfPocty(zaci);
    const nazev = nazevTisku(typ, zaci);
    const def = {
      info:{title:nazev}, pageSize:"A4", pageOrientation: typ==="seznam" ? "landscape" : "portrait",
      pageMargins:[40,48,40,40], defaultStyle:{fontSize:10, lineHeight:1.15},
      header:(strana, stran) => ({ columns:[{text:"GMVV, podpůrná opatření 2026/27", bold:true},
        {text:`${pocty?"":"Důvěrné, osobní údaje žáků. "}Vytištěno ${dnesTxt}, strana ${strana}/${stran}`, alignment:"right"}],
        margin:[40,20,40,0], fontSize:8, color:"#555555" }),
      content:[ nadpis ? {text:nadpis, bold:true, fontSize:13, margin:[0,0,0,3]} : {text:""}, popis ? {text:popis, color:"#555555", margin:[0,0,0,8]} : {text:""}, ...obsah ],
    };
    pm.createPdf(def).download(nazev + ".pdf");
    toast(`PDF se stahuje do Stažených: ${nazev}.pdf`);
  } catch(e) { toast("PDF se nepodařilo vytvořit (" + e.message + "). Zkus Tisk a v něm Uložit jako PDF."); }
}

function pripravTisk(typ, zaci){
  nastavTitulTisku(typ, zaci);
  const pocty = typ==="pocty";
  const orientace = typ==="seznam" ? "A4 landscape" : "A4 portrait";
  $("stranka").textContent = `@page { size:${orientace}; margin:0; }`;
  let nadpis, popis, telo;
  if(typ==="karty"){
    nadpis = zaci.length===1 ? "" : `Karty žáků (${zaci.length})`;
    popis = "";
    telo = zaci.map(z=>kartaHtml(z, true)).join("");
  } else if(typ==="seznam"){
    nadpis = `Seznam žáků s podpůrnými opatřeními (${zaci.length})`;
    popis = popisFiltru();
    telo = `<table class="tab seznam"><colgroup><col style="width:12mm"><col style="width:42mm"><col style="width:26mm"><col><col style="width:30mm"></colgroup><thead><tr><th>Třída</th><th>Žák</th><th>Opatření</th><th>Co zohlednit, uvolnění</th><th>Posudek do</th></tr></thead><tbody>${
      zaci.map(z=>`<tr><td>${esc(z.trida)}</td><td><b>${esc(z.zak)}</b></td><td>${tagy(z)}</td><td>${textHtml(z,false)}</td><td>${posudekHtml(z,false)}</td></tr>`).join("")}</tbody></table>`;
  } else {
    nadpis = "Počty žáků podle opatření";
    popis = popisFiltru() + " Žák s víc opatřeními se počítá v každém z nich, sloupec Žáků je počet různých žáků.";
    telo = `<table class="tab souhrn">${souhrnHtml(zaci, true)}</table>`;
  }
  const zahlavi = `<div class="zahlavi"><span><b>GMVV, podpůrná opatření 2026/27</b></span><span>${pocty?"":"Důvěrné, osobní údaje žáků. "}Vytištěno ${dnesTxt}</span></div>`;
  $("tisk").innerHTML = `<table class="ramec"><thead><tr><td>${zahlavi}</td></tr></thead><tbody><tr><td>${nadpis?`<p class="tnadpis">${esc(nadpis)}</p>`:""}${popis?`<p class="tpopis">${esc(popis)}</p>`:""}${telo}</td></tr></tbody><tfoot><tr><td><div class="mezera"></div></td></tr></tfoot></table>`;
}
window.addEventListener("afterprint", () => {
  $("tisk").innerHTML = "";
  if(titulPredTiskem !== null){ document.title = titulPredTiskem; titulPredTiskem = null; }
});
function zavriMenu(){ $("tiskMenu").hidden = true; $("tiskMenuBtn").setAttribute("aria-expanded","false"); }
$("tiskMenuBtn").onclick = e => { e.stopPropagation(); const m=$("tiskMenu"); m.hidden=!m.hidden; $("tiskMenuBtn").setAttribute("aria-expanded", String(!m.hidden)); if(!m.hidden) m.querySelector("button:not(:disabled)")?.focus(); };
document.addEventListener("click", e => { if(!$("tiskMenu").contains(e.target)) zavriMenu(); });
const vybraniZaci = () => [...stav.vybrani].map(id=>podleId.get(id)).filter(Boolean).sort((a,b)=>cmpTrida(a.trida,b.trida)||a.zak.localeCompare(b.zak,"cs"));
$("tKarty").onclick = () => tiskni("karty", vybraniZaci());
$("tSeznam").onclick = () => tiskni("seznam", vyber());
$("tPocty").onclick = () => tiskni("pocty", vyber());
$("tiskVybranych").onclick = () => tiskni("karty", vybraniZaci());
$("pdfKarty").onclick = () => stahniPdf("karty", vybraniZaci());
$("pdfSeznam").onclick = () => stahniPdf("seznam", vyber());
$("pdfPocty").onclick = () => stahniPdf("pocty", vyber());
$("pdfVybranych").onclick = () => stahniPdf("karty", vybraniZaci());
// Cmd+P: tiskni výběr, ne obrazovku
window.addEventListener("beforeprint", () => {
  if($("tisk").innerHTML) return;
  if(stav.vybrani.size) pripravTisk("karty", vybraniZaci()); else pripravTisk("pocty", vyber());
});

// ---------- ovládání ----------
$("fZak").oninput=e=>{stav.jenVybrani=false; stav.zak=e.target.value; vykresli();};
$("fBudova").onchange=e=>{stav.jenVybrani=false; stav.budova=e.target.value; naplnTridy(); vykresli();};
$("fTrida").onchange=e=>{stav.jenVybrani=false; stav.trida=e.target.value; vykresli();};
$("reset").onclick=()=>{ Object.assign(stav,{zak:"",budova:"",trida:"",jenVybrani:false}); stav.druhy.clear();
  $("fZak").value=""; $("fBudova").value=""; document.querySelectorAll(".chip").forEach(c=>c.setAttribute("aria-pressed","false")); naplnTridy(); vykresli(); };
$("jenVybrani").onclick=()=>{ stav.jenVybrani=!stav.jenVybrani; prepniZalozku("prehled"); };
$("zrusVyber").onclick=()=>{ stav.vybrani.clear(); stav.jenVybrani=false; vykresli(); };
$("okno").onchange = vykresliPosudky;
$("vybratPosudky").onclick = () => { posudkyVOkne().forEach(({z})=>stav.vybrani.add(z.id)); vykresli(); };
function prepniZalozku(k){
  stav.zalozka = k;
  $("zPrehled").setAttribute("aria-selected", String(k==="prehled"));
  $("zPosudky").setAttribute("aria-selected", String(k==="posudky"));
  $("vPrehled").hidden = k!=="prehled"; $("vPosudky").hidden = k!=="posudky";
  $("filtry").style.display = k==="prehled" ? "" : "none";
  vykresli();
}
$("zPrehled").onclick = () => prepniZalozku("prehled");
$("zPosudky").onclick = () => prepniZalozku("posudky");

// ---------- formulář žáka (jen v aplikaci) ----------
let upravovany = null, formZmenen = false, ukladam = false, zastaraly = false;
const POLE_OP = ["Druh","Doporučil","Upřesnění","Opatření – co zohlednit","Posudek do","Platnost (text)","Platí od","Poznámka"];
const POLE_UV = ["Druh","Den","Hodiny","Předměty","Poznámka"];
function moznosti(seznam, hodnota, prazdna){ const s=[...seznam]; if(hodnota && !s.includes(hodnota)) s.push(hodnota); return (prazdna?`<option value="">${prazdna}</option>`:"") + s.map(x=>`<option ${x===hodnota?"selected":""}>${esc(x)}</option>`).join(""); }
function blokOpatreni(p={}){
  const d = document.createElement("div"); d.className="blok";
  const kody = DATA.druhy.map(x=>x.kod).filter(k=>k!=="?");
  d.innerHTML = `<div class="mriz">
      <label>Druh<select data-p="Druh">${moznosti(kody, p["Druh"], "vyber")}</select></label>
      <label>Doporučil<select data-p="Doporučil">${moznosti(DATA.doporucil, p["Doporučil"], "nevyplněno")}</select></label>
      <label><span data-popisek="Upřesnění">Upřesnění</span><input data-p="Upřesnění" value="${esc(p["Upřesnění"])}" placeholder="např. ŠPJ, nadaný BAK"></label>
      <button type="button" class="odeber" title="Odebrat opatření" aria-label="Odebrat opatření">×</button></div>
    <label>Co zohlednit<textarea data-p="Opatření – co zohlednit">${esc(p["Opatření – co zohlednit"])}</textarea></label>
    <div class="mriz2">
      <label><span data-popisek="Posudek do">Posudek do</span><input type="date" min="1900-01-01" max="2099-12-31" data-p="Posudek do" value="${esc(datumIso(p["Posudek do"]) || "")}"></label>
      <label>Platnost slovy<input data-p="Platnost (text)" value="${esc(p["Platnost (text)"])}" placeholder="když není datum, např. do konce studia"></label>
      <label><span data-popisek="Platí od">Platí od</span><input type="${p["Platí od"] && !datumIso(p["Platí od"]) ? "text" : "date"}" min="1900-01-01" max="2099-12-31" data-p="Platí od" value="${esc(datumIso(p["Platí od"]) || p["Platí od"] || "")}"></label>
      <label>Poznámka<input data-p="Poznámka" value="${esc(p["Poznámka"])}"></label></div>`;
  d.querySelector(".odeber").onclick = () => { if($("fmOpatreni").children.length>1 || confirm("Odebrat jediné opatření? Žák bez opatření nejde uložit.")) { d.remove(); formZmenen=true; } };
  // Starší nedatový text v Posudek do zachováme jako slovní platnost.
  if(p["Posudek do"] && !datumIso(p["Posudek do"])){
    d.querySelector('[data-p="Platnost (text)"]').value = [p["Posudek do"], p["Platnost (text)"]].filter(Boolean).join(" · ");
  }
  const prepniDruh = () => {
    const zah = d.querySelector('[data-p="Druh"]').value === "ZAH";
    for(const [pole, popisek] of [["Upřesnění", "Kde (země, město)"], ["Platí od", "Od"], ["Posudek do", "Do"]]){
      d.querySelector(`[data-popisek="${pole}"]`).textContent = zah ? popisek : pole;
    }
    // u zahraničí skrýt jen prázdná pole: vyplněná hodnota musí zůstat vidět a jít smazat
    const skryj = pole => { const el = d.querySelector(`[data-p="${pole}"]`); const h = zah && !el.value; el.closest("label").hidden = h; return h; };
    d.classList.toggle("zah-bez-dop", skryj("Doporučil"));
    d.classList.toggle("zah-bez-plat", skryj("Platnost (text)"));
    d.querySelector('[data-p="Upřesnění"]').placeholder = zah ? "např. Francie, Lyon" : "např. ŠPJ, nadaný BAK";
    d.querySelector('[data-p="Platí od"]').closest("label").style.order = zah ? "-1" : "";   // u zahraničí Od před Do
  };
  d.querySelector('[data-p="Druh"]').addEventListener("change", prepniDruh);
  prepniDruh();
  $("fmOpatreni").appendChild(d);
}
function radekUvolneni(p={}){
  const d = document.createElement("div"); d.className="uvr";
  const kody = DATA.druhy.map(x=>x.kod).filter(k=>k!=="?");
  d.innerHTML = `<label>Druh<select data-p="Druh">${moznosti(kody, p["Druh"], "")}</select></label>
    <label>Den<input data-p="Den" list="dnyList" value="${esc(p["Den"])}"></label>
    <label>Hodiny<input data-p="Hodiny" value="${esc(p["Hodiny"])}" placeholder="např. 1.–2."></label>
    <label>Předměty<input data-p="Předměty" value="${esc(p["Předměty"])}"></label>
    <label>Poznámka<input data-p="Poznámka" value="${esc(p["Poznámka"])}"></label>
    <button type="button" class="odeber" title="Odebrat řádek" aria-label="Odebrat řádek uvolnění">×</button>`;
  d.querySelector(".odeber").onclick = () => { d.remove(); formZmenen=true; };
  $("fmUvolneni").appendChild(d);
}
function otevriFormular(z){
  if(!API?.zapis) return;
  upravovany = z || null; formZmenen = false; zastaraly = false; budovaAuto = false;
  $("fmUlozit").disabled = false; $("fmOdebrat").disabled = false;
  $("formNadpis").textContent = z ? `Upravit žáka ${z.zak}` : "Nový žák";
  naplnTridyFormulare(z?.trida || "");
  const [pr, jm, jm2] = rozdelJmeno(z?.zak || "");
  $("fmPrijmeni").value = pr; $("fmJmeno").value = jm; $("fmJmeno2").value = jm2;
  $("fmBudova").innerHTML = moznosti(DATA.budovy, z?.budova, "vyber");
  $("fmOpatreni").innerHTML = ""; $("fmUvolneni").innerHTML = ""; $("fmChyba").textContent = "";
  (z ? z.zaznamy.map(r=>r.pole) : [{}]).forEach(blokOpatreni);
  (z ? z.uvolneni.map(u=>u.pole) : []).forEach(radekUvolneni);
  $("fmOdebrat").hidden = !z;
  otevriOkno("oknoForm"); (z ? $("fmPrijmeni") : $("fmTrida")).focus();
}
function hodnotyFormulare(){
  const sber = el => Object.fromEntries([...el.querySelectorAll("[data-p]")].map(i=>[i.dataset.p, i.value.trim()]));
  return { trida:vybranaTrida(), budova:$("fmBudova").value, zak:slozJmeno(),
           opatreni:[...$("fmOpatreni").children].map(sber), uvolneni:[...$("fmUvolneni").children].map(sber) };
}
function zkontroluj(f){
  document.querySelectorAll(".form .neplatne").forEach(e=>e.classList.remove("neplatne"));
  const chyby = [];
  $("fmOpatreni").querySelectorAll('input[type="date"]').forEach(i => {
    if(i.validity.badInput || !i.validity.valid || (i.value && !datumIso(i.value))){
      i.classList.add("neplatne");
      chyby.push(`Vyplň celé platné datum v poli ${i.closest("label").querySelector("span").textContent}, nebo ho vymaž.`);
    }
  });
  if(!f.trida){ chyby.push($("fmTrida").value===JINA ? "Napiš novou třídu." : "Vyber třídu."); $($("fmTrida").value===JINA ? "fmTridaJina" : "fmTrida").classList.add("neplatne"); }
  if(!$("fmPrijmeni").value.trim()){ chyby.push("Vyplň příjmení."); $("fmPrijmeni").classList.add("neplatne"); }
  // starý záznam bez křestního jména nechat projít
  if(!$("fmJmeno").value.trim() && !(upravovany && !rozdelJmeno(upravovany.zak)[1])){ chyby.push("Vyplň jméno."); $("fmJmeno").classList.add("neplatne"); }
  if(!f.budova){ chyby.push("Vyber budovu."); $("fmBudova").classList.add("neplatne"); }
  [...$("fmOpatreni").children].forEach((b,i) => {
    if(!f.opatreni[i]["Druh"]){ b.querySelector('[data-p="Druh"]').classList.add("neplatne"); }
  });
  if(!f.opatreni.length) chyby.push("Přidej aspoň jedno opatření.");
  else if(f.opatreni.some(o=>!o["Druh"])) chyby.push("U každého opatření vyber druh.");
  return [...new Set(chyby)];
}
async function posli(akce, telo){
  if(!API?.zapis) throw new Chyba("Evidence je jen ke čtení. Úpravy nejde uložit.");
  // otisk z chvíle otevření formuláře, ne z posledního načtení: jinak by druhé Uložit po konfliktu cizí změnu přepsalo
  const puvodni = telo.puvodni ? {...telo.puvodni, otisk: upravovany?.otisk} : null;
  try { await uloz(API.ev, puvodni, akce === "ulozit" ? telo.zak : null); }
  finally { try { nastavData(await nacti(API.ev)); vykresli(); } catch(e) { /* chybu uložení ukázat přednostně */ } }
}
$("fmUlozit").onclick = async () => {
  const f = hodnotyFormulare(); const chyby = zkontroluj(f);
  if(chyby.length){ $("fmChyba").textContent = chyby.join(" "); return; }
  ukladam = true; ["fmUlozit","fmZrusit","fmOdebrat"].forEach(i=>$(i).disabled=true); $("fmChyba").textContent = "Ukládám…";
  try {
    const puvodni = upravovany ? {zak:upravovany.zak, trida:upravovany.trida} : null;
    const bylVybrany = upravovany && stav.vybrani.has(upravovany.id);
    await posli("ulozit", {puvodni, zak:f});
    const novyId = klic(f.zak, f.trida);
    if(bylVybrany) stav.vybrani.add(novyId);
    zavriOkno("oknoForm"); vykresli();
    toast(upravovany ? `Uloženo: ${f.zak}.` : `Přidán žák ${f.zak} (${f.trida}).`);
  } catch(e) { $("fmChyba").textContent = e.message; zastaraly = upravovany !== null; }
  finally { ukladam = false; ["fmUlozit","fmZrusit","fmOdebrat"].forEach(i=>$(i).disabled=false); if(zastaraly){ $("fmUlozit").disabled = true; $("fmOdebrat").disabled = true; } if($("fmChyba").textContent==="Ukládám…") $("fmChyba").textContent=""; }
};
$("fmOdebrat").onclick = async () => {
  const z = upravovany;
  if(!confirm(`Odebrat žáka ${z.zak} (${z.trida}) z evidence?\n\nSmaže se ${z.zaznamy.length} ${z.zaznamy.length===1?"řádek":"řádky"} opatření a ${z.uvolneni.length} řádků uvolnění. Předchozí verze evidence zůstane v historii verzí SharePointu.`)) return;
  ukladam = true; ["fmUlozit","fmZrusit","fmOdebrat"].forEach(i=>$(i).disabled=true);
  try { await posli("odebrat", {puvodni:{zak:z.zak, trida:z.trida}}); stav.vybrani.delete(z.id); zavriOkno("oknoForm"); vykresli(); toast(`Žák ${z.zak} odebrán z evidence.`); }
  catch(e) { $("fmChyba").textContent = e.message; zastaraly = true; }
  finally { ukladam = false; ["fmUlozit","fmZrusit","fmOdebrat"].forEach(i=>$(i).disabled=false); if(zastaraly){ $("fmUlozit").disabled = true; $("fmOdebrat").disabled = true; } }
};
function zrusFormular(){ if(ukladam) return; if(zastaraly || !formZmenen || confirm("Zahodit neuložené změny?")) zavriOkno("oknoForm"); }
$("fmZrusit").onclick = zrusFormular;
$("oknoForm").addEventListener("input", () => formZmenen = true);
$("fmPridatOp").onclick = () => { blokOpatreni({}); formZmenen = true; $("fmOpatreni").lastElementChild.querySelector("select").focus(); };
$("fmPridatUv").onclick = () => { radekUvolneni({}); formZmenen = true; $("fmUvolneni").lastElementChild.querySelector("select").focus(); };
$("novyZak").onclick = () => otevriFormular(null);
let budovaAuto = false;   // budovu doplnila stránka, ne uživatel: při změně třídy ji smí přepočítat
function doplnBudovu(){
  const trida = vybranaTrida().toUpperCase();
  if(!trida){ if(budovaAuto){ $("fmBudova").value = ""; budovaAuto = false; } return; }
  if($("fmBudova").value && !budovaAuto) return;
  const pocty = new Map();
  DATA.zaci.filter(z=>z.trida.toUpperCase()===trida && z.budova).forEach(z=>pocty.set(z.budova, (pocty.get(z.budova)||0)+1));
  const budova = [...pocty].sort((a,b)=>b[1]-a[1] || a[0].localeCompare(b[0],"cs"))[0]?.[0];
  if(budova){
    if(![...$("fmBudova").options].some(o=>o.value===budova)) $("fmBudova").add(new Option(budova,budova));
    if($("fmBudova").value !== budova){ $("fmBudova").value = budova; formZmenen = true; }
    budovaAuto = true;
  } else if(budovaAuto){ $("fmBudova").value = ""; }
}
$("fmBudova").addEventListener("change", () => budovaAuto = false);
$("fmTrida").addEventListener("change", () => {
  const jina = $("fmTrida").value === JINA;
  $("fmTridaJinaL").hidden = !jina;
  if(jina){ $("fmTridaJina").focus(); } else $("fmTridaJina").value = "";
  doplnBudovu();
});
$("fmTridaJina").addEventListener("change", doplnBudovu);
$("fmTridaJina").addEventListener("blur", doplnBudovu);

// Třída: výběr z tříd, které v evidenci už jsou, plus „Jiná třída…“ pro novou
const JINA = "__jina__";
function naplnTridyFormulare(akt){
  const tridy = [...new Set(DATA.zaci.map(z=>z.trida).filter(Boolean))].sort(cmpTrida);
  const sel = $("fmTrida");
  sel.innerHTML = `<option value="">vyber</option>` + tridy.map(t=>`<option value="${esc(t)}">${esc(t)}</option>`).join("") + `<option value="${JINA}">Jiná třída…</option>`;
  sel.value = akt && tridy.includes(akt) ? akt : (akt ? JINA : "");
  $("fmTridaJina").value = akt && !tridy.includes(akt) ? akt : "";
  $("fmTridaJinaL").hidden = sel.value !== JINA;
}
function vybranaTrida(){
  const v = $("fmTrida").value;
  if(v !== JINA) return v;
  let t = $("fmTridaJina").value.trim().replace(/\s+/g," ");
  if(/^\d+\.?\s*[a-z]$/i.test(t)) t = t.replace(/^(\d+)\.?\s*([a-z])$/i, (_,c,p)=>`${c}.${p.toUpperCase()}`);   // „3 e“, „3.e“ → 3.E
  const bezMezer = x => x.replace(/\s+/g,"").toUpperCase();
  return [...new Set(DATA.zaci.map(z=>z.trida))].find(x => bezMezer(x) === bezMezer(t)) || t;   // existující třída v jejím přesném tvaru
}

// Jméno: v evidenci je jeden sloupec „Žák“ (PŘÍJMENÍ Jméno Druhé). Ve formuláři tři pole.
// Rozdělení musí jít složit zpátky na stejný text, aby se úpravou jiného pole jméno nezměnilo.
function slozJmeno(){
  return slozJmenoZ(...["fmPrijmeni","fmJmeno","fmJmeno2"].map(i=>$(i).value));
}

// ---------- start ----------
function ukazStav(text, chyba){ $("stavStranky").hidden = !text; $("stavStranky").textContent = text || ""; $("stavStranky").classList.toggle("chyba", !!chyba); }
$("obnovit").onclick = async () => {
  $("obnovit").disabled = true;
  try { nastavData(await nacti(API.ev)); vykresli(); toast("Načteno znovu z evidence."); }
  catch(e) { toast(e.message); }
  finally { $("obnovit").disabled = false; }
};
try {
  // Odkaz může přijít i v adrese stránky (?soubor=…), třeba ze zástupce ve sdílené složce.
  // Uloží se hned, aby přežil přesměrování na přihlášení.
  const zAdresy = new URLSearchParams(location.search).get("soubor");
  if (zAdresy && !CFG.web) localStorage.setItem("evidenceOdkaz", zAdresy.trim());
  ukazStav("Přihlašuji…");
  const uzivatel = await prihlas(CFG);
  $("uzivatel").textContent = uzivatel.jmeno;
  if(uzivatel.odhlas){ $("odhlasit").hidden = false; $("odhlasit").onclick = uzivatel.odhlas; }
  ukazStav("Načítám evidenci…");
  // Odkaz na soubor: z nastavení, jinak si ho stránka vyžádá a zapamatuje v tomhle prohlížeči.
  let odkaz = CFG.odkaz || (CFG.web ? "" : localStorage.getItem("evidenceOdkaz") || "");
  if (!CFG.odkaz && !CFG.web && !odkaz) {
    odkaz = (prompt("Vlož odkaz na Excel s evidencí (v OneDrivu u souboru „Kopírovat odkaz“):") || "").trim();
    if (!odkaz) throw new Chyba("Bez odkazu na soubor evidence nejde nic načíst.");
  }
  let ev;
  try { ev = await otevri({...CFG, odkaz, ziskejToken: uzivatel.token}); }
  catch(e) { if (!CFG.odkaz) localStorage.removeItem("evidenceOdkaz"); throw e; }
  if (!CFG.odkaz && odkaz) localStorage.setItem("evidenceOdkaz", odkaz);
  nastavData(await nacti(ev));
  const zapis = await muzeZapisovat(ev);
  API = {ev, uzivatel, zapis};
  $("novyZak").hidden = !zapis; $("oknoForm").hidden = !zapis;
  $("jenCteni").hidden = zapis;
  $("obnovit").hidden = false;
  if(!zapis) $("rezim").textContent = "Evidence je jen ke čtení. Data můžeš prohlížet a tisknout.";
  ukazStav("");
} catch(e) {
  ukazStav((e instanceof Chyba ? e.message : "Evidenci se nepodařilo načíst: " + e.message) + " Obnov stránku.", true);
  throw e;
}
// odkaz s filtrem, např. #trida=4.A nebo #budova=Klamovka nebo #posudky
new URLSearchParams(location.hash.slice(1)).forEach((v,k)=>{
  if(k==="trida") stav.trida=v;
  if(k==="budova"){ stav.budova=v; $("fBudova").value=v; naplnTridy(); }
  if(k==="opatreni") v.split(",").forEach(x=>stav.druhy.add(x));
  if(k==="posudky") stav.zalozka="posudky";
});
// Po samočinném obnovení na novou verzi vrátit filtry, výběr, záložku a místo na stránce
try {
  const o = JSON.parse(sessionStorage.getItem("obnovaStav") || "null");
  sessionStorage.removeItem("obnovaStav");
  if(o){
    stav.zak = o.zak || ""; $("fZak").value = stav.zak;
    stav.budova = o.budova || ""; $("fBudova").value = stav.budova; naplnTridy();
    stav.trida = o.trida || ""; stav.druhy = new Set(o.druhy || []);
    stav.vybrani = new Set((o.vybrani || []).filter(id => podleId.has(id)));
    stav.jenVybrani = !!o.jenVybrani && stav.vybrani.size > 0; stav.zalozka = o.zalozka || "prehled";
    setTimeout(() => scrollTo(0, o.y || 0), 0);
    toast("Stránka se aktualizovala na novou verzi.");
  }
} catch(e) { /* poškozený záznam nevadí */ }
$("fTrida").value = stav.trida;
document.querySelectorAll(".chip").forEach(c=>c.setAttribute("aria-pressed", String(stav.druhy.has(c.textContent))));
prepniZalozku(stav.zalozka);

// Nová verze stránky: nasad.sh nahradí eb26609 číslem verze a zapíše verze.json.
// Otevřená stránka se při nové verzi obnoví sama (viz obnovNaNovou), rozepsaný formulář nikdy.
const VERZE = "eb26609";
async function zkontrolujVerzi(){
  if(!/^[0-9a-f]{7,}$/.test(VERZE)) return;   // lokálně a v testu se verze nehlídá
  try {
    const r = await fetch("./verze.json", {cache:"no-store"});
    const v = r.ok ? (await r.json()).verze : null;
    if(v && v !== VERZE) obnovNaNovou(v);
  } catch(e) { /* bez sítě nevadí, zkusí se příště */ }
}
// Data se ukládají rovnou do Excelu, v prohlížeči nic neleží. Obnovit se smí sama, jen když nic není rozdělané:
// žádné otevřené okno (formulář, karta) a nic se neukládá. Jinak nabídka a další pokus při příští kontrole.
function obnovNaNovou(v){
  const rozdelane = ukladam || document.querySelector(".okno.otevrene");
  // pojistka proti smyčce: na tutéž verzi se sama obnoví jen jednou (třeba když mezipaměť ještě vrací starou stránku)
  if(rozdelane || sessionStorage.getItem("obnovenoNa") === v){ $("novaVerze").hidden = false; return; }
  sessionStorage.setItem("obnovenoNa", v);
  sessionStorage.setItem("obnovaStav", JSON.stringify({ zak:stav.zak, budova:stav.budova, trida:stav.trida, druhy:[...stav.druhy],
    vybrani:[...stav.vybrani], jenVybrani:stav.jenVybrani, zalozka:stav.zalozka, y:scrollY }));
  location.reload();
}
$("obnovVerzi").onclick = () => {
  if($("oknoForm").classList.contains("otevrene") && formZmenen && !confirm("Ve formuláři máš neuložené změny. Obnovit stránku a zahodit je?")) return;
  location.reload();
};
setInterval(zkontrolujVerzi, 5*60*1000);
zkontrolujVerzi();
document.addEventListener("visibilitychange", () => { if(!document.hidden) zkontrolujVerzi(); });
