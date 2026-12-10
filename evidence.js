// Evidence podpůrných opatření: čtení a zápis Excelu přes Microsoft Graph (workbook API).
//
// Stejný kód běží proti skutečnému Graphu (graph.microsoft.com, token z přihlášení školním účtem)
// i proti testovacímu napodobení (mock/graph_mock.py nad vymyšlenými daty). Liší se jen
// adresa `zaklad` a funkce `ziskejToken` v konfiguraci.
//
// Logika odpovídá aplikace.py a prehled_opatreni.py (Python verze u Jiřího na Macu):
// žák = Žák + Třída, jeden řádek Opatreni = žák × druh, jeden řádek Uvolneni = jeden den.

export const SL_OPATRENI = ["Třída", "Budova", "Žák", "Druh", "Doporučil", "Upřesnění", "Opatření – co zohlednit",
  "Posudek do", "Platnost (text)", "Platí od", "Poznámka", "Převod"];
export const SL_UVOLNENI = ["Třída", "Žák", "Druh", "Den", "Hodiny", "Předměty", "Poznámka"];
const DATUMOVE = new Set(["Posudek do", "Platí od"]);
const VOLNY_TEXT = new Set(["Opatření – co zohlednit", "Poznámka", "Upřesnění", "Platnost (text)"]);

/** Chyba se zprávou pro uživatele. */
export class Chyba extends Error {
  constructor(zprava, status) { super(zprava); this.status = status; }
}

// ---------- drobnosti ----------
export const cisty = s => String(s ?? "").replace(/ /g, " ").replace(/\s+/g, " ").trim();
export const klicJmena = j => cisty(j).toUpperCase();
export const klicZaka = (zak, trida) => cisty(trida) + "|" + klicJmena(zak);

const EXCEL_NULA = Date.UTC(1899, 11, 30);
export function serialNaIso(n) {
  const d = new Date(EXCEL_NULA + Math.round(n) * 86400000);
  return d.toISOString().slice(0, 10);
}
export function isoNaSerial(iso) {
  const [r, m, d] = iso.split("-").map(Number);
  return Math.round((Date.UTC(r, m - 1, d) - EXCEL_NULA) / 86400000);
}
/** Datum z buňky nebo textu „d. m. rrrr“ či ISO „rrrr-mm-dd“, jinak null. */
export function datumIso(v) {
  if (typeof v === "number" && isFinite(v) && v > 0) return serialNaIso(v);
  const t = cisty(v);
  const m = /^(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})$/.exec(t);
  const iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(t);
  if (!m && !iso) return null;
  const r = +(m ? m[3] : iso[1]), mes = +(m ? m[2] : iso[2]), den = +(m ? m[1] : iso[3]);
  if (r < 1900 || r > 2100) return null;   // překlep v roce (0202) by v Excelu dal záporné číslo
  const d = new Date(Date.UTC(r, mes - 1, den));
  return d.getUTCFullYear() === r && d.getUTCMonth() === mes - 1 && d.getUTCDate() === den
    ? d.toISOString().slice(0, 10) : null;   // 31. 2. neplatí
}
export const datumCz = iso => `${+iso.slice(8, 10)}. ${+iso.slice(5, 7)}. ${iso.slice(0, 4)}`;

/** Hodnota buňky pro formulář: datum jako d. m. rrrr, jinak text. */
function hodnota(sloupec, v) {
  if (DATUMOVE.has(sloupec) && typeof v === "number" && v > 0) return datumCz(serialNaIso(v));
  return v === null || v === undefined ? "" : String(v).trim();
}

/**
 * Hodnota z formuláře do buňky přes Graph.
 * Text se posílá s apostrofem na začátku: Excel ho pak uloží přesně jako text
 * (žádný vzorec z „=…“, žádné převody „3.“ na číslo nebo „1. 2.“ na datum).
 */
export function naBunku(sloupec, v) {
  const t = VOLNY_TEXT.has(sloupec) ? String(v ?? "").replace(/\r\n/g, "\n").trim() : cisty(v);
  if (!t) return "";
  if (DATUMOVE.has(sloupec)) {
    const iso = datumIso(t);
    if (iso) return isoNaSerial(iso);
  }
  return "'" + t;
}

function razeniTridy(t) {
  const m = /^(\d+)\.?\s*([A-Z]*)/.exec(t || "");
  return m ? [+m[1], m[2]] : [99, t || ""];
}
const cmpTrida = (a, b) => { const x = razeniTridy(a), y = razeniTridy(b); return x[0] - y[0] || String(x[1]).localeCompare(String(y[1])); };

// ---------- spojení s Graphem ----------
/**
 * cfg: { zaklad: "https://graph.microsoft.com/v1.0", ziskejToken: async () => "…" | null,
 *        web: "skola.sharepoint.com:/sites/Web", knihovna: "Dokumenty", soubor: "složka/Evidence.xlsx" }
 */
export function vytvorKlienta(cfg) {
  async function volej(metoda, cesta, telo, relace) {
    const hlavicky = { "Accept": "application/json" };
    const token = cfg.ziskejToken ? await cfg.ziskejToken() : null;
    if (token) hlavicky["Authorization"] = "Bearer " + token;
    if (relace) hlavicky["workbook-session-id"] = relace;
    if (telo !== undefined) hlavicky["Content-Type"] = "application/json";
    let r;
    try {
      r = await fetch(cfg.zaklad + cesta, { method: metoda, headers: hlavicky, body: telo === undefined ? undefined : JSON.stringify(telo) });
    } catch (e) {
      throw new Chyba("Nepodařilo se spojit se školním Microsoftem (síť). Zkus to znovu.");
    }
    if (r.status === 204) return null;
    let j = null;
    try { j = await r.json(); } catch (e) { /* prázdná odpověď */ }
    if (!r.ok) {
      const kod = j?.error?.code || "";
      if (r.status === 401) throw new Chyba("Přihlášení vypršelo. Obnov stránku a přihlas se znovu.", r.status);
      if (r.status === 403) throw new Chyba("K evidenci nemáš přístup. Požádej výchovnou poradkyni o sdílení.", r.status);
      if (r.status === 404) throw new Chyba("Evidenci se nepodařilo otevřít. Buď k ní nemáš přístup (požádej výchovnou poradkyni o sdílení), nebo byl soubor přesunutý či přejmenovaný.", r.status);
      if (r.status === 409 || kod === "EditModeCannotAcquireLock" || kod === "resourceLocked")
        throw new Chyba("Evidenci teď někdo upravuje v Excelu nebo je zamčená. Zkus to za chvíli.");
      throw new Chyba(`Školní Microsoft odpověděl chybou ${r.status}${kod ? " (" + kod + ")" : ""}. Nic se nezměnilo, nebo jen částečně: obnov stránku a zkontroluj žáka.`);
    }
    return j;
  }
  return {
    get: (c, rel) => volej("GET", c, undefined, rel),
    post: (c, t, rel) => volej("POST", c, t ?? {}, rel),
    del: (c, rel) => volej("DELETE", c, undefined, rel),
  };
}

const enc = s => s.split("/").map(encodeURIComponent).join("/");

/** Ověří oprávnění k zápisu bez změny buněk. Ostatní chyby ohlásí až případný zápis. */
export async function muzeZapisovat(ev) {
  let s;
  try { s = await ev.k.post(`${ev.wb}/createSession`, { persistChanges: true }); }
  catch (e) { return e.status !== 403; }   // 401 (vypršelé přihlášení) ohlásí až zápis
  if (!s?.id) return true;
  try { await ev.k.post(`${ev.wb}/closeSession`, {}, s.id); } catch (e) { /* relace vyprší sama */ }
  // Graph může uživateli bez práva zápisu místo chyby vrátit relaci, která se neukládá.
  return s.persistChanges !== false;
}

/** Najde soubor evidence a vrátí kontext pro nacti() a uloz(). */
export async function otevri(cfg) {
  const k = vytvorKlienta(cfg);
  if (cfg.odkaz) {
    // Stačí odkaz na soubor zkopírovaný ze SharePointu/OneDrivu („Kopírovat odkaz", lidé s přístupem).
    const kod = "u!" + btoa(unescape(encodeURIComponent(cfg.odkaz))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
    const s = await k.get(`/shares/${kod}/driveItem?$select=id,name,parentReference`);
    const d = s.parentReference.driveId;
    return { k, polozka: `/drives/${d}/items/${s.id}`, wb: `/drives/${d}/items/${s.id}/workbook` };
  }
  const web = await k.get(`/sites/${cfg.web}`);
  const disky = await k.get(`/sites/${web.id}/drives?$select=id,name`);
  const disk = disky.value.find(d => d.name === cfg.knihovna);
  if (!disk) throw new Chyba(`Na webu chybí knihovna „${cfg.knihovna}“.`);
  const soubor = await k.get(`/drives/${disk.id}/root:/${enc(cfg.soubor)}?$select=id,name,lastModifiedDateTime`);
  return { k, polozka: `/drives/${disk.id}/items/${soubor.id}`, wb: `/drives/${disk.id}/items/${soubor.id}/workbook` };
}

async function hlavicka(ev, tabulka, rel) {
  const r = await ev.k.get(`${ev.wb}/tables/${tabulka}/headerRowRange?$select=values`, rel);
  return r.values[0].map(cisty);
}

/** Řádky těla tabulky: [{index, list, radek, hodnoty}] (radek = číslo řádku na listu). */
async function telo(ev, tabulka, rel) {
  const r = await ev.k.get(`${ev.wb}/tables/${tabulka}/dataBodyRange?$select=address,values`, rel);
  const m = /^'?(.*?)'?!\$?[A-Z]+\$?(\d+)/.exec(r.address || "");
  const list = m ? m[1].replace(/''/g, "'") : tabulka, prvni = m ? +m[2] : 2;
  return (r.values || []).map((h, i) => ({ index: i, list, radek: prvni + i, hodnoty: h }))
    .filter(x => x.hodnoty.some(v => cisty(v)));  // prázdný řádek prázdné tabulky
}

async function overSloupce(ev, rel) {
  const [ho, hu] = await Promise.all([hlavicka(ev, "Opatreni", rel), hlavicka(ev, "Uvolneni", rel)]);
  if (ho.join("|") !== SL_OPATRENI.join("|") || hu.join("|") !== SL_UVOLNENI.join("|"))
    throw new Chyba("Sloupce v evidenci se liší od očekávaných (někdo je přidal, přejmenoval nebo přeházel). Nic se nezměnilo.");
}

const jakoSlovnik = (sloupce, r) => Object.fromEntries(sloupce.map((s, i) => [s, r.hodnoty[i]]));
const patriZakovi = (sloupce, r, klic) => { const d = jakoSlovnik(sloupce, r); return klicZaka(d["Žák"], d["Třída"]) === klic; };
/** Otisk žákových řádků: když se liší od načteného, někdo žáka mezitím změnil. */
const otiskRadku = (ro, ru) => JSON.stringify([ro.map(r => r.hodnoty), ru.map(r => r.hodnoty)]);

// ---------- čtení ----------
export async function nacti(ev) {
  await overSloupce(ev);
  const [ro, ru, cis, meta] = await Promise.all([
    telo(ev, "Opatreni"), telo(ev, "Uvolneni"),
    ev.k.get(`${ev.wb}/worksheets/${encodeURIComponent("Číselníky")}/usedRange?$select=values`),
    ev.k.get(`${ev.polozka}?$select=name,lastModifiedDateTime,lastModifiedBy`),
  ]);
  const radkyCis = (cis.values || []).slice(1);
  const sloupec = i => radkyCis.map(r => cisty(r[i])).filter(Boolean);
  const druhy = radkyCis.filter(r => cisty(r[0]) && cisty(r[0]) !== "?").map(r => [cisty(r[0]), cisty(r[1])]);
  if (!druhy.some(([kod]) => kod === "ZAH")) druhy.push(["ZAH", "studuje v zahraničí"]);
  druhy.push(["?", "druh nevyplněný"]);
  const zmena = new Date(meta.lastModifiedDateTime);
  const kdo = meta.lastModifiedBy?.user?.displayName;
  return {
    vygenerovano: new Date().toLocaleString("cs-CZ"),
    zdroje: [{ nazev: meta.name, zmeneno: `${zmena.toLocaleDateString("cs-CZ")} v ${zmena.toLocaleTimeString("cs-CZ", { hour: "2-digit", minute: "2-digit" })}${kdo ? " (" + kdo + ")" : ""}` }],
    druhy: druhy.map(([kod, popis]) => ({ kod, popis })),
    budovy: sloupec(3),
    doporucil: sloupec(5),
    zaci: sloz(ro, ru, druhy),
  };
}

/** Řádky tabulek → žáci pro přehled (stejné jako sloz() v prehled_opatreni.py). */
export function sloz(ro, ru, druhy) {
  const zname = new Set(druhy.map(d => d[0]));
  const poradi = druhy.map(d => d[0]);
  const zaci = new Map();
  for (const r of ro) {
    const d = jakoSlovnik(SL_OPATRENI, r);
    const zak = cisty(d["Žák"]), trida = cisty(d["Třída"]);
    if (!zak) continue;
    const k = klicZaka(zak, trida);
    if (!zaci.has(k)) zaci.set(k, { zak, trida, budova: cisty(d["Budova"]), druhy: [], zaznamy: [], uvolneni: [], poznamky: [], nesoulad: [], _ro: [], _ru: [] });
    const s = zaci.get(k);
    s._ro.push(r);
    const budova = cisty(d["Budova"]);
    if (budova && s.budova && budova !== s.budova) s.nesoulad.push(`budova ${s.budova} vs. ${budova} (ř. ${r.radek})`);
    s.budova = s.budova || budova;
    let druh = cisty(d["Druh"]).toUpperCase() || "?";
    if (!zname.has(druh)) { s.nesoulad.push(`neznámý druh „${druh}“ (ř. ${r.radek})`); druh = "?"; }
    if (!s.druhy.includes(druh)) s.druhy.push(druh);
    const posIso = datumIso(d["Posudek do"]);
    const posText = [posIso ? "" : cisty(d["Posudek do"]), cisty(d["Platnost (text)"])].filter(Boolean).join(" · ");
    const od = datumIso(d["Platí od"]) || cisty(d["Platí od"]) || null;
    s.zaznamy.push({
      zdroj: `${r.list}, ř. ${r.radek}`,
      druhy: [druh],
      upresneni: [cisty(d["Doporučil"]), cisty(d["Upřesnění"])].filter(Boolean),
      typ_puvodne: "",
      opatreni: String(d["Opatření – co zohlednit"] ?? "").trim(),
      posudek: { text: [posIso ? datumCz(posIso) : "", posText].filter(Boolean).join(" · "), datum: posIso },
      ...(od ? { plati_od: od } : {}),
      pole: Object.fromEntries(SL_OPATRENI.map(c => [c, hodnota(c, d[c])])),
    });
    if (cisty(d["Poznámka"])) s.poznamky.push(cisty(d["Poznámka"]));
  }
  for (const r of ru) {
    const d = jakoSlovnik(SL_UVOLNENI, r);
    const s = zaci.get(klicZaka(d["Žák"], d["Třída"]));
    if (!s) continue;   // uvolnění bez řádku v Opatření: v přehledu chybí (jako v Pythonu)
    s._ru.push(r);
    s.uvolneni.push({ den: cisty(d["Den"]), hodiny: [cisty(d["Hodiny"]), cisty(d["Předměty"])].filter(Boolean).join(" – "),
      pole: Object.fromEntries(SL_UVOLNENI.map(c => [c, hodnota(c, d[c])])) });
    if (cisty(d["Poznámka"])) s.poznamky.push(cisty(d["Poznámka"]));
  }
  const podleJmena = new Map();
  for (const s of zaci.values()) {
    const k = klicJmena(s.zak);
    podleJmena.set(k, [...(podleJmena.get(k) || []), s]);
  }
  for (const sk of podleJmena.values()) if (sk.length > 1)
    for (const s of sk) s.nesoulad.push(`stejné jméno i ve třídě ${sk.filter(x => x !== s).map(x => x.trida).join(", ")} (jmenovec, nebo překlep ve třídě?)`);
  for (const s of zaci.values()) {
    s.druhy.sort((a, b) => poradi.indexOf(a) - poradi.indexOf(b));
    s.posudky = [...new Set(s.zaznamy.filter(z => !z.druhy.includes("ZAH")).map(z => z.posudek.datum).filter(Boolean))].sort();
    s.otisk = otiskRadku(s._ro, s._ru);
    delete s._ro; delete s._ru;
  }
  return [...zaci.values()].sort((a, b) => cmpTrida(a.trida, b.trida) || a.zak.localeCompare(b.zak, "cs"));
}

// ---------- zápis ----------
/** Kontrola formuláře (jako over_zaka v aplikace.py). */
export function overZaka(z) {
  const zak = cisty(z.zak), trida = cisty(z.trida);
  if (!zak || !trida) throw new Chyba("Vyplň jméno žáka a třídu.");
  const opatreni = (z.opatreni || []).filter(o => cisty(o["Druh"])).map(o => ({ ...o }));
  if (!opatreni.length) throw new Chyba("Žák musí mít aspoň jedno opatření s vybraným druhem.");
  for (const o of opatreni) {
    // Pojistka pro starší nedatový text z Excelu; formulář datum kontroluje před odesláním.
    const v = cisty(o["Posudek do"]);
    if (v && !datumIso(v) && !cisty(o["Platnost (text)"])) { o["Platnost (text)"] = v; o["Posudek do"] = ""; }
  }
  return { zak, trida, budova: cisty(z.budova), opatreni,
    uvolneni: (z.uvolneni || []).filter(u => Object.values(u).some(v => cisty(v))) };
}

/** Kam vložit nové řádky: na místo prvního starého, jinak za poslední řádek stejné třídy, jinak na konec. */
function pozice(sloupce, radky, stare, trida) {
  if (stare.length) return stare[0].index;
  const it = sloupce.indexOf("Třída");
  const stejne = radky.filter(r => cisty(r.hodnoty[it]) === trida);
  return stejne.length ? stejne[stejne.length - 1].index + 1 : radky.length;
}

/**
 * Přidá (puvodni = null), upraví (puvodni + zak) nebo odebere (jen puvodni) žáka.
 * puvodni = {zak, trida, otisk}; otisk z načtení hlídá, že žáka mezitím nikdo nezměnil.
 *
 * Pořadí je zvolené tak, aby chyba uprostřed nic neztratila: nejdřív se vloží nové řádky,
 * teprve potom se smažou staré. Spadne-li to mezi tím, žák je v evidenci dvakrát, ne vůbec.
 */
export async function uloz(ev, puvodni, zak) {
  const s = await ev.k.post(`${ev.wb}/createSession`, { persistChanges: true });
  const rel = s?.id;
  if (!rel || s.persistChanges === false) {
    // relace, která se neukládá: úpravy by se po zavření potichu ztratily
    if (rel) { try { await ev.k.post(`${ev.wb}/closeSession`, {}, rel); } catch (e) { /* vyprší sama */ } }
    throw new Chyba("Evidence je jen ke čtení. Úpravy nejde uložit.", 403);
  }
  try {
    await overSloupce(ev, rel);
    const [ro, ru] = await Promise.all([telo(ev, "Opatreni", rel), telo(ev, "Uvolneni", rel)]);
    const klic = puvodni ? klicZaka(puvodni.zak, puvodni.trida) : null;
    const stareO = klic ? ro.filter(r => patriZakovi(SL_OPATRENI, r, klic)) : [];
    const stareU = klic ? ru.filter(r => patriZakovi(SL_UVOLNENI, r, klic)) : [];
    if (klic && !stareO.length) throw new Chyba("Žáka se v evidenci nepodařilo najít (mezitím ho někdo odebral nebo přejmenoval). Aktuální stav jsem načetl, zavři formulář.");
    if (klic && puvodni.otisk !== otiskRadku(stareO, stareU))
      throw new Chyba("Žáka mezitím někdo změnil. Aktuální stav jsem načetl: zavři formulář, otevři žáka znovu a úpravu udělej znovu.");

    let noveO = [], noveU = [], z = null;
    if (zak) {
      z = overZaka(zak);
      const novyKlic = klicZaka(z.zak, z.trida);
      if (novyKlic !== klic && ro.some(r => patriZakovi(SL_OPATRENI, r, novyKlic)))
        throw new Chyba(`Žák ${z.zak} ve třídě ${z.trida} už v evidenci je.`);
      const starePrevod = Object.fromEntries(stareO.map(r => { const d = jakoSlovnik(SL_OPATRENI, r); return [cisty(d["Druh"]).toUpperCase(), d["Převod"]]; }));
      const dnes = new Date().toLocaleDateString("cs-CZ");
      noveO = z.opatreni.map(o => {
        const h = { "Třída": z.trida, "Budova": z.budova, "Žák": z.zak, ...o };
        h["Druh"] = cisty(o["Druh"]).toUpperCase();
        h["Převod"] = cisty(starePrevod[h["Druh"]]) || `zapsáno v aplikaci ${dnes}`;
        return SL_OPATRENI.map(s => naBunku(s, h[s]));
      });
      noveU = z.uvolneni.map(u => SL_UVOLNENI.map(s => naBunku(s, { "Třída": z.trida, "Žák": z.zak, ...u }[s])));
    }

    // 1) vložit nové
    const vloz = async (tabulka, sloupce, radky, stare, nove) => {
      if (!nove.length) return 0;
      const kam = pozice(sloupce, radky, stare, z.trida);
      await ev.k.post(`${ev.wb}/tables/${tabulka}/rows/add`, { index: kam, values: nove }, rel);
      return { kam, pocet: nove.length };
    };
    const vO = await vloz("Opatreni", SL_OPATRENI, ro, stareO, noveO);
    const vU = await vloz("Uvolneni", SL_UVOLNENI, ru, stareU, noveU);

    // 2) smazat staré odspodu (indexy za vloženými řádky se posunuly o počet vložených).
    // Relace sešitu nezamyká, proto se před každým smazáním znovu přečte, co na indexu leží:
    // když to není očekávaný řádek (někdo mezitím vložil nebo smazal řádek), zápis se zastaví.
    const smaz = async (tabulka, stare, v) => {
      const plan = stare.map(r => ({ i: r.index + (v && r.index >= v.kam ? v.pocet : 0), hodnoty: r.hodnoty }))
        .sort((a, b) => b.i - a.i);
      for (const { i, hodnoty } of plan) {
        const radek = await ev.k.get(`${ev.wb}/tables/${tabulka}/rows/$/itemAt(index=${i})?$select=values`, rel);
        if (JSON.stringify(radek?.values?.[0]) !== JSON.stringify(hodnoty))
          throw new Chyba("Evidence se během ukládání změnila (zapisoval někdo další). Zápis zastaven, nic cizího se nesmazalo. "
            + "Zavři formulář a zkontroluj žáka, může v evidenci být dvakrát.");
        await ev.k.del(`${ev.wb}/tables/${tabulka}/rows/$/itemAt(index=${i})`, rel);
      }
    };
    // uvolnění dřív než opatření: kdyby mazání spadlo, žák s opatřením zůstane vidět a jde odebrat znovu
    await smaz("Uvolneni", stareU, vU);
    await smaz("Opatreni", stareO, vO);
  } finally {
    try { await ev.k.post(`${ev.wb}/closeSession`, {}, rel); } catch (e) { /* relace vyprší sama */ }
  }
}

// Jméno: v evidenci jeden sloupec „Žák“ (PŘÍJMENÍ Jméno Druhé), ve formuláři tři pole.
// slozJmenoZ(...rozdelJmeno(x)) musí vrátit x (po sjednocení mezer), jinak by úprava jiného pole změnila jméno.
export function rozdelJmeno(cele){
  const s = String(cele ?? "").trim().split(/\s+/).filter(Boolean);
  if(!s.length) return ["","",""];
  const velke = t => /\p{L}/u.test(t) && t === t.toLocaleUpperCase("cs") && t !== t.toLocaleLowerCase("cs") && [...t].filter(c=>/\p{L}/u.test(c)).length > 1;
  let n = 0; while(n < s.length - 1 && velke(s[n])) n++;
  if(n === 0) n = 1;                        // příjmení není velkými písmeny: bere se první slovo
  return [s.slice(0,n).join(" "), s[n] || "", s.slice(n+1).join(" ")];
}
export const slozJmenoZ = (...casti) => casti.map(c => (c || "").trim()).filter(Boolean).join(" ").replace(/\s+/g, " ");
