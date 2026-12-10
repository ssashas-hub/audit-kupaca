'use strict';
/* Audit kupaca – aplikacija za komercijalistu na terenu.
   Podaci: SharePoint lista „Lične karte kupaca” preko Microsoft Graph-a.
   Rad bez mreže: kupci se čuvaju u telefonu, izmene i fotografije čekaju u redu dok se veza ne vrati. */

const C = window.APP_CONFIG || {};
const DEMO = !C.clientId || /[?&]demo/.test(location.search);
const SCOPES = ['Sites.ReadWrite.All', 'User.Read'];

/* ---------- šifarnici (moraju da se poklapaju sa izborima u listi) ---------- */
const STATUS = ['aktivan', 'neaktivan', 'potencijalni', 'zatvoren'];
const SEG = ['ZDRAVA HRANA KOMPLET - BIOLINE', 'ZDRAVA HRANA NAMENSKA', 'RINFUZNA ROBA / PIJAČNA PRODAVNICA', 'PILJARA', 'APOTEKA / BILJNA APOTEKA', 'MEŠOVITA ROBA / TT - MALA PRODAVNICA', 'MEŠOVITA ROBA / TT - VELIKA PRODAVNICA', 'CANDY SHOP', 'KAFANA / RESTORAN / KAFIĆ SA HRANOM / PICERIJA / BRZA HRANA', 'KETERING / ISHRANA RADNIKA / PROSLAVE', 'POSLASTIČARNICA', 'PEKARA', 'SMOOTHIE SHOP / KAFETERIJA / ČAJDŽINICA / KAFIĆ BEZ HRANE', 'PROIZVODNJA KOLAČA', 'PROIZVODNJA HLEBA I PECIVA', 'PROIZVODNJA KONDITORSKIH PROIZVODA', 'PRERADA MESA', 'PRERADA VOĆA I POVRĆA', 'PAKERAJI', 'OSTALI NESVRSTANI'];
const TER = ['1.01 KRUŠEVAC', '1.02 TRSTENIK', '1.03 ALEKSANDROVAC', '2.01 NEGOTIN', '2.02 ZAJEČAR', '2.03 BOR', '3.01 PROKUPLJE', '3.02 VRANJE', '3.03 LESKOVAC', '4.01 NIŠ', '4.011 NIŠ CENTAR', '4.012 NIŠ SEVER', '4.013 NIŠ JUG', '4.02 ALEKSINAC', '4.03 PIROT', '5.01 PARAĆIN', '5.02 SVILAJNAC', '5.03 JAGODINA', '5.04 KRAGUJEVAC', '5.05 NOVI SAD', '5.06 BEOGRAD', '6.01 KRALJEVO', '6.02 NOVI PAZAR', '6.03 UŽICE', '9 IZVOZ'];
const NRAZ = ['VOZI SE PO RASPOREDU', 'VOZI SE PO POTREBI', 'DOLAZI PO ROBU', 'ŠALJE SE KURIRSKOM SLUŽBOM O NAŠEM TROŠKU', 'ŠALJE SE KURIRSKOM SLUŽBOM O NJIHOVOM TROŠKU'];
const NPOZ = ['KUPAC SE ZOVE PREMA RASPOREDU', 'KUPAC ZOVE SAM PO POTREBI', 'KUPAC NARUČUJE PREKO SAJTA', 'KUPAC DOLAZI SAM'];
const PLAC = ['odmah po prijemu robe', 'na valutu'];
const OBIL = ['801 OBILAZAK NEDELJNO', '802 OBILAZAK DVONEDELJNO', '803 OBILAZAK MESEČNO', '804 OBILAZAK KVARTALNO', '805 OBILAZAK POLUGODIŠNJE', '806 OBILAZAK GODIŠNJE', '809 NE OBILAZI SE'];
const ISH = ['obrađen', 'vratiti se', 'zatvoren / ne postoji', 'odbio saradnju'];
const VEL = ['mali', 'srednji', 'veliki'];
const POT = ['nizak', 'srednji', 'visok'];
const ASORT = ['zdrava hrana', 'čajevi RF', 'Bioline', 'bombone - slatkiši', 'kuhinja - torte', 'grickalice', 'jezgra', 'suvo voće'];
const DANI = ['PONEDELJAK', 'UTORAK', 'SREDA', 'ČETVRTAK', 'PETAK', 'SUBOTA'];
const DANI_K = ['Pon', 'Uto', 'Sre', 'Čet', 'Pet', 'Sub'];

/* ---------- koraci audita ---------- */
const STEPS = [
  { k: 'status', t: 'Status kupca', type: 'one', f: 'StatusNovi', o: STATUS, bs: f => f.field_11 },
  { k: 'seg', t: 'Segment', type: 'one', f: 'AuditSegment', o: SEG, bs: f => f.field_14, find: true },
  { k: 'ter', t: 'Teren', type: 'one', f: 'AuditTeren', o: TER, bs: f => [f.field_8, f.field_9].filter(Boolean).join(' · '), find: true },
  { k: 'nraz', t: 'Način razvoza', type: 'one', f: 'AuditNacinRazvoza', o: NRAZ },
  { k: 'raz', t: 'Dani razvoza', type: 'days', f: 'AuditRazvoz', pre: 'V ', six: true, bs: f => f.field_15 },
  { k: 'npoz', t: 'Način pozivanja', type: 'one', f: 'AuditNacinPozivanja', o: NPOZ },
  { k: 'poz', t: 'Dani poziva za trebovanje', type: 'days', f: 'AuditPozivanje', pre: '', six: false, bs: f => f.field_16 },
  { k: 'kon', t: 'Kontakti', type: 'contacts', bs: f => [f.field_7, f.field_5].filter(Boolean).join(' · ') },
  { k: 'rv', t: 'Radno vreme', type: 'text', f: 'RadnoVreme', ph: 'npr. 8–20, sub 8–14, ned ne radi', quick: ['7–15', '8–16', '8–20', '7–21', 'sub 8–14', 'ned ne radi'] },
  { k: 'plac', t: 'Način plaćanja', type: 'one', f: 'AuditNacinPlacanja', o: PLAC, hint: 'Pitaj kupca: plaća odmah po prijemu robe ili na valutu.' },
  { k: 'vp', t: 'Veličina i potencijal', type: 'pair' },
  { k: 'as', t: 'Naš asortiman', type: 'asort', hint: 'Za svaku grupu: da li je drži ili ne.' },
  { k: 'nab', t: 'Od koga još nabavlja', type: 'area', f: 'NabavljaOd', ph: 'Dobavljači, šta kupuje kod njih, po kojim uslovima…' },
  { k: 'obil', t: 'Plan obilaska', type: 'one', f: 'AuditPlanObilaska', o: OBIL, extra: 'monitoring' },
  { k: 'foto', t: 'Fotografija objekta', type: 'photo' },
  { k: 'kraj', t: 'Beleška i ishod', type: 'end' }
];

/* ---------- stanje ---------- */
const S = {
  items: [], site: null, list: null, account: null, pca: null,
  view: 'danas', teren: null, from: 'danas', ktab: 'pregled', log: [], lastV: {}, pravac: null, showAll: false, nk: null, noteNew: false, filter: 'open', sort: 'promet', q: '',
  cur: null, step: 0, d: null, photos: [], online: navigator.onLine, pending: 0, syncing: false,
  logList: null, day: null, visit: null, busy: false
};
const RADIUS = C.visitRadius || 50, MAXACC = C.maxAccuracy || 100, MAPACC = C.mapAccuracy || 10, MAPWAIT = 45000;
const LS_DAY = 'ak_day_v1', LS_VISIT = 'ak_visit_v1';
try { S.day = JSON.parse(localStorage.getItem(LS_DAY) || 'null'); S.visit = JSON.parse(localStorage.getItem(LS_VISIT) || 'null'); } catch (e) { }
const saveDay = () => { try { localStorage.setItem(LS_DAY, JSON.stringify(S.day)); localStorage.setItem(LS_VISIT, JSON.stringify(S.visit)); } catch (e) { } };
const dayOn = () => S.day && S.day.date === new Date().toLocaleDateString('sr-RS') && !S.day.end;
const userName = () => DEMO ? 'proba@ekoline.rs' : (S.account && S.account.username) || '';
const ROLES = Object.fromEntries(Object.entries(C.roles || {}).map(([k, v]) => [k.toLowerCase(), v]));
// test režim (samo pravi admin): preskače GPS uz objašnjenja, sve zapise označava kao test, može "gledaj kao" drugu ulogu
const LS_TEST = 'ak_test_v1';
S.test = (() => { try { return JSON.parse(localStorage.getItem(LS_TEST) || 'null'); } catch (e) { return null; } })();
const realRole = () => ROLES[userName().toLowerCase()] || C.defaultRole || 'op';
const TEST = () => !DEMO && !!(S.test && S.test.on && realRole() === 'admin');
// čije podatke ekran prikazuje (u "gledaj kao" – te osobe; upis uvek ide pod pravim nalogom, označen kao test)
const meRead = () => (TEST() && S.test.as) ? (Object.keys(ROLES).find(e => ROLES[e] === S.test.as && e !== 'powerapps@ekolineks.onmicrosoft.com') || me()) : me();
function saveTest() { try { localStorage.setItem(LS_TEST, JSON.stringify(S.test)); } catch (e) { } }
const TMARK = '[TEST]';
const isTestLog = e => String(e.m || '').startsWith(TMARK);
const LOG = () => TEST() ? S.log : S.log.filter(e => !isTestLog(e));
const TF = { plan: 'Napomena', zad: 'Title', por: 'Tekst', ods: 'Napomena', konk: 'Napomena', tik: 'Title' };
const isTestX = (k, f) => !!TF[k] && String((f || {})[TF[k]] || '').startsWith(TMARK);
const isTestItem = it => /^NOVO-TEST/.test(String(it && it.f && it.f.Title || ''));
let _thT = 0;
function testHint(txt) {
  if (!TEST()) return;
  let el = document.getElementById('thint');
  if (!el) { el = document.createElement('div'); el.id = 'thint'; el.className = 'thint'; el.addEventListener('click', () => el.remove()); document.body.appendChild(el); }
  el.innerHTML = `<b>🧪 Na terenu:</b> ${esc(txt)}<div class="s">Ti si u test režimu, pa se ovo preskače. Dodirni za zatvaranje.</div>`;
  clearTimeout(_thT); _thT = setTimeout(() => { const e = document.getElementById('thint'); if (e) e.remove(); }, 12000);
}
const hhmm = t => new Date(t).toLocaleTimeString('sr-RS', { hour: '2-digit', minute: '2-digit' });

/* ---------- lokacija ---------- */
function getPos(ms) {
  if (DEMO) return Promise.resolve({ lat: 43.5800 + Math.random() * 0.0004, lon: 21.3300 + Math.random() * 0.0004, acc: 12 });
  return new Promise((res, rej) => {
    if (!navigator.geolocation) return rej(new Error('Telefon ne daje lokaciju.'));
    navigator.geolocation.getCurrentPosition(
      p => res({ lat: p.coords.latitude, lon: p.coords.longitude, acc: Math.round(p.coords.accuracy) }),
      e => rej(new Error(e.code === 1 ? 'Dozvoli aplikaciji pristup lokaciji (podešavanja pretraživača).' : 'Lokacija nije dostupna. Izađi napolje ili uključi GPS i pokušaj ponovo.')),
      { enableHighAccuracy: true, timeout: ms || 25000, maximumAge: 0 });
  });
}
const parseLoc = s => { const m = String(s || '').match(/(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)(?:\s*\(±(\d+))?/); return m ? { lat: +m[1], lon: +m[2], acc: m[3] ? +m[3] : MAPACC } : null; };
// precizno mapiranje objekta: prati GPS dok preciznost ne padne na MAPACC ili istekne vreme
function getPrecise(onTick) {
  if (DEMO) return new Promise(res => { let a = 24; const t = setInterval(() => { a -= 7; onTick && onTick(Math.max(a, 4)); if (a <= 4) { clearInterval(t); res({ lat: 43.5800 + Math.random() * 0.00005, lon: 21.3300 + Math.random() * 0.00005, acc: 4 }); } }, 300); });
  return new Promise((res, rej) => {
    if (!navigator.geolocation) return rej(new Error('Telefon ne daje lokaciju.'));
    let best = null, done = false;
    const stop = (fn, v) => { if (done) return; done = true; navigator.geolocation.clearWatch(w); clearTimeout(t); fn(v); };
    const w = navigator.geolocation.watchPosition(p => {
      const c = { lat: p.coords.latitude, lon: p.coords.longitude, acc: Math.round(p.coords.accuracy) };
      if (!best || c.acc < best.acc) best = c;
      onTick && onTick(c.acc);
      if (c.acc <= MAPACC) stop(res, c);
    }, e => { if (e.code === 1) stop(rej, new Error('Dozvoli aplikaciji pristup lokaciji (podešavanja pretraživača).')); }, { enableHighAccuracy: true, maximumAge: 0 });
    const t = setTimeout(() => stop(rej, new Error(best ? `Signal nije dovoljno precizan (najbolje ±${best.acc} m, treba ±${MAPACC} m). Stani ispred ulaza, dalje od zidova i krošnji, pa pokušaj ponovo.` : 'Nema GPS signala. Izađi napolje i pokušaj ponovo.')), MAPWAIT);
  });
}
// provera mesta pre prvog mapiranja: telefon mora biti blizu mesta kupca (OpenStreetMap, keš u telefonu)
const TOWNKM = C.townRadiusKm || 15;
// brza lokacija za kraj posete, belešku i kraj dana: najviše 8 s, bez lokacije se nastavlja; u test režimu se preskače uz objašnjenje
async function gpsQuick(hint) { if (TEST()) { testHint(hint); return null; } try { return await getPos(8000); } catch (e) { return null; } }
async function townPos(name) {
  const key = String(name || '').trim().toUpperCase(); if (!key) return null;
  let cache = {}; try { cache = JSON.parse(localStorage.getItem('ak_towns_v1') || '{}'); } catch (e) { }
  if (cache[key] !== undefined) return cache[key];
  if (DEMO) { const demo = { 'KRUŠEVAC': { lat: 43.58, lon: 21.33 }, 'TRSTENIK': { lat: 43.617, lon: 21.0 }, 'KRAGUJEVAC': { lat: 44.012, lon: 20.911 }, 'NIŠ': { lat: 43.32, lon: 21.896 }, 'JAGODINA': { lat: 43.977, lon: 21.261 } }; return demo[key] || null; }
  try {
    const ctl = new AbortController(); setTimeout(() => ctl.abort(), 8000);
    const r = await fetch('https://nominatim.openstreetmap.org/search?format=json&limit=1&countrycodes=rs,ba,me&q=' + encodeURIComponent(name), { signal: ctl.signal, headers: { 'Accept-Language': 'sr' } });
    const j = await r.json(); const v = j && j[0] ? { lat: +j[0].lat, lon: +j[0].lon } : null;
    cache[key] = v; try { localStorage.setItem('ak_towns_v1', JSON.stringify(cache)); } catch (e) { }
    return v;
  } catch (e) { return undefined; } // nema mreže – ne može da se proveri
}
const fmtLoc = p => p.lat.toFixed(6) + ', ' + p.lon.toFixed(6) + ' (±' + p.acc + ' m)';
function dist(a, b) { const R = 6371000, r = x => x * Math.PI / 180, dl = r(b.lat - a.lat), dn = r(b.lon - a.lon); const h = Math.sin(dl / 2) ** 2 + Math.cos(r(a.lat)) * Math.cos(r(b.lat)) * Math.sin(dn / 2) ** 2; return Math.round(2 * R * Math.asin(Math.sqrt(h))); }
async function logEvent(type, pos, it, extra = {}) {
  const f = { Title: type, Korisnik: userName(), Vreme: new Date().toISOString() };
  if (pos) { f.Lat = pos.lat; f.Lon = pos.lon; f.Tacnost = pos.acc; }
  if (it) { f.KupacSifra = String(it.f.Title || ''); f.KupacNaziv = String(it.f.field_1 || ''); f.KupacId = String(it.id); }
  Object.assign(f, extra);
  if (TEST()) f.Napomena = TMARK + ' ' + (f.Napomena || '') + (S.test.as ? ` (kao ${S.test.as})` : '');
  S.log.push({ t: f.Title, v: f.Vreme, s: f.KupacSifra || '', n: f.KupacNaziv || '', k: f.Korisnik, u: f.Udaljenost, m: f.Napomena || '' }); saveLog(); buildLogIndex();
  await queue({ type: 'log', fields: f });
}
if (DEMO) window.__t = { S, get DB() { return DB; } };
const $app = document.getElementById('app');

/* ---------- pomoćne ---------- */
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const num = v => Number(v) || 0;
const money = n => { n = num(n); return n >= 1e6 ? (n / 1e6).toFixed(1).replace('.', ',') + ' mil' : n >= 1000 ? Math.round(n / 1000) + ' hilj.' : (n ? Math.round(n) + ' din' : '—'); };
const cv = v => (v && typeof v === 'object' && 'Value' in v) ? v.Value : v; // vrednost izbora
const arr = v => Array.isArray(v) ? v : (v ? [v] : []);
const split = s => String(s || '').split(',').map(x => x.trim()).filter(Boolean);
const today = () => new Date().toISOString().slice(0, 10);
const daysAgo = d => { if (!d) return null; const t = Date.parse(d); return isNaN(t) ? null : Math.floor((Date.now() - t) / 864e5); };
const fmtDate = d => { if (!d) return '—'; const x = new Date(d); return isNaN(x) ? d : x.toLocaleDateString('sr-RS'); };
const terenOf = it => cv(it.f.AuditTeren) || 'Bez terena';
/* ---------- plan obilaska ---------- */
const OBIL_DAYS = { '801': 7, '802': 14, '803': 30, '804': 91, '805': 182, '806': 365, '809': 0 };
const FAR_TER = ['2.01', '2.02', '2.03']; // daleki tereni (Negotin, Zaječar, Bor): najviše kvartalno
const klasaOf = it => { const k = String(it.f.field_13 || it.f.field_12 || '').trim().toUpperCase(); return /^[A-E]/.test(k) ? k[0] : ''; };
function planOf(it) {
  const a = cv(it.f.AuditPlanObilaska);
  if (a) { const c = String(a).slice(0, 3); return { code: c, days: OBIL_DAYS[c] ?? 0, label: String(a).slice(4).toLowerCase(), set: true }; }
  const t = terenOf(it);
  if (/BEOGRAD|NOVI SAD/.test(t)) return { code: '809', days: 0, label: 'ne obilazi se (predlog)', set: false };
  let c = { A: '802', B: '803', C: '804', D: '805', E: '806' }[klasaOf(it)] || '804';
  if (FAR_TER.some(p => t.startsWith(p)) && OBIL_DAYS[c] < 91) c = '804';
  return { code: c, days: OBIL_DAYS[c], label: OBIL.find(o => o.startsWith(c)).slice(4).toLowerCase() + ' (predlog)', set: false };
}
function lastVisit(it) { const a = S.lastV[String(it.f.Title)] || 0, b = it.f.DatumObilaska ? Date.parse(it.f.DatumObilaska) || 0 : 0; return Math.max(a, b) || null; }
// null = ne ide na plan; over = dana kašnjenja (negativno = za toliko dana dolazi na red)
function dueOf(it) {
  if (cv(it.f.StatusNovi) === 'zatvoren') return null;
  const p = planOf(it), ob = !!it.f.Obici;
  if (!p.days && !ob) return null;
  const lv = lastVisit(it);
  if (ob) return { top: true, ob, lv, p, over: lv ? Math.floor((Date.now() - lv) / 864e5) : null };
  if (!lv) return { top: true, never: true, p, over: null };
  return { top: false, lv, p, over: Math.floor((Date.now() - lv - p.days * 864e5) / 864e5) };
}
const LS_LOG = 'ak_log_v1', LS_PRAVAC = 'ak_pravac_v1';
try { S.log = JSON.parse(localStorage.getItem(LS_LOG) || '[]'); } catch (e) { S.log = []; }
try { const pv = JSON.parse(localStorage.getItem(LS_PRAVAC) || 'null'); S.pravac = pv && pv.date === new Date().toLocaleDateString('sr-RS') ? pv : null; } catch (e) { }
function saveLog() { try { localStorage.setItem(LS_LOG, JSON.stringify(S.log.slice(-5000))); } catch (e) { } }
function buildLogIndex() {
  S.lastV = {};
  LOG().forEach(e => { if (e.s && /POSETE/.test(e.t)) { const t = Date.parse(e.v) || 0; if (t > (S.lastV[e.s] || 0)) S.lastV[e.s] = t; } });
}
buildLogIndex();
/* ---------- filteri ekrana Danas ---------- */
const norm = s => String(s || '').toUpperCase().replace(/Đ/g, 'DJ').normalize('NFD').replace(/[̀-ͯ]/g, '').trim();
const daysOf = v => { const t = norm(arr(v).join(',')), out = DANI.filter(d => t.includes(norm(d))); return out.length ? out : ['nije upisano']; };
const FDEF = {
  pravac: { l: 'po pravcu', ic: '🧭', t: 'Pravac', get: it => [terenOf(it)] },
  kat: { l: 'po kategoriji', ic: '🏷', t: 'Kategorija', get: it => [klasaOf(it) || 'bez kategorije'] },
  tip: { l: 'po tipu kupca', ic: '🏪', t: 'Tip kupca', get: it => [cv(it.f.AuditSegment) || 'bez segmenta'] },
  poz: { l: 'po danu poziva', ic: '📞', t: 'Dan poziva', get: it => daysOf(it.f.AuditPozivanje) },
  raz: { l: 'po danu razvoza', ic: '🚚', t: 'Dan razvoza', get: it => daysOf(it.f.AuditRazvoz) },
  st: { t: 'Status', get: it => [cv(it.f.StatusNovi) || 'nije upisan'] },
  plac: { t: 'Način plaćanja', get: it => [cv(it.f.AuditNacinPlacanja) || 'nije upisan'] },
  op: { t: 'Operater', get: it => [it.f.field_10 || 'nedodeljen'] },
  plan: { t: 'Plan obilaska', get: it => [planOf(it).label] },
  vel: { t: 'Veličina', get: it => [cv(it.f.Velicina) || 'nije upisana'] },
  pot: { t: 'Potencijal', get: it => [cv(it.f.Potencijal) || 'nije upisan'] },
  ob: { t: 'Oznaka „obići”', get: it => [it.f.Obici ? 'označen' : 'nije označen'] },
  lok: { t: 'Lokacija objekta', get: it => [parseLoc(it.f.Lokacija) ? 'zabeležena' : 'nije zabeležena'] },
  fin: { t: 'Plaćanje (BizniSoft)', get: it => { const f = finOf(it), b = bsKupac(it), o = []; if (b && String(b.blok) === '1') o.push('blokiran'); if (f && f.d > 0 && f.m > 30) o.push('kasni više od 30 dana'); if (f && f.d > 0) o.push('ima dospeli dug'); if (f && f.s > 0) o.push('ima saldo'); if (!o.length) o.push('bez duga'); return o; } }
};
const MAINF = ['pravac', 'kat', 'tip', 'poz', 'raz'], MOREF = ['fin', 'st', 'plac', 'op', 'plan', 'vel', 'pot', 'ob', 'lok'];
const LS_FLT = 'ak_flt_v1';
S.flt = {}; S.dq = ''; S.onlyDue = true; S.obOpen = true;
try { const x = JSON.parse(localStorage.getItem(LS_FLT) || 'null'); if (x && x.date === new Date().toLocaleDateString('sr-RS')) S.flt = x.f || {}; } catch (e) { }
if (!S.flt.pravac && S.pravac && S.pravac.t) S.flt.pravac = S.pravac.t;
const saveFlt = () => { try { localStorage.setItem(LS_FLT, JSON.stringify({ date: new Date().toLocaleDateString('sr-RS'), f: S.flt })); } catch (e) { } };
const selOf = k => S.flt[k] || [];
const fMatch = (it, skip) => Object.keys(S.flt).every(k => k === skip || !selOf(k).length || FDEF[k].get(it).some(v => selOf(k).includes(v)));
function fOptions(k) {
  const base = k === 'pravac' ? visItems() : visItems().filter(it => !selOf('pravac').length || selOf('pravac').includes(terenOf(it)));
  const c = {}; base.forEach(it => FDEF[k].get(it).forEach(v => c[v] = (c[v] || 0) + 1));
  const ord = { kat: ['A', 'B', 'C', 'D', 'E'], poz: DANI, raz: DANI }[k];
  return Object.keys(c).sort((a, b) => ord ? ((ord.indexOf(a) + 1 || 99) - (ord.indexOf(b) + 1 || 99)) : /^nije|^bez|^ned/.test(a) ? 1 : /^nije|^bez|^ned/.test(b) ? -1 : a.localeCompare(b, 'sr', { numeric: true })).map(v => [v, c[v]]);
}
// prozori: dugme Nazad (Android) zatvara prozor, a ne ekran
function modalOpen(m, close) { m._close = close; history.pushState({ modal: 1 }, ''); document.body.appendChild(m); }
function modalDone(m, cb) { m.remove(); if (history.state && history.state.modal) { S.skipPop = true; S.afterPop = cb || null; history.back(); setTimeout(() => { if (S.afterPop) { const c = S.afterPop; S.afterPop = null; S.skipPop = false; c(); } }, 400); } else if (cb) cb(); }
function pickSheet(title, groups) { // groups: [[key, title, [[val,count]], selected[]]]
  return new Promise(res => {
    const sel = {}; groups.forEach(([k, , , cur]) => sel[k] = new Set(cur));
    const m = document.createElement('div'); m.className = 'modal sheet';
    const paint = () => m.innerHTML = `<div class="box"><div class="mh"><h2>${esc(title)}</h2><button class="x" data-m="x" aria-label="Zatvori">✕</button></div><div class="sbody">${groups.map(([k, t, opts]) => `${groups.length > 1 ? `<div class="sh">${esc(t)}</div>` : ''}${opts.map(([v, n]) => `<button class="ck ${sel[k].has(v) ? 'on' : ''}" data-k="${k}" data-v="${esc(v)}"><span class="box2">${sel[k].has(v) ? '✓' : ''}</span><span class="grow">${esc(v)}</span><span class="s">${n}</span></button>`).join('') || '<div class="s">Nema podataka.</div>'}`).join('')}</div><div class="mbtn"><button class="btn" data-m="clear">Poništi</button><button class="btn pri" data-m="ok">Primeni</button></div></div>`;
    paint();
    m.addEventListener('click', e => {
      e.stopPropagation();
      const c = e.target.closest('.ck'); if (c) { const st = sel[c.dataset.k]; st.has(c.dataset.v) ? st.delete(c.dataset.v) : st.add(c.dataset.v); const sc = m.querySelector('.sbody').scrollTop; paint(); m.querySelector('.sbody').scrollTop = sc; return; }
      const b = e.target.closest('[data-m]');
      if (b && b.dataset.m === 'clear') { Object.values(sel).forEach(x => x.clear()); paint(); return; }
      if (b && b.dataset.m === 'ok') { const out = {}; Object.keys(sel).forEach(k => out[k] = [...sel[k]]); modalDone(m, () => res(out)); return; }
      if ((b && b.dataset.m === 'x') || e.target === m) { modalDone(m, () => res(null)); }
    });
    modalOpen(m, () => { m.remove(); res(null); });
  });
}
async function openFilter(k) {
  const r = k === 'more'
    ? await pickSheet('Još filtera', MOREF.map(x => [x, FDEF[x].t, fOptions(x), selOf(x)]))
    : await pickSheet(FDEF[k].t, [[k, FDEF[k].t, fOptions(k), selOf(k)]]);
  if (!r) return;
  Object.keys(r).forEach(x => { if (r[x].length) S.flt[x] = r[x]; else delete S.flt[x]; });
  saveFlt(); S.showAll = false; render();
}
// teren za nov objekat: po mestu, pa po najbližem kupcu sa lokacijom, pa po izabranom pravcu
function terenFor(mesto, pos, noSel) {
  const m = norm(mesto);
  if (m) {
    const c = {}; S.items.forEach(it => { const t = cv(it.f.AuditTeren); if (t && norm(it.f.field_4) === m) c[t] = (c[t] || 0) + 1; });
    const best = Object.entries(c).sort((a, b) => b[1] - a[1])[0]; if (best) return best[0];
    const t = TER.find(x => norm(x.slice(x.indexOf(' ') + 1)) === m); if (t) return t;
  }
  if (pos) { let bd = 15000, bt = null; S.items.forEach(it => { const l = parseLoc(it.f.Lokacija), t = cv(it.f.AuditTeren); if (l && t) { const d = dist(pos, l); if (d < bd) { bd = d; bt = t; } } }); if (bt) return bt; }
  if (noSel) return null;
  const sel = selOf('pravac'); return sel.length === 1 && sel[0] !== 'Bez terena' ? sel[0] : null;
}
// lokacija i vreme iz slike (EXIF), ako ih telefon nije sklonio
async function exifInfo(file) {
  try {
    const b = new DataView(await file.slice(0, 262144).arrayBuffer());
    if (b.getUint16(0) !== 0xFFD8) return null;
    let o = 2;
    while (o < b.byteLength - 10) {
      const mk = b.getUint16(o), len = b.getUint16(o + 2);
      if (mk === 0xFFE1 && b.getUint32(o + 4) === 0x45786966) {
        const t = o + 10, le = b.getUint16(t) === 0x4949, u16 = p => b.getUint16(p, le), u32 = p => b.getUint32(p, le);
        const ifd = p => { const n = u16(p), out = {}; for (let i = 0; i < n; i++) { const e = p + 2 + i * 12; out[u16(e)] = { cnt: u32(e + 4), off: e + 8 }; } return out; };
        const asc = e => { const p = e.cnt > 4 ? t + u32(e.off) : e.off; let x = ''; for (let i = 0; i < e.cnt - 1; i++) x += String.fromCharCode(b.getUint8(p + i)); return x; };
        const rat = (e, i) => { const p = t + u32(e.off) + i * 8; return u32(p) / (u32(p + 4) || 1); };
        const i0 = ifd(t + u32(t + 4)), res = {};
        if (i0[0x8769]) { const ex = ifd(t + u32(i0[0x8769].off)); if (ex[0x9003]) res.time = asc(ex[0x9003]); }
        if (i0[0x8825]) {
          const gg = ifd(t + u32(i0[0x8825].off));
          if (gg[2] && gg[4]) { const dms = e => rat(e, 0) + rat(e, 1) / 60 + rat(e, 2) / 3600; let lat = dms(gg[2]), lon = dms(gg[4]); if (gg[1] && asc(gg[1]) === 'S') lat = -lat; if (gg[3] && asc(gg[3]) === 'W') lon = -lon; if (lat && lon) { res.lat = +lat.toFixed(6); res.lon = +lon.toFixed(6); } }
        }
        return res;
      }
      if ((mk & 0xFF00) !== 0xFF00) break;
      o += 2 + len;
    }
  } catch (e) { }
  return null;
}
async function fetchLog() {
  if (!S.logList) return;
  let url = '/sites/' + S.site + '/lists/' + S.logList + '/items?$expand=fields($select=Title,Vreme,KupacSifra,KupacNaziv,Korisnik,Udaljenost,Napomena)&$top=999';
  const out = [];
  while (url) { const j = await g(url); j.value.forEach(x => { const f = x.fields; out.push({ t: f.Title, v: f.Vreme, s: f.KupacSifra || '', n: f.KupacNaziv || '', k: f.Korisnik || '', u: f.Udaljenost, m: f.Napomena || '' }); }); url = j['@odata.nextLink']; }
  const pend = (await DB.all()).filter(o => o.type === 'log').map(o => { const f = o.fields; return { t: f.Title, v: f.Vreme, s: f.KupacSifra || '', n: f.KupacNaziv || '', k: f.Korisnik || '', u: f.Udaljenost, m: f.Napomena || '' }; });
  S.log = out.concat(pend).sort((a, b) => String(a.v).localeCompare(String(b.v)));
  saveLog(); buildLogIndex();
}
const phoneOf = it => (split(it.f.field_5)[0] || '').replace(/[^\d+]/g, '');
// potvrda „Da li ste sigurni?” (sopstveni prozor, radi i u aplikaciji na početnom ekranu)
function askSure(title, body, ok = 'Da, siguran sam') {
  return new Promise(res => {
    const m = document.createElement('div'); m.className = 'modal';
    m.innerHTML = `<div class="box"><h2>${esc(title)}</h2><div class="mb">${body}</div><div class="mbtn"><button class="btn" data-m="0">Odustani</button><button class="btn pri" data-m="1">${esc(ok)}</button></div></div>`;
    m.addEventListener('click', e => { const b = e.target.closest('[data-m]'); if (!b && e.target !== m) return; e.stopPropagation(); modalDone(m, () => res(!!b && b.dataset.m === '1')); });
    modalOpen(m, () => { m.remove(); res(false); });
  });
}
function askChoice(title, opts) {
  return new Promise(res => {
    const m = document.createElement('div'); m.className = 'modal';
    m.innerHTML = `<div class="box"><h2>${esc(title)}</h2><div class="opts">${opts.map(([k, t, d]) => `<button class="opt" data-m="${k}"><span><b>${esc(t)}</b><br><span class="s">${esc(d)}</span></span></button>`).join('')}</div><div class="mbtn"><button class="btn" data-m="">Odustani</button></div></div>`;
    m.addEventListener('click', e => { const b = e.target.closest('[data-m]'); if (!b && e.target !== m) return; e.stopPropagation(); modalDone(m, () => res(b ? b.dataset.m : '')); });
    modalOpen(m, () => { m.remove(); res(''); });
  });
}
function toast(msg) { const t = document.getElementById('toast'); t.textContent = msg; t.hidden = false; clearTimeout(toast.h); toast.h = setTimeout(() => t.hidden = true, 2600); }

/* ---------- lokalno skladište ---------- */
const LS_ITEMS = 'ak_items_v1';
function saveItems() { try { localStorage.setItem(LS_ITEMS, JSON.stringify({ at: Date.now(), items: S.items })); } catch (e) { console.warn(e); } }
function loadCached() { try { const x = JSON.parse(localStorage.getItem(LS_ITEMS) || 'null'); return x ? x.items : null; } catch (e) { return null; } }

// Red čekanja u IndexedDB; ako telefon ne dozvoli IndexedDB, red radi u memoriji (dok je aplikacija otvorena).
const DB = {
  db: null, mem: null, seq: 1,
  open() {
    if (this.db) return Promise.resolve(this.db);
    if (this.mem) return Promise.resolve(null);
    return new Promise(res => {
      const done = db => { clearTimeout(tm); if (db) this.db = db; else if (!this.mem) this.mem = []; res(db || null); };
      const tm = setTimeout(() => done(null), 2500);
      try { const r = indexedDB.open('audit-kupaca', 1); r.onupgradeneeded = () => r.result.createObjectStore('q', { keyPath: 'id', autoIncrement: true }); r.onsuccess = () => done(r.result); r.onerror = () => done(null); }
      catch (e) { done(null); }
    });
  },
  async tx(mode, fn) { const db = await this.open(); if (!db) return null; return new Promise((res, rej) => { const t = db.transaction('q', mode); const st = t.objectStore('q'); const out = fn(st); t.oncomplete = () => res(out && out.result !== undefined ? out.result : out); t.onerror = () => rej(t.error); }); },
  async add(op) { await this.open(); if (this.mem) { op.id = this.seq++; this.mem.push(op); return op.id; } return this.tx('readwrite', st => st.add(op)); },
  async all() { await this.open(); return this.mem ? this.mem.slice() : this.tx('readonly', st => st.getAll()); },
  async del(id) { await this.open(); if (this.mem) { this.mem = this.mem.filter(o => o.id !== id); return; } return this.tx('readwrite', st => st.delete(id)); },
  async put(op) { await this.open(); if (this.mem) { const i = this.mem.findIndex(o => o.id === op.id); if (i >= 0) this.mem[i] = op; return; } return this.tx('readwrite', st => st.put(op)); }
};

/* ---------- prijava i Graph ---------- */
async function initAuth() {
  S.pca = new msal.PublicClientApplication({
    auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenantId, redirectUri: location.origin + location.pathname.replace(/\/$/, '/index.html') },
    cache: { cacheLocation: 'localStorage' }
  });
  await S.pca.initialize();
  const r = await S.pca.handleRedirectPromise();
  S.account = (r && r.account) || S.pca.getAllAccounts()[0] || null;
}
async function token() {
  try { return (await S.pca.acquireTokenSilent({ scopes: SCOPES, account: S.account })).accessToken; }
  catch (e) { await S.pca.acquireTokenRedirect({ scopes: SCOPES, account: S.account }); throw e; }
}
async function g(path, opt = {}) {
  const url = path.startsWith('http') ? path : 'https://graph.microsoft.com/v1.0' + path;
  const t = await token();
  const r = await fetch(url, { ...opt, headers: { Authorization: 'Bearer ' + t, ...(opt.body && !(opt.body instanceof Blob) ? { 'Content-Type': 'application/json' } : {}), ...(opt.headers || {}) } });
  if (!r.ok) throw new Error(r.status + ' ' + (await r.text()).slice(0, 300));
  return r.status === 204 ? null : r.json();
}
async function resolveList() {
  if (S.site && S.list) return;
  const site = await g('/sites/' + C.spHost + ':' + C.sitePath + '?$select=id');
  S.site = site.id;
  const lists = await g('/sites/' + S.site + '/lists?$select=id,displayName&$top=200');
  const l = lists.value.find(x => x.displayName === C.listName);
  if (!l) throw new Error('Nema liste ' + C.listName);
  S.list = l.id;
  const ll = lists.value.find(x => x.displayName === (C.logList || 'Dnevnik rada'));
  S.logList = ll ? ll.id : null;
}
async function fetchAll() {
  await resolveList();
  let url = '/sites/' + S.site + '/lists/' + S.list + '/items?$expand=fields&$top=999';
  const out = [];
  while (url) { const j = await g(url); j.value.forEach(x => out.push({ id: x.id, f: x.fields })); url = j['@odata.nextLink']; }
  return out;
}

/* ---------- red izmena (rad bez mreže) ---------- */
async function queue(op) {
  if (TEST()) {
    const it = op.itemId ? S.items.find(x => String(x.id) === String(op.itemId)) : null;
    const create = op.type === 'create' && /^NOVO-TEST/.test(String((op.fields || {}).Title || ''));
    if ((op.type === 'patch' && !isTestItem(it)) || (op.type === 'create' && !create) || op.type === 'photo') { console.info('test režim – ne šalje se', op.type); return; }
  }
  await DB.add(op); await countPending(); flush();
}
async function countPending() { S.pending = (await DB.all()).length; paintSync(); }
async function flush() {
  if (DEMO || S.syncing || !navigator.onLine) return;
  S.syncing = true; paintSync();
  try {
    await resolveList();
    const ops = await DB.all();
    for (const op of ops) {
      if (op.type === 'patch') {
        if (String(op.itemId).startsWith('tmp')) continue;
        await g('/sites/' + S.site + '/lists/' + S.list + '/items/' + op.itemId + '/fields', { method: 'PATCH', body: JSON.stringify(op.fields) });
      } else if (op.type === 'create') {
        const r = await g('/sites/' + S.site + '/lists/' + S.list + '/items', { method: 'POST', body: JSON.stringify({ fields: op.fields }) });
        const it = S.items.find(x => x.id === op.tmp); if (it) it.id = r.id;
        for (const o of await DB.all()) if (o.itemId === op.tmp) { o.itemId = r.id; await DB.put(o); }
        if (S.cur && S.cur.id === op.tmp) S.cur.id = r.id;
        if (S.visit && S.visit.id === op.tmp) S.visit.id = r.id;
        if (S.day && S.day.visits) S.day.visits.forEach(v => { if (v.id === op.tmp) v.id = r.id; });
        saveDay();
        saveItems();
      } else if (op.type === 'x') {
        if (!(await flushX(op))) continue;
      } else if (op.type === 'log') {
        if (!S.logList) throw new Error('Nema liste Dnevnik rada');
        const f = { ...op.fields }; if (String(f.KupacId || '').startsWith('tmp')) { const it = S.items.find(x => x.f.Title === f.KupacSifra); if (it && !String(it.id).startsWith('tmp')) f.KupacId = String(it.id); }
        await g('/sites/' + S.site + '/lists/' + S.logList + '/items', { method: 'POST', body: JSON.stringify({ fields: f }) });
      } else if (op.type === 'photo') {
        const path = encodeURIComponent(C.photoFolder) + '/' + encodeURIComponent(op.name);
        await g('/sites/' + S.site + '/drive/root:/' + path + ':/content', { method: 'PUT', body: op.blob, headers: { 'Content-Type': 'image/jpeg' } });
      }
      await DB.del(op.id);
    }
  } catch (e) { console.warn('sync', e); }
  S.syncing = false; await countPending();
  if ((await DB.all()).some(o => o.type === 'patch' && !String(o.itemId).startsWith('tmp')) && navigator.onLine) setTimeout(flush, 1500);
}
function paintSync() {
  const el = document.getElementById('sync'); if (!el) return;
  const off = !navigator.onLine;
  el.className = 'sync' + (off || S.pending ? ' off' : '');
  el.textContent = DEMO ? 'proba' : off ? (S.pending ? 'bez mreže · ' + S.pending : 'bez mreže') : S.syncing ? 'šaljem…' : S.pending ? 'čeka ' + S.pending : 'sačuvano';
}
addEventListener('online', () => { S.online = true; flush(); paintSync(); });
addEventListener('offline', () => { S.online = false; paintSync(); });

/* ---------- navigacija ---------- */
// navigacija: svaki ekran pamti u istoriji telefona sa kojim kupcem/tiketom/porukom je otvoren, pa Nazad vraća tačno na prethodni ekran
const HOME = () => isKom() ? 'danas' : 'aktivnost';
const navState = v => ({ v, cur: S.cur ? S.cur.id : null, tik: S.tikId || null, thr: S.thr === undefined ? null : S.thr, ktab: S.ktab || null, teren: S.teren === undefined ? null : S.teren });
function go(view, push = true) { S.view = view; if (push) history.pushState(navState(view), ''); render(); scrollTo(0, 0); }
const backFrom = v => { if (S.view === v) history.back(); else render(); };
function formDirty() {
  if (S.view === 'novi') return ['n_naziv', 'n_adresa', 'n_mesto', 'n_tel', 'n_kontakt'].some(id => { const x = document.getElementById(id); return x && x.value.trim(); });
  if (S.view === 'beleska' && S.nk) return !!(String(S.nk.nk_text || '').trim() || S.nk.nk_naziv || S.nk.nk_adresa || S.nk.nk_tel || S.nk.photos.length);
  return false;
}
function navHome() { history.replaceState({ ...navState(HOME()), base: 1 }, ''); history.pushState(navState(HOME()), ''); }
addEventListener('popstate', e => {
  if (S.skipPop) { S.skipPop = false; const c = S.afterPop; S.afterPop = null; if (c) c(); return; }
  const md = [...document.querySelectorAll('.modal')].pop(); if (md && md._close) { md._close(); return; }
  if (!S.leaveOk && formDirty()) {
    history.pushState(navState(S.view), '');
    askSure('Izlaziš bez čuvanja', '<p>Uneti podaci nisu sačuvani i biće izgubljeni.</p><p>Da li ipak izlaziš?</p>', 'Da, izađi').then(y => { if (y) { S.leaveOk = true; if (S.view === 'beleska') S.nk = null; history.back(); } });
    return;
  }
  S.leaveOk = false;
  // audit: Nazad = prethodni korak (unos ostaje sačuvan)
  if (S.view === 'audit' && S.step > 0) { S.step--; history.pushState(navState('audit'), ''); render(); scrollTo(0, 0); return; }
  const st = e.state || {};
  if (st.base) { // početni ekran: prvi Nazad samo upozori, drugi zatvara aplikaciju
    if (S.view !== HOME()) { S.view = HOME(); render(); }
    toast('Pritisni još jednom Nazad za izlaz iz aplikacije.');
    setTimeout(() => { if (history.state && history.state.base) history.pushState(navState(HOME()), ''); }, 2500);
    return;
  }
  const v = st.v || HOME();
  if (st.cur) S.cur = S.items.find(x => String(x.id) === String(st.cur)) || S.cur;
  if (st.tik) S.tikId = st.tik;
  if (st.thr !== null && st.thr !== undefined) S.thr = st.thr;
  if (st.ktab) S.ktab = st.ktab;
  if (st.teren !== null && st.teren !== undefined) S.teren = st.teren;
  if (['kartica', 'audit', 'krajposete', 'pin', 'narudzba'].includes(v) && !S.cur) { S.view = HOME(); render(); return; }
  if (v === 'narudzba' && (!S.ord || S.ord.id !== S.cur.id)) { S.view = 'kartica'; render(); return; }
  S.view = v; render(); scrollTo(0, 0);
});

/* ---------- prikazi ---------- */
function bar(title, back) {
  const tb = TEST() ? `<div class="testbar" data-a="testpanel">🧪 TEST REŽIM${S.test.as ? ' · gledaš kao ' + esc(ROLE_N[S.test.as] || S.test.as) : ''} · podaci se označavaju kao test ›</div>` : '';
  const vb = S.visit && !['audit', 'krajposete', 'danas', 'tereni', 'kupci'].includes(S.view) && !(S.view === 'kartica' && S.cur && S.cur.id === S.visit.id) ? `<div class="visitbar" data-a="govisit">🟢 Poseta u toku: <b>${esc(S.visit.n)}</b> · ${Math.max(1, Math.round((Date.now() - Date.parse(S.visit.start)) / 60000))} min ›</div>` : '';
  return tb + `<header class="bar">${back ? `<button class="icon" data-a="back" aria-label="Nazad">←</button>` : ''}<h1>${esc(title)}</h1><span id="sync" class="sync"></span>${!back ? `<button class="icon" data-a="refresh" aria-label="Osveži">⟳</button>` : ''}</header>` + vb;
}
function saveDraft() { if (S.visit && S.d && S.view === 'audit' && S.cur && S.cur.id === S.visit.id) { S.visit.draft = { d: S.d, step: S.step }; saveDay(); } }
function render() {
  saveDraft(); if (S.visit) visitItem();
  let v = { narudzbine: vNarudzbine, ordpick: vOrdPick, narudzba: vNarudzba, tiketi: vTiketi, tiket: vTiket, poruke: vPoruke, thread: vThread, nedelja: vNedelja, mapa: vMapa, pin: vPin, aktivnost: vAktivnost, nadzor: vNadzor, admin: vAdmin, danas: vDanas, vise: vVise, beleska: vBeleska, tereni: vTereni, kupci: vKupci, kartica: vKartica, audit: vAudit, novi: vNovi, login: vLogin, kraj: vKraj, krajposete: vKrajPosete }[S.view] || vTereni;
  if (S.view !== 'login' && isKom()) { if (dayOpenOld() && !(S.visit && sameDay(S.visit.start))) v = vJuce; else if (!dayOn() && !(S.visit && sameDay(S.visit.start))) v = vDan; }
  $app.innerHTML = (DEMO ? '<div class="demo">Probni režim – izmišljeni kupci, ništa se ne šalje</div>' : '') + v();
  document.body.classList.toggle('tabs-on', !!document.querySelector('.tabs'));
  document.body.classList.toggle('desk', !isKom());
  if (v === vNedelja) wireWeek(); else if (v === vMapa) showMap(S.pday || ymd(), S.mapUser); else if (v === vPin) wirePin(); else if (S.lmap && !document.getElementById('map')) { S.lmap.remove(); S.lmap = null; }
  paintSync();
  const sIn = document.getElementById('q'); if (sIn && S.focusQ) { sIn.focus(); sIn.setSelectionRange(sIn.value.length, sIn.value.length); S.focusQ = false; }
}
function vLogin() {
  return `<div class="login"><h1>Audit kupaca</h1><p class="s" style="margin-bottom:24px">Prijavi se službenim nalogom (@ekoline.rs).</p><button class="btn pri" data-a="login">Prijava</button></div>`;
}
function vDan() {
  const ended = S.day && S.day.date === new Date().toLocaleDateString('sr-RS') && S.day.end;
  const tb = TEST() ? `<div class="testbar" data-a="testas" data-v="">🧪 TEST REŽIM · gledaš kao ${esc(ROLE_N[role()] || role())} · dodirni za povratak na admin</div>` : '';
  return tb + `<div class="login"><h1>${ended ? 'Radni dan je završen' : 'Dobar dan'}</h1>
    <p class="s">${ended ? `Počeo u ${hhmm(S.day.start)}, završio u ${hhmm(S.day.end)}. Ako nastavljaš rad, počni ponovo.` : 'Pre rada na terenu počni radni dan. Beleže se vreme i lokacija.'}</p>
    <p class="s" style="margin-bottom:24px">${esc(userName())}</p>
    <button class="btn pri" data-a="daystart" ${S.busy ? 'disabled' : ''}>${S.busy ? 'Tražim lokaciju…' : (ended ? 'Počni ponovo' : 'Počni radni dan')}</button>
    <div class="err" id="err"></div></div>`;
}
function vKraj() {
  const t = new Date().toLocaleDateString('sr-RS');
  const visits = (S.day && S.day.visits) || [];
  return bar('Kraj radnog dana', true) + `<main class="main">
    <div class="sum"><div class="kpi"><span class="s">Početak</span><b>${S.day ? hhmm(S.day.start) : '—'}</b></div><div class="kpi"><span class="s">Posete danas</span><b>${visits.length}</b></div></div>
    ${visits.map(v => `<div class="row" style="cursor:default"><div class="grow"><div class="t ell">${esc(v.n)}</div><div class="s">${hhmm(v.s)}–${v.e ? hhmm(v.e) : '…'}${v.e ? ' · ' + Math.max(1, Math.round((Date.parse(v.e) - Date.parse(v.s)) / 60000)) + ' min' : ''}</div></div><div class="right s">${esc(v.i || '')}</div></div>`).join('') || '<div class="empty">Danas nije bilo poseta.</div>'}
    ${krajPlanHtml()}
    <div class="err" id="err"></div>
  </main><div class="foot"><div class="in"><button class="btn pri" data-a="dayend" ${S.busy ? 'disabled' : ''}>${S.busy ? 'Završavam…' : 'Završi radni dan'}</button></div></div>`;
}
// za probu: kad GPS ne uspe, nudi se nastavak bez GPS-a (beleži se u dnevnik)
function gpsFail(msg, what, far) {
  S.gpsErr = msg;
  const el = document.getElementById('err'); if (!el) { toast(msg); return; }
  el.innerHTML = esc(msg) + (far ? `<button class="btn" style="width:100%;margin-top:12px" data-a="remap">Lokacija je pogrešna, mapiraj ponovo</button>` : '') + (C.allowNoGps ? `<button class="btn" style="width:100%;margin-top:12px" data-a="nogps" data-v="${what}">Nastavi bez GPS-a</button>` : '');
}
async function noGps(what) {
  const why = 'BEZ GPS-a: ' + (S.gpsErr || 'preskočeno');
  if (what === 'day') {
    await autoCloseOldVisit();
    S.day = { date: new Date().toLocaleDateString('sr-RS'), start: new Date().toISOString(), visits: [], noGps: true };
    saveDay(); await logEvent('POČETAK DANA', null, null, { Napomena: why });
    S.view = 'danas'; render(); toast('Radni dan je počeo bez GPS-a.');
  } else if (what === 'visit') {
    if (S.visit) return;
    beginVisit(S.cur); S.visit.noGps = true; saveDay();
    await logEvent('POČETAK POSETE', null, S.cur, { Napomena: why });
    render(); toast('Poseta je počela bez GPS-a.');
  } else if (what === 'novi') await saveNovi(true);
}
async function dayStart() {
  await autoCloseOldVisit();
  S.busy = true; render();
  try {
    const p = TEST() ? (testHint('Početak dana: beleže se vreme i lokacija. Bez lokacije dan ne počinje.'), null) : await getPos();
    S.day = { date: new Date().toLocaleDateString('sr-RS'), start: new Date().toISOString(), visits: [] };
    saveDay(); await logEvent('POČETAK DANA', p, null);
    S.busy = false; S.view = 'danas'; render(); toast('Radni dan je počeo u ' + hhmm(S.day.start) + '.');
  } catch (e) { S.busy = false; render(); gpsFail(e.message, 'day'); }
}
async function dayEnd() {
  if (S.visit) { toast('Prvo završi posetu u toku.'); return; }
  const chk = krajPlanCheck(); if (chk) { document.getElementById('err').textContent = chk; return; }
  S.busy = true; render();
  await krajPlanApply();
  const p = await gpsQuick('Kraj dana: beleže se vreme i lokacija završetka.');
  S.day.end = new Date().toISOString(); saveDay();
  await logEvent('KRAJ DANA', p, null, p ? {} : { Napomena: 'lokacija nije dostupna' });
  const mr = getSet('izvestajMejl') ? await sendReport(ymd()) : 'off';
  S.busy = false; S.view = 'danas'; render(); toast('Radni dan je završen.' + (mr === 'off' ? '' : mr ? ' Izveštaj: ' + mr : ' Izveštaj je poslat.'));
}
const sameDay = t => t && new Date(t).toLocaleDateString('sr-RS') === new Date().toLocaleDateString('sr-RS');
function visitItem() {
  if (!S.visit) return null;
  const it = S.items.find(x => x.id === S.visit.id) || S.items.find(x => S.visit.sifra && x.f.Title === S.visit.sifra) || S.items.find(x => (x.f.field_1 || x.f.Title) === S.visit.n) || null;
  if (it && it.id !== S.visit.id) { const old = S.visit.id; S.visit.id = it.id; S.visit.sifra = it.f.Title; if (S.day && S.day.visits) S.day.visits.forEach(v => { if (v.id === old) v.id = it.id; }); saveDay(); }
  return it;
}
async function autoCloseOldVisit() {
  if (!S.visit || sameDay(S.visit.start)) return;
  await logEvent('KRAJ POSETE', null, visitItem(), { Napomena: `zatvorena automatski (bila otvorena od ${fmtDate(S.visit.start)} ${hhmm(S.visit.start)})` });
  S.visit = null; saveDay();
}
function beginVisit(it, p) {
  try { markPlanVisited(it); } catch (e) { }
  S.visit = { id: it.id, sifra: it.f.Title, n: it.f.field_1 || it.f.Title, start: new Date().toISOString(), audit: false };
  if (S.day) { S.day.visits = S.day.visits || []; S.day.visits.push({ id: it.id, n: S.visit.n, s: S.visit.start }); } saveDay();
}
// mapiranje objekta na licu mesta: provera mesta, precizan GPS, potvrda
async function mapHere(it, title) {
  const town = it.f.field_4, tp = await townPos(town), here = await getPos();
  if (tp && dist(here, tp) > TOWNKM * 1000 + here.acc) throw new Error(`Kupac je u mestu ${town}, a ti si oko ${Math.round(dist(here, tp) / 1000)} km od tog mesta. Lokacija objekta se beleži samo ispred objekta.`);
  S.townUnchecked = tp === undefined;
  S.busyMsg = 'Stani ispred ulaza, napolju · tražim signal…'; render();
  const p = await getPrecise(a => { S.busyMsg = `Stani ispred ulaza, napolju · ±${a} m${a <= MAPACC ? ' ✓' : '…'}`; const b = document.getElementById('busy'); if (b) b.textContent = S.busyMsg; });
  const ok = await askSure(title, `<p>${esc(it.f.field_1 || it.f.Title)}<br><span class="s">${esc([it.f.field_3, town].filter(Boolean).join(', '))}</span></p><p>Lokacija objekta biće zabeležena na mestu gde stojiš (preciznost ±${p.acc} m). Po njoj se proveravaju sve sledeće posete.</p><p><b>Da li stojiš ispred ulaza ovog objekta?</b></p>`, 'Da, zabeleži');
  if (!ok) { const e = new Error('Lokacija nije zabeležena.'); e.cancel = true; throw e; }
  return p;
}
async function visitStart() {
  const it = S.cur;
  if (S.visit) { toast('Već je u toku poseta kod: ' + S.visit.n); return; }
  if (TEST()) {
    testHint(parseLoc(it.f.Lokacija) ? 'Poseta može da počne samo unutar 50 m od zabeležene lokacije objekta, uz preciznost GPS-a bar ±100 m. Ako je Petar dalje, aplikacija nudi ispravku lokacije.' : 'Prva poseta: Petar mora da stoji ispred ulaza, napolju. Aplikacija proverava da je u mestu kupca, čeka preciznost ±10 m (do 45 s) i traži potvrdu da zabeleži lokaciju objekta.');
    beginVisit(it); await logEvent('POČETAK POSETE', null, it, { Napomena: 'bez lokacije' }); render(); toast('Poseta je počela.'); return;
  }
  S.busy = true; render();
  try {
    let home = parseLoc(it.f.Lokacija), d = null, p, mapped = false;
    if (home) { const tp0 = await townPos(it.f.field_4); if (tp0 && dist(home, tp0) > TOWNKM * 1000) home = null; } // tačka daleko od mesta kupca = pogrešno mapirano, mapira se ponovo
    if (home) {
      p = await getPos();
      if (p.acc > MAXACC) throw new Error(`GPS je neprecizan (±${p.acc} m). Sačekaj malo ili izađi napolje, pa pokušaj ponovo.`);
      d = dist(p, home);
      if (d > RADIUS + p.acc + home.acc) { const e = new Error(`Nisi na lokaciji kupca: udaljen si oko ${d >= 1000 ? (d / 1000).toFixed(1) + ' km' : d + ' m'}. Poseta može da počne samo kod objekta.`); e.far = true; throw e; }
      if (home.acc > MAPACC && p.acc <= MAPACC) mapped = true; // stara, slabija tačka – zameni boljom
    } else {
      p = await mapHere(it, 'Zabeleži lokaciju objekta');
      mapped = true;
    }
    if (mapped) {
      it.f.Lokacija = fmtLoc(p); saveItems();
      await queue({ type: 'patch', itemId: it.id, fields: { Lokacija: it.f.Lokacija } });
    }
    S.busyMsg = '';
    beginVisit(it, p);
    await logEvent('POČETAK POSETE', p, it, Object.assign(d !== null ? { Udaljenost: d } : {}, mapped ? { Napomena: home ? 'lokacija objekta preciznije zabeležena' : 'prva poseta: lokacija objekta zabeležena' + (S.townUnchecked ? ' (mesto nije provereno – nema mreže)' : '') } : {})); S.townUnchecked = false;
    S.busy = false; render(); toast(home ? 'Poseta je počela.' : 'Poseta je počela. Lokacija objekta je zabeležena.');
  } catch (e) { S.busy = false; S.busyMsg = ''; render(); if (e.cancel) toast(e.message); else gpsFail(e.message, 'visit', e.far); }
}
// ispravka pogrešne lokacije: komercijalista sam, uz trag u dnevniku
async function remap() {
  const it = S.cur; if (S.visit) return;
  if (TEST()) { testHint('Ispravka lokacije: Petar stoji ispred objekta, aplikacija čeka preciznost ±10 m i zamenjuje tačku; u dnevnik ide stara i nova tačka.'); return; }
  const old = parseLoc(it.f.Lokacija);
  if (!await askSure('Ispravka lokacije', `<p>Zabeležena lokacija objekta <b>${esc(it.f.field_1 || it.f.Title)}</b> biće zamenjena novom, na mestu gde stojiš.</p><p>Ispravka se beleži u dnevnik rada, sa starom i novom tačkom.</p>`, 'Da, ispravi')) return;
  S.busy = true; render();
  try {
    const p = await mapHere(it, 'Potvrdi novu lokaciju');
    const moved = old ? dist(p, old) : null;
    it.f.Lokacija = fmtLoc(p); saveItems();
    await queue({ type: 'patch', itemId: it.id, fields: { Lokacija: it.f.Lokacija } });
    await logEvent('ISPRAVKA LOKACIJE', p, it, { Udaljenost: moved, Napomena: `stara: ${old ? fmtLoc(old) : '—'}; nova: ${it.f.Lokacija}${moved !== null ? '; pomereno ' + moved + ' m' : ''}${S.townUnchecked ? ' (mesto nije provereno – nema mreže)' : ''}` });
    S.busyMsg = ''; beginVisit(it, p);
    await logEvent('POČETAK POSETE', p, it, { Udaljenost: 0, Napomena: 'posle ispravke lokacije' });
    S.busy = false; render(); toast('Lokacija je ispravljena. Poseta je počela.');
  } catch (e) { S.busy = false; S.busyMsg = ''; render(); if (e.cancel) toast(e.message); else gpsFail(e.message, 'visit'); }
}
const VISH = ['obavljen razgovor', 'urađen audit', 'primljena porudžbina', 'kupac nije bio tu', 'objekat zatvoren', 'ostalo'];
function vKrajPosete() {
  const it = S.items.find(x => x.id === S.visit.id) || S.cur, k = (S.vk && S.vk.id === S.visit.id) ? S.vk : (S.vk = { id: S.visit.id, i: S.visit.audit ? 'urađen audit' : '', b: '' });
  return bar('Kraj posete', true) + `<main class="main">
    <div class="t">${esc(S.visit.n)}</div><div class="s">Poseta od ${hhmm(S.visit.start)} · ${Math.max(1, Math.round((Date.now() - Date.parse(S.visit.start)) / 60000))} min${S.visit.audit ? ' · audit urađen' : S.visit.draft ? ' · audit nije završen – nedovršeni podaci se ne čuvaju' : ' · bez audita'}</div>
    ${(() => { const z = it && ponudaOf(it); if (!z || !(z.kartica || []).length) return ''; const A = S.visit.pon || {}, c = {}; Object.values(A).forEach(x => c[x.o] = (c[x.o] || 0) + 1); const bez = z.kartica.length - Object.keys(A).length; return `<div class="card" style="margin-top:12px"><div class="s">Odgovori na ponudu</div><div>${Object.entries(c).map(([o, n]) => esc(o) + ' ' + n).join(' · ') || 'nema odgovora'}</div>${bez ? `<div class="s late">${bez} artikla bez odgovora – vrati se na karticu kupca i označi ih.</div>` : ''}</div>`; })()}
    ${(() => { const z = it && ponudaOf(it), fin = it && finOf(it); const dosp = (z && z.dospelo) || 0; if (dosp < 10000) return ''; return `<div class="t" style="margin:16px 2px 8px">Naplata dospelog (${din(dosp)} din)</div><div class="opts">${['Platio', 'Obećao datum', 'Odbio', 'Nije bilo reči'].map(x => `<button class="opt ${k.n === x ? 'on' : ''}" data-a="vnap" data-v="${esc(x)}">${esc(x)}</button>`).join('')}</div>`; })()}
    <div class="t" style="margin:16px 2px 8px">Ishod posete</div>
    <div class="opts">${VISH.map(x => `<button class="opt ${k.i === x ? 'on' : ''}" data-a="vish" data-v="${esc(x)}">${esc(x)}</button>`).join('')}</div>
    <div class="fld" style="margin-top:14px"><label>Beleška o poseti</label><textarea id="vkb" placeholder="Šta je dogovoreno, šta treba uraditi…">${esc(k.b)}</textarea></div>
    ${modOn('tik') ? `<div class="fld"><label>Promena podataka za BizniSoft (nije obavezno)</label><textarea id="vkt" rows="2" placeholder="npr. promenio PIB, novi kontakt, nova adresa… – ide operateru kao tiket">${esc(k.t || '')}</textarea></div>` : ''}
    <div class="err" id="err"></div>
  </main><div class="foot"><div class="in"><button class="btn pri" data-a="endvisitsave" ${S.busy ? 'disabled' : ''}>${S.busy ? 'Tražim lokaciju (najviše 8 s)…' : 'Završi posetu'}</button></div></div>`;
}
async function visitEnd() {
  const V0 = S.view;
  const k = S.vk || {}; k.b = (document.getElementById('vkb') || {}).value || k.b || ''; k.t = (document.getElementById('vkt') || {}).value || k.t || '';
  if (!k.i) { document.getElementById('err').textContent = 'Izaberi ishod posete.'; return; }
  const it = visitItem();
  S.busy = true; render();
  const p = await gpsQuick('Kraj posete: beleži se lokacija (najviše 8 s). Ako je Petar dalje od 300 m od objekta, aplikacija pita da li je poseta završena ranije i traži stvarno vreme.');
  // daleko od objekta: poseta je verovatno završena ranije – pitaj za stvarno vreme
  let endAt = null; const hm = it && parseLoc(it.f.Lokacija);
  if (p && hm && dist(p, hm) > Math.max(300, 3 * (C.visitRadius || 50))) {
    S.busy = false; render();
    const ch = await askChoice(`Daleko si od objekta (${dist(p, hm) >= 1000 ? (dist(p, hm) / 1000).toFixed(1) + ' km' : Math.round(dist(p, hm)) + ' m'}).`, [['sada', 'Poseta se završava sada', 'Kraj posete je ovo vreme'], ['ranije', 'Završena je ranije', 'Upiši stvarno vreme završetka']]);
    if (!ch) return;
    if (ch === 'ranije') {
      const t = String(await askText('Kada je poseta završena? (sat:minut)', 'npr. 11:12', '') || '').trim();
      const m = t.match(/^(\d{1,2})[:.](\d{2})$/);
      if (m) { const dt = new Date(); dt.setHours(+m[1], +m[2], 0, 0); if (dt > Date.parse(S.visit.start) && dt < Date.now()) endAt = dt.toISOString(); }
      if (!endAt) { toast('Vreme nije ispravno – uzima se sadašnje.'); }
    }
    S.busy = true; render();
  }
  const home = it && parseLoc(it.f.Lokacija), extra = { Napomena: k.i + (k.b.trim() ? ': ' + k.b.trim() : '') + (S.visit.audit ? '' : S.visit.draft ? ' (audit započet, nije završen)' : ' (bez audita)') + (p ? '' : ' [lokacija nije dostupna]') };
  if (p && home) extra.Udaljenost = dist(p, home);
  if (endAt) extra.Napomena += ` [stvarni kraj posete ${hhmm(endAt)}]`;
  if (k.n) extra.Napomena += ` [naplata: ${k.n}]`;
  for (const [sif, o] of Object.entries(S.visit.pon || {})) await logEvent('PONUDA', null, it, { Napomena: `${sif} · ${o.a} · ${o.o}${o.k ? ' · ' + o.k : ''}` });
  await logEvent('KRAJ POSETE', p, it, extra);
  if (k.t.trim() && it && modOn('tik')) tikAdd({ Title: 'Izmena: promena podataka (sa terena)', Vrsta: 'izmena', KupacSifra: String(it.f.Title), KupacNaziv: it.f.field_1 || '', Izmene: JSON.stringify([['Napomena komercijaliste', '', k.t.trim()]]), Autor: me(), Vreme: new Date().toISOString(), Status: 'novo' });
  if (k.b.trim() && it) {
    const note = `[${new Date().toLocaleString('sr-RS')} · poseta: ${k.i}] ${k.b.trim()}`;
    it.f.Beleske = it.f.Beleske ? note + '\n' + it.f.Beleske : note; saveItems();
    await queue({ type: 'patch', itemId: it.id, fields: { Beleske: it.f.Beleske } });
  }
  if (it && it.f.Obici) { it.f.Obici = false; saveItems(); await queue({ type: 'patch', itemId: it.id, fields: { Obici: false } }); }
  const v = ((S.day && S.day.visits) || []).slice().reverse().find(x => x.id === S.visit.id && !x.e); if (v) { v.e = endAt || new Date().toISOString(); v.i = k.i; }
  S.visit = null; S.vk = null; S.busy = false; saveDay();
  toast('Poseta je završena.'); backFrom(V0);
}
function tabs(on) {
  const n = unreadCount(), P = modOn('por') ? [['poruke', '💬', 'Poruke', n]] : [], TK = modOn('tik') ? [['tiketi', '🎫', 'Tiketi', tikNew()]] : [];
  const N = modOn('nar') && modOn('tik') ? [['narudzbine', '🛒', 'Narudžbine', isKom() ? ordList().filter(t => myOrd(t) && t.f.Status === 'nacrt').length : ordNew()]] : [];
  const T = isKom() ? [['danas', '☀', 'Danas'], ['tereni', '☰', 'Kupci'], ...N, ...P, ['vise', '⋯', 'Više']]
    : isAdmin() ? [['aktivnost', '⚡', 'Aktivnost'], ['nadzor', '📊', 'Nadzor'], ['nedelja', '📅', 'Plan'], ...N, ...P, ...TK, ['tereni', '☰', 'Kupci'], ['admin', '⚙', 'Admin'], ['vise', '⋯', 'Više']]
    : [['aktivnost', '⚡', 'Aktivnost'], ['nedelja', '📅', 'Plan'], ...N, ...P, ...TK, ['tereni', '☰', 'Kupci'], ['vise', '⋯', 'Više']];
  return `<nav class="tabs">${T.map(([k, i, nm, c]) => `<button class="${on === k ? 'on' : ''}" data-a="tab" data-v="${k}"><span>${i}</span>${nm}${c !== undefined ? `<b class="tb">${c || ''}</b>` : ''}</button>`).join('')}</nav>`;
}
function dayStats() {
  const vs = (S.day && S.day.visits) || [], done = vs.filter(v => v.e);
  const avg = done.length ? Math.max(1, Math.round(done.reduce((a, v) => a + (Date.parse(v.e) - Date.parse(v.s)) / 60000, 0) / done.length)) : 0;
  return { n: vs.length, avg, a: (S.day && S.day.audits) || 0, b: (S.day && S.day.notes) || 0 };
}
function danasData() {
  const q = norm(S.dq), anyF = Object.keys(S.flt).some(k => selOf(k).length);
  if (!q && !anyF) return null;
  let base = (q ? S.items : visItems()).filter(it => q ? [it.f.Title, it.f.field_1, it.f.field_2, it.f.field_3, it.f.field_4].some(x => norm(x).includes(q)) && fMatch(it, 'pravac') : fMatch(it));
  const ob = base.filter(it => it.f.Obici && cv(it.f.StatusNovi) !== 'zatvoren').sort((x, y) => String(y.f.Title).localeCompare(String(x.f.Title)));
  const kl = it => 'ABCDE'.indexOf(klasaOf(it)) < 0 ? 9 : 'ABCDE'.indexOf(klasaOf(it));
  const prom = it => num(it.f.field_19) + num(it.f.field_18) / 2;
  let rows = base.filter(it => !it.f.Obici).map(it => ({ it, d: dueOf(it) }));
  if (S.onlyDue && !q) rows = rows.filter(r => r.d && (r.d.top || r.d.over >= -7));
  rows.sort((x, y) => { const a = x.d, b = y.d; if (!a || !b) return (a ? -1 : b ? 1 : 0) || prom(y.it) - prom(x.it); return (a.top === b.top ? 0 : a.top ? -1 : 1) || (a.top ? 0 : b.over - a.over) || kl(x.it) - kl(y.it) || prom(y.it) - prom(x.it); });
  return { ob, rows, q };
}
function danasList() {
  const D = danasData();
  if (!D) return '<div class="empty">Izaberi pravac (jedan ili više terena) ili upiši naziv kupca u pretragu.</div>';
  const lim = S.showAll ? D.rows.length : 40;
  return (D.ob.length ? `<button class="sec" data-a="obtoggle">${S.obOpen ? '▾' : '▸'} Za obići · ${D.ob.length}</button>${S.obOpen ? D.ob.map(it => rowPlan({ it, d: dueOf(it) })).join('') : ''}` : '')
    + `<div class="sech"><span>${D.q ? 'Rezultati pretrage' : S.onlyDue ? 'Na redu' : 'Svi kupci'} · ${D.rows.length}</span>${D.q ? '' : `<button class="lnk" data-a="onlydue">${S.onlyDue ? 'prikaži sve' : 'samo na redu'}</button>`}</div>`
    + (D.rows.slice(0, lim).map(rowPlan).join('') || `<div class="empty">${D.q ? 'Nema kupaca za tu pretragu.' : 'Niko nije na redu za izabrani pravac i filtere.'}</div>`)
    + (D.rows.length > lim ? `<button class="btn" style="width:100%" data-a="showall">Prikaži sve (${D.rows.length})</button>` : '');
}
function rowPlan({ it, d }) {
  const f = it.f, k = klasaOf(it);
  const when = !d ? 'plan: ' + esc(planOf(it).label) : d.ob ? (d.lv ? 'obići · poslednja poseta ' + fmtDate(d.lv) : 'obići · još nije obiđen') : d.never ? 'nikad obiđen' : `poslednja poseta ${fmtDate(d.lv)} · ` + (d.over > 0 ? `<b class="late">kasni ${d.over} d</b>` : d.over === 0 ? '<b class="late">danas na redu</b>' : `na redu za ${-d.over} d`);
  const badges = (isHub(it) ? `<span class="badge">centrala · ${pjOf(it).length} jed.</span> ` : '') + finFlag(it) + (cv(f.StatusNovi) === 'potencijalni' ? '<span class="badge brand">potencijalni</span> ' : '') + (S.visit && S.visit.id === it.id ? '<span class="badge ok">poseta u toku</span>' : '');
  const sm = S.selMode, on = sm && S.sel && S.sel.has(String(it.id)), inP = sm && planOfDay(S.pday || ymd()).some(p => p.f.Title === String(f.Title));
  return `<div class="row ${on ? 'sel' : ''}" data-a="${sm ? 'selrow' : 'kupac'}" data-v="${esc(it.id)}">${sm ? `<span class="ckb">${on ? '✓' : inP ? '•' : ''}</span>` : ''}<div class="grow"><div class="t ell">${esc(f.field_1 || f.Title)}${inP ? ' <span class="badge">u planu</span>' : ''}</div><div class="s ell">${esc([f.field_3, f.field_4].filter(Boolean).join(', ') || '—')}</div><div class="s">${when}</div>${badges ? `<div>${badges}</div>` : ''}</div><div class="right">${k ? `<div class="kl">${k}</div>` : ''}<div class="s">${money(f.field_19)}</div></div></div>`;
}
function fBtn(k) {
  const d = FDEF[k], sel = selOf(k);
  const txt = sel.length ? sel.slice(0, 2).join(', ') + (sel.length > 2 ? ` +${sel.length - 2}` : '') : d.l;
  return `<button class="fsel ${sel.length ? 'on' : ''}" data-a="fsel" data-v="${k}"><span class="ic">${d.ic}</span><span class="fl ell">${esc(txt)}</span>${sel.length ? `<span class="fx" data-a="fclr" data-v="${k}">✕</span>` : '<span class="cv">▾</span>'}</button>`;
}
function vDanas() {
  const st = dayStats(), more = MOREF.filter(k => selOf(k).length).length, t = ymd(), pd = S.pday || t, today = pd === t;
  const filt = `<div class="fsel srch"><span class="ic">🔍</span><input type="search" data-i="dq" placeholder="Pretraži kupce po nazivu, šifri, adresi" value="${esc(S.dq)}"></div>
    ${MAINF.map(fBtn).join('')}
    <button class="fsel ${more ? 'on' : ''}" data-a="fsel" data-v="more"><span class="ic">⚙</span><span class="fl">Još filtera${more ? ` (${more})` : ''}</span><span class="cv">›</span></button>
    ${Object.keys(S.flt).length ? '<button class="lnk" style="margin:2px 2px 10px" data-a="fclrall">Poništi sve filtere</button>' : ''}`;
  return bar('Danas') + `<main class="main">
    ${visitBanner()}
    ${reminderDue() ? '<div class="row alarm" data-a="kraj"><div class="grow"><div class="t">⚠ Završi radni dan</div><div class="s">Pre odlaska zatvori dan i neobiđene kupce iz plana.</div></div><div class="right">›</div></div>' : ''}
    <div class="sum4"><div class="kpi"><span class="s">Posete</span><b>${st.n}</b></div><div class="kpi"><span class="s">Prosečno</span><b>${st.avg ? st.avg + ' min' : '—'}</b></div><div class="kpi"><span class="s">Auditi</span><b>${st.a}</b></div><div class="kpi"><span class="s">Beleške</span><b>${st.b}</b></div></div>
    <div class="s" style="margin:-4px 2px 10px">${S.day ? 'Radni dan od ' + hhmm(S.day.start) + (S.day.noGps ? ' (bez GPS-a)' : '') : ''}</div>
    ${modOn('plan') ? `<div class="seg daysel"><button class="${today ? 'on' : ''}" data-a="pday" data-v="${t}">Danas</button><button class="${pd === addDays(t, 1) ? 'on' : ''}" data-a="pday" data-v="${addDays(t, 1)}">Sutra</button><button class="${!today && pd !== addDays(t, 1) ? 'on' : ''}" data-a="pday" data-v="cal">📅 ${!today && pd !== addDays(t, 1) ? dLabel(pd) : 'Datum'}</button></div>` : ''}
    ${planBlock(pd)}
    ${today ? tasksBlock() : ''}
    <div class="sech" style="margin-top:6px"><span>${today ? 'Kupci' : 'Dodaj kupce u plan za ' + dLabel(pd)}</span></div>
    ${filt}
    <div id="dlist">${danasList()}</div>
  </main>${S.selMode && S.sel && S.sel.size ? `<div class="selbar"><span>Izabrano: ${S.sel.size}</span><button class="btn pri" data-a="seladd">📅 Dodaj u plan${today ? '' : ' za ' + dLabel(pd)}</button></div>` : '<button class="fab" data-a="novi">＋ Nov kupac</button>'}` + tabs('danas');
}
function vVise() {
  return bar('Više') + `<main class="main">
    <div class="card"><dl class="kv"><dt>Prijavljen</dt><dd>${esc(userName() || '—')}</dd><dt>Kupaca u telefonu</dt><dd>${S.items.length}</dd><dt>Čeka na slanje</dt><dd>${S.pending}${S.pending && !navigator.onLine ? ' (nema mreže)' : ''}</dd><dt>Radni dan</dt><dd>${S.day ? 'od ' + hhmm(S.day.start) + (S.day.end ? ' do ' + hhmm(S.day.end) : '') : '—'}</dd></dl></div>
    <button class="btn" style="width:100%;margin-top:12px" data-a="refresh">⟳ Osveži podatke</button>
    ${DEMO ? '' : `<button class="btn" style="width:100%;margin-top:10px" data-a="bssync" ${S.bsWait ? 'disabled' : ''}>${S.bsWait ? '⏳ Server osvežava podatke iz BizniSoft-a…' : '⟳ Osveži iz BizniSoft-a sada'}</button><div class="s" style="margin:4px 2px">${S.SY.stanje && S.SY.stanje.gen ? 'Podaci iz BizniSoft-a od ' + fmtDate(S.SY.stanje.gen) + ' ' + hhmm(S.SY.stanje.gen) : ''}</div>`}
    ${isKom() ? '<button class="btn" style="width:100%;margin-top:10px" data-a="kraj">Kraj radnog dana</button>' : ''}
    ${isKom() && modOn('tik') ? `<button class="btn" style="width:100%;margin-top:10px" data-a="mojitik">🎫 Moji tiketi za BizniSoft · ${S.X.tik.filter(t => (t.f.Autor || '').toLowerCase() === me() && t.f.Status !== 'resen').length} otvorenih</button>` : ''}
    ${modOn('ods') && isKom() ? `<button class="btn" style="width:100%;margin-top:10px" data-a="newods">🏖 Prijavi odsustvo</button>${S.X.ods.filter(o => (o.f.Korisnik || '').toLowerCase() === me() && o.f.Do >= ymd()).map(o => `<div class="s" style="margin:6px 2px">${esc(o.f.Vrsta)} ${fmtDate(o.f.Od)}–${fmtDate(o.f.Do)} · ${esc(o.f.Status)}</div>`).join('')}` : ''}
    <div class="s" style="margin:12px 2px">Uloga: ${esc(ROLE_N[role()] || role())}</div>
    ${!DEMO && realRole() === 'admin' ? testPanel() : ''}
    <button class="btn" style="width:100%;margin-top:10px" data-a="logout">Odjava</button>
    <p class="s" style="text-align:center;margin-top:18px">Audit kupaca · verzija 10.12.2026 · 1</p>
  </main>` + tabs('vise');
}
function testPanel() {
  const on = TEST(), as = (S.test && S.test.as) || '';
  return `<div class="card" style="margin-top:12px"><div class="t">🧪 Test režim</div>
    <p class="s">Za probu na računaru: GPS i provere sa terena se preskaču (aplikacija kaže šta bi Petar morao), sve što uneseš označava se kao test, pravi kupci se ne menjaju i ne šalju se obaveštenja.</p>
    <button class="btn ${on ? 'pri' : ''}" style="width:100%" data-a="testtog">${on ? 'Uključen · isključi' : 'Uključi test režim'}</button>
    ${on ? `<div class="s" style="margin:12px 2px 6px">Gledaj kao</div><div class="chips">${[['', 'Admin'], ['kom', 'Petar'], ['op', 'Call centar'], ['mag', 'Magacin']].map(([r, n]) => `<button class="opt ${as === r ? 'on' : ''}" data-a="testas" data-v="${r}">${n}</button>`).join('')}</div>
    <button class="btn" style="width:100%;margin-top:12px" data-a="testclr">🗑 Obriši test podatke</button>` : ''}
  </div>`;
}
async function testClear() {
  if (!await askSure('Obriši test podatke', '<p>Brišu se svi zapisi označeni kao test: dnevnik, planovi, zadaci, poruke, tiketi i test kupci (NOVO-TEST). Pravi podaci ostaju.</p>', 'Obriši')) return;
  S.busy = true; S.busyMsg = 'Brišem test podatke…'; render(); let n = 0;
  try {
    await resolveList(); await resolveX();
    const del = async (list, id) => { await g('/sites/' + S.site + '/lists/' + list + '/items/' + id, { method: 'DELETE' }); n++; };
    if (S.logList) { let url = '/sites/' + S.site + '/lists/' + S.logList + '/items?$expand=fields($select=Napomena)&$top=999'; const ids = []; while (url) { const j = await g(url); j.value.forEach(x => { if (String(x.fields.Napomena || '').startsWith(TMARK)) ids.push(x.id); }); url = j['@odata.nextLink']; } for (const id of ids) await del(S.logList, id); }
    for (const k of Object.keys(TF)) { if (!S.XL[k]) continue; for (const it of S.X[k].filter(x => isTestX(k, x.f) && !String(x.id).startsWith('tmp'))) await del(S.XL[k], it.id); S.X[k] = S.X[k].filter(x => !isTestX(k, x.f)); }
    for (const it of S.items.filter(x => isTestItem(x) && !String(x.id).startsWith('tmp'))) await del(S.list, it.id);
    S.items = S.items.filter(x => !isTestItem(x)); saveItems(); saveX();
    S.log = S.log.filter(e => !isTestLog(e)); saveLog(); buildLogIndex();
    for (const o of await DB.all()) if ((o.type === 'log' && String((o.fields || {}).Napomena || '').startsWith(TMARK)) || (o.type === 'x' && TF[o.k] && String((o.fields || {})[TF[o.k]] || '').startsWith(TMARK)) || (o.type === 'create' && /^NOVO-TEST/.test(String((o.fields || {}).Title || '')))) await DB.del(o.id);
    S.day = null; S.visit = null; saveDay();
    toast('Obrisano test zapisa: ' + n + '.');
  } catch (e) { toast('Greška pri brisanju: ' + e.message); }
  S.busy = false; S.busyMsg = ''; await refresh(true);
}
function vBeleska() {
  const nw = S.noteNew, it = nw ? null : S.cur, k = S.nk;
  const fld = (id, l, t = 'text', ph = '') => `<div class="fld"><label>${l}</label><input data-i="${id}" type="${t}" placeholder="${esc(ph)}" value="${esc(k[id] || '')}"></div>`;
  return bar(nw ? 'Brza beleška · nov objekat' : 'Brza beleška', true) + `<main class="main">
    ${it ? `<div class="t">${esc(it.f.field_1 || it.f.Title)}</div><div class="s" style="margin-bottom:12px">${esc([it.f.field_3, it.f.field_4].filter(Boolean).join(', '))}</div>` : '<p class="s">Objekat koji si video u prolazu. Upisuje se kao potencijalni kupac, a poseta i lična karta se rade kasnije.</p>'}
    ${nw ? fld('nk_naziv', 'Naziv objekta', 'text', 'ako ne znaš, ostavi prazno') + fld('nk_adresa', 'Adresa') + fld('nk_mesto', 'Mesto') + fld('nk_tel', 'Telefon', 'tel') : ''}
    <div class="fld"><label>Napomena</label><textarea data-i="nk_text" placeholder="Šta si video, zašto vredi doći, kada je otvoreno…">${esc(k.nk_text || '')}</textarea></div>
    <div class="pbtns"><label class="big-act"><span>📷</span>Slikaj<input type="file" accept="image/*" capture="environment" data-i="nphoto" hidden></label><label class="big-act"><span>🖼</span>Iz galerije<input type="file" accept="image/*" multiple data-i="nphoto" hidden></label></div>
    <div class="thumbs">${k.photos.map(p => `<img src="${p.url}" alt="">`).join('')}</div>
    ${k.photoLoc ? `<p class="s ok">📍 Lokacija pročitana sa slike${k.photoLoc.time ? ' (' + esc(k.photoLoc.time.slice(0, 16).replace(/:/g, (m, i) => i < 10 ? '.' : ':')) + ')' : ''}: koristi se za objekat.</p>` : ''}
    <button class="opt ${k.obici ? 'on' : ''}" style="width:100%" data-a="nkobici">${k.obici ? '☑' : '☐'} Obići sledeći put (stavlja ga u plan dana)</button>
    <p class="s">${k.photoLoc ? 'Tačna lokacija objekta se beleži pri prvoj poseti.' : 'Lokacija se beleži okvirno, u trenutku čuvanja (ili sa slike iz galerije, ako je slika ima). Tačna lokacija objekta se beleži pri prvoj poseti.'}</p>
    <div class="err" id="err"></div>
  </main><div class="foot"><div class="in"><button class="btn pri" data-a="notesave" ${S.busy ? 'disabled' : ''}>${S.busy ? 'Čuvam…' : 'Sačuvaj belešku'}</button></div></div>`;
}
function openNote(nw) {
  S.noteNew = nw; S.from = nw ? S.view : S.from;
  S.nk = { obici: nw ? true : !!(S.cur && S.cur.f.Obici), photos: [] };
  go('beleska');
}
async function saveNote() {
  const nw = S.noteNew, k = S.nk, text = String(k.nk_text || '').trim(), er = document.getElementById('err');
  if (nw && !k.nk_naziv && !text && !k.photos.length) { er.textContent = 'Upiši naziv, napomenu ili dodaj sliku.'; return; }
  if (!nw && !text && !k.photos.length && k.obici === !!S.cur.f.Obici) { er.textContent = 'Upiši napomenu ili dodaj sliku.'; return; }
  S.busy = true; render();
  const p = await gpsQuick('Brza beleška: beleži se lokacija gde je Petar; za nov objekat ona postaje lokacija objekta.');
  const now = new Date(), stamp = now.toLocaleString('sr-RS'), line = `[${stamp} · beleška] ${text}`.trim();
  let it;
  if (nw) {
    const code = (TEST() ? 'NOVO-TEST-' : 'NOVO-') + now.toISOString().slice(2, 16).replace(/\D/g, '');
    const fields = { Title: code, field_1: k.nk_naziv || 'Nepoznat objekat', field_3: k.nk_adresa || '', field_4: k.nk_mesto || '', field_5: k.nk_tel || '', StatusNovi: 'potencijalni', Obici: !!k.obici, Beleske: line };
    const loc = k.photoLoc || (p && p.acc <= MAXACC ? p : null);
    if (loc) fields.Lokacija = fmtLoc(loc);
    const ter = terenFor(fields.field_4, loc); if (ter) fields.AuditTeren = ter;
    it = { id: 'tmp' + now.getTime(), f: { ...fields } };
    S.items.push(it); saveItems();
    await queue({ type: 'create', tmp: it.id, fields });
  } else {
    it = S.cur; const fields = {};
    if (text) { it.f.Beleske = it.f.Beleske ? line + '\n' + it.f.Beleske : line; fields.Beleske = it.f.Beleske; }
    if (k.obici !== !!it.f.Obici) { it.f.Obici = !!k.obici; fields.Obici = !!k.obici; }
    if (k.photoLoc && !parseLoc(it.f.Lokacija)) { it.f.Lokacija = fmtLoc(k.photoLoc); fields.Lokacija = it.f.Lokacija; }
    saveItems();
    if (Object.keys(fields).length) await queue({ type: 'patch', itemId: it.id, fields });
  }
  const ps = now.toISOString().slice(0, 16).replace(/\D/g, '');
  for (let i = 0; i < k.photos.length; i++) await queue({ type: 'photo', name: `${it.f.Title}-${ps}-b${i + 1}.jpg`, blob: k.photos[i].blob });
  k.photos.forEach(x => URL.revokeObjectURL(x.url));
  await logEvent('BELEŠKA', k.photoLoc || p, it, { Napomena: (nw ? 'nov objekat: ' : '') + (text || '(bez teksta)') + (k.photos.length ? ` · slika: ${k.photos.length}` : '') + (k.obici ? ' · obići' : '') + (k.photoLoc ? ' · lokacija sa slike' : p ? '' : ' [bez lokacije]') });
  if (S.day) { S.day.notes = (S.day.notes || 0) + 1; saveDay(); }
  S.busy = false; S.nk = null; S.cur = it; S.ktab = 'posete';
  S.view = 'kartica'; history.replaceState(navState('kartica'), ''); render(); scrollTo(0, 0);
  toast('Beleška je sačuvana.');
}
function visitHistory(it) {
  const code = String(it.f.Title), ev = LOG().filter(e => e.s === code).sort((a, b) => String(a.v).localeCompare(String(b.v)));
  const out = []; const open = {};
  ev.forEach(e => {
    if (e.t === 'POČETAK POSETE') { const r = { kind: 'visit', s: e.v, k: e.k, m: e.m && /BEZ GPS/.test(e.m) ? 'bez GPS-a' : '' }; out.push(r); open[e.k] = r; }
    else if (e.t === 'KRAJ POSETE') { const r = open[e.k]; if (r) { r.e = e.v; r.res = e.m; delete open[e.k]; } else out.push({ kind: 'visit', e: e.v, k: e.k, res: e.m }); }
    else if (e.t === 'AUDIT') { const r = open[e.k]; if (r) r.audit = e.m; else out.push({ kind: 'other', t: 'Audit', v: e.v, k: e.k, m: e.m }); }
    else out.push({ kind: 'other', t: e.t === 'BELEŠKA' ? 'Beleška' : e.t === 'ISPRAVKA LOKACIJE' ? 'Ispravka lokacije' : e.t, v: e.v, k: e.k, m: e.m });
  });
  return out.reverse();
}
function vPosete(it) {
  const h = visitHistory(it), who = k => esc(String(k || '').split('@')[0]);
  const old = it.f.DatumObilaska && !h.some(r => r.kind === 'visit') ? `<div class="hrow"><div class="t">Obilazak ${fmtDate(it.f.DatumObilaska)}</div><div class="s">${esc(cv(it.f.AuditIshod) || '')}</div></div>` : '';
  if (!h.length && !old) return '<div class="empty">Nema zabeleženih poseta ni beleški.</div>';
  return h.map(r => r.kind === 'visit'
    ? `<div class="hrow"><div class="t">Poseta ${fmtDate(r.s || r.e)} · ${r.s ? hhmm(r.s) : '?'}–${r.e ? hhmm(r.e) : 'u toku'}${r.s && r.e ? ' · ' + Math.max(1, Math.round((Date.parse(r.e) - Date.parse(r.s)) / 60000)) + ' min' : ''}</div><div class="s">${who(r.k)}${r.audit ? ' · audit: ' + esc(r.audit) : ''}${r.m ? ' · ' + r.m : ''}</div>${r.res ? `<div class="s2">${esc(r.res)}</div>` : ''}</div>`
    : `<div class="hrow"><div class="t">${esc(r.t)} · ${fmtDate(r.v)} ${r.v ? hhmm(r.v) : ''}</div><div class="s">${who(r.k)}</div>${r.m ? `<div class="s2">${esc(r.m)}</div>` : ''}</div>`).join('') + old;
}
function stats(list) { const tot = list.length, done = list.filter(x => x.f.Obradjeno).length; return { tot, done, pct: tot ? Math.round(done / tot * 100) : 0, prom: list.reduce((a, x) => a + num(x.f.field_19), 0) }; }
function vTereni() {
  const groups = {};
  visItems().forEach(it => { (groups[terenOf(it)] = groups[terenOf(it)] || []).push(it); });
  const keys = Object.keys(groups).sort((a, b) => a === 'Bez terena' ? -1 : b === 'Bez terena' ? 1 : stats(groups[b]).prom - stats(groups[a]).prom);
  const all = stats(visItems());
  const td = S.items.filter(x => (x.f.DatumObilaska || '').slice(0, 10) === today()).length;
  return bar('Kupci') + `<main class="main">
    ${visitBanner()}
    <input class="search" type="search" placeholder="Pretraži sve kupce: naziv, šifra, PIB, adresa, mesto…" value="${esc(S.tq || '')}" data-i="tq">
    <div id="tlist">${S.tq && norm(S.tq) ? tqList() : `${bsSyncRow()}
    <div class="sum"><div class="kpi"><span class="s">Obrađeno</span><b>${all.done} / ${all.tot}</b></div><div class="kpi"><span class="s">Danas</span><b>${td}</b></div></div>
    <div class="row" data-a="teren" data-v="*"><div class="grow"><div class="t">Svi kupci</div><div class="s">${all.tot} kupaca · promet 2026: ${money(all.prom)}</div><div class="prog"><i style="width:${all.pct}%"></i></div></div><div class="right s">${all.pct}%</div></div>
    ${keys.map(k => { const s = stats(groups[k]); return `<div class="row" data-a="teren" data-v="${esc(k)}"><div class="grow"><div class="t">${esc(k)}${k === 'Bez terena' ? ' <span class="badge warn">dodeliti</span>' : ''}</div><div class="s">${s.tot} kupaca · obrađeno ${s.done} · ${money(s.prom)}</div><div class="prog"><i style="width:${s.pct}%"></i></div></div><div class="right s">${s.done}/${s.tot}</div></div>`; }).join('')}`}</div>
  </main><button class="fab" data-a="novi">＋ Nov kupac</button>` + tabs('tereni');
}
// opšta pretraga na ekranu Kupci: svi kupci i jedinice, bez obzira na teren
function tqList() {
  const q = norm(S.tq); if (!q) return '';
  const L = S.items.filter(it => [it.f.Title, it.f.field_1, it.f.field_2, it.f.field_3, it.f.field_4, it.f.Centrala].some(x => norm(x).includes(q)));
  L.sort((a, b) => (norm(b.f.field_1).startsWith(q) - norm(a.f.field_1).startsWith(q)) || (num(b.f.field_19) - num(a.f.field_19)));
  return `<div class="sech"><span>Rezultati pretrage · ${L.length}</span></div>` + (L.length ? L.slice(0, 100).map(rowKupac).join('') + (L.length > 100 ? `<div class="empty">Prikazano 100 od ${L.length}. Suzi pretragu.</div>` : '') : '<div class="empty">Nema kupaca za tu pretragu.</div>');
}
// ručna sinhronizacija: zahtev serveru da odmah osveži podatke iz BizniSoft-a
function bsSyncRow() {
  if (DEMO) return '';
  const st = S.SY.stanje, g = st && st.gen;
  return `<div class="row" ${S.bsWait ? '' : 'data-a="bssync"'}><div class="grow"><div class="t">${S.bsWait ? '⏳ Server osvežava podatke iz BizniSoft-a…' : '⟳ Osveži iz BizniSoft-a sada'}</div><div class="s">${S.bsWait ? 'obično 1–2 minuta, možeš da radiš dalje' : g ? 'podaci iz BizniSoft-a od ' + fmtDate(g) + ' ' + hhmm(g) : 'podaci iz BizniSoft-a još nisu stigli'}</div></div></div>`;
}
async function bsSyncNow() {
  if (DEMO) return;
  if (!navigator.onLine) { toast('Nema mreže.'); return; }
  if (S.bsWait) { toast('Zahtev je već poslat, server radi.'); return; }
  const t = new Date().toISOString();
  putSet('syncSada', { t, ko: me() }); S.bsWait = t; render();
  try { await flush(); } catch (e) { }
  toast('Zahtev poslat. Server osvežava podatke iz BizniSoft-a (1–2 min).');
  const t0 = Date.now();
  while (S.bsWait === t && Date.now() - t0 < 6 * 60000) {
    await new Promise(r => setTimeout(r, 15000));
    try { await syncFetch(); } catch (e) { console.warn('bssync', e); }
    const sd = S.SY.stanje && S.SY.stanje.sada;
    if (sd && sd.zahtev && sd.zahtev >= t) {
      S.bsWait = null; toast('Podaci iz BizniSoft-a su osveženi.');
      if (['tereni', 'kupci', 'kartica', 'vise', 'danas', 'aktivnost', 'nadzor', 'admin'].includes(S.view)) render();
      return;
    }
  }
  if (S.bsWait === t) { S.bsWait = null; toast('Server se još nije javio. Proveri za par minuta ili pokušaj ponovo.'); if (['tereni', 'vise'].includes(S.view)) render(); }
}
function inTeren() { return (norm(S.q) ? S.items : visItems()).filter(it => S.teren === '*' || terenOf(it) === S.teren); }
function visitBanner() {
  return S.visit ? `<div class="row" data-a="govisit" style="border-color:var(--brand);background:var(--brand-bg,transparent)"><div class="grow"><div class="t">Poseta u toku: ${esc(S.visit.n)}</div><div class="s">od ${hhmm(S.visit.start)}${S.visit.draft ? ' · audit nedovršen, korak ' + (S.visit.draft.step + 1) + '/' + STEPS.length : S.visit.audit ? ' · audit urađen' : ''}</div></div><div class="right"><b>Nastavi ›</b></div></div>` : '';
}
function vKupci() {
  const { html, cnt } = kupciList();
  const title = S.teren === '*' ? 'Svi kupci' : S.teren;
  return bar(title, true) + `<main class="main">
    ${visitBanner()}
    <input id="q" class="search" type="search" placeholder="Naziv, šifra, PIB, adresa…" value="${esc(S.q)}" data-i="q">
    <div class="seg">${[['open', 'Neobrađeni'], ['pot', 'Potencijalni / obići'], ['back', 'Vratiti se'], ['done', 'Obrađeni'], ['all', 'Svi']].map(([k, n]) => `<button class="${S.filter === k ? 'on' : ''}" data-a="filter" data-v="${k}">${n} ${cnt[k]}</button>`).join('')}</div>
    <div class="sorts">Redosled: ${[['promet', 'promet'], ['mesto', 'mesto i adresa'], ['naziv', 'naziv']].map(([k, n]) => `<button class="${S.sort === k ? 'on' : ''}" data-a="sort" data-v="${k}">${n}</button>`).join('')}</div>
    <div id="list">${html}</div>
  </main><button class="fab" data-a="novi">＋ Nov kupac</button>` + tabs('tereni');
}
function kupciList() {
  const base = inTeren();
  const cnt = { open: 0, back: 0, done: 0, pot: 0, all: base.length };
  const isPot = it => it.f.Obici || cv(it.f.StatusNovi) === 'potencijalni';
  base.forEach(it => { const i = cv(it.f.AuditIshod); if (isPot(it)) cnt.pot++; if (i === 'vratiti se') cnt.back++; else if (it.f.Obradjeno) cnt.done++; else cnt.open++; });
  const q = S.q.trim().toLowerCase();
  let L = base.filter(it => {
    const i = cv(it.f.AuditIshod);
    if (S.filter === 'open' && (it.f.Obradjeno || i === 'vratiti se')) return false;
    if (S.filter === 'back' && i !== 'vratiti se') return false;
    if (S.filter === 'done' && !it.f.Obradjeno) return false;
    if (S.filter === 'pot' && !isPot(it)) return false;
    if (!q) return true;
    return [it.f.Title, it.f.field_1, it.f.field_2, it.f.field_3, it.f.field_4].some(x => String(x || '').toLowerCase().includes(q));
  });
  const sorters = { promet: (a, b) => num(b.f.field_19) + num(b.f.field_18) / 2 - num(a.f.field_19) - num(a.f.field_18) / 2, naziv: (a, b) => String(a.f.field_1).localeCompare(String(b.f.field_1), 'sr'), mesto: (a, b) => String(a.f.field_4).localeCompare(String(b.f.field_4), 'sr') || String(a.f.field_3).localeCompare(String(b.f.field_3), 'sr') };
  L.sort(S.filter === 'pot' ? (a, b) => String(b.f.Title).localeCompare(String(a.f.Title)) : sorters[S.sort]);
  return { cnt, html: L.length ? L.slice(0, 300).map(rowKupac).join('') + (L.length > 300 ? `<div class="empty">Prikazano 300 od ${L.length}. Suzi pretragu.</div>` : '') : '<div class="empty">Nema kupaca za ovaj izbor.</div>' };
}
function rowKupac(it) {
  const f = it.f, i = cv(f.AuditIshod), d = daysAgo(f.field_20);
  const badge = i === 'vratiti se' ? '<span class="badge warn">vratiti se</span>' : f.Obradjeno ? '<span class="badge ok">obrađen</span>' : String(f.Title).startsWith('NOVO') ? '<span class="badge brand">nov</span>' : ''
  const badge2 = (isHub(it) ? `<span class="badge">centrala · ${pjOf(it).length} jed.</span> ` : badge) + ' ' + finFlag(it);
  return `<div class="row" data-a="kupac" data-v="${esc(it.id)}"><div class="grow"><div class="t ell">${esc(f.field_1 || f.Title)}</div><div class="s ell">${esc([f.field_3, f.field_4].filter(Boolean).join(', ') || '—')}</div><div class="s">${esc(cv(f.AuditSegment) || f.field_14 || 'bez segmenta')}</div></div><div class="right"><div class="t">${money(f.field_19)}</div><div class="s">${d === null ? '' : d === 0 ? 'danas' : 'pre ' + d + ' d'}</div>${badge2}</div></div>`;
}
function vKartica() {
  const it = S.cur; if (!it) return vTereni(); const f = it.f;
  const tel = phoneOf(it), addr = [f.field_3, f.field_4].filter(Boolean).join(', ');
  const gps = String(f.Lokacija || '').match(/(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)/);
  const nav = gps ? `https://www.google.com/maps/dir/?api=1&destination=${gps[1]},${gps[2]}` : `https://www.google.com/maps/dir/?api=1&destination=${encodeURIComponent(addr + ', Srbija')}`;
  const d = daysAgo(f.field_20), i = cv(f.AuditIshod);
  return bar(f.field_1 || f.Title, true) + `<main class="main">
    <div class="s">Šifra ${esc(f.Title)}${f.field_2 ? ' · PIB ' + esc(f.field_2) : ''}</div>
    <div style="margin:4px 0 2px">${esc(addr || 'Adresa nije upisana')}</div>
    <div>${i ? `<span class="badge ${i === 'vratiti se' ? 'warn' : f.Obradjeno ? 'ok' : ''}">${esc(i)} · ${fmtDate(f.DatumObilaska)}</span>` : '<span class="badge">nije obiđen</span>'} ${cv(f.StatusNovi) ? `<span class="badge brand">${esc(cv(f.StatusNovi))}</span>` : ''}</div>
    <div class="actions">
      <a class="act" ${tel ? `href="tel:${esc(tel)}"` : 'data-a="notel"'}><span>☎</span>Pozovi</a>
      <a class="act" href="${esc(nav)}" target="_blank" rel="noopener"><span>➤</span>Navigacija</a>
      <a class="act" ${f.field_6 ? `href="mailto:${esc(split(f.field_6)[0])}"` : 'data-a="nomail"'}><span>✉</span>Mejl</a>
    </div>
    ${isHub(it) ? '' : ponudaBlock(it)}
    <div class="kpis">
      <div class="kpi"><span class="s">Promet 2025</span><b>${money(f.field_18)}</b></div>
      <div class="kpi"><span class="s">Promet 2026</span><b>${money(f.field_19)}</b></div>
      <div class="kpi"><span class="s">Poslednja kupovina</span><b>${f.field_20 ? fmtDate(f.field_20) : '—'}</b>${d !== null ? `<span class="s">pre ${d} dana</span>` : ''}</div>
      <div class="kpi"><span class="s">Klasa · operater</span><b>${esc(f.field_12 || '—')}</b><span class="s">${esc(f.field_10 || 'nedodeljen')}</span></div>
    </div>
    ${pjBlock(it)}
    ${isHub(it) ? '' : `<div class="kact">
      ${modOn('nar') && modOn('tik') ? `<button data-a="kord"><span>🛒</span>Narudžbina${ordLoad()[it.id] && Object.keys(ordLoad()[it.id].q || {}).length ? ' <b class="tb">●</b>' : ''}</button>` : ''}
      ${modOn('plan') ? `<button data-a="kplan"><span>📅</span>U plan</button>` : ''}
      ${modOn('zad') ? `<button data-a="ktask"><span>✅</span>Zadatak</button>` : ''}
      ${modOn('por') ? `<button data-a="kmsg"><span>💬</span>Poruka${(() => { const n = S.X.por.filter(m => m.f.KupacSifra === String(f.Title) && unread(m)).length; return n ? ` <b class="tb">${n}</b>` : ''; })()}</button>` : ''}
      ${modOn('konk') ? `<button data-a="kkonk"><span>🏁</span>Konkurencija</button>` : ''}
      ${modOn('mapa') ? `<button data-a="kpin"><span>📍</span>Na mapi</button>` : ''}
    </div>`}
    ${(() => { const P = S.X.plan.filter(p => p.f.Title === String(f.Title) && p.f.Status === 'planiran' && p.f.Datum >= ymd()).sort((a, b) => a.f.Datum.localeCompare(b.f.Datum)); return P.length ? `<div class="s" style="margin:6px 2px">📅 U planu: ${P.map(p => dLabel(p.f.Datum) + (p.f.Korisnik !== me() ? ' (' + esc(nameOf(p.f.Korisnik)) + ')' : '')).join(', ')}</div>` : ''; })()}
    ${isHub(it) ? '' : modOn('pot') ? `<div class="potrow"><span class="s">Potencijal</span>${[1, 2, 3, 4, 5].map(v => `<button class="${num(f.PotencijalOcena) === v ? 'on' : ''}" data-a="pot" data-v="${v}">${v}</button>`).join('')}</div>` : ''}
    ${modOn('nar') && modOn('tik') && !isHub(it) ? (() => { const O = ordList().filter(t => t.f.KupacSifra === String(f.Title) && (t.f.Status !== 'nacrt' || myOrd(t)) && t.f.Status !== 'otkazan').sort((a, b) => String(b.f.Vreme).localeCompare(String(a.f.Vreme))).slice(0, 5); return O.length ? `<div class="sech"><span>Narudžbine</span></div>${O.map(t => { const x = ordOf(t) || {}, st = ORD_ST[t.f.Status] || ['?', '']; return `<div class="row" data-a="ord1" data-v="${esc(t.id)}"><div class="grow"><div class="s">${fmtDate(t.f.Vreme)} ${hhmm(t.f.Vreme)} · ${(x.l || []).length} art · <b>${din(x.iznos)}</b> din${t.f.BSSifra ? ' · ' + esc(t.f.BSSifra) : ''}</div></div><div class="right"><span class="badge ${st[1]}">${st[0]}</span></div></div>`; }).join('')}` : ''; })() : ''}
    ${modOn('zad') ? (() => { const Z = custTasks(f.Title).sort((a, b) => (a.f.Status === 'urađen') - (b.f.Status === 'urađen') || num(a.f.Prioritet) - num(b.f.Prioritet)).slice(0, 8); return Z.length ? `<div class="sech"><span>Zadaci kod ovog kupca</span></div>${Z.map(z => taskHtml(z)).join('')}` : ''; })() : ''}
    ${modOn('konk') ? (() => { const K = S.X.konk.filter(k => k.f.KupacSifra === String(f.Title)).sort((a, b) => String(b.f.Vreme).localeCompare(String(a.f.Vreme)))[0]; return K ? `<div class="card" style="margin-top:8px"><b>Konkurencija</b> (${fmtDate(K.f.Vreme)}): ${esc(K.f.Konkurenti)}${K.f.Grupe ? ' · ' + esc(K.f.Grupe) : ''}${K.f.Cene ? ' · cene: ' + esc(K.f.Cene) : ''}${K.f.Uslovi ? ' · uslovi: ' + esc(K.f.Uslovi) : ''}${K.f.Napomena ? '<div class="s">' + esc(K.f.Napomena) + '</div>' : ''}</div>` : ''; })() : ''}
    ${isHub(it) ? '' : (() => { const d = dueOf(it), p = planOf(it); return `<div class="card plan"><b>Plan obilaska:</b> ${esc(p.label)}${d && !d.top ? ` · ${d.over > 0 ? '<b class="late">kasni ' + d.over + ' d</b>' : d.over === 0 ? '<b class="late">danas na redu</b>' : 'na redu za ' + (-d.over) + ' d'}` : d && d.never ? ' · nikad obiđen' : ''}${it.f.Obici ? ' · <span class="badge warn">obići</span>' : ''}</div>`; })()}
    <div class="seg ktabs"><button class="${S.ktab !== 'posete' && S.ktab !== 'dok' ? 'on' : ''}" data-a="ktab" data-v="pregled">Pregled</button><button class="${S.ktab === 'posete' ? 'on' : ''}" data-a="ktab" data-v="posete">Posete · ${visitHistory(it).length}</button>${modOn('fin') && S.SY.dokumenta ? `<button class="${S.ktab === 'dok' ? 'on' : ''}" data-a="ktab" data-v="dok">Dokumenta</button>` : ''}</div>
    ${S.ktab === 'posete' ? vPosete(it) : S.ktab === 'dok' ? vDokumenta(it) : `
    ${modOn('fin') ? finBlock(it) + prometBlock(it) + stavkeBlock(it) : ''}
    <h2>Trenutno u BizniSoft-u</h2>
    <div class="card"><dl class="kv">
      <dt>Status</dt><dd>${esc(f.field_11 || '—')}</dd>
      <dt>Segment</dt><dd>${esc(f.field_14 || '—')}</dd>
      <dt>Teren</dt><dd>${esc([f.field_8, f.field_9].filter(Boolean).join(' · ') || '—')}</dd>
      <dt>Razvoz</dt><dd>${esc(f.field_15 || '—')}</dd>
      <dt>Poziv</dt><dd>${esc(f.field_16 || '—')}</dd>
      <dt>Kontakt</dt><dd>${esc([f.field_7, f.field_5].filter(Boolean).join(' · ') || '—')}</dd>
      ${f.field_17 ? `<dt>NETO</dt><dd>${esc(f.field_17)}</dd>` : ''}
    </dl></div>
    ${f.Beleske ? `<h2>Beleške</h2><div class="card" style="white-space:pre-wrap">${esc(f.Beleske)}</div>` : ''}`}
    <div class="err" id="err"></div>
  </main><div class="foot"><div class="in">${isHub(it) ? (S.visit ? `<button class="btn" data-a="govisit">Poseta u toku: ${esc(S.visit.n)} ›</button>` : `<button class="btn" data-a="note">Beleška o firmi</button>`) : visitFoot(it, i)}</div></div>`;
}
function visitFoot(it, i) {
  if (S.busy) return `<button class="btn pri" id="busy" disabled>${esc(S.busyMsg || 'Tražim lokaciju…')}</button>`;
  if (!S.visit) return `<button class="btn" data-a="note">Brza beleška</button><button class="btn pri" style="flex:2" data-a="visit">Započni posetu</button>`;
  if (S.visit.id !== it.id) return `<button class="btn" data-a="govisit">Poseta u toku: ${esc(S.visit.n)} ›</button>`;
  if (S.visit.draft) return `<button class="btn" data-a="endvisit">Završi posetu</button><button class="btn pri" style="flex:2" data-a="start">Nastavi audit · korak ${S.visit.draft.step + 1}/${STEPS.length}</button>`;
  return `<button class="btn" data-a="endvisit">Završi posetu</button><button class="btn pri" style="flex:2" data-a="start">${S.visit.audit ? 'Audit je urađen · ponovi' : i ? 'Ponovi audit' : 'Pokreni audit'}</button>`;
}

/* ---------- audit ---------- */
function startAudit(fresh) {
  if (!S.visit || S.visit.id !== S.cur.id) { toast('Audit može samo tokom posete kod ovog kupca.'); return; }
  if (S.visit.draft && !fresh) { S.d = S.visit.draft.d; S.step = S.visit.draft.step; go('audit'); return; }
  if (fresh) { S.visit.draft = null; saveDay(); }
  const f = S.cur.f;
  const bsSeg = split(f.field_14)[0];
  S.d = {
    StatusNovi: cv(f.StatusNovi) || '', AuditSegment: cv(f.AuditSegment) || '', AuditTeren: cv(f.AuditTeren) || '',
    AuditNacinRazvoza: cv(f.AuditNacinRazvoza) || '', AuditRazvoz: arr(f.AuditRazvoz).slice(),
    AuditNacinPozivanja: cv(f.AuditNacinPozivanja) || '', AuditPozivanje: arr(f.AuditPozivanje).slice(),
    NarucujeIme: f.NarucujeIme || f.field_7 || '', NarucujeTel: f.NarucujeTel || phoneOf(S.cur) || '',
    OdlucujeIme: f.OdlucujeIme || '', OdlucujeTel: f.OdlucujeTel || '', PlacaIme: f.PlacaIme || '', PlacaTel: f.PlacaTel || '',
    RadnoVreme: f.RadnoVreme || '', AuditNacinPlacanja: cv(f.AuditNacinPlacanja) || '',
    Velicina: cv(f.Velicina) || '', Potencijal: cv(f.Potencijal) || '',
    DrziAsortiman: arr(f.DrziAsortiman).slice(), NeDrzi: arr(f.NeDrzi).slice(),
    NabavljaOd: f.NabavljaOd || '', AuditPlanObilaska: cv(f.AuditPlanObilaska) || '', AuditMonitoring: !!f.AuditMonitoring,
    Lokacija: f.Lokacija || '', Beleske: '', AuditIshod: '', _bsSeg: bsSeg
  };
  S.d._d0 = JSON.parse(JSON.stringify(S.d));
  S.photos = []; S.step = 0; S.visit.draft = { d: S.d, step: 0 }; saveDay(); go('audit');
}
function vAudit() {
  const st = STEPS[S.step], d = S.d, f = S.cur.f;
  const bsv = st.bs ? st.bs(f) : null;
  const dots = STEPS.map((_, i) => `<i class="${i < S.step ? 'done' : i === S.step ? 'now' : ''}"></i>`).join('');
  let body = '';
  if (st.type === 'one') {
    const was = o => bsv && split(bsv).some(b => { const B = b.toUpperCase(), O = o.toUpperCase(); return B === O || B.endsWith(' ' + O); });
    // „potencijalni“ postoji samo za novog kupca (lid); postojeći kupac koji ne kupuje je neaktivan (vlasnik, 02.12.)
    const OO = st.k === 'status' && !/^NOVO-/.test(String(f.Title)) ? st.o.filter(o => o !== 'potencijalni') : st.o;
    const opts = OO.map(o => `<button class="opt ${d[st.f] === o ? 'on' : ''} ${was(o) ? 'was' : ''}" data-a="pick" data-v="${esc(o)}">${esc(o)}</button>`).join('');
    body = (st.find ? `<input class="search" placeholder="Pretraga…" data-i="optq">` : '') + `<div class="opts" id="opts">${opts}</div>`;
    if (st.extra === 'monitoring') body += `<div class="toggle" data-a="mon"><div><div class="t">Monitoring</div><div class="s">Kupac se posebno prati</div></div><div class="sw ${d.AuditMonitoring ? 'on' : ''}"></div></div>`;
  } else if (st.type === 'days') {
    const days = st.six ? 6 : 5, sel = d[st.f];
    body = `<div class="grid"><span></span>${[1, 2, 3, 4].map(w => `<span class="h">${w}. ned</span>`).join('')}
      ${DANI.slice(0, days).map((dn, i) => `<span class="d">${DANI_K[i]}</span>${[1, 2, 3, 4].map(w => { const v = st.pre + dn + ' ' + w; return `<button class="cell ${sel.includes(v) ? 'on' : ''}" data-a="day" data-v="${esc(v)}" aria-label="${esc(v)}"></button>`; }).join('')}`).join('')}</div>
      <div class="quick">${DANI.slice(0, days).map((dn, i) => `<button data-a="dayrow" data-v="${esc(st.pre + dn)}">${DANI_K[i]} svake nedelje</button>`).join('')}<button data-a="dayclear">Obriši</button></div>
      <p class="s">Ciklus od 4 nedelje se ponavlja.</p>`;
  } else if (st.type === 'contacts') {
    const fl = (k, l, t) => `<div class="fld"><label>${l}</label><input data-i="${k}" type="${t}" value="${esc(d[k])}" ${t === 'tel' ? 'inputmode="tel"' : ''}></div>`;
    body = `<div class="card"><div class="t" style="margin-bottom:8px">Ko naručuje</div>${fl('NarucujeIme', 'Ime', 'text')}${fl('NarucujeTel', 'Telefon', 'tel')}</div>
      <div class="card" style="margin-top:8px"><div class="t" style="margin-bottom:8px">Ko odlučuje</div>${fl('OdlucujeIme', 'Ime', 'text')}${fl('OdlucujeTel', 'Telefon', 'tel')}</div>
      <div class="card" style="margin-top:8px"><div class="t" style="margin-bottom:8px">Ko plaća</div>${fl('PlacaIme', 'Ime', 'text')}${fl('PlacaTel', 'Telefon', 'tel')}</div>`;
  } else if (st.type === 'text') {
    body = `<div class="fld"><input data-i="${st.f}" value="${esc(d[st.f])}" placeholder="${esc(st.ph)}"></div><div class="quick">${st.quick.map(q => `<button data-a="quick" data-v="${esc(q)}">${esc(q)}</button>`).join('')}</div>`;
  } else if (st.type === 'area') {
    body = `<div class="fld"><textarea data-i="${st.f}" placeholder="${esc(st.ph)}">${esc(d[st.f])}</textarea></div>`;
  } else if (st.type === 'pair') {
    const grp = (k, o, l) => `<div class="t" style="margin:6px 2px 8px">${l}</div><div class="opts">${o.map(x => `<button class="opt ${d[k] === x ? 'on' : ''}" data-a="pickk" data-k="${k}" data-v="${x}">${x}</button>`).join('')}</div>`;
    body = grp('Velicina', VEL, 'Veličina objekta') + '<div style="height:14px"></div>' + grp('Potencijal', POT, 'Potencijal za nas');
  } else if (st.type === 'asort') {
    body = `<div class="card">${ASORT.map(a => { const y = d.DrziAsortiman.includes(a), n = d.NeDrzi.includes(a); return `<div class="tri"><span class="n">${esc(a)}</span><button class="${y ? 'y' : ''}" data-a="as" data-k="y" data-v="${esc(a)}">drži</button><button class="${n ? 'x' : ''}" data-a="as" data-k="n" data-v="${esc(a)}">ne drži</button></div>`; }).join('')}</div>`;
  } else if (st.type === 'gps') {
    body = `<button class="big-act" data-a="gps"><span>📍</span>${d.Lokacija ? 'Zabeleži ponovo' : 'Zabeleži lokaciju'}</button>
      ${d.Lokacija ? `<p class="s" style="margin-top:10px">Zabeleženo: ${esc(d.Lokacija)}</p>` : '<p class="s" style="margin-top:10px">Stani ispred objekta i pritisni dugme.</p>'}`;
  } else if (st.type === 'photo') {
    body = `<div class="pbtns"><label class="big-act"><span>📷</span>Slikaj<input type="file" accept="image/*" capture="environment" data-i="photo" hidden></label><label class="big-act"><span>🖼</span>Iz galerije<input type="file" accept="image/*" multiple data-i="photo" hidden></label></div>
      <div class="thumbs">${S.photos.map(p => `<img src="${p.url}" alt="">`).join('')}</div>
      <p class="s">Može i više slika: izlog, police, unutrašnjost.</p>`;
  } else if (st.type === 'end') {
    body = `<div class="fld"><label>Beleška sa obilaska</label><textarea data-i="Beleske" placeholder="Šta je dogovoreno, šta treba uraditi, kada se vratiti…">${esc(d.Beleske)}</textarea></div>
      <div class="t" style="margin:6px 2px 8px">Ishod obilaska</div><div class="opts">${ISH.map(x => `<button class="opt ${d.AuditIshod === x ? 'on' : ''}" data-a="pickk" data-k="AuditIshod" data-v="${esc(x)}">${esc(x)}</button>`).join('')}</div><div class="err" id="err"></div>`;
  }
  const last = S.step === STEPS.length - 1;
  return bar(f.field_1 || f.Title, true) + `<main class="main">
    <div class="dots">${dots}</div><div class="s">Korak ${S.step + 1} od ${STEPS.length}</div>
    <div class="step-h">${esc(st.t)}</div>
    ${bsv !== null && bsv !== undefined ? `<div class="step-bs">U BizniSoft-u: <b>${esc(bsv || 'nije upisano')}</b></div>` : `<div class="step-bs">${esc(st.hint || '')}</div>`}
    ${body}
  </main><div class="foot"><div class="in"><button class="btn" data-a="prev">${S.step ? 'Nazad' : 'Odustani'}</button><button class="btn pri" style="flex:2" data-a="next">${last ? 'Završi i sačuvaj' : 'Dalje'}</button></div></div>`;
}
async function finishAudit() {
  const V0 = S.view;
  const d = S.d;
  if (!d.AuditIshod) { document.getElementById('err').textContent = 'Izaberi ishod obilaska.'; return; }
  const f = S.cur.f, stamp = new Date().toLocaleString('sr-RS');
  const KEY = [['StatusNovi', 'Status'], ['AuditSegment', 'Segment'], ['AuditTeren', 'Teren'], ['AuditNacinPlacanja', 'Način plaćanja'], ['AuditPlanObilaska', 'Plan obilaska'], ['AuditNacinRazvoza', 'Način razvoza'], ['AuditNacinPozivanja', 'Način pozivanja']];
  const ch = KEY.filter(([k]) => cv(f[k]) && d[k] && cv(f[k]) !== d[k]);
  const closing = ['zatvoren', 'neaktivan'].includes(d.StatusNovi) && cv(f.StatusNovi) !== d.StatusNovi;
  if ((ch.length || closing) && !await askSure('Menjaš važne podatke', `<p>Kod kupca <b>${esc(f.field_1 || f.Title)}</b> menjaš:</p><ul>${ch.map(([k, n]) => `<li><b>${n}:</b> ${esc(cv(f[k]))} → <b>${esc(d[k])}</b></li>`).join('')}${closing && !ch.some(([k]) => k === 'StatusNovi') ? `<li><b>Status:</b> → <b>${esc(d.StatusNovi)}</b></li>` : ''}</ul><p>Da li su izmene tačne?</p>`, 'Da, sačuvaj')) return;
  const note = d.Beleske.trim() ? `[${stamp} · ${d.AuditIshod}] ${d.Beleske.trim()}` : `[${stamp} · ${d.AuditIshod}]`;
  const fields = {};
  ['StatusNovi', 'AuditSegment', 'AuditTeren', 'AuditNacinRazvoza', 'AuditNacinPozivanja', 'AuditNacinPlacanja', 'Velicina', 'Potencijal', 'AuditPlanObilaska', 'AuditIshod'].forEach(k => { if (d[k]) fields[k] = d[k]; });
  ['NarucujeIme', 'NarucujeTel', 'OdlucujeIme', 'OdlucujeTel', 'PlacaIme', 'PlacaTel', 'RadnoVreme', 'NabavljaOd', 'Lokacija'].forEach(k => { fields[k] = d[k] || ''; });
  ['AuditRazvoz', 'AuditPozivanje', 'DrziAsortiman', 'NeDrzi'].forEach(k => { fields[k + '@odata.type'] = 'Collection(Edm.String)'; fields[k] = d[k]; });
  fields.AuditMonitoring = !!d.AuditMonitoring;
  fields.Beleske = f.Beleske ? note + '\n' + f.Beleske : note;
  fields.DatumObilaska = today() + 'T12:00:00Z';
  fields.Obradjeno = d.AuditIshod !== 'vratiti se';
  const tst = TEST() && !isTestItem(S.cur);
  if (tst) {
    const lab = { StatusNovi: 'Status', AuditSegment: 'Segment', AuditTeren: 'Teren', AuditNacinRazvoza: 'Način razvoza', AuditNacinPozivanja: 'Način pozivanja', AuditNacinPlacanja: 'Način plaćanja', Velicina: 'Veličina', Potencijal: 'Potencijal', AuditPlanObilaska: 'Plan obilaska', AuditIshod: 'Ishod', NarucujeIme: 'Naručuje', NarucujeTel: 'Tel. naručuje', OdlucujeIme: 'Odlučuje', OdlucujeTel: 'Tel. odlučuje', PlacaIme: 'Plaća', PlacaTel: 'Tel. plaća', RadnoVreme: 'Radno vreme', NabavljaOd: 'Nabavlja od', Lokacija: 'Lokacija', AuditRazvoz: 'Razvoz', AuditPozivanje: 'Pozivanje', DrziAsortiman: 'Drži', NeDrzi: 'Ne drži', AuditMonitoring: 'Praćenje' };
    const sv = x => Array.isArray(x) ? x.map(cv).join(', ') : x === true ? 'da' : x === false ? 'ne' : x && typeof x === 'object' ? String(cv(x) || '') : String(x || '');
    const rows = Object.keys(lab).filter(k => k in fields && (k === 'AuditMonitoring' ? !!fields[k] !== !!f[k] : sv(fields[k]) !== sv(f[k]))).map(k => `<li><b>${lab[k]}:</b> ${esc(sv(f[k]) || '—')} → <b>${esc(sv(fields[k]) || '—')}</b></li>`).join('');
    await askSure('🧪 Test: audit se ne upisuje', `<p>Na terenu bi se u ličnu kartu kupca upisalo:</p><ul>${rows || '<li>nema izmena polja</li>'}</ul><p>uz belešku, datum obilaska i slike (${S.photos.length}). Tiketi za razlike prema BizniSoft-u se prave i označeni su kao test.</p>`, 'U redu');
  } else {
  // lokalno odmah
  Object.keys(fields).forEach(k => { if (!k.includes('@')) f[k] = fields[k]; });
  saveItems();
  }
  await queue({ type: 'patch', itemId: S.cur.id, fields });
  for (const p of S.photos) await queue({ type: 'photo', name: p.name, blob: p.blob });
  S.photos.forEach(p => URL.revokeObjectURL(p.url)); S.photos = [];
  if (S.visit && S.visit.id === S.cur.id) { S.visit.audit = true; S.visit.draft = null; }
  if (S.day) S.day.audits = (S.day.audits || 0) + 1; saveDay();
  S.d = null;
  try { tikFromAudit(S.cur, d); } catch (e) { console.warn('tiket', e); }
  await logEvent('AUDIT', null, S.cur, { Napomena: d.AuditIshod });
  toast((navigator.onLine || DEMO ? 'Audit je sačuvan.' : 'Audit je sačuvan u telefonu, šalje se kad bude mreže.') + ' Poseta i dalje traje.');
  S.step = 0; backFrom(V0);
}

/* ---------- nov kupac ---------- */
function vNovi() {
  return bar('Nov kupac', true) + `<main class="main">
    <p class="s">Radnja koje nema na spisku. Posle upisa odmah kreće audit.</p>
    ${[['n_naziv', 'Naziv radnje', 'text'], ['n_adresa', 'Adresa', 'text'], ['n_mesto', 'Mesto', 'text'], ['n_tel', 'Telefon', 'tel'], ['n_kontakt', 'Kontakt osoba', 'text']].map(([k, l, t]) => `<div class="fld"><label>${l}</label><input id="${k}" type="${t}"></div>`).join('')}
    <div class="err" id="err"></div>
  </main><div class="foot"><div class="in"><button class="btn pri" data-a="novisave">Upiši i pokreni audit</button></div></div>`;
}
async function saveNovi(skipGps) {
  const v = id => document.getElementById(id).value.trim();
  if (!v('n_naziv')) { document.getElementById('err').textContent = 'Upiši naziv radnje.'; return; }
  const now = new Date(), code = (TEST() ? 'NOVO-TEST-' : 'NOVO-') + now.toISOString().slice(2, 16).replace(/\D/g, '');
  const fields = { Title: code, field_1: v('n_naziv'), field_3: v('n_adresa'), field_4: v('n_mesto'), field_5: v('n_tel'), field_7: v('n_kontakt'), StatusNovi: 'potencijalni' };
  if (S.visit) { document.getElementById('err').textContent = 'Prvo završi posetu kod: ' + S.visit.n; return; }
  const btn = document.querySelector('[data-a=novisave]'), er = document.getElementById('err'); let p = null;
  if (!skipGps && TEST()) testHint('Nov kupac: Petar stoji ispred ulaza, aplikacija čeka preciznost ±10 m i traži potvrdu lokacije novog objekta.');
  if (!skipGps && !TEST()) {
  btn.disabled = true; btn.textContent = 'Stani ispred ulaza, napolju · tražim signal…'; er.textContent = '';
  try { p = await getPrecise(a => { btn.textContent = `Stani ispred ulaza, napolju · ±${a} m${a <= MAPACC ? ' ✓' : '…'}`; }); }
  catch (e) { btn.disabled = false; btn.textContent = 'Upiši i pokreni audit'; gpsFail(e.message, 'novi'); return; }
  if (!await askSure('Zabeleži lokaciju objekta', `<p>${esc(fields.field_1)}<br><span class="s">${esc([fields.field_3, fields.field_4].filter(Boolean).join(', '))}</span></p><p>Lokacija novog objekta biće zabeležena na mestu gde stojiš (preciznost ±${p.acc} m).</p><p><b>Da li stojiš ispred ulaza ovog objekta?</b></p>`, 'Da, zabeleži')) { btn.disabled = false; btn.textContent = 'Upiši i pokreni audit'; return; }
  fields.Lokacija = fmtLoc(p);
  }
  { const ter = terenFor(fields.field_4, p); if (ter) fields.AuditTeren = ter; else if (S.teren && S.teren !== '*' && S.teren !== 'Bez terena') fields.AuditTeren = S.teren; }
  const it = { id: 'tmp' + now.getTime(), f: { ...fields } };
  S.items.push(it); saveItems();
  await queue({ type: 'create', tmp: it.id, fields });
  S.cur = it; beginVisit(it, p);
  await logEvent('POČETAK POSETE', p, it, { Napomena: p ? 'nov kupac: lokacija objekta zabeležena' : 'nov kupac, BEZ GPS-a: ' + (S.gpsErr || '') });
  S.view = 'kartica'; history.replaceState(navState('kartica'), ''); startAudit();
}

/* ---------- događaji ---------- */
document.addEventListener('click', async e => {
  const el = e.target.closest('[data-a]'); if (!el) return;
  const a = el.dataset.a, v = el.dataset.v, d = S.d;
  if (['sendmsg', 'osend', 'notesave', 'dayend', 'endvisitsave', 'newtask', 'tasksave', 'pinsave', 'novisave', 'krajsave', 'msgtask'].includes(a)) { if (S.lockA && Date.now() - S.lockA < 2000) return; S.lockA = Date.now(); }
  const rerender = () => { const y = scrollY; render(); scrollTo(0, y); };
  switch (a) {
    case 'back': history.back(); break;
    case 'login': S.pca.loginRedirect({ scopes: SCOPES }); break;
    case 'refresh': await refresh(true); break;
    case 'testpanel': go('vise'); break;
    case 'testtog': S.test = { on: !TEST(), as: '' }; saveTest(); S.view = HOME(); navHome(); render(); toast(TEST() ? 'Test režim je uključen.' : 'Test režim je isključen.'); break;
    case 'testas': S.test.as = v || ''; saveTest(); S.cur = null; S.view = HOME(); navHome(); render(); toast('Gledaš kao: ' + (ROLE_N[v] || 'Admin')); break;
    case 'testclr': await testClear(); break;
    case 'teren': S.teren = v; S.q = ''; S.filter = 'open'; go('kupci'); break;
    case 'filter': S.filter = v; rerender(); break;
    case 'sort': S.sort = v; rerender(); break;
    case 'kupac': S.cur = S.items.find(x => String(x.id) === v); S.from = S.view; S.ktab = 'pregled'; go('kartica'); break;
    case 'tab': S.view = v; S.showAll = false; history.replaceState(navState(v), ''); render(); scrollTo(0, 0); break;
    case 'fsel': await openFilter(v); break;
    case 'fintoggle': S.finOpen = !S.finOpen; rerender(); break;
    case 'pjtoggle': S.pjOpen = !S.pjOpen; rerender(); break;
    case 'pjimport': await pjImport(); break;
    case 'kupimport': await kupImport(); break;
    case 'bssync': bsSyncNow(); break;
    case 'sttoggle': S.stOpen = !S.stOpen; rerender(); break;
    case 'pday': { let d = v; if (v === 'cal') d = await askDate('Izaberi dan za plan', S.pday && S.pday !== ymd() ? S.pday : addDays(ymd(), 2)); if (d) { S.pday = d; S.selMode = false; S.sel = new Set(); render(); } break; }
    case 'pup': planMove(v, -1); break;
    case 'pdn': planMove(v, 1); break;
    case 'pmenu': await planMenu(v); break;
    case 'predlog': await predlogPlana(); break;
    case 'selmode': S.selMode = !S.selMode; S.sel = new Set(); rerender(); break;
    case 'selrow': { S.sel = S.sel || new Set(); S.sel.has(v) ? S.sel.delete(v) : S.sel.add(v); rerender(); break; }
    case 'seladd': { const d = S.pday || ymd(); const its = S.items.filter(x => S.sel.has(String(x.id))); const r = addToPlan(its, d); S.selMode = false; S.sel = new Set(); render(); toast(`Dodato u plan za ${dLabel(d)}: ${r.added}${r.skip ? ' (već u planu: ' + r.skip + ')' : ''}`); break; }
    case 'mapa': go('mapa'); break;
    case 'mapday': S.mapDay = v; render(); break;
    case 'mapsort': await mapSort(); break;
    case 'wdaymap': S.pday = v; S.mapUser = S.planUser || komUsers()[0] || me(); S.from = S.view; go('mapa'); break;
    case 'task': await openTask(v); break;
    case 'newtask': await newTask(null); break;
    case 'tktoggle': S.tkOpen = !S.tkOpen; rerender(); break;
    case 'thread': openThread(v); break;
    case 'tikf': S.tikF = v; rerender(); break;
    case 'kord': openOrder(S.cur); break;
    case 'otip': S.ord.tip = v === 'OAB' ? 'OA' : v; S.ord.brzo = v === 'OAB'; if (S.ord.dost === undefined) S.ord.dost = ordDostDef(S.cur); ordSave(); render(); scrollTo(0, 0); break;
    case 'odost': S.ord.dost = num(v); ordSave(); ordRefresh(); break;
    case 'otipch': S.ord.tip = ''; ordSave(); render(); break;
    case 'otab': S.ord.tab = v; if (v !== 'sve' && v !== 'korpa') { S.ord.s = ''; S.ord.kat = ''; } ordSave(); render(); scrollTo(0, 0); break;
    case 'oq': { const a = S.SY.artikli.art[v], cur = num(S.ord.q[v]); const st = el.dataset.k === 'tp' ? (a.tp || 1) : ordStep(a) * num(el.dataset.k); ordSetQ(v, cur + st); ordRefresh(); break; }
    case 'oclear': if (await askSure('Obriši narudžbinu', '<p>Brišu se sve količine iz ove narudžbine.</p>', 'Obriši')) { S.ord.q = {}; ordSave(); render(); } break;
    case 'osend': await ordSend(); break;
    case 'osave': await ordStore(false); break;
    case 'ouvoz': await ordUvoz(); break;
    case 'oedit': { const t = S.X.tik.find(x => x.id === v); if (t) { const st = await tikFresh(t); if (st === 'nacrt' || st === 'novo') await ordEdit(t, false); else { toast('Operater je u međuvremenu preuzeo narudžbinu. Možeš da je dopuniš.'); render(); } } break; }
    case 'odop': { const t = S.X.tik.find(x => x.id === v); if (t) await ordEdit(t, true); break; }
    case 'ootk': { const t = S.X.tik.find(x => x.id === v); if (t) await ordCancel(t); break; }
    case 'onew': S.opq = ''; go('ordpick'); break;
    case 'opick': { const it = S.items.find(x => String(x.id) === String(v)); if (it) openOrder(it, true); break; }
    case 'onf': { const [kk, vv] = String(v).split(':'); S.onf[kk] = vv; rerender(); break; }
    case 'ord1': { const t = S.X.tik.find(x => x.id === v); if (t && t.f.Status === 'nacrt' && myOrd(t)) await ordEdit(t, false); else { S.tikId = v; go('tiket'); } break; }
    case 'tiket': S.tikId = v; go('tiket'); break;
    case 'mojitik': S.tikF = 'svi'; go('tiketi'); break;
    case 'tikpre': await tikAct('pre'); break;
    case 'tikvrati': await tikAct('vrati'); break;
    case 'tikres': await tikAct('res'); break;
    case 'atrupis': await atrUpis(); break;
    case 'tikaut': { const t = S.X.tik.find(x => x.id === S.tikId); if (t) { S.toWho = isKom() ? 'op' : 'kom'; openThread(t.f.KupacSifra || '', `Tiket „${t.f.Title}”: `); } break; }
    case 'towho': S.toWho = v; S.msgTxt = (document.querySelector('[data-i=msgtxt]') || {}).value || ''; rerender(); break;
    case 'sendtpl': { const inp = document.querySelector('[data-i=msgtxt]'); const cur = inp ? inp.value.trim() : ''; sendMsg(cur && /…$/.test(v) ? v.replace(/…$/, ' ') + cur : v); break; }
    case 'sendmsg': sendMsg((document.querySelector('[data-i=msgtxt]') || {}).value); break;
    case 'msg2task': msgToTask(v); break;
    case 'kplan': { const d = await pickDate('Dodaj u plan: ' + (S.cur.f.field_1 || '')); if (d) { const r = addToPlan([S.cur], d); toast(r.added ? 'Dodato u plan za ' + dLabel(d) + '.' : 'Već je u planu za ' + dLabel(d) + '.'); render(); } break; }
    case 'ktask': await newTask(S.cur); break;
    case 'kmsg': openThread(String(S.cur.f.Title)); break;
    case 'kkonk': await addKonk(S.cur); break;
    case 'kpin': go('pin'); break;
    case 'pinsave': await pinSave(); break;
    case 'pot': await setPot(S.cur, num(v)); break;
    case 'newods': await newAbsence(); break;
    case 'odsok': case 'odsno': { const o = S.X.ods.find(x => x.id === v); if (o) xSet('ods', o, { Status: a === 'odsok' ? 'odobreno' : 'odbijeno', Odobrio: me() }); render(); break; }
    case 'wprev': S.week = addDays(S.week || weekStart(ymd()), -7); render(); break;
    case 'wnext': S.week = addDays(S.week || weekStart(ymd()), 7); render(); break;
    case 'wtoday': S.week = weekStart(ymd()); render(); break;
    case 'nzprev': S.nzDay = addDays(S.nzDay || ymd(), -1); render(); break;
    case 'nznext': S.nzDay = addDays(S.nzDay || ymd(), 1); render(); break;
    case 'nztoday': S.nzDay = ymd(); render(); break;
    case 'nzmail': { const w = window.open('', '_blank'); if (w) { w.document.write(reportHtml(S.nzDay || ymd(), S.planUser || komUsers()[0])); w.document.close(); } break; }
    case 'adminsave': adminSave(); break;
    case 'admt': S.admT = v; render(); break;
    case 'pkd': case 'pkgx': case 'pknet': case 'pkin': case 'pkadd': case 'pkz': case 'pkzx': case 'pkzs': case 'pkne': case 'pkkom': case 'pkvrati': case 'pksend': await pkAct(a, v); break;
    case 'potf': S.potF = v; render(); break;
    case 'jr': S.jr = v; rerender(); break;
    case 'juceok': await closeYesterday(); break;
    case 'kdr': S.kd[el.dataset.k].r = v; rerender(); break;
    case 'kda': { const k = S.kd[el.dataset.k]; if (v === 'date') { const d = await askDate('Prebaci na dan', k.d || nextWorkday(ymd())); if (!d) break; k.d = d; } k.a = v; rerender(); break; }
    case 'fclr': delete S.flt[v]; saveFlt(); render(); break;
    case 'fclrall': S.flt = {}; saveFlt(); render(); break;
    case 'obtoggle': S.obOpen = !S.obOpen; rerender(); break;
    case 'onlydue': S.onlyDue = !S.onlyDue; S.showAll = false; rerender(); break;
    case 'showall': S.showAll = true; rerender(); break;
    case 'ktab': S.ktab = v; rerender(); break;
    case 'note': openNote(false); break;
    case 'nkobici': S.nk.obici = !S.nk.obici; rerender(); break;
    case 'notesave': await saveNote(); break;
    case 'logout': if (DEMO) toast('Probni režim.'); else if (await askSure('Odjava', '<p>Odjaviti se sa aplikacije? Podaci koji čekaju na slanje ostaju u telefonu.</p>', 'Odjavi me')) S.pca.logoutRedirect({ account: S.account }); break;
    case 'notel': toast('Telefon nije upisan.'); break;
    case 'nomail': toast('Mejl nije upisan.'); break;
    case 'start': startAudit(); break;
    case 'novi': { const c = await askChoice('Nov objekat', [['visit', 'Poseta novom kupcu', 'Ušao sam, razgovaram i radim ličnu kartu (audit).'], ['note', 'Brza beleška', 'Prolazio sam: slika, napomena i okvirna lokacija, pa dolazim sledeći put.']]); if (c === 'visit') { S.from = S.view; go('novi'); } else if (c === 'note') openNote(true); break; }
    case 'novisave': await saveNovi(); break;
    case 'pick': d[STEPS[S.step].f] = d[STEPS[S.step].f] === v ? '' : v; rerender(); break;
    case 'pickk': d[el.dataset.k] = d[el.dataset.k] === v ? '' : v; rerender(); break;
    case 'mon': d.AuditMonitoring = !d.AuditMonitoring; rerender(); break;
    case 'day': { const k = STEPS[S.step].f, i = d[k].indexOf(v); i < 0 ? d[k].push(v) : d[k].splice(i, 1); rerender(); break; }
    case 'dayrow': { const k = STEPS[S.step].f, vals = [1, 2, 3, 4].map(w => v + ' ' + w), allOn = vals.every(x => d[k].includes(x)); d[k] = allOn ? d[k].filter(x => !vals.includes(x)) : [...new Set(d[k].concat(vals))]; rerender(); break; }
    case 'dayclear': d[STEPS[S.step].f] = []; rerender(); break;
    case 'quick': { const k = STEPS[S.step].f; d[k] = d[k] ? d[k] + ', ' + v : v; rerender(); break; }
    case 'as': { const y = d.DrziAsortiman, n = d.NeDrzi; [y, n].forEach(l => { const i = l.indexOf(v); if (i >= 0) l.splice(i, 1); }); if (!(el.classList.contains('y') || el.classList.contains('x'))) (el.dataset.k === 'y' ? y : n).push(v); rerender(); break; }
    case 'daystart': await dayStart(); break;
    case 'dayend': await dayEnd(); break;
    case 'kraj': go('kraj'); break;
    case 'visit': await visitStart(); break;
    case 'govisit': { const it = visitItem(); if (it) { S.cur = it; S.from = S.view; S.ktab = 'pregled'; go('kartica'); } else { go('krajposete'); } break; }
    case 'endvisit': if (S.vk && S.vk.id !== S.visit.id) S.vk = null; go('krajposete'); break;
    case 'nogps': await noGps(v); break;
    case 'remap': await remap(); break;
    case 'startnew': startAudit(true); break;
    case 'vish': S.vk.b = document.getElementById('vkb').value; S.vk.i = S.vk.i === v ? '' : v; rerender(); break;
    case 'vnap': S.vk.b = document.getElementById('vkb').value; S.vk.n = S.vk.n === v ? '' : v; rerender(); break;
    case 'pon': await ponSet(v); break;
    case 'ponuvoz': await ponudaUvoz(); break;
    case 'planod': await planIsprazniOdSutra(); break;
    case 'endvisitsave': await visitEnd(); break;
    case 'prev': if (S.step) { S.step--; go('audit', false); } else history.back(); break;
    case 'next': if (S.step < STEPS.length - 1) { S.step++; go('audit', false); } else await finishAudit(); break;
  }
});
document.addEventListener('input', e => {
  if ((e.target.id === 'vkb' || e.target.id === 'vkt') && S.vk) { S.vk[e.target.id === 'vkb' ? 'b' : 't'] = e.target.value; return; }
  const k = e.target.dataset.i; if (!k) return;
  if (k === 'pq') { S.pq = e.target.value; const y = scrollY; render(); const i = document.querySelector('[data-i=pq]'); if (i) { i.focus(); i.setSelectionRange(i.value.length, i.value.length); } scrollTo(0, y); return; }
  if (k === 'msgtxt') { S.msgTxt = e.target.value; return; }
  if (k === 'opq') { S.opq = e.target.value; const l = document.getElementById('oplist'); if (l) l.innerHTML = ordPickList(); return; }
  if (k === 'onq') { S.onf.q = e.target.value; const l = document.getElementById('onlist'); if (l) l.innerHTML = ordListHtml(); return; }
  if (k === 'onko') { S.onf.ko = e.target.value; rerender(); return; }
  if (k === 'ordq' && S.ord) { S.ord.s = e.target.value; if (S.ord.tab === 'korpa') S.ord.tab = 'sve'; ordSave(); ordRefresh(); return; }
  if (k === 'ordkat' && S.ord) { S.ord.kat = e.target.value; if (S.ord.tab !== 'sve') S.ord.tab = 'sve'; ordSave(); ordRefresh(); return; }
  if (k.startsWith('oq_') && S.ord) { ordSetQ(k.slice(3), e.target.value); const t = ordTotal(S.cur), f = document.querySelector('.foot .grow'); if (f) f.innerHTML = `<b>${din(t.sum)}</b><div class="s">${t.n} artikala · bez PDV</div>`; const b = document.querySelector('[data-a=osend]'); if (b) b.disabled = !t.n; return; }
  if (k === 'planuser') { S.planUser = e.target.value; render(); return; }
  if (k.startsWith('kdt_')) { const x = S.kd[k.slice(4)]; if (x) x.t = e.target.value; return; }
  if (k === 'dq') { S.dq = e.target.value; S.showAll = false; const l = document.getElementById('dlist'); if (l) l.innerHTML = danasList(); else { render(); const i = document.querySelector('[data-i=dq]'); if (i) { i.focus(); i.setSelectionRange(i.value.length, i.value.length); } } return; }
  if (k === 'pkq') { S.pkQ = e.target.value; const l = document.getElementById('pkqres'); if (l) l.innerHTML = pkQList(); return; }
  if (k === 'potq') { S.potQ = e.target.value; const l = document.getElementById('potlist'); if (l) l.innerHTML = potList(); return; }
  if (k === 'tq') { S.tq = e.target.value; const l = document.getElementById('tlist'); if (l) { if (norm(S.tq)) l.innerHTML = tqList(); else render(); } if (!norm(S.tq)) { const i = document.querySelector('[data-i=tq]'); if (i) i.focus(); } return; }
  if (k === 'q') { S.q = e.target.value; const l = document.getElementById('list'); if (l) l.innerHTML = kupciList().html; return; }
  if (k === 'optq') { const q = e.target.value.toLowerCase(); document.querySelectorAll('#opts .opt').forEach(b => b.style.display = b.textContent.toLowerCase().includes(q) ? '' : 'none'); return; }
  if (k === 'photo' || k === 'nphoto') return;
  if (k.startsWith('nk_')) { if (S.nk) S.nk[k] = e.target.value; return; }
  if (S.d) { S.d[k] = e.target.value; saveDraft(); }
});
document.addEventListener('change', async e => {
  if (e.target.dataset.i === 'pkg' && e.target.value) { const N = pkNacrt(), D = N.dani[S.pkD || 0]; if (!D.gradovi.includes(e.target.value)) D.gradovi.push(e.target.value); pkSave(); render(); return; }
  if (e.target.dataset.i === 'pkod' && e.target.value) { const N = pkNacrt(); N.od = e.target.value; S.pkN = N; pkNacrt(); pkSave(); render(); return; }
  if (e.target.dataset.i === 'pott') { S.potT = e.target.value; render(); return; }
  if (e.target.dataset.i === 'potfile' && e.target.files.length) { const f = e.target.files[0]; e.target.value = ''; await potUpload(f); return; }
  if (e.target.dataset.i === 'nphoto' && e.target.files.length && S.nk) {
    for (const file of e.target.files) {
      if (!S.nk.photoLoc) { const x = await exifInfo(file); if (x && x.lat) S.nk.photoLoc = { lat: x.lat, lon: x.lon, acc: 30, time: x.time }; }
      const blob = await shrink(file); S.nk.photos.push({ blob, url: URL.createObjectURL(blob) });
    }
    e.target.value = '';
    render(); return;
  }
  if (e.target.dataset.i !== 'photo' || !e.target.files.length) return;
  for (const file of e.target.files) {
    const blob = await shrink(file);
    const n = S.photos.length + 1, stamp = new Date().toISOString().slice(0, 16).replace(/\D/g, '');
    S.photos.push({ blob, url: URL.createObjectURL(blob), name: `${S.cur.f.Title}-${stamp}-${n}.jpg` });
  }
  render();
});
function shrink(file) {
  return new Promise(res => {
    const img = new Image(), url = URL.createObjectURL(file);
    img.onload = () => {
      const m = 1600, k = Math.min(1, m / Math.max(img.width, img.height));
      const c = document.createElement('canvas'); c.width = Math.round(img.width * k); c.height = Math.round(img.height * k);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height); URL.revokeObjectURL(url);
      c.toBlob(b => res(b || file), 'image/jpeg', 0.8);
    };
    img.onerror = () => res(file);
    img.src = url;
  });
}

/* ---------- učitavanje ---------- */
/* ================= PLANIRANJE, ZADACI, PORUKE, KONKURENCIJA, ODSUSTVA, NADZOR, ADMIN ================= */
const NAMES = Object.fromEntries(Object.entries(C.names || {}).map(([k, v]) => [k.toLowerCase(), v]));
const role = () => DEMO ? (new URLSearchParams(location.search).get('role') || 'kom') : (TEST() && S.test.as) ? S.test.as : realRole();
const me = () => userName().toLowerCase();
const isKom = () => role() === 'kom';
const isAdmin = () => role() === 'admin';
const nameOf = e => { e = String(e || '').toLowerCase(); return NAMES[e] || ({ kom: 'Komercijalista', op: 'Call centar', mag: 'Magacin', admin: 'Admin' })[e] || e.split('@')[0] || '—'; };
const ROLE_N = { kom: 'Petar (komercijalista)', op: 'Call centar (Goca, Tamara)', mag: 'Magacin', admin: 'Admin' };
const komUsers = () => Object.keys(ROLES).filter(k => ROLES[k] === 'kom');
const ymd = d => { const x = d ? new Date(d) : new Date(); return x.getFullYear() + '-' + String(x.getMonth() + 1).padStart(2, '0') + '-' + String(x.getDate()).padStart(2, '0'); };
const addDays = (s, n) => { const x = new Date(s + 'T12:00:00'); x.setDate(x.getDate() + n); return ymd(x); };
const dLabel = s => { const t = ymd(); if (s === t) return 'danas'; if (s === addDays(t, 1)) return 'sutra'; if (s === addDays(t, 2)) return 'prekosutra'; if (s === addDays(t, -1)) return 'juče'; return new Date(s + 'T12:00:00').toLocaleDateString('sr-Latn-RS', { weekday: 'short', day: 'numeric', month: 'numeric' }); };
const DOW = ['nedelja', 'ponedeljak', 'utorak', 'sreda', 'četvrtak', 'petak', 'subota'];

/* ---------- podaci iz BizniSoft-a (folder Sinhronizacija, puni ga program na serveru) ---------- */
const SYNC_FILES = ['finansije', 'promet', 'dokumenta', 'stavke', 'kupci', 'stanje', 'artikli', 'zalihe', 'kontrola-nk', 'plan_nedelje'];
S.SY = {}; S.SYtag = {};
try { S.SYtag = JSON.parse(localStorage.getItem('ak_sytag_v1') || '{}'); } catch (e) { }
async function syncLoadCache() {
  if (!('caches' in window)) return;
  try { const c = await caches.open('ak-sync'); for (const n of SYNC_FILES) { const r = await c.match('/sync/' + n + '.json'); if (r) S.SY[n] = await r.json(); } } catch (e) { console.warn('sync cache', e); }
}
async function syncFetch() {
  if (DEMO || !navigator.onLine) return;
  await resolveList();
  const ch = await g('/sites/' + S.site + '/drive/root:/Sinhronizacija:/children?$top=50');
  const c = ('caches' in window) ? await caches.open('ak-sync') : null;
  for (const f of ch.value) {
    const n = f.name.replace(/\.json$/, ''); if (!SYNC_FILES.includes(n)) continue;
    if (S.SYtag[n] === f.eTag && S.SY[n]) continue;
    const r = f['@microsoft.graph.downloadUrl'] ? await fetch(f['@microsoft.graph.downloadUrl']) : await fetch('https://graph.microsoft.com/v1.0/sites/' + S.site + '/drive/root:/Sinhronizacija/' + f.name + ':/content', { headers: { Authorization: 'Bearer ' + await token() } }); if (!r.ok) continue;
    const txt = await r.text();
    try { S.SY[n] = JSON.parse(txt); S.SYtag[n] = f.eTag; if (n === 'kupci') S.SY._kmap = null; if (c) await c.put('/sync/' + n + '.json', new Response(txt, { headers: { 'Content-Type': 'application/json' } })); } catch (e) { console.warn('sync', n, e); }
  }
  try { localStorage.setItem('ak_sytag_v1', JSON.stringify(S.SYtag)); } catch (e) { }
}
const bsKey = it => { const v = it && (it.f.Centrala || it.f.Title); const n = Number(v); return isNaN(n) ? '' : String(n); };
const finOf = it => (S.SY.finansije && S.SY.finansije.k[bsKey(it)]) || null;
const bsKupac = it => { const k = bsKey(it); if (!k || !S.SY.kupci) return null; if (!S.SY._kmap) { S.SY._kmap = {}; S.SY.kupci.kupci.forEach(x => S.SY._kmap[String(x.s)] = x); } return S.SY._kmap[k] || null; };
/* ---------- kartica ponude (plan iz jezgra: Sinhronizacija/plan_nedelje.json) ---------- */
const PON_ODG = ['Uzeo', 'Probaće', 'Ne drži', 'Skupo', 'Kod drugog', 'Ne želi'];
function ponudaOf(it) {
  const P = S.SY.plan_nedelje, k = bsKey(it); if (!P || !k) return null;
  let z = null; (P.dani || []).forEach(d => (d.kupci || []).forEach(x => { if (String(x.partner) === k) z = { ...x, dan: d.dan, datum: d.datum }; }));
  return z;
}
const ponAns = it => (S.visit && it && S.visit.id === it.id) ? (S.visit.pon || (S.visit.pon = {})) : null;
function ponudaBlock(it) {
  const z = ponudaOf(it); if (!z) return '';
  const A = ponAns(it), K = z.kartica || [];
  const zad = (z.zadatak || []).map(t => `<div>• ${esc(t)}</div>`).join('');
  return `<div class="card pon">
    <div class="s">Zadatak posete${z.dan ? ' · plan ' + esc(z.dan) : ''}</div>
    <div class="ponzad">${zad || '—'}</div>
    ${z.napomena ? `<div class="pondir">Direktor: ${esc(z.napomena)}</div>` : ''}
  </div>
  ${K.length ? `<div class="sech"><span>Kartica ponude${A ? ` · odgovoreno ${Object.keys(A).length} od ${K.length}` : ''}</span></div>
  ${K.map((a, i) => { const o = A && A[a.sifra]; return `<div class="card ponart">
      <div class="ponh"><div class="grow"><div class="t">${esc(a.artikal)}</div><div class="s">${esc(a.grupa || '')}</div></div>
      <div class="right"><div class="t">${a.vp_cena ? din(a.vp_cena) + ' din' : 'cena ?'}</div><div class="s ${/prestao/.test(a.izvor) ? 'late' : ''}">${esc(a.izvor)}</div></div></div>
      ${A ? `<div class="pong">${PON_ODG.map(t => `<button class="${o && o.o === t ? (t === 'Uzeo' || t === 'Probaće' ? 'on ok' : 'on') : ''}" data-a="pon" data-v="${i}|${t}">${t}</button>`).join('')}</div>
      ${o && o.k ? `<div class="s">↳ ${esc(o.k)}</div>` : ''}` : ''}
    </div>`; }).join('')}
  ${A ? '' : '<div class="s" style="margin:4px 2px 10px">Odgovori po artiklu se upisuju kad započneš posetu.</div>'}` : ''}`;
}
async function ponSet(v) {
  const it = visitItem(), z = it && ponudaOf(it), A = ponAns(it); if (!z || !A) return;
  const [i, t] = [Number(v.split('|')[0]), v.split('|').slice(1).join('|')], a = (z.kartica || [])[i]; if (!a) return;
  if (A[a.sifra] && A[a.sifra].o === t) { delete A[a.sifra]; saveDay(); render(); return; }
  let k = '';
  if (t === 'Kod drugog' || t === 'Skupo') k = String(await askText(t === 'Skupo' ? 'Skupo – u odnosu na koga i koju cenu?' : 'Kod koga uzima i po kojoj ceni?', 'npr. Metro, 1.050 din (nije obavezno)', '') || '').trim();
  A[a.sifra] = { o: t, k, a: a.artikal }; saveDay(); render();
}
// plan iz jezgra -> lista Plan (admin)
async function ponudaUvoz() {
  const P = S.SY.plan_nedelje, user = komUsers()[0];
  if (!P || !user) { toast('Plan iz jezgra nije stigao (Sinhronizacija/plan_nedelje.json).'); return; }
  const dani = (P.dani || []).filter(d => d.datum && d.datum >= ymd());
  if (!dani.length) { toast('U planu iz jezgra nema dana od danas nadalje.'); return; }
  const n = dani.reduce((a, d) => a + (d.kupci || []).length, 0);
  if (!await askSure(`Uvesti plan iz jezgra za ${nameOf(user)}?`, `${dani.length} dana (${esc(dani.map(d => d.dan).join(', '))}), ${n} kupaca. Kupci koji su već u planu tog dana se preskaču.`)) return;
  let add = 0, nema = [];
  dani.forEach(d => {
    const its = [];
    (d.kupci || []).forEach(z => { const it = itemBySifra(z.partner); if (it && !isHub(it)) its.push(it); else nema.push(z.naziv); });
    add += addToPlan(its, d.datum, user).added;
    planOfDay(d.datum, user).forEach(p => { const z = (d.kupci || []).find(x => String(x.partner) === String(p.f.Title)); if (z && z.napomena && !p.f.Napomena) xSet('plan', p, { Napomena: 'Direktor: ' + z.napomena }); });
  });
  toast(`Dodato u plan: ${add}.` + (nema.length ? ` Nisu nađeni (ili imaju jedinice): ${nema.length}` : ''));
  if (nema.length) console.warn('plan iz jezgra – nisu nađeni', nema);
  render();
}
// admin: izbaci ceo plan komercijaliste od sutra (današnji dan ostaje)
async function planIsprazniOdSutra() {
  const user = komUsers()[0]; if (!user) return;
  const od = addDays(ymd(), 1);
  const sv = S.X.plan.filter(p => (TEST() || !isTestX('plan', p.f)) && (p.f.Datum || '') >= od && (p.f.Korisnik || '').toLowerCase() === user.toLowerCase() && !['izbačen', 'prebačen'].includes(p.f.Status));
  if (!sv.length) { toast('Od sutra nema ničega u planu.'); return; }
  const dani = [...new Set(sv.map(p => p.f.Datum))].sort();
  if (!await askSure(`Izbaciti plan za ${nameOf(user)} od sutra?`, `<p>${sv.length} kupaca u ${dani.length} dana (${esc(dani.map(dLabel).join(', '))}). Današnji dan ostaje. Stavke se označavaju kao izbačene, ne brišu se.</p>`, 'Izbaci')) return;
  sv.forEach(p => xSet('plan', p, { Status: 'izbačen', Izmenio: me() }));
  toast(`Izbačeno iz plana: ${sv.length}.`); render();
}
// valuta: tabela rokoviplacanja (kupac/jedinica pre kategorije), inače rok iz kartice kupca
function rokOf(it) {
  const b = bsKupac(it); if (!b) return null;
  const R0 = (S.SY.kupci && S.SY.kupci.rokovi) || [], k = Number(b.s), pj = it.f.Centrala ? num(it.f.PJ) : 0, A = new Set((b.atr || []).map(Number)), d = ymd();
  const R = R0.filter(r => (!r.od || r.od <= d) && (!r.dd || r.dd >= d) && !r.a && !r.aa && (!r.k || r.k === k) && (!r.ka || A.has(r.ka)) && (!r.pj || r.pj === pj));
  R.sort((x, y) => ((y.k ? 4 : 0) + (y.ka ? 2 : 0) + (y.pj ? 1 : 0)) - ((x.k ? 4 : 0) + (x.ka ? 2 : 0) + (x.pj ? 1 : 0)) || y.id - x.id);
  if (R.length) return { d: R[0].r, src: R[0].k ? 'lični rok' : R[0].ka ? 'rok kategorije' : 'opšti rok' };
  return num(b.rok) ? { d: num(b.rok), src: 'rok iz kartice kupca' } : null;
}
function valutaHtml(it, f) {
  const r = rokOf(it), p = f && f.p !== null && f.p !== undefined ? f : null;
  if (!r && !p) return '';
  const late = p && r && p.p > r.d + 7;
  return `<div class="s" style="margin-top:6px">Valuta: <b>${r ? r.d + ' d' : '—'}</b>${r ? ' (' + r.src + ')' : ''} · stvarno plaća za <b class="${late ? 'late' : ''}">${p ? p.p + ' d' : '—'}</b>${p ? ` (${p.pk > 0 ? p.pk + ' d posle valute' : 'u roku'}, prosek uplata u poslednja 3 meseca${p.pu ? ', ' + p.pu + ' uplata' : ''})` : ' (nema uplata u poslednja 3 meseca)'}</div>`;
}
function finFlag(it) {
  const f = finOf(it), b = bsKupac(it);
  if (b && String(b.blok) === '1') return '<span class="badge bad">blokiran</span>';
  if (f && f.d > 0 && f.m > 30) return `<span class="badge bad">kasni ${f.m} d</span>`;
  if (f && f.d > 0) return `<span class="badge warn">dospelo ${money(f.d)}</span>`;
  return '';
}
const ago = s => s ? Math.floor((Date.now() - Date.parse(s)) / 864e5) : null;
function finBlock(it) {
  if (!modOn('fin')) return '';
  const f = finOf(it), b = bsKupac(it), gen = S.SY.finansije && S.SY.finansije.gen;
  if (!S.SY.finansije) return '';
  const lim = b && Number(b.lim) > 0 ? Number(b.lim) : 0;
  if (!f) return `<div class="card fin ok"><b>Finansije:</b> nema duga${b && String(b.blok) === '1' ? ' · <b class="late">BLOKIRAN</b>' : ''}${valutaHtml(it, null)}<div class="s">stanje iz BizniSoft-a ${fmtDate(gen)} ${hhmm(gen)}</div></div>`;
  const late = f.d > 0;
  return `<div class="card fin ${late ? 'bad' : ''}">
    <div class="fgrid"><div><span class="s">Saldo</span><b>${money(f.s)}</b></div><div><span class="s">Dospelo</span><b class="${late ? 'late' : ''}">${money(f.d)}</b></div><div><span class="s">Kasni najviše</span><b class="${f.m > 30 ? 'late' : ''}">${f.m ? f.m + ' d' : '—'}</b></div><div><span class="s">Poslednja uplata</span><b>${f.u ? fmtDate(f.u) : '—'}</b>${f.u ? `<span class="s">${money(f.ui)} · pre ${ago(f.u)} d</span>` : ''}</div></div>
    ${valutaHtml(it, f)}
    ${lim ? `<div class="s">Kreditni limit ${money(lim)}${f.s > lim ? ' · <b class="late">prekoračen</b>' : ''}</div>` : ''}${b && String(b.blok) === '1' ? '<div><b class="late">Kupac je BLOKIRAN u BizniSoft-u</b></div>' : ''}
    ${f.n ? `<button class="sec" data-a="fintoggle">${S.finOpen ? '▾' : '▸'} Neplaćene fakture · ${f.n}</button>${S.finOpen ? `<table class="tbl">${f.o.map(o => { const d = ago(o[2]); return `<tr><td>${esc(String(o[0]).replace(/^VFNL\w+-VFNL\w+-/, 'KA-'))}<div class="s">${fmtDate(o[1])}</div></td><td>${money(o[4])}${o[4] !== o[3] ? `<div class="s">od ${money(o[3])}</div>` : ''}</td><td>${o[2] ? fmtDate(o[2]) : ''}${d > 0 ? `<div class="late s">kasni ${d} d</div>` : ''}</td></tr>`; }).join('')}</table>` : ''}` : ''}
    <div class="s">stanje iz BizniSoft-a ${fmtDate(gen)} ${hhmm(gen)}</div></div>`;
}
function prometBlock(it) {
  const P = S.SY.promet && S.SY.promet.k[bsKey(it)]; if (!P) return '';
  const now = new Date(), ms = []; for (let i = 23; i >= 0; i--) { const d = new Date(now.getFullYear(), now.getMonth() - i, 1); ms.push(d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0')); }
  const v = ms.map(m => (P.m[m] || [0])[0]), last12 = v.slice(12).reduce((a, b) => a + b, 0), prev12 = v.slice(0, 12).reduce((a, b) => a + b, 0), mx = Math.max(1, ...v.slice(12));
  const tr = prev12 ? Math.round((last12 - prev12) / prev12 * 100) : null;
  return `<div class="card"><div class="fgrid"><div><span class="s">Promet 12 mes.${isPJ(it) ? ' (cela firma)' : ''}</span><b>${money(last12)}</b></div><div><span class="s">Prethodnih 12</span><b>${money(prev12)}</b></div><div><span class="s">Trend</span><b class="${tr !== null && tr < -10 ? 'late' : ''}">${tr === null ? '—' : (tr > 0 ? '+' : '') + tr + '%'}</b></div><div><span class="s">Poslednja kupovina</span><b>${P.z ? fmtDate(P.z) : '—'}</b></div></div>
    <div class="bars">${ms.slice(12).map((m, i) => `<div title="${m}: ${money(v[12 + i])}"><i style="height:${Math.round(v[12 + i] / mx * 100)}%"></i><span>${m.slice(5)}</span></div>`).join('')}</div></div>`;
}
function stavkeBlock(it) {
  const st = S.SY.stavke; const L = st && st.k[bsKey(it)]; if (!L) return '';
  const A = st.artikli, now = Date.now();
  const top = L.slice(0, 10), stopped = L.filter(x => x[3] && (now - Date.parse(x[3])) / 864e5 > 90 && x[4] >= 2).slice(0, 10);
  const row = x => `<tr><td>${esc((A[x[0]] || [x[0]])[0])}<div class="s">${esc((A[x[0]] || [])[1] || x[0])}</div></td><td>${money(x[2])}</td><td class="s">${fmtDate(x[3])}</td></tr>`;
  return `<button class="sec" data-a="sttoggle">${S.stOpen ? '▾' : '▸'} Šta kupuje (12 meseci)</button>${S.stOpen ? `<table class="tbl">${top.map(row).join('')}</table>${stopped.length ? `<div class="sh" style="margin-top:10px">⚠ Prestao da kupuje (ranije redovno, nije kupio 90+ dana)</div><table class="tbl">${stopped.map(row).join('')}</table>` : ''}` : ''}`;
}
function vDokumenta(it) {
  const D = S.SY.dokumenta && S.SY.dokumenta.k[bsKey(it)];
  if (!D) return '<div class="empty">Nema dokumenata u poslednjih 12 meseci (ili podaci još nisu stigli).</div>';
  const N = { FA: 'Faktura', PF: 'Profaktura', NK: 'Narudžbina', PK: 'Povraćaj', OK: 'Odobrenje' };
  return `<table class="tbl">${D.map(d => d && d.value && !Array.isArray(d) ? d.value : d).map(d => `<tr><td><b>${N[d[0]] || d[0]}</b><div class="s">${esc(d[1])}</div></td><td>${fmtDate(d[2])}</td><td>${money(d[3])}<div class="s">${d[6]} st.</div></td></tr>`).join('')}</table><p class="s">stanje iz BizniSoft-a ${fmtDate(S.SY.dokumenta.gen)} ${hhmm(S.SY.dokumenta.gen)}</p>`;
}
/* ---------- poslovne jedinice ---------- */
const isPJ = it => !!(it && it.f.Centrala);
const pjOf = c => { const k = String(Number(c.f.Title)); return S.items.filter(x => x.f.Centrala === k).sort((a, b) => num(a.f.PJ) - num(b.f.PJ)); };
const centralaOf = it => S.items.find(x => !x.f.Centrala && String(Number(x.f.Title)) === String(it.f.Centrala));
// pravilo (20.11.): firma sa poslovnim jedinicama se nikada ne obilazi niti se na nju naručuje – samo njene jedinice
function hubSet() { if (S._hubN !== S.items.length) { S._hub = new Set(S.items.filter(x => x.f.Centrala).map(x => String(x.f.Centrala))); S._hubN = S.items.length; } return S._hub; }
const isHub = it => !!it && !it.f.Centrala && hubSet().has(String(Number(it.f.Title)));
const visItems = () => S.items.filter(x => !isHub(x));
function pjMissing() {
  const K = S.SY.kupci; if (!K) return [];
  const have = new Set(S.items.map(x => String(x.f.Title)));
  const byK = {}; S.items.forEach(x => { if (!x.f.Centrala) byK[String(Number(x.f.Title))] = x; });
  return K.pj.filter(p => byK[String(p.k)] && !have.has(p.k + '/' + p.s)).map(p => ({ p, c: byK[String(p.k)] }));
}
// teren iz šifre atributa regiona/grada (1110 = 1.01 KRUŠEVAC, 1411 = 4.011 NIŠ CENTAR)
function terenCode(c) { c = num(c); if (c < 1101 || c > 1999 || c % 100 === 0) return null; const pre = (Math.floor(c / 100) - 10) + '.0' + Math.floor(c % 100 / 10) + (c % 10 ? String(c % 10) : ''); return TER.find(x => x.startsWith(pre + ' ')) || null; }
// teren kupaca po poštanskom broju: tačan broj (5 cifara) ili isti početak (3 cifre)
function pbrTeren(pbr, len) {
  const P = String(pbr || '').replace(/\D/g, ''); if (P.length < 5) return null; const key = P.slice(0, len);
  const K = (S.SY.kupci && S.SY.kupci.kupci) || []; const c = {};
  K.forEach(k => { const kp = String(k.pbr || '').replace(/\D/g, ''); if (kp.length < 5 || kp.slice(0, len) !== key) return;
    const it = S.items.find(x => x.f.Title === String(k.s)); let t = it && cv(it.f.AuditTeren);
    if (!t) { const g = (k.atr || []).map(num).filter(x => x > 1100 && x < 2000 && x % 100).sort((a, b) => b - a)[0]; t = g && terenCode(g); }
    if (t) c[t] = (c[t] || 0) + 1; });
  const best = Object.entries(c).sort((a, b) => b[1] - a[1])[0]; return best ? best[0] : null;
}
// teren poslovne jedinice: BizniSoft → poštanski broj → mesto → okolina (pbr) → centrala; filter na ekranu se ne koristi
function pjTeren(p, c) {
  return terenCode(p.teren) || pbrTeren(p.pbr, 5) || (norm(p.mesto) && terenFor(p.mesto, null, true)) || pbrTeren(p.pbr, 3) || (c && cv(c.f.AuditTeren)) || null;
}
// jednokratno: ponovo izračunaj teren postojećih PJ (preskače one gde je Petar uradio audit); dry = samo spisak
async function pjRecalcTeren(dry) {
  const PJ = (S.SY.kupci && S.SY.kupci.pj) || [], out = [];
  for (const it of S.items.filter(isPJ)) {
    if (S.log.some(e => e.s === it.f.Title && e.t === 'AUDIT') || cv(it.f.AuditIshod)) continue;
    const p = PJ.find(x => x.k + '/' + x.s === it.f.Title); if (!p) continue;
    const t = pjTeren(p, centralaOf(it)), old = cv(it.f.AuditTeren) || '';
    if (t && t !== old) { out.push([it.f.Title, p.mesto, p.pbr, old, t]); if (!dry) { it.f.AuditTeren = t; await queue({ type: 'patch', itemId: it.id, fields: { AuditTeren: t } }); } }
  }
  if (!dry) saveItems(); return out;
}
window.pjRecalcTeren = pjRecalcTeren;
// novi kupci iz BizniSoft-a: svaki aktivan kupac iz veleprodaje (atribut 1), koji nije zatvoren (13) i nema ga u aplikaciji
function kupMissing() {
  const K = S.SY.kupci; if (!K) return [];
  const have = new Set(S.items.map(x => String(x.f.Title)));
  return K.kupci.filter(k => String(k.akt) === '1' && (k.atr || []).map(String).includes('1') && !(k.atr || []).map(String).includes('13') && !have.has(String(k.s)));
}
function kupTeren(k) { const g = (k.atr || []).map(num).filter(x => x > 1100 && x < 2000 && x % 100).sort((a, b) => b - a)[0]; return (g && terenCode(g)) || pbrTeren(k.pbr, 5) || (norm(k.mesto) && terenFor(k.mesto, null, true)) || pbrTeren(k.pbr, 3) || null; }
async function kupImport(silent) {
  const M = kupMissing(); if (!M.length) { if (!silent) toast('Nema novih kupaca u BizniSoft-u.'); return 0; }
  if (!silent && !await askSure('Novi kupci', `<p>Dodati <b>${M.length}</b> kupaca iz BizniSoft-a (aktivni, kupac iz veleprodaje) u aplikaciju?</p><p class="s">${M.slice(0, 12).map(k => esc(k.s + ' ' + k.n)).join('<br>')}${M.length > 12 ? '<br>…' : ''}</p>`, 'Dodaj')) return 0;
  for (const k of M) {
    const fields = { Title: String(k.s), field_1: k.n || '', field_2: k.pib || '', field_3: k.adr || '', field_4: k.mesto || '', field_5: k.tel || '', field_6: k.mail || '', field_7: k.kon || '', field_11: 'KUPAC AKTIVAN' };
    const t = kupTeren(k); if (t) fields.AuditTeren = t;
    const it = { id: 'tmp' + Date.now() + Math.random().toString(36).slice(2, 6), f: { ...fields } };
    S.items.push(it); await queue({ type: 'create', tmp: it.id, fields });
  }
  saveItems(); if (!silent) { toast(`Dodato ${M.length} kupaca. Šalje se na SharePoint…`); render(); }
  return M.length;
}
window.kupMissing = kupMissing;
async function pjImport(silent) {
  const M = pjMissing(); if (!M.length) { if (!silent) toast('Nema novih poslovnih jedinica.'); return; }
  if (!silent && !await askSure('Poslovne jedinice', `<p>Dodati <b>${M.length}</b> poslovnih jedinica iz BizniSoft-a u listu kupaca? Svaka dobija svoju ličnu kartu, plan i posete; finansije ostaju na centrali.</p>`, 'Dodaj')) return;
  for (const { p, c } of M) {
    const f = c.f, fields = { Title: p.k + '/' + p.s, Centrala: String(p.k), PJ: num(p.s), field_1: `${f.field_1 || ''} · ${p.n || 'PJ ' + p.s}`, field_2: f.field_2 || '', field_3: p.adr || '', field_4: p.mesto || '', field_5: p.tel || '', field_7: p.kon || '' };
    ['field_8', 'field_10', 'field_11', 'field_12', 'field_13', 'field_14'].forEach(k => { if (f[k]) fields[k] = f[k]; });
    if (cv(f.StatusNovi)) fields.StatusNovi = cv(f.StatusNovi);
    if (cv(f.AuditSegment)) fields.AuditSegment = cv(f.AuditSegment);
    const t = pjTeren(p, c); if (t) fields.AuditTeren = t;
    const it = { id: 'tmp' + Date.now() + Math.random().toString(36).slice(2, 6), f: { ...fields } };
    S.items.push(it); await queue({ type: 'create', tmp: it.id, fields });
  }
  saveItems(); if (!silent) { toast(`Dodato ${M.length} poslovnih jedinica. Šalje se na SharePoint…`); render(); }
}
function pjBlock(it) {
  if (isPJ(it)) { const c = centralaOf(it); return `<div class="card pjc">🏢 Poslovna jedinica ${esc(String(it.f.PJ || ''))} firme ${c ? `<button class="lnk" data-a="kupac" data-v="${esc(c.id)}">${esc(c.f.field_1 || c.f.Title)} ›</button>` : esc(it.f.Centrala)}<div class="s">Finansije, dokumenta i promet su na nivou cele firme.</div></div>`; }
  const P = pjOf(it); if (!P.length) return '';
  if (isHub(it)) return `<div class="card pjc">🏢 <b>Centrala firme</b> – ovde su finansije, dokumenta i promet cele firme. Obilazak, audit i narudžbine idu na poslovne jedinice:</div>${P.map(rowKupac).join('')}`;
  return `<button class="sec" data-a="pjtoggle">${S.pjOpen ? '▾' : '▸'} Poslovne jedinice · ${P.length}</button>${S.pjOpen ? P.map(rowKupac).join('') : ''}`;
}
/* ---------- liste ---------- */
const XL = { plan: 'Plan poseta', zad: 'Zadaci', por: 'Poruke', ods: 'Odsustva', konk: 'Konkurencija', pod: 'Podešavanja', tik: 'Tiketi' };
const LS_X = 'ak_x_v1';
S.X = { plan: [], zad: [], por: [], ods: [], konk: [], pod: [], tik: [] }; S.XL = {};
try { const x = JSON.parse(localStorage.getItem(LS_X) || 'null'); if (x) Object.assign(S.X, x); } catch (e) { }
if (!S.X.tik) S.X.tik = [];
const saveX = () => { try { localStorage.setItem(LS_X, JSON.stringify(S.X)); } catch (e) { } };
async function resolveX() {
  if (Object.keys(S.XL).length) return;
  await resolveList();
  const lists = await g('/sites/' + S.site + '/lists?$select=id,displayName&$top=200');
  Object.entries(XL).forEach(([k, n]) => { const l = lists.value.find(x => x.displayName === n); if (l) S.XL[k] = l.id; });
}
async function fetchX(k) {
  if (!S.XL[k]) return;
  let url = '/sites/' + S.site + '/lists/' + S.XL[k] + '/items?$expand=fields&$top=999';
  const out = [];
  while (url) { const j = await g(url); j.value.forEach(x => { const f = { ...x.fields }; ['@odata.etag', 'ContentType', 'Attachments', 'AuthorLookupId', 'EditorLookupId', '_UIVersionString', 'Edit', 'LinkTitleNoMenu', 'LinkTitle', 'ItemChildCount', 'FolderChildCount', '_ComplianceFlags', '_ComplianceTag', '_ComplianceTagWrittenTime', '_ComplianceTagUserId', 'AppAuthorLookupId', 'AppEditorLookupId'].forEach(z => delete f[z]); out.push({ id: String(x.id), f }); }); url = j['@odata.nextLink']; }
  const pend = await DB.all();
  const tmp = S.X[k].filter(x => String(x.id).startsWith('tmp'));
  pend.filter(o => o.type === 'x' && o.k === k && o.act === 'patch').forEach(o => { const it = out.find(x => x.id === String(o.itemId)); if (it) Object.assign(it.f, o.fields); });
  S.X[k] = out.concat(tmp);
}
async function fetchAllX(keys) {
  if (DEMO) return;
  await resolveX();
  for (const k of keys || Object.keys(XL)) { try { await fetchX(k); } catch (e) { console.warn('x', k, e); } }
  saveX();
}
function xAdd(k, fields) {
  if (TEST() && TF[k]) fields = { ...fields, [TF[k]]: TMARK + ' ' + (fields[TF[k]] || '') };
  const it = { id: 'tmp' + Date.now() + Math.random().toString(36).slice(2, 6), f: { ...fields, Created: new Date().toISOString() } };
  S.X[k].push(it); saveX();
  queue({ type: 'x', k, act: 'create', tmp: it.id, fields });
  return it;
}
function xSet(k, it, fields) {
  if (TEST() && TF[k] && !isTestX(k, it.f)) { if (Date.now() - (S._xw || 0) > 4000) { S._xw = Date.now(); toast('Test režim: pravi podaci se ne menjaju.'); } return; }
  if (TEST() && TF[k] && fields[TF[k]] !== undefined && !String(fields[TF[k]]).startsWith(TMARK)) fields = { ...fields, [TF[k]]: TMARK + ' ' + fields[TF[k]] };
  Object.assign(it.f, fields); saveX();
  queue({ type: 'x', k, act: 'patch', itemId: it.id, fields });
}
async function flushX(op) {
  await resolveX();
  if (!S.XL[op.k]) throw new Error('Nema liste ' + XL[op.k]);
  if (op.act === 'create') {
    const r = await g('/sites/' + S.site + '/lists/' + S.XL[op.k] + '/items', { method: 'POST', body: JSON.stringify({ fields: op.fields }) });
    const it = S.X[op.k].find(x => x.id === op.tmp); if (it) it.id = String(r.id);
    try {
      const f = op.fields;
      if (op.k === 'por') notifyTeams(f.Za, `💬 ${nameOf(f.Od)}${f.KupacNaziv ? ' · ' + f.KupacNaziv : ''}: ${f.Tekst || f.Title}`);
      if (op.k === 'zad' && f.Za && (f.Za || '').toLowerCase() !== (f.Zadao || '').toLowerCase()) notifyTeams(f.Za, `✅ Nov zadatak od ${nameOf(f.Zadao)} (${(PRI[num(f.Prioritet) || 2] || [''])[0]})${f.KupacNaziv ? ' · ' + f.KupacNaziv : ''}: ${f.Title}${f.Rok ? ' · rok ' + f.Rok : ''}`);
    } catch (e) { console.warn('notify', e); }
    for (const o of await DB.all()) if (o.type === 'x' && String(o.itemId) === op.tmp) { o.itemId = String(r.id); await DB.put(o); }
    saveX();
  } else {
    if (String(op.itemId).startsWith('tmp')) return false;
    await g('/sites/' + S.site + '/lists/' + S.XL[op.k] + '/items/' + op.itemId + '/fields', { method: 'PATCH', body: JSON.stringify(op.fields) });
  }
  return true;
}

/* ---------- Teams obaveštenja (šalje ih aplikacija pošiljaoca) ---------- */
const APP_URL = 'https://ssashas-hub.github.io/audit-kupaca/index.html';
function recipientsOf(za) {
  za = String(za || '').toLowerCase();
  if (za.includes('@')) return [za];
  return Object.keys(ROLES).filter(e => ROLES[e] === za && e !== 'powerapps@ekolineks.onmicrosoft.com');
}
async function notifyTeams(za, text) {
  if (DEMO || TEST()) return;
  const to = recipientsOf(za).filter(e => e !== me()); if (!to.length) return;
  let tk;
  try { tk = (await S.pca.acquireTokenSilent({ scopes: ['Chat.Create', 'ChatMessage.Send', 'Mail.Send'], account: S.account })).accessToken; }
  catch (e) { try { tk = (await S.pca.acquireTokenSilent({ scopes: ['Mail.Send'], account: S.account })).accessToken; } catch (e2) { console.warn('notify token', e2); return; } }
  const H = { Authorization: 'Bearer ' + tk, 'Content-Type': 'application/json' };
  const html = `${esc(text)}<br><a href="${APP_URL}">Otvori aplikaciju Audit kupaca</a>`;
  let chats = {}; try { chats = JSON.parse(localStorage.getItem('ak_chats_v1') || '{}'); } catch (e) { }
  for (const r of to) {
    try {
      if (ROLES[r] === 'mag') throw new Error('mejl');
      let id = chats[r];
      if (!id) {
        const c = await fetch('https://graph.microsoft.com/v1.0/chats', { method: 'POST', headers: H, body: JSON.stringify({ chatType: 'oneOnOne', members: [me(), r].map(u => ({ '@odata.type': '#microsoft.graph.aadUserConversationMember', roles: ['owner'], 'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${u}')` })) }) });
        if (!c.ok) throw new Error('chat ' + c.status);
        id = chats[r] = (await c.json()).id; localStorage.setItem('ak_chats_v1', JSON.stringify(chats));
      }
      const m = await fetch(`https://graph.microsoft.com/v1.0/chats/${id}/messages`, { method: 'POST', headers: H, body: JSON.stringify({ body: { contentType: 'html', content: html } }) });
      if (!m.ok) { delete chats[r]; localStorage.setItem('ak_chats_v1', JSON.stringify(chats)); throw new Error('msg ' + m.status); }
    } catch (e) {
      // rezerva: mejl
      try { await fetch('https://graph.microsoft.com/v1.0/me/sendMail', { method: 'POST', headers: H, body: JSON.stringify({ message: { subject: 'Audit kupaca: ' + text.slice(0, 80), body: { contentType: 'HTML', content: ROLES[r] === 'mag' ? `${esc(text)}<br><br>Odgovorite na ovaj mejl, odgovor stiže direktno pošiljaocu.` : html }, toRecipients: [{ emailAddress: { address: r } }] }, saveToSentItems: false }) }); } catch (e2) { console.warn('notify', r, e, e2); }
    }
  }
}
/* ---------- podešavanja (admin) ---------- */
const DEF_SET = {
  moduli: { '*': { fin: 1, plan: 1, zad: 1, por: 1, konk: 1, pot: 1, ods: 1, mapa: 1, tik: 1, nar: 1 } },
  podsetnik: '17:30',
  konkurenti: ['Špajz', 'Viva', 'Macrobiotic', 'NS COM', 'Mrvica'],
  praznici: ['2026-01-01', '2026-01-02', '2026-01-07', '2026-02-16', '2026-02-17', '2026-04-10', '2026-04-11', '2026-04-12', '2026-04-13', '2026-05-01', '2026-05-02', '2026-11-11', '2027-01-01', '2027-01-02', '2027-01-07', '2027-02-15', '2027-02-16', '2027-04-30', '2027-05-01', '2027-05-02', '2027-05-03', '2027-05-04', '2027-11-11'],
  sabloni: {
    op2kom: ['Pitaj za neplaćenu fakturu', 'Ponudi aktuelnu akciju', 'Kupac se žali na dostavu, proveri', 'Kupac nije naručio duže vreme, obiđi ga', 'Donesi katalog / cenovnik', 'Proveri policu i izlaganje', 'Kupac traži da ga posetiš'],
    kom2op: ['Kupac traži poziv', 'Kupac želi da naruči', 'Promenio kontakt osobu', 'Zatvorio objekat', 'Nezadovoljan cenom', 'Nezadovoljan dostavom', 'Traži cenovnik / katalog', 'Pošalji mu ponudu'],
    kom2mag: ['Ima li na stanju…', 'Kada stiže roba…', 'Kupac prijavio oštećenu robu', 'Kupac prijavio pogrešnu robu', 'Fali roba u isporuci'],
    odgovori: ['Urađeno', 'Kupac nije bio tu', 'Plaća do petka', 'Odbija', 'Javiće se', 'Treba mi još informacija', 'Na stanju je', 'Nema na stanju', 'Stiže sledeće nedelje']
  },
  razlozi: ['nije stigao, nestalo vremena', 'kupac zatvoren ili odsutan', 'promena plana, hitno drugo', 'kupac otkazao ili tražio drugi termin', 'put ili vreme', 'ostalo'],
  vrsteOdsustva: ['godišnji odmor', 'bolovanje', 'slobodan dan', 'službeno drugde', 'ostalo'],
  predlogBroj: 12,
  izvestajMejl: false,
  kupAuto: true, // automatsko dodavanje novih kupaca iz BizniSoft-a: tip 1 (VP) i aktivan u BS (vlasnik 02.12.2026)
  nkUvoz: false,
  atrUpis: false, // dugme „Upiši u BizniSoft“ na tiketima izmene (atributi kupca preko programa na serveru)
  bsOperateri: {}, // nalog → BizniSoft operater za uvoz NK (dopuna stalnog spiska BS_OP) // dugme „Uvezi u BizniSoft“ se pali kad program na serveru proradi
 // dnevni izveštaj mejlom isključen (20.11.): dovoljan je pregled u adminu
  izdvojeno: [],
  sinhronizacija: { kupci: 60, promet: 60, dokumenta: 30, finansije: 30, stavke: 1440, artikli: 60, zalihe: 30, od: 7, do: 19, nocu: 2 },
  kpi: { posetaDnevno: null, postovanjePlana: null, primarniZadaci: null },
  pragoviPotencijala: { 1: '', 2: '', 3: '', 4: '', 5: '' }
};
function getSet(k) {
  const it = S.X.pod.find(x => x.f.Title === k);
  if (it) { try { return JSON.parse(it.f.Vrednost); } catch (e) { } }
  return DEF_SET[k] === undefined ? undefined : JSON.parse(JSON.stringify(DEF_SET[k]));
}
function putSet(k, v) {
  const it = S.X.pod.find(x => x.f.Title === k), val = JSON.stringify(v);
  if (it) xSet('pod', it, { Vrednost: val, Izmenio: me() }); else xAdd('pod', { Title: k, Vrednost: val, Izmenio: me() });
}
const MODS = [['fin', 'Finansije i dokumenta'], ['plan', 'Planiranje'], ['zad', 'Zadaci'], ['por', 'Poruke'], ['konk', 'Konkurencija'], ['pot', 'Potencijal 1–5'], ['ods', 'Odsustva'], ['mapa', 'Mapa i ruta'], ['tik', 'Tiketi za BizniSoft'], ['nar', 'Narudžbine']];
function modOn(m, user) {
  const s = getSet('moduli'), u = (user || me()).toLowerCase();
  const v = s[u] && m in s[u] ? s[u][m] : s['*'] && m in s['*'] ? s['*'][m] : 1;
  return !!v;
}
const isHoliday = s => getSet('praznici').includes(s);
function absentOn(s, user) { return S.X.ods.some(o => (o.f.Korisnik || '').toLowerCase() === (user || me()) && o.f.Status !== 'odbijeno' && o.f.Od <= s && s <= o.f.Do); }
function nextWorkday(s, user) { let d = addDays(s, 1); for (let i = 0; i < 30; i++) { const w = new Date(d + 'T12:00:00').getDay(); if (w !== 0 && !isHoliday(d) && !absentOn(d, user)) return d; d = addDays(d, 1); } return d; }

/* ---------- plan ---------- */
const planOfDay = (s, user) => S.X.plan.filter(p => (TEST() || !isTestX('plan', p.f)) && p.f.Datum === s && (p.f.Korisnik || '').toLowerCase() === (user || meRead()).toLowerCase() && !['izbačen', 'prebačen'].includes(p.f.Status)).sort((a, b) => num(a.f.Redosled) - num(b.f.Redosled));
const itemBySifra = s => S.items.find(x => String(x.f.Title) === String(s));
function visitedOn(sifra, s, user) {
  return LOG().some(e => e.s === String(sifra) && /POSETE/.test(e.t) && e.v && ymd(e.v) === s && (!user || (e.k || '').toLowerCase() === user.toLowerCase()));
}
function addToPlan(its, s, user) {
  user = (user || me()).toLowerCase();
  const cur = planOfDay(s, user); let n = cur.length ? num(cur[cur.length - 1].f.Redosled) : 0, added = 0, skip = 0;
  its.forEach(it => {
    if (isHub(it) || cur.some(p => p.f.Title === String(it.f.Title))) { skip++; return; }
    xAdd('plan', { Title: String(it.f.Title), KupacId: String(it.id), KupacNaziv: it.f.field_1 || '', Datum: s, Redosled: ++n, Korisnik: user, Status: 'planiran', Dodao: me() });
    added++;
  });
  return { added, skip };
}
async function pickDate(title, sug) {
  const t = ymd();
  const opts = [['d:' + addDays(t, 1), 'Sutra', dLabel(addDays(t, 1)) + ' · ' + DOW[new Date(addDays(t, 1) + 'T12:00:00').getDay()]], ['d:' + addDays(t, 2), 'Prekosutra', DOW[new Date(addDays(t, 2) + 'T12:00:00').getDay()]], ['d:' + t, 'Danas', ''], ['cal', '📅 Izaberi datum', '']];
  if (sug) opts.unshift(['d:' + sug, 'Sledeći radni dan', dLabel(sug)]);
  const c = await askChoice(title, opts);
  if (!c) return null;
  if (c.startsWith('d:')) return c.slice(2);
  return await askDate(title);
}
function askDate(title, val) {
  return new Promise(res => {
    const m = document.createElement('div'); m.className = 'modal';
    m.innerHTML = `<div class="box"><div class="mh"><h2>${esc(title)}</h2><button class="x" data-m="x">✕</button></div><input type="date" class="dinp" value="${val || addDays(ymd(), 1)}" min="${ymd()}"><div class="mbtn"><button class="btn" data-m="x">Odustani</button><button class="btn pri" data-m="ok">Izaberi</button></div></div>`;
    m.addEventListener('click', e => { const b = e.target.closest('[data-m]'); if (!b && e.target !== m) return; e.stopPropagation(); const v = m.querySelector('input').value; modalDone(m, () => res(b && b.dataset.m === 'ok' && v ? v : null)); });
    modalOpen(m, () => { m.remove(); res(null); });
  });
}
function askText(title, ph, val) {
  return new Promise(res => {
    const m = document.createElement('div'); m.className = 'modal';
    m.innerHTML = `<div class="box"><div class="mh"><h2>${esc(title)}</h2><button class="x" data-m="x">✕</button></div><textarea class="dinp" rows="3" placeholder="${esc(ph || '')}">${esc(val || '')}</textarea><div class="mbtn"><button class="btn" data-m="x">Odustani</button><button class="btn pri" data-m="ok">Sačuvaj</button></div></div>`;
    m.addEventListener('click', e => { const b = e.target.closest('[data-m]'); if (!b && e.target !== m) return; e.stopPropagation(); const v = m.querySelector('textarea').value; modalDone(m, () => res(b && b.dataset.m === 'ok' ? v : null)); });
    modalOpen(m, () => { m.remove(); res(null); });
  });
}
function planRowHtml(p, i, s, user) {
  const it = itemBySifra(p.f.Title), f = it ? it.f : { field_1: p.f.KupacNaziv, Title: p.f.Title };
  const done = p.f.Status === 'obiđen' || visitedOn(p.f.Title, s, user), act = S.visit && it && S.visit.id === it.id;
  return `<div class="prow ${done ? 'done' : ''}">
    <div class="pn">${done ? '✓' : i + 1}</div>
    <div class="grow" data-a="${it ? 'kupac' : ''}" data-v="${it ? esc(it.id) : ''}"><div class="t ell">${esc(f.field_1 || f.Title)}</div><div class="s ell">${esc([f.field_3, f.field_4].filter(Boolean).join(', ') || '')}</div>${p.f.Napomena ? `<div class="s2">📝 ${esc(p.f.Napomena)}</div>` : ''}${act ? '<span class="badge ok">poseta u toku</span>' : ''}${(p.f.Dodao || '').toLowerCase() !== (p.f.Korisnik || '').toLowerCase() ? `<div class="s">dodao: ${esc(nameOf(p.f.Dodao))}</div>` : ''}</div>
    <div class="pact"><button data-a="pup" data-v="${p.id}" aria-label="Gore">▲</button><button data-a="pdn" data-v="${p.id}" aria-label="Dole">▼</button><button data-a="pmenu" data-v="${p.id}" aria-label="Više">⋯</button></div>
  </div>`;
}
function planBlock(s) {
  if (!modOn('plan')) return '';
  const user = me(), P = planOfDay(s, user), done = P.filter(p => p.f.Status === 'obiđen' || visitedOn(p.f.Title, s, user)).length;
  const next = s === ymd() ? P.find(p => !(p.f.Status === 'obiđen' || visitedOn(p.f.Title, s, user))) : null, nit = next && itemBySifra(next.f.Title);
  const nl = nit && parseLoc(nit.f.Lokacija), nav = nit ? (nl ? `https://www.google.com/maps/dir/?api=1&destination=${nl.lat},${nl.lon}` : `https://www.google.com/maps/dir/?api=1&destination=${encodeURIComponent([nit.f.field_3, nit.f.field_4].filter(Boolean).join(', ') + ', Srbija')}`) : '';
  return `<div class="sech"><span>Plan · ${dLabel(s)} · ${P.length ? `obiđeno ${done} od ${P.length}` : 'prazan'}</span><span>${P.length && modOn('mapa') ? '<button class="lnk" data-a="mapa">🗺 Mapa</button>' : ''}</span></div>
    ${P.length ? `<div class="pbar"><i style="width:${Math.round(done / P.length * 100)}%"></i></div>` : ''}
    ${nit ? `<div class="card next"><div class="grow"><div class="s">Sledeći kupac</div><div class="t">${esc(nit.f.field_1 || nit.f.Title)}</div></div><a class="btn pri" href="${esc(nav)}" target="_blank" rel="noopener">➤ Vozi</a></div>` : ''}
    ${P.map((p, i) => planRowHtml(p, i, s, user)).join('')}
    ${P.length && done === P.length && s === ymd() ? '<div class="card ok">🎉 Plan za danas je ispunjen. Svaka čast!</div>' : ''}
    <div class="pbtns2"><button class="btn" data-a="predlog">✨ Predlog plana</button><button class="btn" data-a="selmode">${S.selMode ? '✕ Prekini biranje' : '☑ Biraj kupce'}</button></div>`;
}
async function planMenu(id) {
  const p = S.X.plan.find(x => x.id === id); if (!p) return;
  const c = await askChoice(p.f.KupacNaziv || p.f.Title, [['nap', '📝 Napomena', p.f.Napomena || 'npr. doneti katalog'], ['mov', '📅 Prebaci na drugi dan', ''], ['del', '✕ Izbaci iz plana', '']]);
  if (c === 'nap') { const t = await askText('Napomena', 'npr. doneti katalog, pitati za fakturu', p.f.Napomena); if (t !== null) xSet('plan', p, { Napomena: t, Izmenio: me() }); }
  if (c === 'mov') { const d = await pickDate('Prebaci na dan', nextWorkday(p.f.Datum)); if (d) movePlan(p, d, 'premešteno'); }
  if (c === 'del') { if (await askSure('Izbaci iz plana', `<p>Izbaciti <b>${esc(p.f.KupacNaziv)}</b> iz plana za ${dLabel(p.f.Datum)}?</p>`, 'Izbaci')) xSet('plan', p, { Status: 'izbačen', Izmenio: me() }); }
  render();
}
function movePlan(p, d, razlog) {
  xSet('plan', p, { Status: 'prebačen', Razlog: razlog || '', Izmenio: me() });
  const it = itemBySifra(p.f.Title) || { id: p.f.KupacId, f: { Title: p.f.Title, field_1: p.f.KupacNaziv } };
  addToPlan([it], d, p.f.Korisnik);
  const np = S.X.plan[S.X.plan.length - 1]; if (np && p.f.Napomena) np.f.Napomena = p.f.Napomena;
}
function planMove(id, dir) {
  const p = S.X.plan.find(x => x.id === id); if (!p) return;
  const P = planOfDay(p.f.Datum, p.f.Korisnik), i = P.indexOf(p), j = i + dir; if (j < 0 || j >= P.length) return;
  [P[i], P[j]] = [P[j], P[i]];
  P.forEach((x, n) => { if (num(x.f.Redosled) !== n + 1) xSet('plan', x, { Redosled: n + 1, Izmenio: me() }); });
  render();
}
function markPlanVisited(it) {
  const t = [String(it.f.Title)]; if (it.f.Centrala) { const c = centralaOf(it); if (c) t.push(String(c.f.Title)); }
  planOfDay(ymd()).filter(x => t.includes(x.f.Title) && x.f.Status !== 'obiđen').forEach(p => xSet('plan', p, { Status: 'obiđen' }));
}
async function predlogPlana() {
  const s = S.pday || ymd(), D = danasData();
  const pool = D ? D.rows.filter(r => r.d && (r.d.top || r.d.over >= -7)).map(r => r.it).concat(D.ob) : [];
  if (!pool.length) { toast('Prvo izaberi pravac (i filtere) za koji praviš plan.'); return; }
  const already = planOfDay(s).map(p => p.f.Title), cand = pool.filter(it => !already.includes(String(it.f.Title))).slice(0, getSet('predlogBroj') || 12);
  if (!cand.length) { toast('Svi kupci na redu su već u planu.'); return; }
  const r = await pickSheet(`Predlog plana · ${dLabel(s)}`, [['k', 'Kupci', cand.map(it => [it.f.field_1 + ' · ' + (it.f.field_4 || ''), klasaOf(it) || '']), cand.map(it => it.f.field_1 + ' · ' + (it.f.field_4 || ''))]]);
  if (!r) return;
  const pick = cand.filter(it => r.k.includes(it.f.field_1 + ' · ' + (it.f.field_4 || '')));
  const x = addToPlan(pick, s); toast(`Dodato u plan: ${x.added}`); render();
}

/* ---------- kraj dana: neobiđeni iz plana ---------- */
function unvisitedPlan(s) {
  return planOfDay(s).filter(p => {
    if (p.f.Status === 'obiđen' || visitedOn(p.f.Title, s, meRead())) return false;
    const it = itemBySifra(p.f.Title); // centrala: dovoljno je da je obiđena bilo koja njena jedinica
    return !(it && isHub(it) && pjOf(it).some(j => visitedOn(j.f.Title, s, meRead())));
  });
}
S.kd = {}; // id plana -> {r: razlog, a: 'next'|'date'|'del', d: datum, t: tekst}
function krajPlanHtml() {
  if (!modOn('plan')) return '';
  const U = unvisitedPlan(ymd()); if (!U.length) return '';
  const R = getSet('razlozi');
  return `<h2>Neobiđeni iz plana · ${U.length}</h2><p class="s">Za svakog izaberi razlog i šta dalje.</p>` + U.map(p => {
    const k = S.kd[p.id] || (S.kd[p.id] = { a: 'next', d: nextWorkday(ymd()) });
    return `<div class="card kd"><div class="t">${esc(p.f.KupacNaziv || p.f.Title)}</div>
      <div class="chipsel">${R.map(r => `<button class="${k.r === r ? 'on' : ''}" data-a="kdr" data-k="${p.id}" data-v="${esc(r)}">${esc(r)}</button>`).join('')}</div>
      ${k.r === 'ostalo' ? `<input class="dinp" data-i="kdt_${p.id}" placeholder="Upiši razlog" value="${esc(k.t || '')}">` : ''}
      <div class="seg" style="margin-top:8px"><button class="${k.a === 'next' ? 'on' : ''}" data-a="kda" data-k="${p.id}" data-v="next">${dLabel(nextWorkday(ymd()))}</button><button class="${k.a === 'date' ? 'on' : ''}" data-a="kda" data-k="${p.id}" data-v="date">${k.a === 'date' && k.d ? dLabel(k.d) : '📅 drugi dan'}</button><button class="${k.a === 'del' ? 'on' : ''}" data-a="kda" data-k="${p.id}" data-v="del">izbaci</button></div></div>`;
  }).join('');
}
function krajPlanCheck() {
  const U = unvisitedPlan(ymd());
  for (const p of U) { const k = S.kd[p.id]; if (!k || !k.r || (k.r === 'ostalo' && !String(k.t || '').trim())) return 'Za svakog neobiđenog kupca iz plana izaberi razlog.'; }
  return '';
}
async function krajPlanApply() {
  for (const p of unvisitedPlan(ymd())) {
    const k = S.kd[p.id], razlog = k.r === 'ostalo' ? 'ostalo: ' + k.t.trim() : k.r, it = itemBySifra(p.f.Title);
    if (k.a === 'del') xSet('plan', p, { Status: 'izbačen', Razlog: razlog, Izmenio: me() });
    else movePlan(p, k.a === 'date' && k.d ? k.d : nextWorkday(ymd()), razlog);
    await logEvent('PLAN NIJE OBIĐEN', null, it || { id: p.f.KupacId, f: { Title: p.f.Title, field_1: p.f.KupacNaziv } }, { Napomena: razlog + (k.a === 'del' ? ' · izbačen iz plana' : ' · prebačen na ' + (k.a === 'date' && k.d ? k.d : nextWorkday(ymd()))) });
  }
  S.kd = {};
}

/* ---------- dnevni izveštaj mejlom ---------- */
function reportHtml(s, user) {
  user = (user || me()).toLowerCase();
  const ev = LOG().filter(e => e.v && ymd(e.v) === s && (e.k || '').toLowerCase() === user);
  const st = ev.find(e => e.t === 'POČETAK DANA'), en = ev.filter(e => e.t === 'KRAJ DANA').pop();
  const vis = []; const open = {};
  ev.forEach(e => { if (e.t === 'POČETAK POSETE') { open[e.s] = { n: e.n, s: e.v, m: e.m }; vis.push(open[e.s]); } if (e.t === 'KRAJ POSETE' && open[e.s]) { open[e.s].e = e.v; open[e.s].res = e.m; } });
  const P = S.X.plan.filter(p => p.f.Datum === s && (p.f.Korisnik || '').toLowerCase() === user && p.f.Status !== 'izbačen' || (p.f.Datum === s && p.f.Status === 'prebačen' && (p.f.Korisnik || '').toLowerCase() === user));
  const nis = ev.filter(e => e.t === 'PLAN NIJE OBIĐEN'), bel = ev.filter(e => e.t === 'BELEŠKA');
  const zd = S.X.zad.filter(z => z.f.Uradjeno && ymd(z.f.Uradjeno) === s && (z.f.Uradio || '').toLowerCase() === user);
  const td = (a) => `<td style="padding:4px 8px;border-bottom:1px solid #ddd">${a}</td>`;
  return `<div style="font-family:Arial,sans-serif;font-size:14px"><h2 style="margin:0 0 6px">Dnevni izveštaj · ${esc(nameOf(user))} · ${new Date(s + 'T12:00:00').toLocaleDateString('sr-RS')}</h2>
    <p>Radni dan: <b>${st ? hhmm(st.v) : '—'}</b> – <b>${en ? hhmm(en.v) : '—'}</b> · Posete: <b>${vis.length}</b> · Plan: <b>${P.length}</b> · Neobiđeno: <b>${nis.length}</b> · Beleške: <b>${bel.length}</b> · Urađeni zadaci: <b>${zd.length}</b>${(() => { const n = ev.filter(e => e.t === 'NARUDŽBINA'); return n.length ? ` · Narudžbine: <b>${n.length}</b>` : ''; })()}</p>${(() => { const n = ev.filter(e => e.t === 'NARUDŽBINA'); return n.length ? `<h3>Narudžbine</h3><table style="border-collapse:collapse">${n.map(e => `<tr>${td(esc(e.n || ''))}${td(hhmm(e.v))}${td(esc(e.m || ''))}</tr>`).join('')}</table>` : ''; })()}
    <h3>Posete</h3><table style="border-collapse:collapse">${vis.map(v => `<tr>${td(esc(v.n))}${td(hhmm(v.s) + '–' + (v.e ? hhmm(v.e) : '?'))}${td(v.e ? Math.max(1, Math.round((Date.parse(v.e) - Date.parse(v.s)) / 60000)) + ' min' : '')}${td(esc(v.res || ''))}${td(/BEZ GPS/.test(v.m || '') ? 'bez GPS-a' : '')}</tr>`).join('') || '<tr><td>—</td></tr>'}</table>
    ${nis.length ? `<h3>Neobiđeni iz plana</h3><table style="border-collapse:collapse">${nis.map(e => `<tr>${td(esc(e.n))}${td(esc(e.m))}</tr>`).join('')}</table>` : ''}
    ${bel.length ? `<h3>Beleške</h3><table style="border-collapse:collapse">${bel.map(e => `<tr>${td(esc(e.n))}${td(esc(e.m))}</tr>`).join('')}</table>` : ''}
    ${zd.length ? `<h3>Urađeni zadaci</h3><table style="border-collapse:collapse">${zd.map(z => `<tr>${td(esc(z.f.Title))}${td(esc(z.f.KupacNaziv || ''))}${td(esc(z.f.Izvrsenje || ''))}</tr>`).join('')}</table>` : ''}
    <p style="color:#888;font-size:12px">Automatski izveštaj aplikacije Audit kupaca.</p></div>`;
}
async function sendReport(s) {
  const to = C.reportTo; if (!to || DEMO) return 'probni režim';
  try {
    const t = (await S.pca.acquireTokenSilent({ scopes: ['Mail.Send'], account: S.account })).accessToken;
    const r = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', { method: 'POST', headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/json' }, body: JSON.stringify({ message: { subject: `Dnevni izveštaj · ${nameOf(me())} · ${new Date(s + 'T12:00:00').toLocaleDateString('sr-RS')}`, body: { contentType: 'HTML', content: reportHtml(s) }, toRecipients: [{ emailAddress: { address: to } }] }, saveToSentItems: true }) });
    if (!r.ok) throw new Error(r.status);
    return '';
  } catch (e) { console.warn('mail', e); return 'mejl nije poslat (' + String(e.message || e).slice(0, 40) + ')'; }
}

/* ---------- zadaci ---------- */
const PRI = { 1: ['primarni', 'p1'], 2: ['sekundarni', 'p2'], 3: ['tercijarni', 'p3'] };
const myTasks = () => S.X.zad.filter(z => z.f.Status !== 'urađen' && z.f.Status !== 'otkazan' && ((z.f.Za || '').toLowerCase() === me() || z.f.Za === role()));
const custTasks = sifra => S.X.zad.filter(z => z.f.KupacSifra === String(sifra) && z.f.Status !== 'otkazan');
function taskHtml(z, withCust) {
  const p = PRI[num(z.f.Prioritet) || 2], late = z.f.Rok && z.f.Status !== 'urađen' && z.f.Rok < ymd();
  return `<div class="task ${p[1]} ${z.f.Status === 'urađen' ? 'done' : ''}" data-a="task" data-v="${z.id}"><div class="pr">${p[0]}</div><div class="grow"><div class="t">${z.f.Status === 'urađen' ? '✓ ' : ''}${esc(z.f.Title)}</div>${z.f.Opis ? `<div class="s">${esc(z.f.Opis)}</div>` : ''}<div class="s">${withCust && z.f.KupacNaziv ? '🏪 ' + esc(z.f.KupacNaziv) + ' · ' : ''}od: ${esc(nameOf(z.f.Zadao))}${z.f.Za ? ' → ' + esc(nameOf(z.f.Za)) : ''}${z.f.Rok ? ` · rok ${late ? '<b class="late">' : ''}${dLabel(z.f.Rok)}${late ? '</b>' : ''}` : ''}</div>${z.f.Status === 'urađen' ? `<div class="s2">✓ ${esc(z.f.Izvrsenje || '')} · ${esc(nameOf(z.f.Uradio))}</div>` : ''}</div></div>`;
}
function tasksBlock() {
  if (!modOn('zad')) return '';
  const T = myTasks().filter(z => !z.f.KupacSifra).sort((a, b) => num(a.f.Prioritet) - num(b.f.Prioritet) || String(a.f.Rok || '9').localeCompare(String(b.f.Rok || '9')));
  const TK = myTasks().filter(z => z.f.KupacSifra);
  return `<div class="sech"><span>Moji zadaci · ${T.length + TK.length}</span><button class="lnk" data-a="newtask">＋ Zadatak</button></div>${T.map(z => taskHtml(z)).join('')}${TK.length ? `<button class="sec" data-a="tktoggle">${S.tkOpen ? '▾' : '▸'} Zadaci kod kupaca · ${TK.length}</button>${S.tkOpen ? TK.map(z => taskHtml(z, true)).join('') : ''}` : ''}${!T.length && !TK.length ? '<div class="s" style="margin:0 2px 8px">Nema otvorenih zadataka.</div>' : ''}`;
}
async function newTask(it) {
  const forOpts = isKom() ? [['me', 'Za mene', ''], ['op', 'Za call centar', 'Goca, Tamara'], ['mag', 'Za magacin', '']] : [['kom', 'Za Petra (komercijalista)', ''], ['op', 'Za call centar', ''], ['mag', 'Za magacin', '']];
  const za = await askChoice('Nov zadatak' + (it ? ' · ' + (it.f.field_1 || '') : ''), forOpts); if (!za) return;
  const S2 = getSet('sabloni'), tpl = za === 'mag' ? S2.kom2mag : (za === 'op' ? S2.kom2op : S2.op2kom);
  const r = await taskForm(tpl); if (!r) return;
  xAdd('zad', { Title: r.title, Opis: r.opis || '', Prioritet: r.pri, KupacSifra: it ? String(it.f.Title) : '', KupacNaziv: it ? it.f.field_1 || '' : '', Rok: r.rok || '', Zadao: me(), Za: za === 'me' ? me() : za, Status: 'otvoren' });
  toast('Zadatak je zadat.'); render();
}
function taskForm(tpl) {
  return new Promise(res => {
    const st = { title: '', pri: 2, rok: '', opis: '' };
    const m = document.createElement('div'); m.className = 'modal sheet';
    const paint = () => m.innerHTML = `<div class="box"><div class="mh"><h2>Zadatak</h2><button class="x" data-m="x">✕</button></div><div class="sbody">
      <div class="sh">Šta (izaberi ili upiši)</div><div class="chipsel">${tpl.map(t => `<button class="${st.title === t ? 'on' : ''}" data-t="${esc(t)}">${esc(t)}</button>`).join('')}</div>
      <input class="dinp" data-f="title" placeholder="ili upiši zadatak" value="${esc(st.title)}">
      <div class="sh">Prioritet</div><div class="seg">${[1, 2, 3].map(p => `<button class="${st.pri === p ? 'on' : ''}" data-p="${p}">${PRI[p][0]}</button>`).join('')}</div>
      <div class="sh">Rok (nije obavezan)</div><input type="date" class="dinp" data-f="rok" value="${st.rok}">
      <div class="sh">Napomena</div><input class="dinp" data-f="opis" value="${esc(st.opis)}"></div>
      <div class="mbtn"><button class="btn" data-m="x">Odustani</button><button class="btn pri" data-m="ok">Zadaj</button></div></div>`;
    paint();
    const sync = () => m.querySelectorAll('[data-f]').forEach(i => st[i.dataset.f] = i.value);
    m.addEventListener('click', e => {
      e.stopPropagation(); const t = e.target.closest('[data-t]'), p = e.target.closest('[data-p]'), b = e.target.closest('[data-m]');
      if (t) { sync(); st.title = t.dataset.t; paint(); return; }
      if (p) { sync(); st.pri = +p.dataset.p; paint(); return; }
      if (b && b.dataset.m === 'ok') { sync(); if (!st.title.trim()) { m.querySelector('[data-f=title]').focus(); return; } modalDone(m, () => res({ ...st, title: st.title.trim() })); return; }
      if (b || e.target === m) { modalDone(m, () => res(null)); }
    });
    modalOpen(m, () => { m.remove(); res(null); });
  });
}
async function openTask(id) {
  const z = S.X.zad.find(x => x.id === id); if (!z) return;
  if (z.f.Status === 'urađen') { if (await askSure('Zadatak je urađen', `<p><b>${esc(z.f.Title)}</b></p><p>${esc(z.f.Izvrsenje || '')}</p><p class="s">${esc(nameOf(z.f.Uradio))} · ${fmtDate(z.f.Uradjeno)}</p>`, 'Vrati kao otvoren')) { xSet('zad', z, { Status: 'otvoren' }); render(); } return; }
  const ans = getSet('sabloni').odgovori;
  const opts = ans.map(a => ['a:' + a, a, '']).concat([['txt', '✍ Upiši šta je urađeno', ''], ['msg', '💬 Napiši poruku o ovome', ''], ...(z.f.Zadao === me() || isAdmin() ? [['cancel', '✕ Otkaži zadatak', '']] : [])]);
  const c = await askChoice('✓ ' + z.f.Title, opts); if (!c) return;
  if (c === 'cancel') { xSet('zad', z, { Status: 'otkazan' }); render(); return; }
  if (c === 'msg') { openThread(z.f.KupacSifra || '', z.f.Title); return; }
  let txt = c.startsWith('a:') ? c.slice(2) : await askText('Šta je urađeno', '', ''); if (txt === null) return;
  xSet('zad', z, { Status: 'urađen', Izvrsenje: txt, Uradio: me(), Uradjeno: new Date().toISOString() });
  if (z.f.KupacSifra) { const it = itemBySifra(z.f.KupacSifra); await logEvent('ZADATAK', null, it || null, { Napomena: z.f.Title + ' → ' + txt }); }
  toast('Zadatak je označen kao urađen.'); render();
}

/* ---------- poruke ---------- */
const forMe = m => { const z = (m.f.Za || '').toLowerCase(); return z === me() || z === role() || (z === 'svi'); };
const unread = m => (m.f.Od || '').toLowerCase() !== me() && forMe(m) && !String(m.f.Procitali || '').toLowerCase().split(',').includes(me());
const unreadCount = () => modOn('por') ? S.X.por.filter(unread).length + (isKom() ? 0 : 0) : 0;
function threads() {
  const T = {};
  S.X.por.forEach(m => { const k = m.f.KupacSifra || ''; (T[k] = T[k] || { k, n: m.f.KupacNaziv || 'Opšte poruke', msgs: [] }).msgs.push(m); });
  return Object.values(T).map(t => { t.msgs.sort((a, b) => String(a.f.Vreme).localeCompare(String(b.f.Vreme))); t.last = t.msgs[t.msgs.length - 1]; t.un = t.msgs.filter(unread).length; return t; }).sort((a, b) => String(b.last.f.Vreme).localeCompare(String(a.last.f.Vreme)));
}
function vPoruke() {
  const T = threads(), q = norm(S.pq || '');
  const L = T.filter(t => !q || norm(t.n).includes(q));
  return bar('Poruke') + `<main class="main">
    <div class="fsel srch"><span class="ic">🔍</span><input type="search" data-i="pq" placeholder="Pretraži razgovore po kupcu" value="${esc(S.pq || '')}"></div>
    <button class="btn" style="width:100%;margin-bottom:10px" data-a="thread" data-v="">💬 Opšte poruke${(T.find(t => t.k === '') || {}).un ? ` <span class="bdg">${T.find(t => t.k === '').un}</span>` : ''}</button>
    ${L.filter(t => t.k).map(t => `<div class="row" data-a="thread" data-v="${esc(t.k)}"><div class="grow"><div class="t ell">${esc(t.n)}</div><div class="s ell">${esc(nameOf(t.last.f.Od))}: ${esc(t.last.f.Title)}</div></div><div class="right"><div class="s">${dLabel(ymd(t.last.f.Vreme))}</div>${t.un ? `<span class="bdg">${t.un}</span>` : ''}</div></div>`).join('') || '<div class="empty">Još nema razgovora o kupcima. Poruku o kupcu šalješ sa njegove kartice (💬).</div>'}
  </main>` + tabs('poruke');
}
function openThread(k, prefill) { S.thr = k; S.thrPre = prefill || ''; S.from2 = S.view; go('thread'); }
function vThread() {
  const k = S.thr || '', it = k ? itemBySifra(k) : null, T = S.X.por.filter(m => (m.f.KupacSifra || '') === k).sort((a, b) => String(a.f.Vreme).localeCompare(String(b.f.Vreme)));
  T.filter(unread).forEach(m => xSet('por', m, { Procitali: [String(m.f.Procitali || ''), me()].filter(Boolean).join(',') }));
  const S2 = getSet('sabloni'), tpl = isKom() ? (S.toWho === 'mag' ? S2.kom2mag : S2.kom2op) : S2.op2kom;
  const who = S.toWho || (isKom() ? 'op' : 'kom');
  const tos = isKom() ? [['op', 'Call centar'], ['mag', 'Magacin'], ['admin', 'Admin']] : [['kom', 'Petar'], ['op', 'Call centar'], ['mag', 'Magacin']];
  return bar(it ? it.f.field_1 || k : (k ? 'Razgovor · ' + k : 'Opšte poruke'), true) + `<main class="main chat">
    ${it ? `<button class="lnk" data-a="kupac" data-v="${esc(it.id)}">› Otvori karticu kupca</button>` : ''}
    ${T.map(m => { const mine = (m.f.Od || '').toLowerCase() === me(); return `<div class="msg ${mine ? 'me' : ''}"><div class="mt">${esc(m.f.Title)}</div>${m.f.Tekst && m.f.Tekst !== m.f.Title ? `<div class="mx">${esc(m.f.Tekst)}</div>` : ''}<div class="mm">${esc(nameOf(m.f.Od))} → ${esc(nameOf(m.f.Za))} · ${dLabel(ymd(m.f.Vreme))} ${hhmm(m.f.Vreme)}${m.f.ZadatakId ? ' · ✓ postao zadatak' : ''}${!mine && !m.f.ZadatakId ? ` · <button class="lnk" data-a="msg2task" data-v="${m.id}">→ zadatak za mene</button>` : ''}</div></div>`; }).join('') || '<div class="empty">Još nema poruka. Izaberi gotovu poruku ispod ili upiši svoju.</div>'}
  </main><div class="foot chatfoot"><div class="in" style="flex-direction:column;align-items:stretch">
    <div class="seg">${tos.map(([v, n]) => `<button class="${who === v ? 'on' : ''}" data-a="towho" data-v="${v}">${n}</button>`).join('')}</div>
    <div class="chipsel tpl">${tpl.concat(S2.odgovori).map(t => `<button data-a="sendtpl" data-v="${esc(t)}">${esc(t)}</button>`).join('')}</div>
    <div style="display:flex;gap:8px"><input class="dinp" style="margin:0;flex:1" data-i="msgtxt" placeholder="Upiši poruku…" value="${esc(S.msgTxt || S.thrPre || '')}"><button class="btn pri" data-a="sendmsg">Pošalji</button></div>
  </div></div>`;
}
function sendMsg(text) {
  text = String(text || '').trim(); if (!text) return;
  const k = S.thr || '', it = k ? itemBySifra(k) : null, who = S.toWho || (isKom() ? 'op' : 'kom');
  xAdd('por', { Title: text.slice(0, 250), Tekst: text, Od: me(), Za: who, KupacSifra: k, KupacNaziv: it ? it.f.field_1 || '' : (k ? k : ''), Vreme: new Date().toISOString(), Procitali: me() });
  S.msgTxt = ''; S.thrPre = ''; render(); scrollTo(0, document.body.scrollHeight);
}
function msgToTask(id) {
  const m = S.X.por.find(x => x.id === id); if (!m) return;
  const z = xAdd('zad', { Title: m.f.Title, Opis: m.f.Tekst !== m.f.Title ? m.f.Tekst || '' : '', Prioritet: 2, KupacSifra: m.f.KupacSifra || '', KupacNaziv: m.f.KupacNaziv || '', Zadao: m.f.Od, Za: me(), Status: 'otvoren' });
  xSet('por', m, { ZadatakId: 1 }); toast('Poruka je postala tvoj zadatak.'); render();
}

/* ---------- tiketi za BizniSoft ---------- */
const TIK_ST = { novo: ['Novo', 'warn'], preuzet: ['Preuzet', 'brand'], upis: ['Upis u BS…', 'brand'], resen: ['Rešen', 'ok'], otkazan: ['Otkazan', ''], nacrt: ['Nacrt', ''] };
// atributi kupca koje program na serveru upisuje iz tiketa izmene (opseg šifara grupe u BizniSoft-u); isto računa i program (nk-uvoz.ps1)
const ATR_GR = { 'Status': [11, 15], 'Segment': [501, 530], 'Pravac': [1100, 1999], 'Dani razvoza': [611, 634], 'Dani poziva': [711, 745] };
function atrPlan(t) {
  const A = (S.SY.kupci && S.SY.kupci.atributi) || {}, k = String(t.f.KupacSifra || ''), out = [];
  const NA = s => String(s || '').trim().toUpperCase().replace(/\s+/g, ' ');
  const kod = (nm, lo, hi) => { const n = NA(nm); const e = Object.entries(A).find(([c, v]) => +c >= lo && +c <= hi && NA(v) === n); return e ? +e[0] : null; };
  const lst = (p, v) => p.startsWith('Dani') ? String(v || '').split(',').map(x => x.trim()).filter(Boolean) : (String(v || '').trim() ? [String(v).trim()] : []);
  if (!/^\d+$/.test(k)) return tikRows(t).map(r => ({ p: r[0], ok: false, why: 'poslovna jedinica ili nov kupac – rešava se ručno' }));
  tikRows(t).forEach(r => {
    const p = r[0], g = ATR_GR[p]; let nv = r[2];
    if (!g) return out.push({ p, ok: false, why: 'nije atribut – ručno' });
    if (p === 'Status') { const s = NA(nv); if (/^(KUPAC )?AKTIVAN$/.test(s)) nv = 'KUPAC AKTIVAN'; else if (/^(KUPAC )?NEAKTIVAN$|^POTENCIJALNI$/.test(s)) nv = 'KUPAC NEAKTIVAN'; else return out.push({ p, ok: false, why: /ZATVOREN/.test(s) ? 'zatvaranje kupca ima i druge korake – ručno' : `„${nv}“ ne postoji u BizniSoft-u – ručno` }); }
    const c = lst(p, nv).map(x => [x, kod(x, g[0], g[1])]), bad = c.find(x => x[1] === null);
    if (bad) return out.push({ p, ok: false, why: `nema atributa „${bad[0]}“ – ručno` });
    let codes = c.map(x => x[1]);
    if (p === 'Pravac') codes = [...new Set(codes.flatMap(x => [x, Math.floor(x / 100) * 100].concat(x % 10 ? [Math.floor(x / 10) * 10] : [])))].filter(x => A[x]);
    out.push({ p, ok: true, from: r[1] || '—', to: codes.map(x => `${A[x]} (${x})`).join(', ') });
  });
  return out;
}
async function atrUpis() {
  const t = S.X.tik.find(x => x.id === S.tikId); if (!t || t.f.Vrsta !== 'izmena') return;
  const op = bsOpOf(me()); if (!op) { toast('Tvoj nalog nema podešenog BizniSoft operatera (Admin → Podešavanja).'); return; }
  await tikFresh(t);
  if (!['novo', 'preuzet'].includes(t.f.Status)) { toast('Tiket je u međuvremenu promenjen (' + ((TIK_ST[t.f.Status] || [t.f.Status])[0]) + ').'); render(); return; }
  if (t.f.Status === 'preuzet' && (t.f.Preuzeo || '').toLowerCase() !== me()) { toast('Tiket je preuzeo ' + nameOf(t.f.Preuzeo) + '.'); return; }
  const P = atrPlan(t), ok = P.filter(x => x.ok), no = P.filter(x => !x.ok);
  if (!ok.length) { toast('Na ovom tiketu nema ništa što program može da upiše. Reši ga ručno.'); return; }
  if (!await askSure('Upiši u BizniSoft', `<p>Program na serveru upisuje u BizniSoft (najviše minut), kao operater <b>${esc(op)}</b>:</p><ul>${ok.map(x => `<li><b>${esc(x.p)}:</b> ${esc(x.from)} → <b>${esc(x.to)}</b></li>`).join('')}</ul>${no.length ? `<p>Ostaje za ručno:</p><ul>${no.map(x => `<li><b>${esc(x.p)}:</b> ${esc(x.why)}</li>`).join('')}</ul>` : ''}<p class="s">Ako je u BizniSoft-u u međuvremenu neko promenio isto polje, program to polje ne dira i javlja na tiketu.</p>`, 'Upiši')) return;
  const now = new Date().toISOString(), fx = { Status: 'upis', Komentar: 'upis|' + op };
  if (t.f.Status === 'novo') { fx.Preuzeo = me(); fx.Preuzeto = now; }
  xSet('tik', t, fx); flush(); render(); toast('Poslato programu na serveru. Rezultat stiže za najviše minut.');
}
const ORD_ST = { nacrt: ['Nacrt', ''], novo: ['Poslata', 'warn'], preuzet: ['Preuzeta', 'brand'], uvoz: ['Uvozi se u BS…', 'brand'], resen: ['U BizniSoft-u', 'ok'], otkazan: ['Otkazana', ''] };
// BizniSoft operater za uvoz NK (nalog → operater u BS)
const BS_OP = { 'goca@ekolineks.onmicrosoft.com': 'GORDANA', 'tamara@ekolineks.onmicrosoft.com': 'TAMARA' };
const bsOpOf = e => (getSet('bsOperateri') || {})[String(e || '').toLowerCase()] || BS_OP[String(e || '').toLowerCase()] || '';
const isOrd = t => t && t.f.Vrsta === 'narudzba';
const myOrd = t => (t.f.Autor || '').toLowerCase() === meRead();
const ordList = () => S.X.tik.filter(t => isOrd(t) && (TEST() || !isTestX('tik', t.f)));
const tikRows = t => { try { const x = JSON.parse(t.f.Izmene || '[]'); return Array.isArray(x) ? x : []; } catch (e) { return []; } };
const tikNew = () => modOn('tik') ? S.X.tik.filter(t => !isOrd(t) && t.f.Status === 'novo' && (TEST() || !isTestX('tik', t.f))).length : 0;
const ordNew = () => S.X.tik.filter(t => isOrd(t) && t.f.Status === 'novo' && (TEST() || !isTestX('tik', t.f))).length;
const daySet = s => new Set((Array.isArray(s) ? s : String(s || '').split(',')).map(x => norm(x)).filter(Boolean));
const sameSet = (a, b) => a.size === b.size && [...a].every(x => b.has(x));
const telN = s => String(s || '').replace(/\D/g, '').slice(-8);
function tikDiff(f, d) {
  const r = [], N = norm, d0 = d._d0 || null;
  if (d.StatusNovi && !N(f.field_11).split(/\s+/).includes(N(d.StatusNovi))) r.push(['Status', f.field_11 || '', d.StatusNovi]);
  if (d.AuditSegment && !(f.field_14 && (N(d.AuditSegment).includes(N(f.field_14)) || N(f.field_14).includes(N(d.AuditSegment))))) r.push(['Segment', f.field_14 || '', d.AuditSegment]);
  if (d.AuditTeren && N(d.AuditTeren) !== N(f.field_9)) r.push(['Pravac', f.field_9 || '', d.AuditTeren]);
  if (d.AuditRazvoz && d.AuditRazvoz.length && !sameSet(daySet(d.AuditRazvoz), daySet(f.field_15))) r.push(['Dani razvoza', f.field_15 || '', d.AuditRazvoz.join(', ')]);
  if (d.AuditPozivanje && d.AuditPozivanje.length && !sameSet(daySet(d.AuditPozivanje), daySet(f.field_16))) r.push(['Dani poziva', f.field_16 || '', d.AuditPozivanje.join(', ')]);
  if (d.NarucujeIme && N(d.NarucujeIme) !== N(f.field_7)) r.push(['Kontakt osoba', f.field_7 || '', d.NarucujeIme]);
  if (d.NarucujeTel && telN(d.NarucujeTel) !== telN(f.field_5)) r.push(['Telefon', f.field_5 || '', d.NarucujeTel]);
  if (!d0) return f.Centrala ? r.filter(x => ['Kontakt osoba', 'Telefon'].includes(x[0]) || (x[0] === 'Status' && /zatvoren/i.test(String(x[2])))) : r;
  const K = { 'Status': 'StatusNovi', 'Segment': 'AuditSegment', 'Pravac': 'AuditTeren', 'Dani razvoza': 'AuditRazvoz', 'Dani poziva': 'AuditPozivanje', 'Kontakt osoba': 'NarucujeIme', 'Telefon': 'NarucujeTel' };
  const same = (a, b) => JSON.stringify(Array.isArray(a) ? a.slice().sort() : a || '') === JSON.stringify(Array.isArray(b) ? b.slice().sort() : b || '');
  // BizniSoft nema vrednost, a Petar je nije menjao (aplikacija ju je sama predložila): nije izmena za BizniSoft
  const out = r.filter(x => String(x[1] || '').trim() || !same(d[K[x[0]]], d0[K[x[0]]]));
  // poslovna jedinica: atributi (status, segment, pravac, dani) se u BizniSoft-u ne vode po jedinici – ostaju samo u aplikaciji; izuzetak: objekat zatvoren
  return f.Centrala ? out.filter(x => ['Kontakt osoba', 'Telefon'].includes(x[0]) || (x[0] === 'Status' && /zatvoren/i.test(String(x[2])))) : out;
}
function opPrimary() {
  const ops = recipientsOf('op'), d = ymd(); if (!ops.length) return null;
  const order = ops.slice().sort((a, b) => (/goca|gordana/i.test(b) ? 1 : 0) - (/goca|gordana/i.test(a) ? 1 : 0));
  return order.find(e => !absentOn(d, e)) || order[0];
}
function tikNotify(fields) {
  if (TEST() || !modOn('tik') || fields.Vrsta === 'provera') return;
  const who = opPrimary(); if (!who || who === me()) return;
  const what = fields.Vrsta === 'narudzba' ? '🛒 Nova narudžbina' : fields.Vrsta === 'novi' ? '🆕 Nov kupac za BizniSoft' : '🎫 Izmena podataka za BizniSoft';
  notifyTeams(who, `${what} · ${fields.KupacNaziv || fields.KupacSifra} · ${fields.Title}. Otvori ${fields.Vrsta === 'narudzba' ? 'Narudžbine' : 'Tiketi'} u aplikaciji i preuzmi.`).catch(e => console.warn('tik notify', e));
}
function tikAdd(fields) { xAdd('tik', fields); tikNotify(fields); }
function tikFromAudit(it, d) {
  if (!modOn('tik')) return;
  const f = it.f, k = String(f.Title), old = S.X.tik.filter(t => t.f.KupacSifra === k);
  if (/^NOVO-/.test(k)) {
    if (old.some(t => t.f.Vrsta === 'novi')) return;
    const rows = [['Naziv', '', f.field_1], ['Adresa', '', f.field_3], ['Mesto', '', f.field_4], ['Telefon', '', d.NarucujeTel || f.field_5], ['Kontakt osoba', '', d.NarucujeIme || f.field_7], ['Segment', '', d.AuditSegment], ['Pravac', '', d.AuditTeren], ['Dani razvoza', '', (d.AuditRazvoz || []).join(', ')], ['Dani poziva', '', (d.AuditPozivanje || []).join(', ')], ['Način plaćanja', '', d.AuditNacinPlacanja], ['Lokacija', '', d.Lokacija || f.Lokacija]].filter(x => x[2]);
    tikAdd({ Title: 'Nov kupac: ' + (f.field_1 || k), Vrsta: 'novi', KupacSifra: k, KupacNaziv: f.field_1 || '', Izmene: JSON.stringify(rows), Autor: me(), Vreme: new Date().toISOString(), Status: 'novo' });
    return;
  }
  const done = new Set(old.flatMap(t => tikRows(t).map(x => x[0] + '|' + norm(x[2]))));
  const rows = tikDiff(f, d).filter(x => !done.has(x[0] + '|' + norm(x[2])));
  if (!rows.length) return;
  tikAdd({ Title: 'Izmena: ' + rows.map(x => x[0]).join(', '), Vrsta: 'izmena', KupacSifra: k, KupacNaziv: f.field_1 || '', Izmene: JSON.stringify(rows), Autor: me(), Vreme: new Date().toISOString(), Status: 'novo' });
}
function tikCheck(t) {
  if (t.f.Vrsta === 'narudzba') return t.f.Status === 'resen' ? ordCheck(t) : '';
  if (t.f.Vrsta === 'provera') return '';
  if (t.f.Status !== 'resen' || !S.SY.kupci) return '';
  if (t.f.Vrsta === 'novi') { const s = t.f.BSSifra; if (!s) return ''; const ok = S.SY.kupci.kupci.some(x => String(x.s) === String(Number(s))); return ok ? '<span class="badge ok">✓ vidi se u BS</span>' : '<span class="badge bad">⚠ nije vidljivo u BS</span>'; }
  const it = itemBySifra(t.f.KupacSifra); if (!it) return '';
  let b = null;
  if (it.f.Centrala) { const p = (S.SY.kupci.pj || []).find(x => String(x.k) === String(it.f.Centrala) && String(x.s) === String(it.f.PJ)); if (p) b = { kon: p.kon, tel: p.tel }; } else b = bsKupac(it);
  if (!b) return '';
  const chk = tikRows(t).filter(x => x[0] === 'Kontakt osoba' || x[0] === 'Telefon');
  if (!chk.length) return '';
  const ok = chk.every(x => x[0] === 'Telefon' ? telN(b.tel) === telN(x[2]) : norm(b.kon) === norm(x[2]));
  return ok ? '<span class="badge ok">✓ vidi se u BS</span>' : '<span class="badge bad">⚠ nije vidljivo u BS</span>';
}
function vTiketi() {
  const fl = S.tikF || 'otvoreni', mine = isKom();
  let L = S.X.tik.filter(t => !isOrd(t) && t.f.Status !== 'nacrt' && (TEST() || !isTestX('tik', t.f))).sort((a, b) => String(b.f.Vreme || '').localeCompare(String(a.f.Vreme || '')));
  if (mine) L = L.filter(t => (t.f.Autor || '').toLowerCase() === meRead() || (TEST() && isTestX('tik', t.f)));
  const opn = t => t.f.Status !== 'resen' && t.f.Status !== 'otkazan';
  const cnt = s => L.filter(t => s === 'otvoreni' ? opn(t) : t.f.Status === s).length;
  const V = L.filter(t => fl === 'svi' ? true : fl === 'otvoreni' ? opn(t) : t.f.Status === fl);
  return bar(mine ? 'Moji tiketi' : 'Tiketi za BizniSoft', mine) + `<main class="main">
    <div class="seg">${[['otvoreni', 'Otvoreni'], ['novo', 'Novi'], ['preuzet', 'Preuzeti'], ['resen', 'Rešeni'], ['svi', 'Svi']].map(([k, n]) => `<button class="${fl === k ? 'on' : ''}" data-a="tikf" data-v="${k}">${n}${k !== 'svi' ? ' · ' + cnt(k) : ''}</button>`).join('')}</div>
    ${V.map(t => { const s = TIK_ST[t.f.Status] || ['?', '']; return `<div class="row" data-a="tiket" data-v="${esc(t.id)}"><div class="grow"><div class="t ell">${esc(t.f.KupacNaziv || t.f.KupacSifra)}</div><div class="s ell">${esc(t.f.Title)}</div><div class="s">${esc(nameOf(t.f.Autor))} · ${dLabel(ymd(t.f.Vreme))} ${hhmm(t.f.Vreme)}${t.f.Preuzeo && t.f.Status === 'preuzet' ? ' · preuzeo ' + esc(nameOf(t.f.Preuzeo)) : ''}</div></div><div class="right"><span class="badge ${s[1]}">${s[0]}</span>${tikCheck(t)}</div></div>`; }).join('') || '<div class="empty">Nema tiketa u ovom prikazu.</div>'}
  </main>` + (mine ? '' : tabs('tiketi'));
}
function vTiket() {
  const t = S.X.tik.find(x => x.id === S.tikId); if (!t) return bar('Tiket', true) + '<main class="main"><div class="empty">Tiket nije pronađen.</div></main>';
  const f = t.f, s = TIK_ST[f.Status] || ['?', ''], it = itemBySifra(f.KupacSifra), mine = (f.Preuzeo || '').toLowerCase() === me(), can = !isKom() || isAdmin();
  const wait = (a, b) => { if (!a || !b) return ''; const m = Math.round((Date.parse(b) - Date.parse(a)) / 60000); return m < 60 ? m + ' min' : m < 1440 ? Math.round(m / 60) + ' h' : Math.round(m / 1440) + ' d'; };
  const s2 = isOrd(t) ? (ORD_ST[f.Status] || s) : s;
  const atrBtn = f.Vrsta === 'izmena' && getSet('atrUpis') && atrPlan(t).some(x => x.ok);
  return bar(f.Vrsta === 'novi' ? 'Tiket · nov kupac' : f.Vrsta === 'narudzba' ? (isKom() ? 'Narudžbina' : 'Tiket · narudžbina') : f.Vrsta === 'provera' ? 'Tiket · provera' : 'Tiket · izmena', true) + `<main class="main">
    <div class="t">${esc(f.KupacNaziv || f.KupacSifra)}</div><div class="s">šifra u aplikaciji: ${esc(f.KupacSifra)}${it && it.f.Centrala ? ` · poslovna jedinica ${esc(it.f.PJ)} centrale ${esc(it.f.Centrala)}` : ''}</div>
    ${it ? `<button class="lnk" data-a="kupac" data-v="${esc(it.id)}">› Otvori karticu kupca</button>` : ''}
    ${f.Vrsta === 'narudzba' ? ordTikHtml(t) : f.Vrsta === 'provera' ? `<div class="card"><table class="tbl">${tikRows(t).map(r => `<tr><td><b>${esc(r[0])}</b></td><td style="white-space:pre-wrap">${esc(r[1] || '')}</td></tr>`).join('')}</table></div>` : `<div class="card"><table class="tbl"><tr><th>Polje</th><th>U BizniSoft-u</th><th>Treba da bude</th></tr>${tikRows(t).map(r => `<tr><td><b>${esc(r[0])}</b></td><td class="s">${esc(r[1] || '—')}</td><td>${esc(r[2] || '')}</td></tr>`).join('')}</table></div>`}
    <div class="card"><dl class="kv"><dt>Status</dt><dd><span class="badge ${s2[1]}">${s2[0]}</span> ${tikCheck(t)}</dd>
      <dt>Napravio</dt><dd>${esc(nameOf(f.Autor))} · ${fmtDate(f.Vreme)} ${hhmm(f.Vreme)}</dd>
      ${f.Preuzeo ? `<dt>Preuzeo</dt><dd>${esc(nameOf(f.Preuzeo))} · ${fmtDate(f.Preuzeto)} ${hhmm(f.Preuzeto)} <span class="s">(čekao ${wait(f.Vreme, f.Preuzeto)})</span></dd>` : ''}
      ${f.Resio ? `<dt>Rešio</dt><dd>${esc(nameOf(f.Resio))} · ${fmtDate(f.Reseno)} ${hhmm(f.Reseno)} <span class="s">(rešavanje ${wait(f.Preuzeto || f.Vreme, f.Reseno)})</span></dd>` : ''}
      ${f.BSSifra ? `<dt>${f.Vrsta === 'narudzba' ? 'Broj NK' : 'Šifra u BS'}</dt><dd>${esc(f.BSSifra)}</dd>` : ''}
      ${f.Komentar && !/^upis\|/.test(f.Komentar) ? `<dt>Komentar</dt><dd>${esc(f.Komentar)}</dd>` : ''}</dl></div>
    ${isOrd(t) && myOrd(t) ? `<div class="row2" style="display:flex;gap:8px;margin-bottom:10px">${f.Status === 'nacrt' || f.Status === 'novo' ? `<button class="btn pri" style="flex:2" data-a="oedit" data-v="${esc(t.id)}">${f.Status === 'nacrt' ? '✏️ Nastavi nacrt' : '✏️ Ispravi'}</button><button class="btn" style="flex:1" data-a="ootk" data-v="${esc(t.id)}">${f.Status === 'nacrt' ? 'Obriši' : 'Otkaži'}</button>` : f.Status !== 'otkazan' ? `<button class="btn pri" style="flex:1" data-a="odop" data-v="${esc(t.id)}">➕ Dopuni narudžbinu</button>` : ''}</div>` : ''}
    ${f.Status === 'nacrt' ? '' : `<button class="btn" style="width:100%" data-a="tikaut">💬 ${myOrd(t) && !isKom() ? 'Piši' : 'Piši autoru (' + esc(nameOf(f.Autor)) + ')'}</button>`}
  </main>${can && ((isOrd(t) && f.Status === 'uvoz') || f.Status === 'upis') ? `<div class="foot"><div class="in"><span class="s grow">⏳ ${f.Status === 'upis' ? 'Program na serveru upisuje u BizniSoft' : 'Program na serveru pravi NK'} (najviše minut). Osveži za rezultat.</span><button class="btn" data-a="refresh">Osveži</button></div></div>` : can && f.Status !== 'resen' && f.Status !== 'otkazan' && f.Status !== 'nacrt' && f.Status !== 'uvoz' ? `<div class="foot"><div class="in">${f.Status === 'novo' ? `<button class="btn ${isOrd(t) ? '' : 'pri'}" data-a="tikpre">Preuzmi</button>${isOrd(t) && getSet('nkUvoz') ? '<button class="btn pri" style="flex:2" data-a="ouvoz">⇪ Uvezi u BizniSoft</button>' : atrBtn ? '<button class="btn pri" style="flex:2" data-a="atrupis">⇪ Upiši u BizniSoft</button>' : ''}` : `${mine ? '<button class="btn" data-a="tikvrati">Vrati</button>' : `<span class="s grow">Preuzeo ${esc(nameOf(f.Preuzeo))}</span>`}${isOrd(t) && getSet('nkUvoz') ? '<button class="btn pri" style="flex:2" data-a="ouvoz">⇪ Uvezi u BizniSoft</button><button class="btn" data-a="tikres" title="NK uneta ručno">Rešeno</button>' : atrBtn ? '<button class="btn pri" style="flex:2" data-a="atrupis">⇪ Upiši u BizniSoft</button><button class="btn" data-a="tikres" title="uneto ručno">Rešeno</button>' : '<button class="btn pri" style="flex:2" data-a="tikres">Rešeno</button>'}`}</div></div>` : ''}`;
}
async function tikAct(a) {
  const t = S.X.tik.find(x => x.id === S.tikId); if (!t) return;
  const now = new Date().toISOString();
  if (a === 'pre') { if (t.f.Status !== 'novo') return; xSet('tik', t, { Status: 'preuzet', Preuzeo: me(), Preuzeto: now }); toast('Tiket je tvoj.'); }
  if (a === 'vrati') { if (!await askSure('Vrati tiket', '<p>Tiket se vraća u „Novo“ i neko drugi može da ga preuzme.</p>', 'Vrati')) return; xSet('tik', t, { Status: 'novo', Preuzeo: '', Preuzeto: null }); }
  if (a === 'res') {
    const fx = { Status: 'resen', Resio: me(), Reseno: now };
    if (t.f.Status === 'novo') { fx.Preuzeo = me(); fx.Preuzeto = now; }
    if (t.f.Vrsta === 'narudzba') {
      const nk = String(await askText('Broj narudžbine (NK) u BizniSoft-u', 'npr. NK400009600', t.f.BSSifra || '') || '').trim().toUpperCase();
      if (!nk) return;
      fx.BSSifra = /^\d+$/.test(nk) ? 'NK400' + nk.padStart(6, '0') : nk;
    }
    if (t.f.Vrsta === 'novi') {
      const s = String(await askText('Šifra kupca u BizniSoft-u', 'npr. 3721', t.f.BSSifra || '') || '').trim();
      if (!s) return;
      if (!/^\d+$/.test(s)) { toast('Šifra treba da bude broj.'); return; }
      fx.BSSifra = s;
    }
    const c = await askText('Komentar (nije obavezno)', 'npr. uneto, promenjen i drugi telefon', t.f.Komentar || '');
    if (c === null) return;
    if (String(c).trim()) fx.Komentar = String(c).trim();
    if (fx.BSSifra && t.f.Vrsta === 'novi') {
      const s = fx.BSSifra, it = itemBySifra(t.f.KupacSifra), dup = S.items.find(x => String(x.f.Title) === s);
      if (it && !dup) { it.f.Title = s; saveItems(); await queue({ type: 'patch', itemId: it.id, fields: { Title: s } }); fx.KupacSifra = s; }
      else if (dup) toast('Kupac ' + s + ' već postoji u aplikaciji, pa NOVO zapis nije preimenovan.');
    }
    xSet('tik', t, fx); toast('Tiket je rešen.');
  }
  render();
}

/* ---------- narudžbine ---------- */
const din = n => (Math.round(num(n) * 100) / 100).toLocaleString('sr-RS', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const qfmt = n => (Math.round(num(n) * 1000) / 1000).toLocaleString('sr-RS');
const LS_ORD = 'ak_ord_v1';
function artIdx() {
  const A = S.SY.artikli; if (!A) return null;
  if (S.SY._ai && S.SY._ai.gen === A.gen) return S.SY._ai;
  const cen = {}, aat = {};
  (A.cen || []).forEach(r => { ((cen[r.c] = cen[r.c] || {})[r.a] = cen[r.c][r.a] || []).push(r); });
  Object.entries(A.artatr || {}).forEach(([t, L]) => (L || []).forEach(s => { (aat[s] = aat[s] || new Set()).add(Number(t)); }));
  const km = {}; Object.values(A.art).forEach(a => { const k = (a.kat || '').trim(); if (k && !/^izba/i.test(k) && !km[k.toUpperCase()]) km[k.toUpperCase()] = k; });
  const kats = Object.values(km).sort((a, b) => a.localeCompare(b, 'sr'));
  return S.SY._ai = { gen: A.gen, cen, aat, kats };
}
const dateOk = (r, d) => (!r.od || String(r.od).slice(0, 10) <= d) && (!r.dd || String(r.dd).slice(0, 10) >= d);
function priceFor(kup, pj, sifra, tip) {
  const A = S.SY.artikli, X = artIdx(); if (!A || !X) return null;
  const d = ymd(), k = Number(kup), s = Number(sifra), ki = (A.kup || {})[String(k)] || {};
  const pick = n => { const R = ((X.cen[n] || {})[s] || []).filter(r => dateOk(r, d) && (!r.p || r.p === k) && (!r.pj || r.pj === Number(pj))); R.sort((a, b) => ((b.p ? 2 : 0) + (b.pj ? 1 : 0)) - ((a.p ? 2 : 0) + (a.pj ? 1 : 0))); return R.length ? R[0].v : 0; };
  const base = pick(ki.c || 'CENOVNIK') || pick('CENOVNIK');
  const katr = new Set((A.kupatr || {})[String(k)] || []), aatr = X.aat[s] || new Set();
  const ak = (A.akc || []).filter(x => dateOk(x, d) && (x.a === s || (!x.a && x.aa && aatr.has(x.aa))) && (!x.k || x.k === k) && (!x.ka || katr.has(x.ka)));
  const fx = ak.filter(x => x.c > 0).sort((a, b) => (!!b.k - !!a.k) || (!!b.a - !!a.a) || (a.pr - b.pr));
  const usl = () => {
    const U = (A.usl || []).filter(u => dateOk(u, d) && (u.k || u.ka) && (!u.k || u.k === k) && (!u.ka || katr.has(u.ka)) && (!u.a || u.a === s) && (!u.aa || aatr.has(u.aa)) && (!u.d || u.d === tip));
    U.sort((a, b) => ((b.k ? 8 : 0) + (b.a ? 4 : b.aa ? 2 : 0) + (b.d ? 1 : 0)) - ((a.k ? 8 : 0) + (a.a ? 4 : a.aa ? 2 : 0) + (a.d ? 1 : 0)));
    return U.length ? [U[0].r, U[0].k ? 'lični rabat' : 'rabat kategorije'] : ki.r ? [ki.r, 'rabat kupca'] : [0, ''];
  };
  // akcijska cena je konačna: bez rabata kupca (provereno na ~150 stavki pravih NK i kod vlasnika, 01.12.2026)
  if (fx.length) return { base, cena: fx[0].c, rab: 0, neto: fx[0].c, akc: fx[0].n || 'akcija' };
  const ar = ak.filter(x => x.r > 0 && !(x.c > 0)).sort((a, b) => (!!b.k - !!a.k) || (!!b.a - !!a.a));
  let rab = 0, izvor = '';
  if (ar.length) { rab = ar[0].r; izvor = ar[0].n || 'akcija'; }
  else [rab, izvor] = usl();
  return { base, cena: base, rab, neto: base * (1 - rab / 100), akc: ar.length ? izvor : '', izvor };
}
// prevoz na NK (BizniSoft kolona dostava): podrazumevano iz atributa razvoza kupca
const DOST = [[0, 'Naš prevoz'], [1, 'Lično preuzimanje'], [2, 'Kurir na naš trošak'], [3, 'Kurir na račun kupca']];
const dostTxt = n => (DOST.find(d => d[0] === num(n)) || DOST[0])[1];
function ordDostDef(it) { const b = bsKupac(it), A = new Set(((b && b.atr) || []).map(num)); return A.has(602) ? 1 : A.has(603) ? 2 : A.has(604) ? 3 : 0; }
const ordRT = o => o && o.tip === 'OA' && o.brzo ? 'PF' : (o && o.tip);
const ordTipTxt = o => o.tip === 'PF' ? 'profaktura (PF)' : o.brzo ? 'otpremnica, plaća odmah' : 'otpremnica, na valutu';
function ordKup(it) { return { k: Number(bsKey(it)), pj: it.f.Centrala ? num(it.f.PJ) : 0 }; }
function ordLoad() { try { return JSON.parse(localStorage.getItem(LS_ORD) || '{}'); } catch (e) { return {}; } }
function ordSave() { const all = ordLoad(); if (S.ord) { if (Object.keys(S.ord.q).length || S.ord.tip) all[S.ord.id] = S.ord; else delete all[S.ord.id]; } try { localStorage.setItem(LS_ORD, JSON.stringify(all)); } catch (e) { } }
function openOrder(it, replace) {
  if (isHub(it)) { toast('Narudžbina se pravi na poslovnu jedinicu, ne na centralu.'); return; }
  if (!S.SY.artikli) { toast('Artikli još nisu stigli iz BizniSoft-a. Osveži podatke kad bude mreže.'); return; }
  if (!bsKey(it)) { toast('Kupac još nema BizniSoft šifru. Narudžbina se pravi kada bude unet u BizniSoft.'); return; }
  S.ord = ordLoad()[it.id] || null;
  if (!S.ord) { const dr = ordList().filter(t => t.f.Status === 'nacrt' && myOrd(t) && t.f.KupacSifra === String(it.f.Title)).sort((a, b) => String(b.f.Vreme).localeCompare(String(a.f.Vreme)))[0]; if (dr) S.ord = ordFromTik(it, dr); }
  if (!S.ord) S.ord = { id: it.id, tip: '', q: {}, s: '', kat: '', tab: 'obicno' };
  S.cur = it;
  if (replace) { history.replaceState(navState('narudzba'), ''); go('narudzba', false); } else go('narudzba');
}
// narudžbina iz tiketa (nacrt ili poslata, za ispravku)
function ordFromTik(it, t) {
  const x = ordOf(t) || { l: [] }, q = {}; x.l.forEach(r => { q[String(r[0])] = num(r[2]); });
  return { id: it.id, tip: x.tip || '', brzo: !!x.brzo, dost: x.dost === undefined ? undefined : num(x.dost), q, s: '', kat: '', tab: 'korpa', tid: t.id, nap: x.nap || '', dop: x.dop || null, hist: x.hist || [] };
}
async function ordEdit(t, dopuna) {
  const it = itemBySifra(t.f.KupacSifra); if (!it) { toast('Kupac nije pronađen u aplikaciji.'); return; }
  if (!S.SY.artikli) { toast('Artikli još nisu stigli iz BizniSoft-a.'); return; }
  const loc = ordLoad()[it.id];
  if (loc && Object.keys(loc.q || {}).length && loc.tid !== t.id && !dopuna && !await askSure('Započeta narudžbina', `<p>Za ovog kupca već postoji započeta narudžbina u telefonu (${Object.keys(loc.q).length} artikala). Ona se zamenjuje ovom.</p>`, 'Zameni')) return;
  if (dopuna) S.ord = (loc && !loc.tid) ? loc : { id: it.id, tip: (ordOf(t) || {}).tip || '', q: {}, s: '', kat: '', tab: 'obicno' };
  else S.ord = ordFromTik(it, t);
  if (dopuna) { S.ord.dop = { id: t.id, title: t.f.Title, nk: t.f.BSSifra || '', v: t.f.Vreme }; delete S.ord.tid; }
  ordSave(); S.cur = it; go('narudzba');
}
// trenutni status sa SharePoint-a (da ispravka ne pregazi narudžbinu koju je operater upravo preuzeo)
async function tikFresh(t) {
  if (DEMO || String(t.id).startsWith('tmp') || !navigator.onLine) return t.f.Status;
  try { await resolveX(); const r = await g('/sites/' + S.site + '/lists/' + S.XL.tik + '/items/' + t.id + '?$expand=fields($select=Status,Preuzeo,Preuzeto,BSSifra,Resio,Reseno)'); ['Status', 'Preuzeo', 'Preuzeto', 'BSSifra', 'Resio', 'Reseno'].forEach(k => { if (r.fields[k] !== undefined) t.f[k] = r.fields[k]; }); saveX(); } catch (e) { }
  return t.f.Status;
}
function ordUsual(it) {
  const st = S.SY.stavke, L = st && st.k[bsKey(it)]; if (!L) return [];
  return L.map(x => ({ s: String(x[0]), avg: x[4] ? x[1] / x[4] : x[1], z: x[3] })).filter(x => S.SY.artikli.art[x.s]);
}
function ordStats(it) {
  const st = S.SY.stavke, L = (st && st.k[bsKey(it)]) || [], now = Date.now(), A = S.SY.artikli.art;
  const ok = x => A[String(x[0])];
  return { top: L.filter(ok).slice(0, 10), stop: L.filter(x => ok(x) && x[3] && (now - Date.parse(x[3])) / 864e5 > 90 && x[4] >= 2), mine: new Set(L.map(x => String(x[0]))) };
}
function ordPreporuka(it) {
  const A = S.SY.artikli, d = ymd(), my = ordStats(it).mine, out = [], seen = new Set();
  const add = (s, why) => { s = String(s); if (!A.art[s] || my.has(s) || seen.has(s)) return; seen.add(s); out.push({ s, why }); };
  (getSet('izdvojeno') || []).forEach(x => add(typeof x === 'string' ? x : x.s, '⭐ izdvojeno' + (x.n ? ' · ' + esc(x.n) : '')));
  // slični kupci (posle izdvojenih): isti segment (tip objekta), bez centrala sa jedinicama, svaka firma jednom
  const segOf = x => norm(cv(x.f.AuditSegment) || x.f.field_14 || '');
  const sg = segOf(it), st = S.SY.stavke;
  if (sg && st) {
    const keys = new Set(S.items.filter(x => !isHub(x) && segOf(x) === sg && bsKey(x) && bsKey(x) !== bsKey(it)).map(x => bsKey(x)).filter(k => st.k[k]));
    const cnt = {}; keys.forEach(k => new Set(st.k[k].map(x => String(x[0]))).forEach(s => cnt[s] = (cnt[s] || 0) + 1));
    const n = keys.size;
    if (n >= 3) Object.entries(cnt).filter(([, c]) => c >= 2 && c / n >= 0.25).sort((a, b) => b[1] - a[1]).slice(0, 40).forEach(([s, c]) => add(s, `👥 kupuje ${c} od ${n} sličnih`));
  }
  // letak na kraju (inače ga ima ~80 artikala i prekrije ostalo)
  (A.akc || []).filter(x => !x.k && !x.ka && x.c > 0 && x.od && dateOk(x, d)).forEach(x => { if (x.a) add(x.a, '🏷 letak ' + esc(x.n || '')); });
  return out;
}
function ordStep(a) { return a && a.kp > 0 ? a.kp : 1; }
function ordRow(it, s, hint) {
  const A = S.SY.artikli, a = A.art[s]; if (!a) return '';
  const o = S.ord, k = ordKup(it), p = priceFor(k.k, k.pj, s, ordRT(o)) || {}, q = num(o.q[s]);
  const z = S.SY.zalihe && S.SY.zalihe.k[s], fr = z ? num(z.f) : null;
  const pak = [a.kp > 0 ? `kom. pak. ${qfmt(a.kp)}` : '', a.tp > 0 ? `trans. pak. ${qfmt(a.tp)}` : ''].filter(Boolean).join(' · ');
  const odd = q && a.kp > 1 && Math.abs(q / a.kp - Math.round(q / a.kp)) > 1e-6;
  return `<div class="orow${q ? ' on' : ''}"><div class="grow">
    <div class="t">${esc(a.n)}</div>
    <div class="s">${esc(s)}${a.kat ? ' · ' + esc(a.kat) : ''} · ${esc(a.jm || '')}${pak ? ' · ' + pak : ''}</div>
    <div class="s">${p.neto > 0 ? (p.akc && p.rab === 0 ? `<span class="badge brand">${esc(p.akc)}</span> <b>${din(p.neto)}</b>${p.base > p.neto ? ` <s>${din(p.base)}</s>` : ''}` : `${din(p.cena)}${p.rab ? ` −${qfmt(p.rab)}% = <b>${din(p.neto)}</b>` : ''}${p.akc ? ` <span class="badge brand">${esc(p.akc)}</span>` : ''}`) : '<span class="late">nema cene</span>'}
      · ${fr === null ? 'stanje —' : `<span class="${fr <= 0 || (q && q > fr) ? 'late' : ''}">slobodno ${qfmt(fr)}</span>`}${hint ? ' · ' + hint : ''}</div>
    ${odd ? `<div class="s late">nije ceo broj kom. pakovanja (${qfmt(a.kp)})</div>` : ''}
  </div><div class="qty"><button data-a="oq" data-v="${esc(s)}" data-k="-1">−</button><input type="number" inputmode="decimal" data-i="oq_${esc(s)}" value="${q || ''}" placeholder="0"><button data-a="oq" data-v="${esc(s)}" data-k="1">+</button>${a.tp > 0 ? `<button class="tp" data-a="oq" data-v="${esc(s)}" data-k="tp">+TP</button>` : ''}</div></div>`;
}
function ordTotal(it) {
  const k = ordKup(it); let n = 0, sum = 0;
  Object.entries(S.ord.q).forEach(([s, q]) => { if (num(q) > 0) { n++; const p = priceFor(k.k, k.pj, s, ordRT(S.ord)); if (p) sum += p.neto * num(q); } });
  return { n, sum };
}
function ordWarn(it) {
  const f = finOf(it), b = bsKupac(it), w = [];
  if (b && String(b.blok) === '1') w.push('Račun kupca je u <b>blokadi</b> (prinudna naplata).');
  if (f && f.d > 0) w.push(`Kupac ima dospeli dug <b>${money(f.d)}</b>${f.m ? `, kasni najviše ${f.m} dana` : ''}.`);
  return w;
}
function vNarudzba() {
  const it = S.cur, o = S.ord; if (!it || !o) return vTereni();
  const A = S.SY.artikli, X = artIdx(), k = ordKup(it), w = ordWarn(it);
  if (!o.tip) {
    const r = t => { const p = priceFor(k.k, k.pj, 0, t); return p ? p.rab : 0; };
    return bar('Narudžbina', true) + `<main class="main">
      <div class="t">${esc(it.f.field_1 || it.f.Title)}</div>${it.f.Centrala ? `<div class="s">poslovna jedinica · cene i rabat centrale ${esc(it.f.Centrala)}</div>` : ''}
      ${w.length ? `<div class="card warnc">${w.join('<br>')}</div>` : ''}
      <div class="sh" style="margin-top:12px">Dokument i plaćanje</div>
      <button class="big-act" style="width:100%;margin-bottom:10px" data-a="otip" data-v="OA"><span>📄</span>Otpremnica (OA) · plaća na valutu · rabat ${qfmt(r('OA'))}%</button>
      <button class="big-act" style="width:100%;margin-bottom:10px" data-a="otip" data-v="OAB"><span>⚡</span>Otpremnica (OA) · plaća odmah · predlog rabata za brzo plaćanje ${qfmt(r('PF'))}%</button>
      <button class="big-act" style="width:100%" data-a="otip" data-v="PF"><span>💵</span>Profaktura (PF) · rabat ${qfmt(r('PF'))}%</button>
      <p class="s">Rabat je iz uslova u BizniSoft-u. Na artiklima sa akcijskom cenom nema rabata. Kod otpremnice o rabatu za brzo plaćanje konačno odlučuje operater.</p>
    </main>`;
  }
  const us = ordUsual(it), qn = norm(o.s || '');
  let list;
  const OS = ordStats(it);
  if (o.tab === 'korpa') list = Object.keys(o.q).filter(s => num(o.q[s]) > 0).map(s => ordRow(it, s));
  else if (o.tab === 'top' && !qn && !o.kat) list = OS.top.map(x => ordRow(it, String(x[0]), `kupljeno ${money(x[2])} · poslednji put ${fmtDate(x[3])}`));
  else if (o.tab === 'stop' && !qn && !o.kat) list = OS.stop.map(x => ordRow(it, String(x[0]), `<span class="late">ne kupuje od ${fmtDate(x[3])}</span> · ranije ${x[4]}×`));
  else if (o.tab === 'prep' && !qn && !o.kat) list = ordPreporuka(it).map(x => ordRow(it, x.s, x.why));
  else if (o.tab === 'obicno' && !qn && !o.kat) list = us.slice(0, 80).map(x => ordRow(it, x.s, `obično ${qfmt(Math.round(x.avg * 10) / 10)}`));
  else {
    const L = Object.entries(A.art).filter(([s, a]) => !/^izba/i.test((a.kat || '').trim()) && (!o.kat || (a.kat || '').trim().toUpperCase() === o.kat.toUpperCase()) && (!qn || norm(a.n + ' ' + s + ' ' + (a.kat || '')).includes(qn)));
    list = L.slice(0, 60).map(([s]) => ordRow(it, s)); if (L.length > 60) list.push(`<div class="s" style="margin:8px 2px">Prikazano 60 od ${L.length}. Suzi pretragu.</div>`);
  }
  const t = ordTotal(it), kc = Object.keys(o.q).filter(s => num(o.q[s]) > 0).length;
  const zg = S.SY.zalihe ? S.SY.zalihe.gen : null;
  const tk = o.tid ? S.X.tik.find(x => x.id === o.tid) : null, ed = tk && tk.f.Status === 'novo';
  return bar((ed ? 'Ispravka · ' : o.dop ? 'Dopuna · ' : 'Narudžbina · ') + (o.tip === 'PF' ? 'PF' : o.brzo ? 'OA, plaća odmah' : 'OA, na valutu'), true) + `<main class="main">
    <div class="t ell">${esc(it.f.field_1 || it.f.Title)}</div>
    ${ed ? `<div class="card warnc">✏️ Ispravljaš narudžbinu poslatu ${fmtDate(tk.f.Vreme)} u ${hhmm(tk.f.Vreme)}. Operater je još nije preuzeo.</div>` : tk && tk.f.Status === 'nacrt' ? `<div class="s">📝 Nacrt sačuvan ${fmtDate(tk.f.Vreme)} ${hhmm(tk.f.Vreme)}</div>` : ''}
    <div class="seg">${DOST.map(([n, t]) => `<button class="${num(o.dost === undefined ? ordDostDef(it) : o.dost) === n ? 'on' : ''}" data-a="odost" data-v="${n}">${n === 0 ? '🚚' : n === 1 ? '🏪' : '📦'} ${t}</button>`).join('')}</div>
    ${o.dop ? `<div class="card">➕ Dopuna uz narudžbinu od ${fmtDate(o.dop.v)} ${hhmm(o.dop.v)}${o.dop.nk ? ' · ' + esc(o.dop.nk) : ''}</div>` : ''}
    ${w.length ? `<div class="card warnc">${w.join('<br>')}</div>` : ''}
    <div class="seg">${[['obicno', `Obično · ${us.length}`], ['top', 'Najprodavaniji'], ['stop', `Kupovao, ne kupuje · ${OS.stop.length}`], ['prep', 'Preporuka'], ['sve', 'Svi artikli'], ['korpa', `Korpa · ${kc}`]].map(([v, n]) => `<button class="${o.tab === v ? 'on' : ''}" data-a="otab" data-v="${v}">${n}</button>`).join('')}</div>
    ${o.tab !== 'korpa' ? `<div class="fsel srch"><span class="ic">🔍</span><input type="search" data-i="ordq" placeholder="Naziv, šifra ili katalog" value="${esc(o.s || '')}"></div>
    <select class="dinp" data-i="ordkat"><option value="">Svi katalozi</option>${X.kats.map(c => `<option ${o.kat === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select>` : ''}
    <div id="olist">${list.join('') || '<div class="empty">Nema artikala za prikaz.</div>'}</div>
    <p class="s">Cene su bez PDV-a. Konačnu cenu računa BizniSoft pri unosu.${zg ? ` Stanje magacina 400 od ${fmtDate(zg)} ${hhmm(zg)}.` : ''} <button class="lnk" data-a="otipch">Promeni način plaćanja</button></p>
  </main><div class="foot"><div class="in"><div class="grow"><b>${din(t.sum)}</b><div class="s">${t.n} artikala · bez PDV</div></div><button class="btn" data-a="oclear" title="Obriši količine">🗑</button>${ed ? '' : `<button class="btn" data-a="osave" ${t.n ? '' : 'disabled'}>Sačuvaj</button>`}<button class="btn pri" data-a="osend" ${t.n ? '' : 'disabled'}>${ed ? 'Pošalji ispravku' : 'Pošalji'}</button></div></div>`;
}
function ordSetQ(s, v) {
  v = Math.max(0, Math.round(num(v) * 1000) / 1000);
  if (v) S.ord.q[s] = v; else delete S.ord.q[s];
  ordSave();
}
function ordRefresh() {
  const y = scrollY, f = document.activeElement && document.activeElement.dataset && document.activeElement.dataset.i;
  render(); scrollTo(0, y);
  if (f) { const i = document.querySelector(`[data-i="${f}"]`); if (i) { i.focus(); try { i.setSelectionRange(i.value.length, i.value.length); } catch (e) { } } }
}
async function ordSend() { return ordStore(true); }
async function ordStore(send) {
  const V0 = S.view;
  const it = S.cur, o = S.ord, k = ordKup(it), A = S.SY.artikli;
  const L = Object.entries(o.q).filter(([, q]) => num(q) > 0).map(([s, q]) => { const p = priceFor(k.k, k.pj, s, ordRT(o)) || {}; return [s, (A.art[s] || {}).n || s, num(q), Math.round((p.cena || 0) * 100) / 100, p.rab || 0, Math.round((p.neto || 0) * num(q) * 100) / 100, p.akc || '']; });
  if (!L.length) return;
  const sum = L.reduce((a, x) => a + x[5], 0), w = ordWarn(it), now = new Date().toISOString();
  let t = o.tid ? S.X.tik.find(x => x.id === o.tid) : null;
  let st = t ? await tikFresh(t) : '';
  let dop = o.dop || null, note = '';
  if (t && (st === 'preuzet' || st === 'resen')) { dop = { id: t.id, title: t.f.Title, nk: t.f.BSSifra || '', v: t.f.Vreme }; note = `Operater ${nameOf(t.f.Preuzeo)} je već preuzeo narudžbinu, pa se ovo šalje kao <b>dopuna</b> uz nju.`; t = null; st = ''; }
  if (t && st === 'otkazan') { t = null; st = ''; }
  const edit = t && st === 'novo';
  if (send) {
    const low = L.filter(x => { const z = S.SY.zalihe && S.SY.zalihe.k[x[0]]; return z && x[2] > num(z.f); });
    const head = edit ? 'Pošalji ispravku' : dop ? 'Pošalji dopunu' : 'Pošalji narudžbinu';
    if (!await askSure(head, `${note ? `<p class="late">${note}</p>` : ''}<p><b>${esc(it.f.field_1 || it.f.Title)}</b><br>${ordTipTxt(o)} · ${L.length} artikala · <b>${din(sum)} din</b> bez PDV</p>${dop ? `<p>Dopuna uz: ${esc(dop.title)}${dop.nk ? ' · ' + esc(dop.nk) : ''}</p>` : ''}${w.length ? `<p class="late">${w.join('<br>')}</p>` : ''}${low.length ? `<p class="late">Nema dovoljno na stanju: ${low.map(x => esc(x[1])).join(', ')}</p>` : ''}<p>${edit ? 'Ista narudžbina se menja, a operater dobija obaveštenje o ispravci.' : 'Narudžbina ide operateru kao tiket.'}</p>`, 'Pošalji')) return;
  } else if (note) toast('Narudžbina je već preuzeta: čuva se kao nacrt dopune.');
  let nap = o.nap || '';
  if (send) { const r = await askText('Napomena uz narudžbinu (nije obavezno)', 'npr. isporuka u petak, pozvati pre dostave', nap); if (r === null) return; nap = String(r || '').trim(); }
  const hist = (o.hist || []).slice();
  if (edit) hist.push({ v: now, ko: me(), sta: 'ispravka' });
  const pay = { tip: o.tip, brzo: !!(o.tip === 'OA' && o.brzo), dost: num(o.dost === undefined ? ordDostDef(it) : o.dost), kupac: k.k, pj: k.pj, l: L, iznos: Math.round(sum * 100) / 100, nap };
  if (dop) pay.dop = dop; if (hist.length) pay.hist = hist;
  const base = { Title: `${dop ? 'Dopuna' : 'Narudžbina'} · ${L.length} art · ${din(sum)} din`, Vrsta: 'narudzba', KupacSifra: String(it.f.Title), KupacNaziv: it.f.field_1 || '', Izmene: JSON.stringify(pay) };
  let tid;
  if (t) {
    const fx = { ...base };
    if (st === 'nacrt') { fx.Status = send ? 'novo' : 'nacrt'; if (send) fx.Vreme = now; }
    xSet('tik', t, fx); tid = t.id;
    if (send && st === 'nacrt') tikNotify({ ...t.f });
    if (edit && !TEST()) { const who = opPrimary(); if (who && who !== me()) notifyTeams(who, `✏️ Narudžbina ispravljena · ${base.KupacNaziv || base.KupacSifra} · ${base.Title}. Još nije preuzeta, otvori Narudžbine.`).catch(e => console.warn(e)); }
  } else {
    const fx = { ...base, Autor: me(), Vreme: now, Status: send ? 'novo' : 'nacrt' };
    if (send) tikAdd(fx); else xAdd('tik', fx);
  }
  if (send) await logEvent('NARUDŽBINA', null, it, { Napomena: `${edit ? 'ispravka · ' : dop ? 'dopuna · ' : ''}${o.tip} · ${L.length} art · ${din(sum)} din${nap ? ' · ' + nap : ''}` });
  S.ord.q = {}; S.ord.tip = ''; delete S.ord.tid; delete S.ord.dop; ordSave(); S.ord = null;
  toast(send ? (edit ? 'Ispravka je poslata.' : dop ? 'Dopuna je poslata.' : 'Narudžbina je poslata.') : 'Narudžbina je sačuvana kao nacrt. Nađeš je u Narudžbinama.'); backFrom(V0);
}
/* ---------- ekran Narudžbine ---------- */
const ONF_ST = [['otv', 'Otvorene'], ['nacrt', 'Nacrti'], ['novo', 'Poslate'], ['preuzet', 'Preuzete'], ['uvoz', 'Uvoz u BS'], ['resen', 'U BizniSoft-u'], ['otkazan', 'Otkazane'], ['sve', 'Sve']];
const ONF_PER = [['1', 'Danas'], ['7', '7 dana'], ['30', '30 dana'], ['90', '3 meseca'], ['0', 'Sve']];
function ordFiltered(ignoreSt) {
  const F = S.onf, q = norm(F.q || ''), op = !isKom();
  let L = ordList().filter(t => t.f.Status !== 'nacrt' || myOrd(t));
  if (!op || F.ko === 'moje') L = L.filter(myOrd); else if (F.ko) L = L.filter(t => (t.f.Autor || '').toLowerCase() === F.ko);
  if (num(F.per) > 0) { const od = ymd(new Date(Date.now() - (num(F.per) - 1) * 864e5)); L = L.filter(t => t.f.Status === 'nacrt' || ymd(t.f.Vreme) >= od); }
  if (q) L = L.filter(t => norm([t.f.KupacNaziv, t.f.KupacSifra, t.f.BSSifra].join(' ')).includes(q));
  if (!ignoreSt) L = L.filter(t => F.st === 'sve' ? true : F.st === 'otv' ? ['nacrt', 'novo', 'preuzet', 'uvoz'].includes(t.f.Status) : t.f.Status === F.st);
  return L.sort((a, b) => (b.f.Status === 'nacrt') - (a.f.Status === 'nacrt') || String(b.f.Vreme || '').localeCompare(String(a.f.Vreme || '')));
}
function ordListHtml() {
  const L = ordFiltered(); let sum = 0;
  const rows = L.map(t => { const x = ordOf(t) || {}, st = ORD_ST[t.f.Status] || ['?', '']; if (t.f.Status !== 'otkazan') sum += num(x.iznos);
    return `<div class="row" data-a="ord1" data-v="${esc(t.id)}"><div class="grow"><div class="t ell">${esc(t.f.KupacNaziv || t.f.KupacSifra)}</div>
      <div class="s ell">${x.dop ? '➕ dopuna · ' : ''}${(x.l || []).length} art · <b>${din(x.iznos)}</b> din · ${x.tip === 'PF' ? 'PF' : x.brzo ? 'OA ⚡' : 'OA'}${(x.hist || []).length ? ' · ✏️ ispravljena' : ''}</div>
      <div class="s">${!isKom() ? esc(nameOf(t.f.Autor)) + ' · ' : ''}${dLabel(ymd(t.f.Vreme))} ${hhmm(t.f.Vreme)}${t.f.Preuzeo && t.f.Status !== 'novo' ? ' · ' + esc(nameOf(t.f.Preuzeo)) : ''}${t.f.BSSifra ? ' · ' + esc(t.f.BSSifra) : ''}</div></div>
      <div class="right"><span class="badge ${st[1]}">${st[0]}</span>${x.uvozRez && (x.uvozRez.provera || []).length ? '<span class="badge warn">⚠ za proveru</span>' : ''}${t.f.Status === 'resen' ? tikCheck(t) : ''}</div></div>`; });
  return (rows.join('') || '<div class="empty">Nema narudžbina u ovom prikazu.</div>') + (L.length ? `<div class="s" style="margin:10px 2px">${L.length} narudžbina · ukupno ${din(sum)} din bez PDV (bez otkazanih)</div>` : '');
}
function vNarudzbine() {
  const F = S.onf || (S.onf = { st: 'otv', per: '30', q: '', ko: '' }), op = !isKom();
  const all = ordFiltered(true), cnt = k => all.filter(t => k === 'sve' ? true : k === 'otv' ? ['nacrt', 'novo', 'preuzet', 'uvoz'].includes(t.f.Status) : t.f.Status === k).length;
  const autori = [...new Set(ordList().map(t => (t.f.Autor || '').toLowerCase()).filter(Boolean))];
  return bar('Narudžbine', false) + `<main class="main">
    <button class="btn pri" style="width:100%;margin-bottom:10px" data-a="onew">＋ Nova narudžbina</button>
    <div class="fsel srch"><span class="ic">🔍</span><input type="search" data-i="onq" placeholder="Kupac, šifra ili broj NK" value="${esc(F.q || '')}"></div>
    ${op ? `<select class="dinp" data-i="onko"><option value="">Svi komercijalisti i operateri</option><option value="moje" ${F.ko === 'moje' ? 'selected' : ''}>Moje</option>${autori.map(a => `<option value="${esc(a)}" ${F.ko === a ? 'selected' : ''}>${esc(nameOf(a))}</option>`).join('')}</select>` : ''}
    <div class="seg">${ONF_ST.map(([k, n]) => `<button class="${F.st === k ? 'on' : ''}" data-a="onf" data-v="st:${k}">${n} · ${cnt(k)}</button>`).join('')}</div>
    <div class="seg">${ONF_PER.map(([k, n]) => `<button class="${String(F.per) === k ? 'on' : ''}" data-a="onf" data-v="per:${k}">${n}</button>`).join('')}</div>
    <div id="onlist">${ordListHtml()}</div>
  </main>` + tabs('narudzbine');
}
function ordPickList() {
  const q = norm(S.opq || ''), ok = it => !isHub(it) && bsKey(it) && cv(it.f.StatusNovi) !== 'zatvoren';
  const row = (it, why) => `<div class="row" data-a="opick" data-v="${esc(it.id)}"><div class="grow"><div class="t ell">${esc(it.f.field_1 || it.f.Title)}</div><div class="s ell">${esc(it.f.Title)}${it.f.field_4 ? ' · ' + esc(it.f.field_4) : ''}${why ? ' · ' + why : ''}</div></div><div class="right">${ordLoad()[it.id] && Object.keys(ordLoad()[it.id].q || {}).length ? '<span class="badge warn">započeta</span>' : ''}›</div></div>`;
  if (q) { const L = S.items.filter(it => ok(it) && norm([it.f.Title, it.f.field_1, it.f.field_2, it.f.field_4].join(' ')).includes(q)); return L.slice(0, 40).map(it => row(it)).join('') + (L.length > 40 ? `<div class="s" style="margin:8px 2px">Prikazano 40 od ${L.length}. Suzi pretragu.</div>` : '') || '<div class="empty">Nema kupca za ovu pretragu.</div>'; }
  const seen = new Set(), out = [], push = (it, why, h) => { if (!it || !ok(it) || seen.has(it.id)) return; seen.add(it.id); out.push([h, row(it, why)]); };
  Object.keys(ordLoad()).forEach(id => push(S.items.find(x => String(x.id) === String(id)), 'započeta narudžbina', 'Započete'));
  ((S.day && S.day.visits) || []).slice().reverse().forEach(v => push(S.items.find(x => String(x.id) === String(v.id)), 'posećen danas', 'Danas'));
  if (modOn('plan')) planOfDay(ymd()).forEach(p => push(itemBySifra(p.f.Title), 'u planu za danas', 'Danas'));
  ordList().filter(myOrd).sort((a, b) => String(b.f.Vreme).localeCompare(String(a.f.Vreme))).slice(0, 30).forEach(t => push(itemBySifra(t.f.KupacSifra), 'naručivao ' + dLabel(ymd(t.f.Vreme)), 'Nedavno'));
  let h = '', last = ''; out.slice(0, 40).forEach(([g, r]) => { if (g !== last) { h += `<div class="sh" style="margin-top:12px">${g}</div>`; last = g; } h += r; });
  return h || '<div class="empty">Upiši naziv ili šifru kupca.</div>';
}
function vOrdPick() {
  return bar('Nova narudžbina', true) + `<main class="main">
    <div class="fsel srch"><span class="ic">🔍</span><input type="search" data-i="opq" placeholder="Naziv, šifra, PIB ili mesto kupca" value="${esc(S.opq || '')}" autofocus></div>
    <div id="oplist">${ordPickList()}</div></main>`;
}
// komanda za uvoz u BizniSoft: program na serveru pravi NK na BS operatera onoga ko je pritisnuo
async function ordUvoz() {
  const t = S.X.tik.find(x => x.id === S.tikId); if (!t || !isOrd(t)) return;
  const op = bsOpOf(me()); if (!op) { toast('Tvoj nalog nema podešenog BizniSoft operatera (Admin → Podešavanja).'); return; }
  const st = await tikFresh(t);
  if (st !== 'novo' && st !== 'preuzet') { toast('Narudžbina je u međuvremenu promenjena (' + ((ORD_ST[st] || [st])[0]) + ').'); render(); return; }
  if (st === 'preuzet' && (t.f.Preuzeo || '').toLowerCase() !== me()) { toast('Narudžbinu je preuzeo ' + nameOf(t.f.Preuzeo) + '.'); return; }
  const x = ordOf(t) || {};
  let rab = 'PF', isti = false;
  if (x.tip !== 'PF') {
    // ako kupac ima isti rabat za OA i PF (nova politika: jedan rabat bez obzira na plaćanje), ne pitamo
    const i0 = itemBySifra(t.f.KupacSifra), kk = i0 ? ordKup(i0) : null;
    if (kk && S.SY.artikli && (x.l || []).length) isti = (x.l || []).every(l => { const a = priceFor(kk.k, kk.pj, l[0], 'OA'), b = priceFor(kk.k, kk.pj, l[0], 'PF'); return a && b && a.rab === b.rab; });
  }
  if (isti) rab = 'OA';
  else if (x.tip !== 'PF') {
    rab = await askChoice('Koji rabat ide na ovu otpremnicu?', [['OA', 'Rabat za plaćanje na valutu (OA)' + (!x.brzo ? ' · predlog komercijaliste' : ''), 'kupac plaća u roku valute'], ['PF', 'Rabat za brzo plaćanje (PF)' + (x.brzo ? ' · predlog komercijaliste' : ''), 'kupac plaća odmah, a dokument je otpremnica']]);
    if (!rab) return;
  }
  const it0 = itemBySifra(t.f.KupacSifra), dPred = x.dost !== undefined ? num(x.dost) : (it0 ? ordDostDef(it0) : 0);
  const dSel = await askChoice('Prevoz za ovu NK', DOST.map(([n, tx]) => [String(n), tx + (n === dPred ? ' · predlog' : ''), n === 0 ? 'vozimo mi' : n === 1 ? 'kupac dolazi po robu' : n === 2 ? 'kurirska služba, plaćamo mi' : 'kurirska služba, plaća kupac']));
  if (dSel === '') return;
  const dost = num(dSel);
  if (!await askSure('Uvezi u BizniSoft', `<p><b>${esc(t.f.KupacNaziv || t.f.KupacSifra)}</b>${x.pj ? ' · poslovna jedinica ' + esc(x.pj) : ''}<br>${x.tip === 'PF' ? 'profaktura (PF)' : 'otpremnica (OA)'} · rabat ${isti ? 'isti za OA i PF' : rab === 'PF' ? 'za brzo plaćanje (PF)' : 'na valutu (OA)'} · ${esc(dostTxt(dost))} · ${(x.l || []).length} artikala · ${din(x.iznos)} din bez PDV</p><p>Program na serveru pravi <b>nepotvrđenu NK</b> na operatera <b>${esc(op)}</b>. Cene, rabat i akcije računa BizniSoft; ako se razlikuju od cena u narudžbini, videćeš to ovde.</p><p>NK posle proveri i potvrdi u BizniSoft-u.</p>`, 'Uvezi')) return;
  const now = new Date().toISOString(); x.uvoz = { op, ko: me(), v: now, rab, dost };
  const fx = { Status: 'uvoz', Izmene: JSON.stringify(x) };
  if (st === 'novo') { fx.Preuzeo = me(); fx.Preuzeto = now; }
  xSet('tik', t, fx); await flush(); toast('Poslato na uvoz. NK stiže za najviše minut.'); render();
}
// jutarnja kontrola: ručno otkucane NK od juče izračunate postupkom aplikacije i upoređene sa BizniSoft-om
function kontrolaHtml() {
  const K = S.SY['kontrola-nk']; if (!K) return '<div class="card s">Još nema izveštaja. Program na serveru ga pravi svako jutro (zadatak „NK iz aplikacije - kontrola cena“).</div>';
  const pc = v => `<b class="${v >= 99 ? '' : 'late'}">${String(v).replace('.', ',')}%</b>`;
  return `<div class="card">Ručno otkucane NK od <b>${fmtDate(K.dan)}</b>: ${K.nk} NK, ${K.stavki} stavki · cena se poklapa ${pc(K.cena)} · rabat ${pc(K.rabat)} · razlika ${K.razlike.length}<div class="s">Razlike su najčešće ručno promenjene cene ili rabat. Ako se ponavlja ista vrsta razlike, postupak aplikacije treba dopuniti.</div></div>
    ${K.razlike.length ? `<div class="card" style="overflow:auto;max-height:420px"><table class="tbl"><tr><th>NK</th><th>Kupac</th><th>Operater</th><th>Artikal</th><th>Cena BS</th><th>Aplikacija</th><th>Rabat BS</th><th>Aplikacija</th></tr>${K.razlike.map(r => `<tr><td>${esc(r.nk)}</td><td>${esc(r.k)}${r.pj ? '/' + esc(r.pj) : ''}</td><td>${esc(r.op || '')}</td><td>${esc(r.s)} ${esc(r.n || '')}${r.ak ? `<div class="s">akcija ${esc(r.ak)}</div>` : ''}</td><td>${din(r.bsC)}</td><td class="${Math.abs(r.bsC - r.miC) > 0.01 ? 'late' : ''}">${din(r.miC)}</td><td>${qfmt(r.bsR)}%</td><td class="${Math.abs(r.bsR - r.miR) > 0.01 ? 'late' : ''}">${qfmt(r.miR)}% <span class="s">${esc(r.gr)}</span></td></tr>`).join('')}</table></div>` : ''}
    ${(K.istorija || []).length > 1 ? `<div class="card s">Po danima: ${K.istorija.slice(0, 14).map(h => `${fmtDate(h.dan)} cena ${String(h.cena).replace('.', ',')}% · rabat ${String(h.rabat).replace('.', ',')}%`).join(' | ')}</div>` : ''}`;
}
async function ordCancel(t) {
  const st = await tikFresh(t);
  if (st !== 'nacrt' && st !== 'novo') { toast('Narudžbina je već preuzeta i ne može da se otkaže iz aplikacije. Piši operateru.'); render(); return; }
  if (!await askSure(st === 'nacrt' ? 'Obriši nacrt' : 'Otkaži narudžbinu', st === 'nacrt' ? '<p>Nacrt se briše iz spiska narudžbina.</p>' : '<p>Narudžbina se otkazuje i operater dobija obaveštenje.</p>', st === 'nacrt' ? 'Obriši' : 'Otkaži')) return;
  xSet('tik', t, { Status: 'otkazan', Komentar: (st === 'nacrt' ? 'nacrt obrisan' : 'otkazao ' + nameOf(me())) + ' · ' + fmtDate(new Date().toISOString()) + ' ' + hhmm(new Date().toISOString()) });
  if (st === 'novo' && !TEST()) { const who = opPrimary(); if (who && who !== me()) notifyTeams(who, `❌ Narudžbina otkazana · ${t.f.KupacNaziv || t.f.KupacSifra} · ${t.f.Title}`).catch(e => console.warn(e)); }
  const it = itemBySifra(t.f.KupacSifra), loc = it && ordLoad()[it.id];
  if (loc && loc.tid === t.id) { const all = ordLoad(); delete all[it.id]; localStorage.setItem(LS_ORD, JSON.stringify(all)); }
  toast(st === 'nacrt' ? 'Nacrt je obrisan.' : 'Narudžbina je otkazana.'); render();
}
const ordOf = t => { try { const x = JSON.parse(t.f.Izmene || '{}'); return x && x.l ? x : null; } catch (e) { return null; } };
function ordTikHtml(t) {
  const x = ordOf(t); if (!x) return '';
  return `<div class="card"><div class="s">${x.tip === 'PF' ? 'Profaktura (PF)' : x.brzo ? 'Otpremnica (OA) · <b>plaća odmah</b> (predlog: rabat za brzo plaćanje)' : 'Otpremnica (OA) · plaća na valutu'}${x.uvoz && x.uvoz.rab ? ' · rabat ' + esc(x.uvoz.rab) + ' (operater)' : ''} · prevoz: <b>${esc(dostTxt(x.uvoz && x.uvoz.dost !== undefined ? x.uvoz.dost : x.dost))}</b> · šifra kupca u BS: <b>${esc(x.kupac)}</b>${x.pj ? ` · poslovna jedinica <b>${esc(x.pj)}</b>` : ''}</div>
    <table class="tbl"><tr><th>Artikal</th><th>Kol.</th><th>Cena</th><th>Rab.</th><th>Iznos</th></tr>${x.l.map(r => `<tr><td>${esc(r[1])}<div class="s">${esc(r[0])}${r[6] ? ' · ' + esc(r[6]) : ''}</div></td><td>${qfmt(r[2])}</td><td>${din(r[3])}</td><td>${r[4] ? qfmt(r[4]) + '%' : ''}</td><td>${din(r[5])}</td></tr>`).join('')}
    <tr><td colspan="4"><b>Ukupno bez PDV</b></td><td><b>${din(x.iznos)}</b></td></tr></table>${x.nap ? `<p><b>Napomena:</b> ${esc(x.nap)}</p>` : ''}${x.dop ? `<p class="s">➕ Dopuna uz narudžbinu od ${fmtDate(x.dop.v)} ${hhmm(x.dop.v)}${x.dop.nk ? ' · ' + esc(x.dop.nk) : ''} <button class="lnk" data-a="tiket" data-v="${esc(x.dop.id)}">otvori ›</button></p>` : ''}${(x.hist || []).length ? `<p class="s">✏️ ${x.hist.map(h => `${esc(h.sta)} ${fmtDate(h.v)} ${hhmm(h.v)}`).join(' · ')}</p>` : ''}${x.uvoz ? `<p class="s">⇪ Uvoz u BS: ${esc(nameOf(x.uvoz.ko))} · ${fmtDate(x.uvoz.v)} ${hhmm(x.uvoz.v)} · operater ${esc(x.uvoz.op)}</p>` : ''}${x.uvozRez && (x.uvozRez.razlike || []).length ? `<div class="card warnc"><b>Cene u BizniSoft-u se razlikuju:</b><table class="tbl"><tr><th>Artikal</th><th>Aplikacija</th><th>BizniSoft</th></tr>${x.uvozRez.razlike.map(r => `<tr><td>${esc(r.n || r.s)}</td><td>${din(r.app)}</td><td><b>${din(r.bs)}</b></td></tr>`).join('')}</table><div class="s">neto cena po jedinici, bez PDV</div></div>` : ''}${x.uvozRez && x.uvozRez.greska ? `<div class="card warnc"><b>Uvoz nije uspeo:</b> ${esc(x.uvozRez.greska)}</div>` : ''}${x.uvozRez && (x.uvozRez.provera || []).length ? `<div class="card warnc"><b>⚠ Za proveru u BizniSoft-u pre potvrde:</b><ul>${x.uvozRez.provera.map(p => `<li><b>${esc(p.s)} ${esc(p.n || '')}</b>: ${(p.r || []).map(esc).join('; ')}</li>`).join('')}</ul></div>` : ''}${x.uvozRez && (x.uvozRez.trag || []).length ? `<details class="card"><summary>Odakle su cene i rabati (${x.uvozRez.trag.length})</summary><table class="tbl"><tr><th>Artikal</th><th>Cena</th><th>Rabat</th><th>Izvor</th></tr>${x.uvozRez.trag.map(t => `<tr><td>${esc(t.s)}</td><td>${din(t.cena)}</td><td>${qfmt(t.rab)}%</td><td class="s">${t.ak ? 'akcija ' + esc(t.akn || t.ak) : 'cenovnik ' + esc(t.cen || '') + (t.cid ? ' #' + esc(t.cid) : '')}${!t.ak && t.usl ? ' · uslov #' + esc(t.usl) : ''}</td></tr>`).join('')}</table></details>` : ''}</div>`;
}
function ordCheck(t) {
  const x = ordOf(t), nk = String(t.f.BSSifra || '').trim().toUpperCase(); if (!x || !nk || !S.SY.dokumenta) return '';
  const D = (S.SY.dokumenta.k[String(x.kupac)] || []).map(d => d && d.value && !Array.isArray(d) ? d.value : d);
  const d = D.find(d => String(d[1]).toUpperCase() === nk || String(d[1]).toUpperCase().endsWith(nk));
  return d ? `<span class="badge ok">✓ ${esc(d[1])} u BS · ${din(d[3])}</span>` : '<span class="badge bad">⚠ NK nije vidljiva u BS</span>';
}

/* ---------- konkurencija ---------- */
function konkForm(it) {
  return new Promise(res => {
    const st = { k: new Set(), g: new Set(), c: '', u: '', n: '', o: '' };
    const KO = getSet('konkurenti');
    const m = document.createElement('div'); m.className = 'modal sheet';
    const paint = () => m.innerHTML = `<div class="box"><div class="mh"><h2>Konkurencija · ${esc(it.f.field_1 || '')}</h2><button class="x" data-m="x">✕</button></div><div class="sbody">
      <div class="sh">Čiju robu drži</div><div class="chipsel">${KO.map(k => `<button class="${st.k.has(k) ? 'on' : ''}" data-k="${esc(k)}">${esc(k)}</button>`).join('')}</div>
      <input class="dinp" data-f="o" placeholder="ostali (upiši naziv)" value="${esc(st.o)}">
      <div class="sh">Za koje grupe proizvoda</div><div class="chipsel">${ASORT.map(a => `<button class="${st.g.has(a) ? 'on' : ''}" data-g="${esc(a)}">${esc(a)}</button>`).join('')}</div>
      <div class="sh">Cene u odnosu na nas</div><div class="seg">${['jeftiniji', 'slično', 'skuplji'].map(x => `<button class="${st.c === x ? 'on' : ''}" data-c="${x}">${x}</button>`).join('')}</div>
      <div class="sh">Uslovi (rabat, valuta)</div><div class="seg">${['bolji', 'slično', 'lošiji'].map(x => `<button class="${st.u === x ? 'on' : ''}" data-u="${x}">${x}</button>`).join('')}</div>
      <div class="sh">Napomena</div><input class="dinp" data-f="n" value="${esc(st.n)}"></div>
      <div class="mbtn"><button class="btn" data-m="x">Odustani</button><button class="btn pri" data-m="ok">Sačuvaj</button></div></div>`;
    paint();
    const sync = () => m.querySelectorAll('[data-f]').forEach(i => st[i.dataset.f] = i.value);
    m.addEventListener('click', e => {
      e.stopPropagation(); const b = e.target.closest('button'); if (!b && e.target !== m) return;
      if (b && b.dataset.k) { sync(); st.k.has(b.dataset.k) ? st.k.delete(b.dataset.k) : st.k.add(b.dataset.k); paint(); return; }
      if (b && b.dataset.g) { sync(); st.g.has(b.dataset.g) ? st.g.delete(b.dataset.g) : st.g.add(b.dataset.g); paint(); return; }
      if (b && b.dataset.c) { sync(); st.c = st.c === b.dataset.c ? '' : b.dataset.c; paint(); return; }
      if (b && b.dataset.u) { sync(); st.u = st.u === b.dataset.u ? '' : b.dataset.u; paint(); return; }
      if (b && b.dataset.m === 'ok') { sync(); const ks = [...st.k].concat(st.o.split(',').map(x => x.trim()).filter(Boolean).map(x => 'ostali: ' + x)); if (!ks.length) { m.querySelector('[data-f=o]').focus(); return; } modalDone(m, () => res({ ks, gs: [...st.g], c: st.c, u: st.u, n: st.n })); return; }
      if (!b || b.dataset.m) { modalDone(m, () => res(null)); }
    });
    modalOpen(m, () => { m.remove(); res(null); });
  });
}
async function addKonk(it) {
  const r = await konkForm(it); if (!r) return;
  xAdd('konk', { Title: String(it.f.Title), KupacSifra: String(it.f.Title), KupacNaziv: it.f.field_1 || '', Konkurenti: r.ks.join(', '), Grupe: r.gs.join(', '), Cene: r.c, Uslovi: r.u, Napomena: r.n, Korisnik: me(), Vreme: new Date().toISOString() });
  await logEvent('KONKURENCIJA', null, it, { Napomena: r.ks.join(', ') + (r.gs.length ? ' · ' + r.gs.join(', ') : '') });
  toast('Konkurencija je zabeležena.'); render();
}

/* ---------- potencijal 1–5 ---------- */
async function setPot(it, v) {
  const old = num(it.f.PotencijalOcena); if (old === v) return;
  it.f.PotencijalOcena = v; saveItems();
  await queue({ type: 'patch', itemId: it.id, fields: { PotencijalOcena: v } });
  await logEvent('POTENCIJAL', null, it, { Napomena: (old ? old + ' → ' : '') + v });
  render();
}

/* ---------- odsustva ---------- */
async function newAbsence() {
  const V = getSet('vrsteOdsustva');
  const c = await askChoice('Prijavi odsustvo', V.map(v => [v, v, ''])); if (!c) return;
  const od = await askDate('Od kog dana', ymd()); if (!od) return;
  const doo = await askDate('Do kog dana (uključujući)', od); if (!doo) return;
  xAdd('ods', { Title: c, Korisnik: me(), Od: od, Do: doo < od ? od : doo, Vrsta: c, Status: 'prijavljeno' });
  toast('Odsustvo je prijavljeno.'); render();
}

/* ---------- desktop: nedeljni plan ---------- */
function weekStart(s) { const x = new Date(s + 'T12:00:00'), w = (x.getDay() + 6) % 7; x.setDate(x.getDate() - w); return ymd(x); }
function vNedelja() {
  const ws = S.week || weekStart(ymd()), user = S.planUser || komUsers()[0] || me();
  const days = [0, 1, 2, 3, 4, 5].map(i => addDays(ws, i));
  const D = danasData(), pool = D ? D.rows.map(r => r.it).concat(D.ob) : [];
  const col = s => { const P = planOfDay(s, user), hol = isHoliday(s), ab = absentOn(s, user); return `<div class="wcol ${s === ymd() ? 'today' : ''}" data-day="${s}"><div class="wh" data-a="wdaymap" data-v="${s}" style="cursor:pointer" title="Mapa dana">🗺️ ${DOW[new Date(s + 'T12:00:00').getDay()]} ${new Date(s + 'T12:00:00').toLocaleDateString('sr-Latn-RS', { day: 'numeric', month: 'numeric' })}${hol ? ' · praznik' : ''}${ab ? ' · odsutan' : ''}<span class="s"> · ${P.length}</span></div>${P.map((p, i) => { const done = p.f.Status === 'obiđen' || visitedOn(p.f.Title, s, user); const it = itemBySifra(p.f.Title), z = it && ponudaOf(it), zad = z && (z.zadatak || [])[0]; return `<div class="wit ${done ? 'done' : ''}" draggable="true" data-pid="${p.id}"${it ? ` data-a="kupac" data-v="${it.id}" style="cursor:pointer"` : ''}><b>${i + 1}.</b> ${esc(p.f.KupacNaziv || p.f.Title)}${zad ? `<div class="s">🎯 ${esc(zad)}</div>` : ''}${p.f.Napomena ? `<div class="s">📝 ${esc(p.f.Napomena)}</div>` : ''}<button class="wx" data-a="pmenu" data-v="${p.id}">⋯</button></div>`; }).join('')}<div class="wdrop">prevuci kupca ovde</div></div>`; };
  return bar('Plan po nedeljama') + `<main class="main wide">
    <div class="wtop"><button class="btn" data-a="wprev">‹</button><b>${new Date(ws + 'T12:00:00').toLocaleDateString('sr-RS')} – ${new Date(addDays(ws, 5) + 'T12:00:00').toLocaleDateString('sr-RS')}</b><button class="btn" data-a="wnext">›</button><button class="btn" data-a="wtoday">Ova nedelja</button>${isAdmin() ? '<button class="btn" data-a="planod">✕ Isprazni od sutra</button><button class="btn pri" data-a="ponuvoz">📥 Plan iz jezgra</button>' : ''}
      ${komUsers().length > 1 ? `<select data-i="planuser">${komUsers().map(u => `<option value="${u}" ${u === user ? 'selected' : ''}>${esc(nameOf(u))}</option>`).join('')}</select>` : `<span class="s">Komercijalista: ${esc(nameOf(user))}</span>`}</div>
    <div class="wgrid">
      <div class="wside"><div class="fsel srch"><span class="ic">🔍</span><input type="search" data-i="dq" placeholder="Pretraži kupce" value="${esc(S.dq)}"></div>${MAINF.map(fBtn).join('')}
        <div class="s" style="margin:6px 2px">${pool.length ? `Prevuci kupca u dan · ${pool.length}` : 'Izaberi pravac ili pretraži kupce.'}</div>
        <div class="wpool">${pool.slice(0, 150).map(it => `<div class="wit" draggable="true" data-kid="${esc(it.id)}">${esc(it.f.field_1 || it.f.Title)}<div class="s">${esc(it.f.field_4 || '')} · ${klasaOf(it) || '–'}${(() => { const d = dueOf(it); return d ? d.never ? ' · nikad' : d.over > 0 ? ' · kasni ' + d.over + ' d' : '' : ''; })()}</div></div>`).join('')}</div></div>
      <div class="wdays">${days.map(col).join('')}</div>
      ${modOn('mapa') ? `<div class="wmap"><div class="s">Mapa dana: ${days.map(s => `<button class="lnk ${S.mapDay === s ? 'on' : ''}" data-a="mapday" data-v="${s}">${DOW[new Date(s + 'T12:00:00').getDay()].slice(0, 3)}</button>`).join(' ')}</div><div id="map" class="mapbox"></div></div>` : ''}
    </div></main>` + tabs('nedelja');
}
function wireWeek() {
  const user = S.planUser || komUsers()[0] || me();
  document.querySelectorAll('.wit[draggable]').forEach(el => el.addEventListener('dragstart', e => { e.dataTransfer.setData('text/plain', JSON.stringify({ pid: el.dataset.pid, kid: el.dataset.kid })); }));
  document.querySelectorAll('.wcol').forEach(col => {
    col.addEventListener('dragover', e => { e.preventDefault(); col.classList.add('over'); });
    col.addEventListener('dragleave', () => col.classList.remove('over'));
    col.addEventListener('drop', e => {
      e.preventDefault(); col.classList.remove('over');
      let d; try { d = JSON.parse(e.dataTransfer.getData('text/plain')); } catch (x) { return; }
      const day = col.dataset.day, items = [...col.querySelectorAll('.wit')], before = items.find(x => e.clientY < x.getBoundingClientRect().top + x.offsetHeight / 2);
      if (d.kid) { const it = S.items.find(x => String(x.id) === d.kid); if (it) addToPlan([it], day, user); }
      else if (d.pid) {
        const p = S.X.plan.find(x => x.id === d.pid); if (!p) return;
        if (p.f.Datum !== day) { xSet('plan', p, { Datum: day, Redosled: 999, Izmenio: me() }); }
      }
      // redosled po mestu spuštanja
      const P = planOfDay(day, user); const moved = d.pid ? P.find(x => x.id === d.pid) : P[P.length - 1];
      if (moved && before) { const rest = P.filter(x => x !== moved), bi = rest.findIndex(x => x.id === before.dataset.pid); rest.splice(bi < 0 ? rest.length : bi, 0, moved); rest.forEach((x, n) => { if (num(x.f.Redosled) !== n + 1) xSet('plan', x, { Redosled: n + 1, Izmenio: me() }); }); }
      else P.forEach((x, n) => { if (num(x.f.Redosled) !== n + 1) xSet('plan', x, { Redosled: n + 1, Izmenio: me() }); });
      render();
    });
  });
  if (document.getElementById('map')) showMap(S.mapDay || ymd(), user);
}

/* ---------- mapa ---------- */
function loadLeaflet() {
  if (window.L) return Promise.resolve();
  return new Promise((res, rej) => {
    const c = document.createElement('link'); c.rel = 'stylesheet'; c.href = 'https://unpkg.com/leaflet@1.9.4/dist/leaflet.css'; document.head.appendChild(c);
    const s = document.createElement('script'); s.src = 'https://unpkg.com/leaflet@1.9.4/dist/leaflet.js'; s.onload = res; s.onerror = () => rej(new Error('Mapa nije dostupna (nema mreže).')); document.head.appendChild(s);
  });
}
function routeUrl(pts) {
  if (!pts.length) return '';
  const f = p => p.lat + ',' + p.lon, last = pts[pts.length - 1], mid = pts.slice(0, -1).slice(0, 9);
  return `https://www.google.com/maps/dir/?api=1&destination=${f(last)}${mid.length ? '&waypoints=' + encodeURIComponent(mid.map(f).join('|')) : ''}&travelmode=driving`;
}
async function showMap(s, user) {
  const el = document.getElementById('map'); if (!el) return;
  try { await loadLeaflet(); } catch (e) { el.innerHTML = `<div class="empty">${esc(e.message)}</div>`; return; }
  const P = planOfDay(s, user || me()), pts = [];
  const pribl = [];
  for (const [i, p] of P.entries()) {
    const it = itemBySifra(p.f.Title), l = it && parseLoc(it.f.Lokacija), done = p.f.Status === 'obiđen' || visitedOn(p.f.Title, s, user);
    if (l) { pts.push({ ...l, n: i + 1, name: p.f.KupacNaziv, done, pid: p.id }); continue; }
    const t = it && await townPos(it.f.field_4);  // nema GPS: približno, po mestu
    if (t) { const k = pribl.filter(x => x.m === it.f.field_4).length; pribl.push({ lat: t.lat + 0.004 * Math.sin(k * 2.1), lon: t.lon + 0.004 * Math.cos(k * 2.1), n: i + 1, name: p.f.KupacNaziv + ' (približno: ' + it.f.field_4 + ')', m: it.f.field_4, done, pid: p.id }); }
  }
  if (!document.getElementById('map')) return;
  if (S.lmap) { S.lmap.remove(); S.lmap = null; }
  const map = S.lmap = L.map(el).setView(pts.length ? [pts[0].lat, pts[0].lon] : [43.58, 21.33], pts.length ? 11 : 8);
  L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19, attribution: '© OpenStreetMap' }).addTo(map);
  const svi = pts.concat(pribl.map(p => ({ ...p, pr: true }))).sort((a, b) => a.n - b.n);
  S.mapPts = { s, user, svi, P };
  svi.forEach(p => L.marker([p.lat, p.lon], { icon: L.divIcon({ className: 'mnum' + (p.done ? ' done' : '') + (p.pr ? ' pribl' : ''), html: String(p.n), iconSize: [26, 26] }) }).addTo(map).bindPopup(esc(p.n + '. ' + p.name)));
  if (svi.length > 1) { L.polyline(svi.map(p => [p.lat, p.lon]), { weight: 3, opacity: .7 }).addTo(map); map.fitBounds(svi.map(p => [p.lat, p.lon]), { padding: [30, 30] }); }
  else if (svi.length) map.setView([svi[0].lat, svi[0].lon], 12);
  const miss = P.length - svi.length, info = document.getElementById('mapinfo');
  if (info) info.innerHTML = `${svi.length > 2 && (isAdmin() || user === me()) ? '<button class="btn" data-a="mapsort">↻ Složi redosled po putu (od firme)</button> ' : ''}${pts.length ? `<a class="btn pri" href="${esc(routeUrl(pts.filter(p => !p.done)))}" target="_blank" rel="noopener">➤ Otvori rutu u Google mapama</a>` : ''}${pribl.length ? `<p class="s">Sivi brojevi (${pribl.length}) nemaju tačnu lokaciju – stoje približno, u centru mesta. Tačna lokacija se upisuje pri prvoj poseti.</p>` : ''}${miss ? `<p class="s">${miss} kupaca iz plana nije na mapi (nema ni lokaciju ni mesto).</p>` : ''}`;
}
// redosled obilaska: najbliži sledeći od firme (Kruševac), pa 2-opt popravka; kupci bez tačke ostaju na kraju
async function mapSort() {
  const M = S.mapPts; if (!M || M.svi.length < 3) return;
  const d = (a, b) => Math.hypot(a.lat - b.lat, (a.lon - b.lon) * Math.cos(a.lat * Math.PI / 180));
  const FIRMA = { lat: 43.5833, lon: 21.3267 };
  let rest = M.svi.slice(), r = [], cur = FIRMA;
  while (rest.length) { rest.sort((a, b) => d(cur, a) - d(cur, b)); cur = rest.shift(); r.push(cur); }
  const len = x => x.reduce((t, p, i) => t + d(i ? x[i - 1] : FIRMA, p), 0);
  for (let ok = true, k = 0; ok && k < 50; k++) { ok = false;
    for (let i = 0; i < r.length - 1; i++) for (let j = i + 1; j < r.length; j++) { const n = r.slice(0, i).concat(r.slice(i, j + 1).reverse(), r.slice(j + 1)); if (len(n) < len(r) - 1e-9) { r = n; ok = true; } } }
  if (!await askSure('Složiti redosled po putu?', `<p>${r.length} kupaca, od firme ka najbližem sledećem. Kupci bez lokacije ostaju na kraju.</p>`, 'Složi')) return;
  const ids = r.map(p => p.pid), ostali = M.P.filter(p => !ids.includes(p.id));
  ids.concat(ostali.map(p => p.id)).forEach((id, n) => { const p = M.P.find(x => x.id === id); if (p && num(p.f.Redosled) !== n + 1) xSet('plan', p, { Redosled: n + 1, Izmenio: me() }); });
  toast('Redosled je složen po putu.'); render();
}
function vMapa() {
  return bar('Mapa · plan ' + dLabel(S.pday || ymd()) + (S.mapUser && S.mapUser !== me() ? ' · ' + nameOf(S.mapUser) : ''), true) + `<main class="main"><div id="map" class="mapbox tall"></div><div id="mapinfo" style="margin-top:10px"></div></main>`;
}
// postavljanje lokacije kupca čiodom
function vPin() {
  const it = S.cur;
  return bar('Lokacija na mapi', true) + `<main class="main"><p class="s">${esc(it.f.field_1 || '')} · ${esc([it.f.field_3, it.f.field_4].filter(Boolean).join(', '))}</p><p class="s">Pomeri čiodu na ulaz objekta. Lokacija sa mape važi dok je prva poseta ne potvrdi ili ispravi.</p><div id="map" class="mapbox tall"></div></main><div class="foot"><div class="in"><button class="btn pri" data-a="pinsave">Sačuvaj lokaciju</button></div></div>`;
}
async function wirePin() {
  const el = document.getElementById('map'); if (!el) return;
  try { await loadLeaflet(); } catch (e) { el.innerHTML = `<div class="empty">${esc(e.message)}</div>`; return; }
  const it = S.cur, l = parseLoc(it.f.Lokacija);
  let c = l ? [l.lat, l.lon] : null;
  if (!c) { const t = await townPos(it.f.field_4); c = t ? [t.lat, t.lon] : [43.58, 21.33]; }
  if (S.lmap) { S.lmap.remove(); S.lmap = null; }
  const map = S.lmap = L.map(el).setView(c, l ? 17 : 14);
  L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19, attribution: '© OpenStreetMap' }).addTo(map);
  S.pin = L.marker(c, { draggable: true }).addTo(map);
  map.on('click', e => S.pin.setLatLng(e.latlng));
}
async function pinSave() {
  const V0 = S.view;
  const it = S.cur, ll = S.pin.getLatLng(), old = it.f.Lokacija;
  if (!await askSure('Sačuvaj lokaciju', `<p>Lokacija objekta <b>${esc(it.f.field_1 || '')}</b> biće postavljena na mesto čiode.</p>`, 'Da, sačuvaj')) return;
  it.f.Lokacija = `${ll.lat.toFixed(6)}, ${ll.lng.toFixed(6)} (±50 m) mapa`; saveItems();
  await queue({ type: 'patch', itemId: it.id, fields: { Lokacija: it.f.Lokacija } });
  await logEvent('LOKACIJA SA MAPE', { lat: ll.lat, lon: ll.lng, acc: 50 }, it, { Napomena: 'stara: ' + (old || '—') });
  toast('Lokacija je sačuvana.'); backFrom(V0);
}

/* ---------- aktivnost (call centar, admin) ---------- */
function vAktivnost() {
  const ev = LOG().slice().reverse().filter(e => e.t !== 'POTENCIJAL').slice(0, 150);
  const op = S.X.zad.filter(z => z.f.Status !== 'urađen' && z.f.Status !== 'otkazan' && ((z.f.Za || '').toLowerCase() === me() || z.f.Za === role()));
  let lastD = '';
  return bar('Aktivnost') + `<main class="main wide">
    ${op.length ? `<div class="sech"><span>Zadaci za mene · ${op.length}</span></div>${op.map(z => taskHtml(z, true)).join('')}` : ''}
    <div class="sech"><span>Šta se dešava na terenu</span><button class="lnk" data-a="newtask">＋ Zadatak za Petra</button></div>
    ${ev.map(e => { const d = e.v ? ymd(e.v) : ''; const h = d !== lastD ? `<div class="dsep">${dLabel(d)}</div>` : ''; lastD = d; const it = e.s && itemBySifra(e.s); return h + `<div class="hrow" ${it ? `data-a="kupac" data-v="${esc(it.id)}"` : ''}><div class="t">${esc(e.t.toLowerCase())}${e.n ? ' · ' + esc(e.n) : ''}</div><div class="s">${hhmm(e.v)} · ${esc(nameOf(e.k))}${e.u ? ' · ' + e.u + ' m' : ''}</div>${e.m ? `<div class="s2">${esc(e.m)}</div>` : ''}</div>`; }).join('') || '<div class="empty">Još nema aktivnosti.</div>'}
  </main>` + tabs('aktivnost');
}

/* ---------- nadzor (admin) ---------- */
function vNadzor() {
  const s = S.nzDay || ymd(), user = S.planUser || komUsers()[0] || '';
  const ev = LOG().filter(e => e.v && ymd(e.v) === s && (e.k || '').toLowerCase() === user);
  const st = ev.find(e => e.t === 'POČETAK DANA'), en = ev.filter(e => e.t === 'KRAJ DANA').pop();
  const P = S.X.plan.filter(p => p.f.Datum === s && (p.f.Korisnik || '').toLowerCase() === user && p.f.Status !== 'izbačen');
  const pd = P.filter(p => p.f.Status === 'obiđen' || visitedOn(p.f.Title, s, user)).length, pAll = P.filter(p => p.f.Status !== 'prebačen').length + P.filter(p => p.f.Status === 'prebačen').length;
  const vis = ev.filter(e => e.t === 'POČETAK POSETE').length, nog = ev.filter(e => /BEZ GPS/.test(e.m || '')).length;
  const zOpen = S.X.zad.filter(z => z.f.Status === 'otvoren' && ((z.f.Za || '').toLowerCase() === user || z.f.Za === 'kom'));
  const zLate = zOpen.filter(z => z.f.Rok && z.f.Rok < ymd()), zP1 = zOpen.filter(z => num(z.f.Prioritet) === 1);
  // 7 dana
  const wk = [...Array(7)].map((_, i) => addDays(s, -6 + i)).map(d => { const pp = S.X.plan.filter(p => p.f.Datum === d && (p.f.Korisnik || '').toLowerCase() === user && p.f.Status !== 'izbačen'); const ok = pp.filter(p => p.f.Status === 'obiđen' || visitedOn(p.f.Title, d, user)).length; const vv = S.log.filter(e => e.v && ymd(e.v) === d && (e.k || '').toLowerCase() === user && e.t === 'POČETAK POSETE').length; return { d, pp: pp.length, ok, vv }; });
  const ods = S.X.ods.filter(o => o.f.Status === 'prijavljeno');
  return bar('Nadzor') + `<main class="main wide">
    <div class="wtop"><button class="btn" data-a="nzprev">‹</button><b>${new Date(s + 'T12:00:00').toLocaleDateString('sr-Latn-RS', { weekday: 'long', day: 'numeric', month: 'numeric', year: 'numeric' })}</b><button class="btn" data-a="nznext">›</button><button class="btn" data-a="nztoday">Danas</button><span class="s">${esc(nameOf(user))}</span><button class="btn" data-a="nzmail">✉ Izveštaj</button></div>
    ${ods.length ? `<div class="card warnc"><b>Prijavljena odsustva za odobrenje:</b>${ods.map(o => `<div style="display:flex;gap:8px;align-items:center;margin-top:6px"><span class="grow">${esc(nameOf(o.f.Korisnik))} · ${esc(o.f.Vrsta)} · ${fmtDate(o.f.Od)}–${fmtDate(o.f.Do)}</span><button class="btn" data-a="odsok" data-v="${o.id}">Odobri</button><button class="btn" data-a="odsno" data-v="${o.id}">Odbij</button></div>`).join('')}</div>` : ''}
    <div class="sum4"><div class="kpi"><span class="s">Radni dan</span><b>${st ? hhmm(st.v) : '—'}–${en ? hhmm(en.v) : (st ? '…' : '—')}</b></div><div class="kpi"><span class="s">Posete</span><b>${vis}</b></div><div class="kpi"><span class="s">Plan</span><b>${pd}/${pAll}</b></div><div class="kpi"><span class="s">Bez GPS-a</span><b>${nog}</b></div></div>
    <div class="sum4"><div class="kpi"><span class="s">Otvoreni zadaci</span><b>${zOpen.length}</b></div><div class="kpi"><span class="s">Primarni</span><b>${zP1.length}</b></div><div class="kpi"><span class="s">Kasne</span><b class="${zLate.length ? 'late' : ''}">${zLate.length}</b></div><div class="kpi"><span class="s">Beleške</span><b>${ev.filter(e => e.t === 'BELEŠKA').length}</b></div></div>
    ${st && !en && s < ymd() ? '<div class="card warnc">⚠ Dan nije završen.</div>' : ''}
    <h2>Poslednjih 7 dana</h2><div class="card"><table class="tbl"><tr><th>Dan</th><th>Posete</th><th>Plan</th><th>Poštovanje plana</th></tr>${wk.map(w => `<tr><td>${dLabel(w.d)}</td><td>${w.vv}</td><td>${w.ok}/${w.pp}</td><td>${w.pp ? Math.round(w.ok / w.pp * 100) + '%' : '—'}</td></tr>`).join('')}</table></div>
    <h2>Izveštaj dana</h2><div class="card rep">${reportHtml(s, user)}</div>
  </main>` + tabs('nadzor');
}

/* ---------- admin ---------- */
function vAdmin() {
  const mods = getSet('moduli'), users = ['*', ...Object.keys(ROLES)], sab = getSet('sabloni');
  const ta = (k, v, rows = 5) => `<textarea class="dinp" rows="${rows}" data-set="${k}">${esc(v)}</textarea>`;
  const counts = {}; S.X.konk.forEach(k => String(k.f.Konkurenti || '').split(',').map(x => x.trim()).filter(x => x.startsWith('ostali:')).forEach(x => counts[x.slice(7).trim()] = (counts[x.slice(7).trim()] || 0) + 1));
  const atab = `<div class="seg">${[['set', 'Podešavanja'], ['plk', 'Plan za komercijalistu'], ['pot', 'Potencijalni kupci' + (S.POT ? ' · ' + S.POT.r.length : '')]].map(([k, n]) => `<button class="${(S.admT || 'set') === k ? 'on' : ''}" data-a="admt" data-v="${k}">${n}</button>`).join('')}</div>`;
  if (S.admT === 'pot') return bar('Admin') + `<main class="main wide">${atab}${vPot()}</main>` + tabs('admin');
  if (S.admT === 'plk') { if (!S.log || !S.log.length) fetchLog().then(() => { if (S.admT === 'plk') render(); }).catch(() => {}); return bar('Admin') + `<main class="main wide">${atab}${vPlanKom()}</main>` + tabs('admin'); }
  return bar('Admin') + `<main class="main wide">${atab}
    <h2>Moduli po korisniku</h2><p class="s">Kvačica = ekran je uključen. „Svi” važi za one koji nemaju svoje podešavanje.</p>
    <div class="card" style="overflow:auto"><table class="tbl"><tr><th>Korisnik</th>${MODS.map(([, n]) => `<th>${n}</th>`).join('')}</tr>${users.map(u => `<tr><td>${u === '*' ? '<b>Svi</b>' : esc(nameOf(u)) + `<div class="s">${esc(ROLES[u] || '')}</div>`}</td>${MODS.map(([m]) => { const on = u === '*' ? !!(mods['*'] || {})[m] : modOn(m, u); return `<td><input type="checkbox" data-mod="${esc(u)}|${m}" ${on ? 'checked' : ''}></td>`; }).join('')}</tr>`).join('')}</table></div>
    <h2>Sinhronizacija sa BizniSoft-om</h2>
    ${(() => { const sy = getSet('sinhronizacija'), st = S.SY.stanje; const N = { kupci: 'Kupci i jedinice', promet: 'Promet', dokumenta: 'Dokumenta', finansije: 'Finansije', stavke: 'Stavke (šta kupuje)', artikli: 'Artikli, cene, akcije, rabati', zalihe: 'Stanje magacina 400' };
      return bsSyncRow() + `<div class="card" style="overflow:auto"><table class="tbl"><tr><th>Skup</th><th>Na koliko minuta</th><th>Poslednje osvežavanje</th><th>Rezultat</th></tr>${Object.keys(N).map(k => { const x = st && st.skupovi && st.skupovi[k]; return `<tr><td>${N[k]}</td><td><input class="dinp" style="width:90px;margin:0" type="number" min="0" data-sync="${k}" value="${esc(sy[k])}"></td><td>${x ? fmtDate(x.last) + ' ' + hhmm(x.last) : '—'}</td><td class="${x && !x.ok ? 'late' : ''}">${x ? esc(x.poruka || '') : '—'}</td></tr>`; }).join('')}</table>
      <p class="s">0 = isključeno · 1440 = jednom noću. Radno vreme za češće osvežavanje: od <input class="dinp" style="width:60px;display:inline-block;margin:0" type="number" data-sync="od" value="${esc(sy.od)}"> do <input class="dinp" style="width:60px;display:inline-block;margin:0" type="number" data-sync="do" value="${esc(sy.do)}"> h, noćno osvežavanje u <input class="dinp" style="width:60px;display:inline-block;margin:0" type="number" data-sync="nocu" value="${esc(sy.nocu)}"> h. Program na serveru proverava svaki minut; „Osveži iz BizniSoft-a sada” osvežava sve odmah.${st ? ' Server: ' + esc(st.server || '') + ', poslednji rad ' + fmtDate(st.gen) + ' ' + hhmm(st.gen) : ''}</p></div>`; })()}
    <h2>Kontrola cena NK</h2>${kontrolaHtml()}
    <h2>Kupci iz BizniSoft-a</h2>${(() => { const m = kupMissing().length; return `<div class="card">Aplikacija sama dodaje svakog aktivnog kupca iz veleprodaje (atribut 1) koji nije zatvoren. ${m ? `Čeka dodavanje: <b>${m}</b> <button class="btn" data-a="kupimport">Dodaj sada</button>` : 'Svi su dodati.'}</div>`; })()}
    <h2>Poslovne jedinice</h2>${(() => { const K = S.SY.kupci, n = S.items.filter(isPJ).length, m = pjMissing().length; return `<div class="card">U BizniSoft-u: <b>${K ? K.pj.length : '—'}</b> jedinica · u aplikaciji: <b>${n}</b>${m ? ` · nove za dodavanje: <b>${m}</b> <button class="btn" data-a="pjimport">Dodaj nove</button>` : ''}<p class="s">Dodaju se samo jedinice kupaca koji su u aplikaciji. Svaka jedinica ima svoju ličnu kartu, plan i posete; finansije ostaju na centrali.</p></div>`; })()}
    <h2>Šabloni poruka i zadataka</h2><p class="s">Jedan šablon po redu.</p>
    <div class="agrid"><div><div class="sh">Call centar → Petar</div>${ta('sab.op2kom', sab.op2kom.join('\n'))}</div><div><div class="sh">Petar → call centar</div>${ta('sab.kom2op', sab.kom2op.join('\n'))}</div><div><div class="sh">Petar → magacin</div>${ta('sab.kom2mag', sab.kom2mag.join('\n'))}</div><div><div class="sh">Odgovori dodirom</div>${ta('sab.odgovori', sab.odgovori.join('\n'))}</div></div>
    <div class="agrid"><div><div class="sh">Konkurenti</div>${ta('konkurenti', getSet('konkurenti').join('\n'))}${Object.keys(counts).length ? `<div class="s">Ručno upisani: ${Object.entries(counts).sort((a, b) => b[1] - a[1]).map(([k, n]) => esc(k) + ' (' + n + ')').join(', ')}</div>` : ''}</div><div><div class="sh">Razlozi za neobiđene</div>${ta('razlozi', getSet('razlozi').join('\n'))}</div><div><div class="sh">Praznici (GGGG-MM-DD)</div>${ta('praznici', getSet('praznici').join('\n'), 8)}</div><div><div class="sh">Vrste odsustva</div>${ta('vrsteOdsustva', getSet('vrsteOdsustva').join('\n'))}</div></div>
    <div class="agrid"><div><div class="sh">Podsetnik za kraj dana (sat)</div><input class="dinp" data-set="podsetnik" value="${esc(getSet('podsetnik'))}"></div><div><div class="sh">Predlog plana: broj kupaca</div><input class="dinp" type="number" data-set="predlogBroj" value="${esc(getSet('predlogBroj'))}"></div><div><div class="sh">KPI ciljevi (za kasnije)</div>${ta('kpi', JSON.stringify(getSet('kpi'), null, 1), 4)}</div><div><div class="sh">Pragovi potencijala 1–5 (za kasnije)</div>${ta('pragoviPotencijala', JSON.stringify(getSet('pragoviPotencijala'), null, 1), 4)}</div></div>
    <h2>Izdvojeni artikli (preporuka u narudžbini)</h2><p class="s">Šifra artikla po redu; posle šifre može napomena (npr. <i>8252 novo u ponudi</i>). Petar ih vidi prve u kartici Preporuka.</p>
    ${ta('izdvojeno', (getSet('izdvojeno') || []).map(x => typeof x === 'string' ? x : (x.s + (x.n ? ' ' + x.n : ''))).join('\n'))}
    <button class="btn pri" style="width:100%;margin-top:12px" data-a="adminsave">Sačuvaj podešavanja</button>
  </main>` + tabs('admin');
}
/* ---------- potencijalni kupci (spisak sa strane, npr. Coverage.xlsx) – samo admin, za kasnije ---------- */
// fajl Sinhronizacija/potencijalni.json: { gen, izvor, r: [[sifra, naziv, adresa, mesto]] }; učitava se tek kad se otvori tab
const POT_FORME = /\b(D\.?\s?O\.?\s?O\.?|DOO|STR|SZTR|SZR|SUR|TR|PR|AD|ZZ|OD|DP|PREDUZETNIK|RADNJA|ZADRUGA)\b/g;
const potCore = s => norm(s).replace(/[„“"'.,()\-\/]/g, ' ').replace(POT_FORME, ' ').replace(/\b\d+\b/g, ' ').replace(/\s+/g, ' ').trim();
async function potLoad(force) {
  if (DEMO || (S.POT && !force) || S.potBusy) return;
  S.potBusy = true; render();
  try {
    await resolveList();
    const r = await fetch('https://graph.microsoft.com/v1.0/sites/' + S.site + '/drive/root:/Sinhronizacija/potencijalni.json:/content', { headers: { Authorization: 'Bearer ' + await token() } });
    S.POT = r.ok ? await r.json() : { r: [], nema: true };
  } catch (e) { S.POT = { r: [], greska: String(e.message || e) }; }
  S.potBusy = false; S.potIdx = null; render();
}
function potIndex() {
  if (S.potIdx) return S.potIdx;
  const K = (S.SY.kupci && S.SY.kupci.kupci) || [], P = (S.SY.kupci && S.SY.kupci.pj) || [], by = {};
  K.map(k => ({ s: String(k.s), n: k.n, m: k.mesto })).concat(P.map(p => ({ s: p.k + '/' + p.s, n: p.n, m: p.mesto }))).forEach(k => { const m = norm(k.m), c = potCore(k.n); if (c.length >= 3) (by[m] = by[m] || []).push([c, k]); });
  const tc = {}, ter = m => tc[m] !== undefined ? tc[m] : (tc[m] = terenFor(m, null, true) || '');
  S.potIdx = (S.POT.r || []).map(r => {
    const m = norm(r[3]), c = potCore(r[1]);
    const hit = c.length >= 3 ? (by[m] || []).find(([x]) => x === c || (Math.min(x.length, c.length) >= 5 && (x.startsWith(c) || c.startsWith(x)))) : null;
    return { r, t: ter(r[3]), nas: hit ? hit[1] : null, q: norm(r.join(' ')) };
  });
  return S.potIdx;
}
/* ---------- plan za komercijalistu: kupac po kupac (admin) – vlasnik 10.12.2026 ----------
   Predlog kupaca: Sinhronizacija/plan_terena.json iz jezgra (padaju, prestali, zdravi). Odluke i komentari po kupcu
   pamte se u podešavanju 'planKom' (kupac sa „ne ide” se više ne predlaže), nacrt nedelje u 'planNacrt'.
   „Pošalji plan” piše Sinhronizacija/plan_nedelje.json (zadaci i kartica ponude) i upisuje kupce u listu Plan. */
const PK_VRSTA = { pada: ['pada', 'warn'], prestao: ['prestao', 'warn'], zdrav: ['radi dobro', 'ok'], rucno: ['dodat ručno', ''] };
const pkKom = () => getSet('planKom') || {};
function pkNacrt() {
  let n = S.pkN || getSet('planNacrt');
  if (!n || !n.od) { const t = new Date(ymd() + 'T12:00:00'), dd = (8 - t.getDay()) % 7 || 7; n = { od: addDays(ymd(), dd), dani: [] }; }
  for (let i = 0; i < 5; i++) { const d = addDays(n.od, i); if (!n.dani[i] || n.dani[i].datum !== d) n.dani[i] = { datum: d, gradovi: (n.dani[i] && n.dani[i].gradovi) || [], kupci: (n.dani[i] && n.dani[i].datum === d && n.dani[i].kupci) || [] }; }
  n.dani.length = 5; S.pkN = n; return n;
}
function pkSave() { clearTimeout(S.pkT); S.pkT = setTimeout(() => { putSet('planNacrt', S.pkN); flush().catch(() => {}); }, 1200); }
const pkDanTxt = d => { const x = new Date(d + 'T12:00:00'); const w = DOW[x.getDay()]; return w.charAt(0).toUpperCase() + w.slice(1) + ' ' + x.getDate() + '.' + (x.getMonth() + 1) + '.'; };
async function pkLoad(force) {
  if (DEMO || (S.PT && !force) || S.ptBusy) return;
  S.ptBusy = true; render();
  try {
    await resolveList();
    const r = await fetch('https://graph.microsoft.com/v1.0/sites/' + S.site + '/drive/root:/Sinhronizacija/plan_terena.json:/content', { headers: { Authorization: 'Bearer ' + await token() } });
    S.PT = r.ok ? await r.json() : { nema: true };
  } catch (e) { S.PT = { greska: String(e.message || e) }; }
  S.ptBusy = false; S.ptIdx = null; render();
}
function pkIdx() {
  if (S.ptIdx) return S.ptIdx;
  const m = {};
  Object.values((S.PT && S.PT.po_regionu) || {}).forEach(L => L.forEach(k => { m[k.partner] = { ...k }; }));
  ((S.PT && S.PT.zdravi) || []).forEach(z => { if (!m[z.partner]) m[z.partner] = { ...z, vrsta: 'zdrav' }; });
  return (S.ptIdx = m);
}
function pkPoseta(p) {
  const s = String(p); let v = '';
  (S.log || []).forEach(l => { if (l.t === 'POČETAK POSETE' && (String(l.s) === s || String(l.s).startsWith(s + '/')) && l.v > v) v = l.v; });
  return v;
}
const pkN0 = x => Math.round(num(x)).toLocaleString('sr-RS');
const pkDM = d => d ? d.slice(8, 10) + '.' + d.slice(5, 7) + '.' : '';
const pkLow = a => String(a || '').toLowerCase();
// moji predlozi zadataka za kupca (vlasnik ih bira, menja ili dopisuje svoje)
function pkPredlozi(k) {
  const o = [], v = k.vratiti || [], nov = k.predlog_novog || [], kup = k.kupovao || [];
  if (num(k.dospelo) >= 10000) o.push(`Naplata: ${pkN0(k.dospelo)} dospelo${k.kasni_dana ? ', kasni ' + k.kasni_dana + ' dana' : ''} – dogovoriti datum uplate.`);
  if (k.vrsta === 'prestao') {
    o.push(`Saznati zašto je prestao (ništa od ${pkDM(k.poslednja_kupovina)}) i kod koga sada uzima ${kup.slice(0, 2).map(pkLow).join(' i ')}, po kojoj ceni.`);
    if (v.length) o.push(`Ponuditi povratak: ${v.slice(0, 3).map(pkLow).join(', ')}; cilj: prva porudžbina.`);
    o.push('Proveriti da li objekat radi; ako je zatvoren, na kraju posete izabrati „Zatvoren”.');
  } else if (k.vrsta === 'pada') {
    o.push(`Pitati zašto uzima manje nego lane (${(String(k.razlog || '').match(/\(([^)]+)\)/) || ['', ''])[1]}).`);
    if (v.length) o.push(`Vratiti artikle koje je prestao da uzima: ${v.slice(0, 3).map(pkLow).join(', ')}.`);
  }
  if (nov.length) o.push(`Ponuditi nove artikle: ${nov.slice(0, 3).map(pkLow).join(', ')}; cilj: bar jedan nov artikal u sledećoj porudžbini.`);
  const it = itemBySifra(k.partner), b = it && bsKupac(it);
  if (b && !(b.atr || []).some(a => num(a) >= 501 && num(a) <= 530)) o.push('Uraditi audit – kupcu nedostaje segment (tip objekta).');
  o.push('Zapisati šta drži od drugih dobavljača i po kojoj ceni.');
  o.push('Predstaviti artikle sa letka i akcije.');
  return o;
}
function pkKartica(k) {
  const A = S.SY.artikli && S.SY.artikli.art; if (!A) return [];
  const byN = {}; Object.entries(A).forEach(([s, a]) => { byN[norm(a.n)] = s; });
  const out = [], add = (nm, izvor) => { const s = byN[norm(nm)]; if (!s || out.some(x => x.sifra === Number(s)) || out.length >= 6) return; const pr = priceFor(k.partner, 0, s, 'OA'); out.push({ sifra: Number(s), artikal: A[s].n, grupa: A[s].kat || '', vp_cena: pr ? Math.round(pr.base || pr.cena || 0) : 0, izvor }); };
  (k.vratiti || []).forEach(n => add(n, 'prestao da uzima')); (k.predlog_novog || []).forEach(n => add(n, 'slični kupci uzimaju'));
  return out;
}
function pkGradOf(it) { const b = bsKupac(it); return terenOf(it) !== 'Bez terena' ? terenOf(it) : ''; }
function vPlanKom() {
  if (!S.PT) { pkLoad(); return '<div class="empty">Učitavam predlog kupaca iz jezgra…</div>'; }
  if (S.PT.nema || S.PT.greska) return `<div class="card">Predlog kupaca iz jezgra nije stigao (Sinhronizacija/plan_terena.json)${S.PT.greska ? ': ' + esc(S.PT.greska) : ''}.</div>`;
  const N = pkNacrt(), di = S.pkD || 0, D = N.dani[di], KOM = pkKom(), I = pkIdx(), user = komUsers()[0];
  const uPlanu = new Set(); N.dani.forEach((d, i) => d.kupci.forEach(x => uPlanu.add(String(x.p) + '|' + i)));
  const top = `<div class="card"><div class="t">Plan za ${esc(user ? nameOf(user) : 'komercijalistu')} · nedelja od <input type="date" class="dinp" style="display:inline-block;width:auto;margin:0" data-i="pkod" value="${N.od}"></div>
    <div class="s">Predlog iz jezgra od ${fmtDate(S.PT.datum)} · ${esc((S.PT.pravila || []).slice(0, 2).join(' '))}</div></div>
    <div class="seg">${N.dani.map((d, i) => `<button class="${i === di ? 'on' : ''}" data-a="pkd" data-v="${i}">${pkDanTxt(d.datum)}${d.kupci.length ? ' · ' + d.kupci.length : ''}</button>`).join('')}</div>`;
  const gr = `<div class="card"><div class="s">Gradovi za ${pkDanTxt(D.datum)}</div><div class="pong">${D.gradovi.map(g => `<button class="on" data-a="pkgx" data-v="${esc(g)}">${esc(g)} ✕</button>`).join('')}
    <select class="dinp" style="display:inline-block;width:auto;margin:4px 0" data-i="pkg"><option value="">＋ grad</option>${TER.filter(g => !D.gradovi.includes(g)).map(g => `<option>${esc(g)}</option>`).join('')}</select></div></div>`;
  if (!D.gradovi.length) return top + gr + '<div class="empty">Izaberi gradove za ovaj dan, pa se pojavljuju predloženi kupci.</div>';
  const inDay = new Set(D.kupci.map(x => String(x.p)));
  const ruc = D.kupci.filter(x => !I[x.p]).map(x => ({ partner: Number(x.p), naziv: x.naziv || (itemBySifra(x.p) || { f: {} }).f.field_1, mesto: x.mesto || '', grad: '', vrsta: 'rucno' }));
  const cand = Object.values(I).filter(k => D.gradovi.includes(k.grad)).concat(ruc);
  const ord = k => (inDay.has(String(k.partner)) ? 0 : 1) * 1e12 + ({ pada: 1, prestao: 2, zdrav: 3, rucno: 0 }[k.vrsta] || 3) * 1e10 - num(k.dospelo) - num(k.promet_90) / 1000;
  cand.sort((a, b) => ord(a) - ord(b));
  const ne = cand.filter(k => KOM[k.partner] && KOM[k.partner].ne && !inDay.has(String(k.partner))), da = cand.filter(k => !(KOM[k.partner] && KOM[k.partner].ne) || inDay.has(String(k.partner)));
  const card = k => {
    const p = String(k.partner), x = D.kupci.find(y => String(y.p) === p), km = KOM[p], it = itemBySifra(p), vr = PK_VRSTA[k.vrsta] || PK_VRSTA.zdrav;
    const drugi = N.dani.map((d, i) => i !== di && d.kupci.some(y => String(y.p) === p) ? pkDanTxt(d.datum) : '').filter(Boolean);
    const pos = pkPoseta(p), hub = it && isHub(it);
    const info = [k.razlog ? esc(k.razlog) : k.promet_90 ? 'promet 90 dana: ' + pkN0(k.promet_90) : '', num(k.dospelo) ? `<span class="${num(k.dospelo) >= 10000 ? 'late' : ''}">dospelo ${pkN0(k.dospelo)}${k.kasni_dana ? ' (' + k.kasni_dana + ' d)' : ''}</span>` : '', k.poslednja_kupovina ? 'kupio ' + fmtDate(k.poslednja_kupovina) : '', pos ? 'posećen ' + fmtDate(pos) : 'nije posećen'].filter(Boolean).join(' · ');
    return `<div class="card ponart" ${x ? 'style="border-left:4px solid var(--brand)"' : ''}>
      <div class="ponh"><div class="grow"><div class="t">${esc(k.naziv || p)} <span class="badge ${vr[1]}">${vr[0]}</span>${hub ? ' <span class="badge">ima jedinice</span>' : ''}</div><div class="s">${esc(k.mesto || '')} · šifra ${p}</div></div></div>
      <div class="s">${info}</div>
      ${(k.kupovao || []).length ? `<div class="s">Kupovao: ${esc(k.kupovao.slice(0, 4).map(pkLow).join(', '))}</div>` : ''}
      ${km && km.k ? `<div class="pondir">Tvoj komentar: ${esc(km.k)}${km.t ? ' · ' + fmtDate(km.t) : ''}</div>` : ''}
      ${drugi.length ? `<div class="s">Već u planu: ${esc(drugi.join(', '))}</div>` : ''}
      ${x ? `<div class="ponzad">${(x.z || []).map((t, j) => `<div>• ${esc(t)} <button style="border:0;background:none;color:#999;cursor:pointer;padding:0 4px" data-a="pkzx" data-v="${p}|${j}">✕</button></div>`).join('') || '<div class="s">Još nema zadataka – izaberi ispod ili dopiši svoj.</div>'}</div>
        <div class="pong">${pkPredlozi(k).filter(t => !(x.z || []).includes(t)).map(t => `<button data-a="pkz" data-v="${p}|${esc(t)}">＋ ${esc(t)}</button>`).join('')}<button data-a="pkzs" data-v="${p}">✎ Svoj zadatak</button></div>` : ''}
      <div class="pong">${x ? `<button class="on ok" data-a="pkin" data-v="${p}">✓ U planu (ukloni)</button>` : `<button data-a="pkin" data-v="${p}">＋ U plan</button>`}<button data-a="pkne" data-v="${p}">✕ Ne ide</button><button data-a="pkkom" data-v="${p}">✎ Komentar</button></div>
    </div>`;
  };
  const neHtml = ne.length ? `<button class="sec" data-a="pknet">${S.pkNe ? '▾' : '▸'} Ne predlaže se · ${ne.length}</button>${S.pkNe ? ne.map(k => `<div class="row"><div class="grow"><div class="t">${esc(k.naziv)}</div><div class="s">${esc(KOM[k.partner].k || '')}</div></div><button class="btn" data-a="pkvrati" data-v="${k.partner}">Vrati</button></div>`).join('') : ''}` : '';
  const ukupno = N.dani.reduce((a, d) => a + d.kupci.length, 0);
  return top + gr + `<div class="sech"><span>${pkDanTxt(D.datum)}: u planu ${D.kupci.length} · predloženo ${da.length}</span></div>
    <input class="search" type="search" placeholder="Dodaj drugog kupca: naziv ili šifra…" value="${esc(S.pkQ || '')}" data-i="pkq"><div id="pkqres">${pkQList()}</div>
    ${da.map(card).join('')}${neHtml}
    <button class="btn pri" style="width:100%;margin-top:12px" data-a="pksend" ${ukupno ? '' : 'disabled'}>Pošalji plan u aplikaciju (${ukupno} kupaca)</button>`;
}
function pkQList() {
  const q = norm(S.pkQ); if (!q || q.length < 2) return '';
  const L = S.items.filter(it => !isHub(it) && norm((it.f.field_1 || '') + ' ' + it.f.Title + ' ' + (it.f.field_4 || '')).includes(q)).slice(0, 8);
  return L.map(it => `<div class="row" data-a="pkadd" data-v="${esc(it.f.Title)}"><div class="grow"><div class="t">${esc(it.f.field_1 || '')}</div><div class="s">${esc(it.f.field_4 || '')} · ${esc(it.f.Title)}</div></div><b>＋</b></div>`).join('') || '<div class="empty">Nema takvog kupca.</div>';
}
async function pkAct(a, v) {
  const N = pkNacrt(), D = N.dani[S.pkD || 0], KOM = pkKom(), I = pkIdx();
  const [p, ...rest] = String(v || '').split('|'), x = D.kupci.find(y => String(y.p) === p);
  if (a === 'pkd') { S.pkD = Number(v); S.pkQ = ''; render(); return; }
  if (a === 'pkgx') { D.gradovi = D.gradovi.filter(g => g !== v); pkSave(); render(); return; }
  if (a === 'pknet') { S.pkNe = !S.pkNe; render(); return; }
  if (a === 'pkin') {
    if (x) D.kupci = D.kupci.filter(y => y !== x);
    else { let t = p; const it = itemBySifra(p); if (it && isHub(it)) { const J = pjOf(it); const c = await askChoice('Koja jedinica?', J.map(j => [j.f.Title, j.f.field_1 || j.f.Title, j.f.field_3 || ''])); if (!c) return; t = c; } const k = I[p]; D.kupci.push({ p, t, naziv: (k && k.naziv) || (it && it.f.field_1) || '', mesto: (k && k.mesto) || (it && it.f.field_4) || '', z: [] }); }
    pkSave(); render(); return;
  }
  if (a === 'pkadd') { if (!D.kupci.some(y => String(y.p) === String(Number(v) || v))) { const it = itemBySifra(v); const pp = it && it.f.Centrala ? it.f.Centrala : v; D.kupci.push({ p: String(pp), t: v, naziv: it ? it.f.field_1 : v, mesto: it ? it.f.field_4 : '', z: [] }); } S.pkQ = ''; pkSave(); render(); return; }
  if (a === 'pkz' && x) { const t = rest.join('|'); if (!x.z.includes(t)) x.z.push(t); pkSave(); render(); return; }
  if (a === 'pkzx' && x) { x.z.splice(Number(rest[0]), 1); pkSave(); render(); return; }
  if (a === 'pkzs' && x) { const t = String(await askText('Zadatak za komercijalistu', 'npr. pitati za novogodišnje paketiće', '') || '').trim(); if (t) { x.z.push(t); pkSave(); } render(); return; }
  if (a === 'pkne') { const r = String(await askText('Zašto ne ide u plan?', 'npr. uzima kod drugog, sezonski, zatvoren, vodi ga neko drugi', (KOM[p] && KOM[p].k) || '') || '').trim(); if (!r) return; KOM[p] = { ne: true, k: r, ko: me(), t: new Date().toISOString() }; putSet('planKom', KOM); D.kupci = D.kupci.filter(y => String(y.p) !== p); pkSave(); flush().catch(() => {}); render(); return; }
  if (a === 'pkkom') { const r = await askText('Komentar uz kupca (pamti se)', 'razlog, šta znaš o kupcu…', (KOM[p] && KOM[p].k) || ''); if (r === null || r === undefined) return; KOM[p] = { ...(KOM[p] || {}), k: String(r).trim(), ko: me(), t: new Date().toISOString() }; if (!KOM[p].k && !KOM[p].ne) delete KOM[p]; putSet('planKom', KOM); flush().catch(() => {}); render(); return; }
  if (a === 'pkvrati') { if (KOM[p]) { delete KOM[p].ne; putSet('planKom', KOM); flush().catch(() => {}); } render(); return; }
  if (a === 'pksend') return pkPosalji();
}
async function pkPosalji() {
  const N = pkNacrt(), I = pkIdx(), user = komUsers()[0]; if (!user) { toast('Nema komercijaliste u ulogama.'); return; }
  const dani = N.dani.filter(d => d.kupci.length && d.datum >= ymd());
  const bez = dani.reduce((a, d) => a + d.kupci.filter(x => !(x.z || []).length).length, 0);
  if (!await askSure(`Poslati plan za ${nameOf(user)}?`, `<p>${dani.length} dana: ${esc(dani.map(d => pkDanTxt(d.datum) + ' (' + d.kupci.length + ')').join(', '))}.</p>${bez ? `<p class="late">${bez} kupaca nema nijedan zadatak.</p>` : ''}<p class="s">Kupci se upisuju u plan, a zadaci i kartica ponude idu u njegovu aplikaciju. Kupci koji su već u planu tog dana se preskaču.</p>`, 'Pošalji')) return;
  const nd = dani.map(d => ({ dan: pkDanTxt(d.datum), datum: d.datum, gradovi: d.gradovi, kupci: d.kupci.map(x => { const k = I[x.p] || { partner: Number(x.p), naziv: x.naziv, mesto: x.mesto }; return { partner: Number(x.p), naziv: k.naziv || x.naziv, mesto: k.mesto || x.mesto, adresa: k.adresa || '', grad: k.grad || '', vrsta: k.vrsta || 'rucno', razlog: k.razlog || '', poslednja_kupovina: k.poslednja_kupovina || '', dug: k.dug || 0, dospelo: k.dospelo || 0, kasni_dana: k.kasni_dana || 0, kupovao: k.kupovao || [], vratiti: k.vratiti || [], predlog_novog: k.predlog_novog || [], zadatak: x.z || [], kartica: pkKartica(k) }; }) }));
  // zadrži dane iz ranijeg plana koji nisu u ovoj nedelji (npr. sutrašnji dan)
  const old = (S.SY.plan_nedelje && S.SY.plan_nedelje.dani) || [], datumi = new Set(nd.map(d => d.datum));
  const fajl = { datum: ymd(), izvor: 'admin – plan kupac po kupac', po_danu: Math.max(...nd.map(d => d.kupci.length)), dani: old.filter(d => d.datum >= ymd() && !datumi.has(d.datum)).concat(nd).sort((a, b) => a.datum.localeCompare(b.datum)) };
  try {
    await resolveList();
    const r = await fetch('https://graph.microsoft.com/v1.0/sites/' + S.site + '/drive/root:/Sinhronizacija/plan_nedelje.json:/content', { method: 'PUT', headers: { Authorization: 'Bearer ' + await token(), 'Content-Type': 'application/json' }, body: JSON.stringify(fajl) });
    if (!r.ok) throw new Error('SharePoint ' + r.status);
    S.SY.plan_nedelje = fajl;
  } catch (e) { toast('Slanje plana nije uspelo: ' + (e.message || e)); return; }
  let add = 0;
  dani.forEach(d => {
    const its = d.kupci.map(x => itemBySifra(x.t || x.p)).filter(it => it && !isHub(it));
    add += addToPlan(its, d.datum, user).added;
  });
  flush().catch(() => {});
  toast(`Plan poslat. Dodato u plan: ${add}.`); render();
}

function vPot() {
  if (!S.POT) { potLoad(); return '<div class="empty">Učitavam spisak…</div>'; }
  const up = `<label class="btn" style="display:inline-block;margin-top:8px">⇪ Učitaj nov spisak (.json)<input type="file" accept=".json,application/json" data-i="potfile" style="display:none"></label>`;
  if (!S.POT.r.length) return `<div class="card">${S.POT.greska ? 'Greška pri učitavanju: ' + esc(S.POT.greska) : 'Spisak još nije učitan na SharePoint.'}<br>${up}</div>`;
  const I = potIndex(), fl = S.potF || 'svi', tf = S.potT || '', q = norm(S.potQ);
  const tcnt = {}; I.forEach(x => { const k = x.t || 'Van naših terena'; tcnt[k] = (tcnt[k] || 0) + 1; });
  const V = I.filter(x => (fl === 'svi' || (fl === 'nas' ? x.nas : !x.nas)) && (!tf || (x.t || 'Van naših terena') === tf) && (!q || x.q.includes(q)));
  const nNas = I.filter(x => x.nas).length;
  return `<div class="card"><b>${I.length}</b> objekata · izvor ${esc(S.POT.izvor || '')}${S.POT.gen ? ' · ' + fmtDate(S.POT.gen) : ''} · možda već naši: <b>${nNas}</b> <span class="s">(upareno po nazivu i mestu, približno)</span><br>${up}</div>
    <div class="seg">${[['svi', 'Svi'], ['novi', 'Nisu naši · ' + (I.length - nNas)], ['nas', 'Možda naši · ' + nNas]].map(([k, n]) => `<button class="${fl === k ? 'on' : ''}" data-a="potf" data-v="${k}">${n}</button>`).join('')}</div>
    <select class="dinp" data-i="pott"><option value="">Svi tereni</option>${Object.entries(tcnt).sort((a, b) => a[0] === 'Van naših terena' ? 1 : b[0] === 'Van naših terena' ? -1 : a[0].localeCompare(b[0])).map(([k, n]) => `<option value="${esc(k)}" ${tf === k ? 'selected' : ''}>${esc(k)} · ${n}</option>`).join('')}</select>
    <input class="search" type="search" placeholder="Pretraži: naziv, adresa, mesto, šifra…" value="${esc(S.potQ || '')}" data-i="potq">
    <div id="potlist">${potList(V)}</div>`;
}
function potList(V) {
  if (!V) { const I = potIndex(), fl = S.potF || 'svi', tf = S.potT || '', q = norm(S.potQ); V = I.filter(x => (fl === 'svi' || (fl === 'nas' ? x.nas : !x.nas)) && (!tf || (x.t || 'Van naših terena') === tf) && (!q || x.q.includes(q))); }
  return `<div class="sech"><span>Prikazano ${Math.min(V.length, 200)} od ${V.length}</span></div><div class="card" style="overflow:auto"><table class="tbl"><tr><th>Naziv</th><th>Adresa</th><th>Mesto</th><th>Teren</th><th>Naš kupac?</th></tr>${V.slice(0, 200).map(x => `<tr><td>${esc(x.r[1])}<div class="s">${esc(x.r[0])}</div></td><td>${esc(x.r[2])}</td><td>${esc(x.r[3])}</td><td class="s">${esc(x.t || '—')}</td><td>${x.nas ? `<span class="badge ok">možda</span><div class="s">${esc(x.nas.n)} (${esc(x.nas.s)})</div>` : ''}</td></tr>`).join('')}</table></div>${V.length > 200 ? '<div class="empty">Suzi pretragu ili izaberi teren da vidiš ostale.</div>' : ''}`;
}
async function potUpload(file) {
  try {
    const txt = await file.text(), o = JSON.parse(txt);
    if (!o || !Array.isArray(o.r)) { toast('Fajl nije spisak potencijalnih kupaca.'); return; }
    if (!await askSure('Učitaj spisak', `<p>Spisak od <b>${o.r.length}</b> objekata zamenjuje dosadašnji.</p>`, 'Učitaj')) return;
    await resolveList();
    const r = await fetch('https://graph.microsoft.com/v1.0/sites/' + S.site + '/drive/root:/Sinhronizacija/potencijalni.json:/content', { method: 'PUT', headers: { Authorization: 'Bearer ' + await token(), 'Content-Type': 'application/json' }, body: txt });
    if (!r.ok) throw new Error('SharePoint ' + r.status);
    S.POT = o; S.potIdx = null; toast('Spisak je učitan.'); render();
  } catch (e) { toast('Učitavanje nije uspelo: ' + (e.message || e)); }
}
function adminSave() {
  const mods = getSet('moduli');
  document.querySelectorAll('[data-mod]').forEach(c => { const [u, m] = c.dataset.mod.split('|'); mods[u] = mods[u] || {}; mods[u][m] = c.checked ? 1 : 0; });
  putSet('moduli', mods);
  const sy = getSet('sinhronizacija'); document.querySelectorAll('[data-sync]').forEach(i => sy[i.dataset.sync] = Math.max(0, num(i.value))); putSet('sinhronizacija', sy);
  const lines = k => document.querySelector(`[data-set="${k}"]`).value.split('\n').map(x => x.trim()).filter(Boolean);
  const sab = { op2kom: lines('sab.op2kom'), kom2op: lines('sab.kom2op'), kom2mag: lines('sab.kom2mag'), odgovori: lines('sab.odgovori') };
  putSet('sabloni', sab); putSet('konkurenti', lines('konkurenti')); putSet('razlozi', lines('razlozi')); putSet('praznici', lines('praznici')); putSet('vrsteOdsustva', lines('vrsteOdsustva'));
  putSet('podsetnik', document.querySelector('[data-set="podsetnik"]').value.trim() || '17:30');
  putSet('predlogBroj', num(document.querySelector('[data-set="predlogBroj"]').value) || 12);
  putSet('izdvojeno', lines('izdvojeno').map(l => { const m = l.match(/^(\d+)\s*(.*)$/); return m ? { s: m[1], n: m[2].trim() } : null; }).filter(Boolean));
  try { putSet('kpi', JSON.parse(document.querySelector('[data-set="kpi"]').value)); putSet('pragoviPotencijala', JSON.parse(document.querySelector('[data-set="pragoviPotencijala"]').value)); } catch (e) { toast('KPI ili pragovi nisu ispravno napisani; ostalo je sačuvano.'); render(); return; }
  toast('Podešavanja su sačuvana.'); render();
}

/* ---------- podsetnik i jučerašnji dan ---------- */
function reminderDue() {
  if (!isKom() || !dayOn()) return false;
  const [h, m] = String(getSet('podsetnik') || '17:30').split(':').map(Number), n = new Date();
  return n.getHours() * 60 + n.getMinutes() >= h * 60 + (m || 0);
}
const dayOpenOld = () => isKom() && S.day && S.day.date !== new Date().toLocaleDateString('sr-RS') && !S.day.end && S.day.start;
function vJuce() {
  const R = ['zaboravio sam', 'telefon se ugasio', 'nije bilo mreže', 'ostalo'];
  return `<div class="login"><h1>Juče nije završen radni dan</h1><p class="s">Dan je počeo ${fmtDate(S.day.start)} u ${hhmm(S.day.start)}. Pre novog dana zatvori jučerašnji: izaberi razlog.</p>
    <div class="opts">${R.map(r => `<button class="opt ${S.jr === r ? 'on' : ''}" data-a="jr" data-v="${esc(r)}">${esc(r)}</button>`).join('')}</div>
    <button class="btn pri" style="margin-top:14px" data-a="juceok" ${S.jr ? '' : 'disabled'}>Zatvori jučerašnji dan</button></div>`;
}
async function closeYesterday() {
  const old = ymd(S.day.start), when = new Date().toISOString();
  await logEvent('KRAJ DANA', null, null, { Napomena: 'dan zatvoren naknadno (' + S.jr + '), počeo ' + fmtDate(S.day.start) });
  // neobiđeni iz jučerašnjeg plana prelaze na danas
  planOfDay(old).filter(p => p.f.Status !== 'obiđen' && !visitedOn(p.f.Title, old, me())).forEach(p => movePlan(p, ymd(), 'dan nije završen'));
  S.day.end = when; S.jr = ''; saveDay(); render();
}

/* ---------- osvežavanje u pozadini (poruke, zadaci, plan) ---------- */
async function pollX() {
  if (DEMO || !navigator.onLine || document.hidden || !S.account) return;
  const before = unreadCount();
  try { await flush(); await fetchAllX(['por', 'zad', 'plan', 'tik']); } catch (e) { return; }
  const after = unreadCount();
  if (after > before) toast(`📩 Nova poruka (${after})`);
  if (!['audit', 'novi', 'beleska', 'krajposete', 'thread', 'admin', 'pin'].includes(S.view)) { const y = scrollY; render(); scrollTo(0, y); }
  else paintBadge();
}
function paintBadge() { const b = document.querySelector('[data-v=poruke] .tb'); const n = unreadCount(); if (b) b.textContent = n || ''; }
setInterval(pollX, 60000);

async function refresh(manual) {
  if (DEMO) { if (manual) toast('Probni režim.'); return; }
  if (!navigator.onLine) { if (manual) toast('Nema mreže – radiš sa podacima iz telefona.'); return; }
  try {
    if (manual) toast('Osvežavam…');
    await flush();
    const fresh = await fetchAll();
    const pend = await DB.all();
    // zadrži lokalne nove kupce koji još nisu poslati
    const tmp = S.items.filter(x => String(x.id).startsWith('tmp'));
    S.items = fresh.concat(tmp);
    try { await fetchLog(); } catch (e) { console.warn('log', e); }
    try { await fetchAllX(); } catch (e) { console.warn('x', e); }
    try { await syncFetch(); } catch (e) { console.warn('sync', e); }
    // nove poslovne jedinice iz BizniSoft-a dodaje admin ili operater (ne komercijalista), samo kad ništa ne čeka na slanje
    try { if (!TEST() && (isAdmin() || role() === 'op') && !tmp.length && !pend.some(o => o.type === 'create')) { if (getSet('kupAuto')) await kupImport(true); await pjImport(true); if (S.items.some(x => String(x.id).startsWith('tmp'))) flush(); } } catch (e) { console.warn('pj', e); }
    // ponovo primeni izmene koje još čekaju
    pend.filter(o => o.type === 'patch').forEach(o => { const it = S.items.find(x => x.id === o.itemId); if (it) Object.keys(o.fields).forEach(k => { if (!k.includes('@')) it.f[k] = o.fields[k]; }); });
    if (S.cur) S.cur = S.items.find(x => x.id === S.cur.id) || S.cur;
    saveItems();
    if (!['audit', 'novi', 'beleska', 'krajposete', 'thread', 'admin', 'pin'].includes(S.view)) render();
    if (manual) toast('Osveženo: ' + S.items.length + ' kupaca.');
  } catch (e) { console.warn(e); toast('Osvežavanje nije uspelo: ' + String(e.message || e).slice(0, 80)); }
}
// ako je aplikacija zatvorena tokom posete, vrati se pravo na tog kupca
function resumeVisit() {
  if (!S.visit) return false;
  if (!sameDay(S.visit.start)) return false; // stara poseta: zatvara se pri početku dana
  const it = visitItem(); if (!it) return false;
  S.cur = it; go('kartica'); toast('Nastavljaš posetu: ' + S.visit.n); return true;
}
/* ---------- nulovanje: admin postavi znak u Podešavanjima, svaki uređaj jednom obriše svoje lokalne podatke ---------- */
async function checkReset() {
  if (DEMO || !navigator.onLine) return false;
  try {
    await resolveX(); if (!S.XL.pod) return false;
    const j = await g('/sites/' + S.site + '/lists/' + S.XL.pod + '/items?$expand=fields($select=Title,Vrednost)&$top=200');
    const it = j.value.find(x => x.fields.Title === 'nulovanje'), v = it && String(it.fields.Vrednost || '').replace(/"/g, '').trim();
    if (!v || localStorage.getItem('ak_reset_seen') === v) return false;
    const keep = ['ak_towns_v1', 'ak_chats_v1', 'ak_sytag_v1'];
    Object.keys(localStorage).filter(k => k.startsWith('ak_') && !keep.includes(k)).forEach(k => localStorage.removeItem(k));
    for (const o of (await DB.all()) || []) await DB.del(o.id);
    localStorage.setItem('ak_reset_seen', v);
    $app.innerHTML = '<div class="login"><h1>Aplikacija je vraćena na početak</h1><p class="s">Probni podaci su obrisani. Učitavam…</p></div>';
    setTimeout(() => location.reload(), 800);
    return true;
  } catch (e) { console.warn('nulovanje', e); return false; }
}
async function boot() {
  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    // nova verzija aplikacije: odmah je aktiviraj i jednom osveži stranicu (osim usred unosa)
    let reloaded = false;
    navigator.serviceWorker.addEventListener('controllerchange', () => { if (reloaded || ['audit', 'novi', 'beleska', 'krajposete'].includes(S.view)) return; reloaded = true; location.reload(); });
    navigator.serviceWorker.register('sw.js').then(r => { const skip = () => r.waiting && r.waiting.postMessage('skip'); skip(); r.addEventListener('updatefound', () => { const n = r.installing; n && n.addEventListener('statechange', () => { if (n.state === 'installed') skip(); }); }); r.update().catch(() => {}); }).catch(() => {});
  }
  if (DEMO) { S.items = demoItems(); S.view = isKom() ? 'danas' : 'aktivnost'; resumeVisit() || render(); return; }
  try { await initAuth(); } catch (e) { $app.innerHTML = `<div class="login"><h1>Greška pri prijavi</h1><p class="s">${esc(e.message)}</p></div>`; return; }
  if (!S.account) { S.view = 'login'; render(); return; }
  if (await checkReset()) return;
  if (!isKom() && S.view === 'danas') S.view = 'aktivnost';
  navHome();
  await syncLoadCache();
  const cached = loadCached();
  if (cached) { S.items = cached; resumeVisit() || render(); }
  await countPending();
  await refresh(false);
  if (!cached && !S.items.length) render();
}

/* ---------- probni podaci (izmišljeni) ---------- */
function demoItems() {
  const raw = [
    ['10001', 'Zdrava kuća', 'Cara Lazara 12', 'Kruševac', '1.01 KRUŠEVAC', 3360000, 2510000, 'A1', 'GORDANA', 'ZDRAVA HRANA NAMENSKA', 'V PONEDELJAK 1, V PONEDELJAK 3', 'PETAK 2', '+381641112233', 'Jelena Petrović'],
    ['10002', 'Biljna apoteka Neven', 'Vidovdanska 4', 'Kruševac', '1.01 KRUŠEVAC', 1840000, 1020000, 'B1', 'GORDANA', 'BILJNA APOTEKA', 'V UTORAK 1', 'PONEDELJAK 1', '+381652223344', 'Marija Ilić'],
    ['10003', 'Pekara Klas', 'Kosovska 8', 'Kruševac', '1.01 KRUŠEVAC', 920000, 610000, 'C1', 'TAMARA', 'PEKARA', '', '', '+381603334455', ''],
    ['10004', 'Piljara Kod Mire', 'Gradska pijaca', 'Kruševac', '1.01 KRUŠEVAC', 210000, 80000, 'C3', '', '', '', '', '', ''],
    ['10005', 'Zrno', 'Vuka Karadžića 3', 'Trstenik', '1.02 TRSTENIK', 1310000, 990000, 'B2', 'PETAR', 'ZDRAVA HRANA NAMENSKA', 'V SREDA 1, V SREDA 3', 'UTORAK 1, UTORAK 3', '+381631234567', 'Dragan'],
    ['10006', 'Slatki kutak', 'Kneza Miloša 21', 'Kragujevac', '5.04 KRAGUJEVAC', 2200000, 1700000, 'A3', 'GORDANA', 'CANDY SHOP', 'V ČETVRTAK 2', 'SREDA 2', '+381649876543', 'Ana'],
    ['10007', 'Bistro Bašta', 'Obrenovićeva 40', 'Niš', '4.01 NIŠ', 640000, 520000, 'C1', 'MILAN', 'KAFANA / RESTORAN / KAFIĆ SA HRANOM / PICERIJA', '', '', '+381611112222', ''],
    ['10008', 'Market Jabuka', 'Zelena pijaca 19', 'Jagodina', '', 400000, 120000, 'C2', '', 'MEŠOVITA ROBA / TT', '', '', '+381621231231', '']
  ];
  return raw.map((r, i) => ({ id: 'd' + i, f: {
    Title: r[0], field_1: r[1], field_3: r[2], field_4: r[3], field_9: r[4], field_8: r[4] ? '1 CENTAR' : '', field_18: r[5], field_19: r[6], field_12: r[7], field_10: r[8],
    field_14: r[9], field_15: r[10], field_16: r[11], field_5: r[12], field_7: r[13], field_11: 'KUPAC AKTIVAN', field_20: new Date(Date.now() - (i * 9 + 2) * 864e5).toISOString().slice(0, 10),
    AuditTeren: r[4] ? { Value: r[4] } : null, AuditSegment: r[9] && SEG.includes(r[9]) ? r[9] : '', AuditRazvoz: split(r[10]), AuditPozivanje: split(r[11]), StatusNovi: 'aktivan', Obradjeno: i === 2
  } }));
}

boot();
