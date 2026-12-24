'use strict';
/* Aufmaß-App Schreinerei Patrick Weiss
   Projekt -> Ordner (Küche, Flur …) -> Aufmaßblatt mit Maßen, Bildern, Skizzen, Notizen
   - offline: alle Daten in IndexedDB auf dem Tablet
   - Messwerte: Bosch GLM und Solaflex per Web Bluetooth, Nedo als Bluetooth-Tastatur
   - Ablage: je Ordner eine OneNote-Seite im Projekt-Abschnitt des Team-Notizbuchs
   - Abgleich: Tablet und Büro teilen sich die Aufmaße über Dateien im Team „Projekte“ */

const TENANT_DEFAULT = 'adaf1c24-d253-4d9a-9d2a-20398cfda7b3';
const CLIENT_ID = 'e66a957a-e250-40e2-87c3-00ef4971e174'; // Entra-App „Aufmaß Schreinerei Patrick Weiss“, kein Geheimnis
const TEAM_ID = '95bcb7a3-42ef-4c56-98ab-bf52dacac698'; // Team „Projekte“
const TEAM_NOTEBOOK = 'Notizbuch für Projekte';
const ALT_NOTEBOOK = 'Kunden Termine'; // ältere Projekte
const SCOPES = 'Files.ReadWrite.All Notes.ReadWrite.All User.Read offline_access';
const GRAPH = 'https://graph.microsoft.com/v1.0';

// Aufmaßblätter: f = Felder [Schlüssel, Name], ans = Auswahl Anschlag
const BL = {
  raum:      { n: 'Raum',        f: [['L', 'Länge'], ['B', 'Breite'], ['H', 'Höhe']] },
  wand:      { n: 'Wand',        f: [['B', 'Breite'], ['H', 'Höhe']] },
  nische:    { n: 'Nische',      f: [['Bo', 'Breite oben'], ['Bm', 'Breite Mitte'], ['Bu', 'Breite unten'], ['Hl', 'Höhe links'], ['Hm', 'Höhe Mitte'], ['Hr', 'Höhe rechts'], ['T', 'Tiefe']] },
  anschluss: { n: 'Anschlüsse',  f: [['Wx', 'Wasser ab Wand'], ['Wh', 'Wasser Höhe'], ['Ex', 'Herd ab Wand'], ['Sh', 'Steckdose Höhe']] },
  tuer:      { n: 'Innentür',    f: [['B', 'Breite'], ['H', 'Höhe ab OFF'], ['W', 'Wandstärke']], ans: true },
  tuerliste: { n: 'Zimmertüren', f: [] },
  fensterliste: { n: 'Fenster', f: [] },
  fenster:   { n: 'Fenster',     f: [['B', 'Breite'], ['H', 'Höhe'], ['Br', 'Brüstung'], ['Lt', 'Laibung']], ans: true },
  boden:     { n: 'Bodenfläche', f: [['L', 'Länge'], ['B', 'Breite'], ['T', 'Türen abziehen']] },
  frei:      { n: 'Freies Maß',  f: [['M1', 'Maß 1'], ['M2', 'Maß 2'], ['M3', 'Maß 3']] },
};
// Schnelltasten je Ordner; gilt auch für eigene Namen wie „Fenster OG“
const ART = { Küche: ['wand', 'nische', 'anschluss'], Flur: ['wand', 'nische', 'tuerliste'], Fenster: ['fensterliste'], Boden: ['boden', 'raum'], Tür: ['tuerliste'], Bad: ['wand', 'nische', 'anschluss'], Treppe: ['raum'] };
const ALLE = ['raum', 'wand', 'nische', 'tuerliste', 'fensterliste', 'boden'];
// Listen: eine Zeile je POS. Zimmertüren nach Patricks Vorlage „Zimmertüren Aufmaß“, Fenster gleich aufgebaut
const VORN = [['st', 'Stockwerk', ['UG', 'EG', '1 OG', '2 OG', '3 OG', 'DG']], ['ra', 'Raum', ['Wohnen', 'Flur', 'WC', 'Bad', 'Küche', 'Büro', 'Kind 1', 'Kind 2', 'Schlaf', 'HWR', 'Technik', 'Abstell']]];
const LISTE = {
  tuerliste: { ein: 'Tür', aus: 'Ausführung Türen', vor: VORN, mass: [['RB', 'R-Breite'], ['RH', 'R-Höhe'], ['RW', 'R-Wand']],
    nach: [['din', 'DIN', ['Links', 'Rechts']], ['an', 'Anschlag', ['Innen', 'Außen']], ['sl', 'Schließung', ['BB', 'WC', 'PZ', 'NV']]] },
  fensterliste: { ein: 'Fenster', aus: 'Ausführung Fenster', vor: VORN, mass: [['RB', 'R-Breite'], ['RH', 'R-Höhe'], ['BR', 'Brüstung'], ['LT', 'Laibung']],
    nach: [['oe', 'Öffnung', ['DK links', 'DK rechts', '2-flügelig', 'Fest', 'Kipp', 'Fenstertür', 'PSK', 'HST', 'Haustür']], ['so', 'Sonnenschutz', ['Ohne', 'Rollladen', 'Raffstore', 'Textil']], ['fb', 'Fensterbank', ['Innen', 'Außen', 'Beide', 'Keine']]],
    egal: (z, k) => k === 'BR' && ['Fenstertür', 'PSK', 'HST', 'Haustür'].includes(z.w.oe) }, // bodentief: keine Brüstung nötig
};
const EIGENE = ['st', 'ra', 'sl', 'oe', 'so']; // hier sind eigene Werte erlaubt
const neueZeile = vor => ({ id: uid(), v: {}, w: vor ? { st: vor.w.st } : {}, bez: '', info: '', b: [] });
const zeileLeer = z => !Object.keys(z.v).length && !z.bez && !z.info && !z.b.length && !Object.entries(z.w).some(([k, x]) => k !== 'st' && x);
const posStart = (d, e) => { let n = 1; for (const x of d.e) { if (x.id === e.id) break; if (x.t === e.t) n += x.z.length; } return n; }; // POS läuft im Ordner durch
const tasten = n => { const k = Object.keys(ART).find(a => n.toLowerCase().includes(a.toLowerCase())); return k ? ART[k] : ALLE; };

// ---------- Hilfen ----------
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const fmtDate = t => new Date(t).toLocaleDateString('de-DE');
const fmtMM = v => (v == null || v === '' || isNaN(v)) ? '' : String(Math.round(v));
function toast(msg, ms = 2500) { const t = $('#toast'); t.textContent = msg; t.classList.remove('hidden'); clearTimeout(t._h); t._h = setTimeout(() => t.classList.add('hidden'), ms); }
function lsGet(k) { try { return localStorage.getItem(k); } catch { return null; } }
function lsSet(k, v) { try { v == null ? localStorage.removeItem(k) : localStorage.setItem(k, v); } catch {} }
const GERAET = lsGet('geraet') || uid(); lsSet('geraet', GERAET); // wer zuletzt geändert hat, legt auch in OneNote ab

// Text vom Messgerät/Tastatur -> mm
function parseMM(str, unit) {
  if (str == null) return null;
  let s = String(str).trim().toLowerCase();
  if (!s) return null;
  let u = unit || 'auto';
  if (/mm\s*$/.test(s)) u = 'mm'; else if (/cm\s*$/.test(s)) u = 'cm'; else if (/m\s*$/.test(s)) u = 'm';
  s = s.replace(/[^0-9,.\-]/g, '');
  // "1.234,5" -> 1234.5 ; "1,234" -> 1.234
  if (s.includes(',') && s.includes('.')) s = s.replace(/\./g, '').replace(',', '.'); else s = s.replace(',', '.');
  const n = parseFloat(s);
  if (isNaN(n)) return null;
  if (u === 'auto') u = (s.includes('.') && n < 30) ? 'm' : 'mm';
  return u === 'm' ? n * 1000 : u === 'cm' ? n * 10 : n;
}

// Bild = { bg: Foto oder null, shapes: Zeichnung, png: fertiges Bild }; alte Einträge waren nur Foto-Strings
const pic = p => typeof p === 'string' ? { bg: p, shapes: [], png: p } : p;

// Eigenes Eingabefenster statt prompt/confirm. felder: [[Schlüssel, Name, Wert]]; Ergebnis: Objekt oder null
function frage(titel, felder = [], ok = 'Speichern', text = '', art = felder.length ? '' : ' del') {
  return new Promise(res => {
    const d = document.createElement('dialog');
    d.innerHTML = `<form method="dialog"><h2>${esc(titel)}</h2>${text ? `<p>${esc(text)}</p>` : ''}${felder.map(([k, l, v]) => `<label>${esc(l)}<input name="${k}" value="${esc(v)}" autocomplete="off"></label>`).join('')}
      <div class="zeile"><button class="btn${art}" value="ok">${esc(ok)}</button><button class="btn sec" value="" formnovalidate>Abbrechen</button></div></form>`;
    d.onclose = () => { const r = d.returnValue === 'ok' ? Object.fromEntries([...new FormData(d.firstChild)].map(([k, v]) => [k, v.trim()])) : null; d.remove(); res(r); };
    document.body.append(d); d.showModal();
    const i = d.querySelector('input'); if (i) { i.focus(); i.select(); }
  });
}

// ---------- IndexedDB ----------
let _db;
function db() {
  if (_db) return Promise.resolve(_db);
  return new Promise((res, rej) => {
    const r = indexedDB.open('aufmass-neu', 2);
    r.onupgradeneeded = () => {
      const d = r.result, da = n => d.objectStoreNames.contains(n);
      if (!da('kv')) d.createObjectStore('kv');
      if (!da('projekte')) d.createObjectStore('projekte', { keyPath: 'id' });
      if (!da('ordner')) d.createObjectStore('ordner', { keyPath: 'id' }).createIndex('pid', 'pid');
      if (!da('basis')) d.createObjectStore('basis', { keyPath: 'id' }); // zuletzt abgeglichener Stand
      if (!da('marke')) { // hier geändert, noch nicht abgeglichen; vorhandene Aufmaße gehen beim ersten Abgleich mit
        const m = d.createObjectStore('marke', { keyPath: 'id' }), t = r.transaction;
        t.objectStore('ordner').getAllKeys().onsuccess = e => e.target.result.forEach(k => m.put({ id: 'o-' + k, t: 'v1' }));
        t.objectStore('projekte').getAll().onsuccess = e => e.target.result.forEach(q => { if (q.quelle === 'hand') m.put({ id: 'p-' + q.id, t: 'v1' }); });
      }
    };
    r.onblocked = () => toast('Bitte die App in anderen Fenstern schließen', 8000);
    r.onsuccess = () => { _db = r.result; _db.onversionchange = () => { _db.close(); _db = null; }; res(_db); };
    r.onerror = () => rej(r.error);
  });
}
async function tx(stores, mode, fn) {
  const d = await db();
  return new Promise((res, rej) => {
    const t = d.transaction(stores, mode);
    const out = fn(...[].concat(stores).map(s => t.objectStore(s)));
    t.oncomplete = () => res(out instanceof IDBRequest ? out.result : out); t.onerror = t.onabort = () => rej(t.error);
  });
}
const KV = {
  get: k => tx('kv', 'readonly', s => s.get(k)),
  set: (k, v) => tx('kv', 'readwrite', s => s.put(v, k)),
};
let P = [];              // alle Projekte (klein, ohne Inhalte)
const OC = new Map();    // geladene Ordner: genau ein Objekt je Ordner, damit Upload und Bearbeitung sich nicht überschreiben
const marken = new Set(); // noch nicht abgeglichene Dateien
const merke = (id, weg) => { marken.add(id); return { id, t: uid(), ...(weg ? { weg } : {}) }; };
const pSpeichern = p => tx('projekte', 'readwrite', s => s.put(p));
const pGeaendert = p => { p.m = Date.now(); const m = merke('p-' + p.id); bald(); return tx(['projekte', 'marke'], 'readwrite', (s, k) => { s.put(p); if (p.quelle === 'hand') k.put(m); }); };
async function oSpeichern(o) { try { const m = merke('o-' + o.id); await tx(['ordner', 'marke'], 'readwrite', (s, k) => { s.put(o); k.put(m); }); bald(); } catch (e) { toast('Speichern fehlgeschlagen: ' + (e && e.message || 'Speicher voll?'), 8000); throw e; } }
const cache = o => { if (!OC.has(o.id)) OC.set(o.id, o); return OC.get(o.id); };
const ordnerVon = async pid => (await tx('ordner', 'readonly', s => s.index('pid').getAll(pid))).map(cache).filter(o => !o.weg).sort((a, b) => a.created - b.created);
const offen = (o, nurEigene) => o.e.some(e => dran(e, nurEigene)), dran = (e, nurEigene) => e.m !== e.um && !(nurEigene && e.g && e.g !== GERAET);
const nrVon = s => (String(s).match(/(\d{7})\s*$/) || [])[1] || '';

// Datenbank der bisherigen App nur lesen; gibt es sie nicht, wird auch keine angelegt
function alteDaten() {
  return new Promise(res => {
    const r = indexedDB.open('aufmass');
    r.onupgradeneeded = () => r.transaction.abort();
    r.onerror = () => res({ alt: [] });
    r.onsuccess = () => {
      const d = r.result; if (!d.objectStoreNames.contains('aufmass')) { d.close(); return res({ alt: [] }); }
      const t = d.transaction(['aufmass', 'kv']), a = t.objectStore('aufmass').getAll(), s = t.objectStore('kv').get('settings');
      t.oncomplete = () => { d.close(); res({ alt: a.result, settings: s.result }); }; t.onerror = t.onabort = () => { d.close(); res({ alt: [] }); };
    };
  });
}
// Aufmaße aus der bisherigen App übernehmen (altes Projekt -> Projekt, Raum -> Ordner), jedes nur einmal
async function umziehen() {
  const da = (await KV.get('umzug')) || [], roh = await alteDaten(), alt = roh.alt.filter(a => !da.includes(a.id));
  if (roh.settings && !await KV.get('settings')) { Object.assign(settings, roh.settings); await saveSettings(); }
  if (!alt.length) return 0;
  const ps = new Map(), os = new Map(), jetzt = Date.now();
  for (const a of alt.sort((x, y) => x.created - y.created)) {
    const name = (a.projekt ? a.projekt.name : a.projektText) || 'Ohne Projekt';
    if (!ps.has(name)) ps.set(name, P.find(q => nrVon(name) ? q.nr === nrVon(name) : q.name === name));
    if (!ps.get(name)) ps.set(name, { id: uid(), name: name.replace(/\s*\d{7}\s*$/, '') || name, nr: nrVon(name), ort: '', quelle: 'hand', sec: a.projekt ? a.projekt.id : null, team: false, used: a.updated || a.created });
    const p = ps.get(name);
    const ordner = r => { const k = p.id + '|' + (r || 'Aufmaß'); if (!os.has(k)) os.set(k, { id: uid(), pid: p.id, name: r || 'Aufmaß', created: a.created + os.size, e: [] }); return os.get(k); };
    const neu = x => ({ id: uid(), m: jetzt, ...x });
    if (a.notiz) ordner(a.items[0] && a.items[0].raum).e.push(neu({ t: 'notiz', x: a.notiz }));
    for (const it of a.items) {
      const o = ordner(it.raum);
      if (it.type !== 'skizze') o.e.push(neu({ t: it.type, name: it.label, v: { ...it.v }, ans: it.anschlag || '', x: it.notiz || '' }));
      else if (it.notiz) o.e.push(neu({ t: 'notiz', x: it.notiz }));
      for (const f of it.photos || []) o.e.push(neu({ t: 'bild', name: it.label, p: pic(f) }));
    }
  }
  await tx(['projekte', 'ordner', 'kv', 'marke'], 'readwrite', (sp, so, sk, sm) => { ps.forEach(p => { sp.put(p); if (p.quelle === 'hand') sm.put(merke('p-' + p.id)); }); os.forEach(o => { so.put(o); sm.put(merke('o-' + o.id)); }); sk.put([...da, ...alt.map(a => a.id)], 'umzug'); });
  return alt.length;
}

// ---------- Einstellungen ----------
let settings = { name: '', konto: '', unit: 'auto' };
async function loadSettings() { Object.assign(settings, (await KV.get('settings')) || {}); }
async function saveSettings() { await KV.set('settings', settings); }

// ---------- Anmeldung Microsoft (PKCE, ohne Fremdbibliothek) ----------
const auth = { access: null, exp: 0 };
const b64url = buf => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const redirectUri = () => location.origin + location.pathname;
const authority = () => `https://login.microsoftonline.com/${TENANT_DEFAULT}/oauth2/v2.0`;

async function login(still) { // still = ohne Rückfrage erneuern, die Anmeldung gilt bei Microsoft nur 24 Stunden
  if (!navigator.onLine) { toast('Anmelden geht nur mit Internet'); return; }
  const verifier = b64url(crypto.getRandomValues(new Uint8Array(48)));
  const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  const state = uid();
  lsSet('pkce', JSON.stringify({ verifier, state, still: !!still }));
  const p = new URLSearchParams({ client_id: CLIENT_ID, response_type: 'code', redirect_uri: redirectUri(), scope: SCOPES, code_challenge: challenge, code_challenge_method: 'S256', state, prompt: still ? 'none' : 'select_account', ...(settings.konto ? { login_hint: settings.konto } : {}) });
  location.href = `${authority()}/authorize?${p}`;
}
async function tokenRequest(body) {
  const r = await fetch(`${authority()}/token`, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams({ client_id: CLIENT_ID, scope: SCOPES, ...body }) });
  const j = await r.json();
  if (!r.ok) throw Object.assign(new Error(j.error_description || j.error || 'Anmeldung fehlgeschlagen'), { status: r.status });
  auth.access = j.access_token; auth.exp = Date.now() + (j.expires_in - 120) * 1000;
  if (j.refresh_token) await KV.set('refresh', j.refresh_token);
  return auth.access;
}
async function handleRedirect() {
  const q = new URLSearchParams(location.search);
  if (!q.has('code') && !q.has('error')) return;
  history.replaceState(null, '', redirectUri());
  const pk = JSON.parse(lsGet('pkce') || '{}'); lsSet('pkce', null);
  if (q.has('error')) { if (!pk.still) toast('Anmeldung: ' + (q.get('error_description') || q.get('error')), 6000); return; }
  if (pk.state !== q.get('state')) { toast('Anmeldung abgebrochen (state)'); return; }
  try { await tokenRequest({ grant_type: 'authorization_code', code: q.get('code'), redirect_uri: redirectUri(), code_verifier: pk.verifier }); if (!pk.still) toast('Angemeldet');
    const ich = await graph('/me?$select=displayName,userPrincipalName'); settings.konto = ich.userPrincipalName; if (!settings.name) settings.name = ich.displayName; await saveSettings(); }
  catch (e) { toast(e.message, 6000); }
}
async function getToken() {
  if (auth.access && Date.now() < auth.exp) return auth.access;
  const rt = await KV.get('refresh');
  if (!rt) throw new Error('LOGIN');
  try { return await tokenRequest({ grant_type: 'refresh_token', refresh_token: rt }); }
  catch (e) { if (!(e.status >= 400 && e.status < 500 && e.status !== 429)) throw new Error('Kein Netz'); await KV.set('refresh', null); throw new Error('LOGIN'); } // Funkloch meldet nicht ab
}
async function graph(path, opt = {}) {
  const tok = await getToken();
  const r = await fetch(path.startsWith('http') ? path : GRAPH + path, { ...opt, headers: { Authorization: 'Bearer ' + tok, ...(opt.headers || {}) } });
  if (!r.ok) { let m = r.status + ''; try { m += ' ' + (await r.json()).error.message; } catch {} throw new Error('Graph ' + m); }
  return r.status === 204 ? null : r.json();
}

// ---------- Projekte aus OneNote: jeder Abschnitt ist ein WinWorker-Projekt ----------
async function abschnitte(basis, buch) {
  const nb = await graph(`${basis}/onenote/notebooks?$filter=${encodeURIComponent(`displayName eq '${buch}'`)}&$select=id,displayName`);
  if (!nb.value.length) return [];
  let url = `${basis}/onenote/notebooks/${nb.value[0].id}/sections?$select=id,displayName`; const out = [];
  while (url) { const r = await graph(url); out.push(...r.value); url = r['@odata.nextLink']; }
  return out;
}
async function refreshProjects(still) {
  const liste = new Map();
  const dazu = (s, team) => {
    const plus = !s.displayName.includes(' ') && s.displayName.includes('+');
    const name = plus ? s.displayName.replace(/\++/g, ' ') : s.displayName, nr = nrVon(name), k = nr || name, da = liste.get(k);
    if (!da || (da.team === team && da.plus && !plus)) liste.set(k, { sec: s.id, name: name.replace(/\s*\d{7}\s*$/, '') || name, nr, team, plus });
  };
  try {
    (await abschnitte('/groups/' + TEAM_ID, TEAM_NOTEBOOK)).forEach(s => dazu(s, true));
    try { (await abschnitte('/me', ALT_NOTEBOOK)).forEach(s => dazu(s, false)); } catch (e) { if (e.message === 'LOGIN') throw e; } // hat nur Patrick
  } catch (e) { if (!still) toast(e.message === 'LOGIN' ? 'Bitte anmelden (Einstellungen)' : e.message, 5000); return; }
  const neu = [];
  liste.forEach(x => {
    let p = P.find(q => (x.nr && q.nr === x.nr) || q.sec === x.sec || (!x.nr && !q.nr && !q.sec && q.quelle === 'onenote' && q.name === x.name));
    if (!p) { p = { id: uid(), ort: '', quelle: 'onenote', used: 0 }; P.push(p); }
    if (p.quelle === 'onenote') p.name = x.name;
    Object.assign(p, { nr: x.nr || p.nr || '', sec: x.sec, team: x.team }); neu.push(p);
  });
  await tx('projekte', 'readwrite', s => neu.forEach(p => s.put(p)));
  await KV.set('projectsAt', Date.now());
  if (!still) toast(neu.length + ' Projekte geladen');
  malProjekte();
}

// ---------- Messgeräte über Web Bluetooth ----------
// Beide Protokolle am 24.12.2026 an den echten Geräten mitgelesen.
// Bosch GLM 150-27 C: C0 55 10 06 .. .. .. <float32 LE, Meter> ab Byte 7. Byte 3: Bits 2+ = Messart (1 = Einzelmessung).
// Solaflex Rollmeter (Solaflex_RLX_…): Text je Paket. "M 0.354 m B" = laufende Anzeige, "B 1 0.355 m B" = Taste gedrückt.
const GLM_SVC = '02a6c0d0-0451-4000-b000-fb3210111989';
const GLM_CHR = '02a6c0d1-0451-4000-b000-fb3210111989';
const GLM_AUTOSYNC = [0xC0, 0x55, 0x02, 0x01, 0x00, 0x1A];
const SOLA_SVC = '0000fff0-0000-1000-8000-00805f9b34fb';
const SOLA_CHR = '0000fff1-0000-1000-8000-00805f9b34fb';
const METER = { mm: 0.001, cm: 0.01, m: 1, in: 0.0254, ft: 0.3048 };
const laser = { devs: new Map(), log: [] }; // devs: Geräte-ID -> { dev, name, on }
const laserOn = () => [...laser.devs.values()].filter(d => d.on);
function laserLog(s) { laser.log.push(new Date().toLocaleTimeString('de-DE') + '  ' + s); if (laser.log.length > 80) laser.log.shift(); const el = $('#laserlog'); if (el) el.textContent = laser.log.join('\n'); }
const hex = dv => [...new Uint8Array(dv.buffer, dv.byteOffset, dv.byteLength)].map(b => b.toString(16).padStart(2, '0')).join(' ');
function laserState(busy) {
  const b = $('#btnLaser'), on = laserOn();
  b.textContent = busy || (on.length ? on.map(d => d.name).join(' + ') + ' ✓' : 'Messgerät verbinden');
  b.className = 'pill ' + (busy ? 'busy' : on.length ? 'on' : '');
}

async function nurChrome() {
  if (!await frage('Hier geht kein Bluetooth', [], 'Link kopieren', 'Dieses Fenster kann keine Messgeräte verbinden. Öffne die App direkt in Chrome, am Tablet oder am PC:\n' + redirectUri(), '')) return;
  try { await navigator.clipboard.writeText(redirectUri()); toast('Link kopiert – in Chrome einfügen', 4000); } catch { toast('Kopieren ging nicht. Adresse: ' + redirectUri(), 8000); }
}
async function laserConnect(all) {
  if (!navigator.bluetooth) return nurChrome();
  const start = Date.now();
  try {
    const optionalServices = [GLM_SVC, SOLA_SVC];
    const dev = await navigator.bluetooth.requestDevice(all ? { acceptAllDevices: true, optionalServices }
      : { filters: [{ services: [GLM_SVC] }, { namePrefix: 'GLM' }, { namePrefix: 'Bosch' }, { namePrefix: 'Solaflex' }], optionalServices });
    let d = laser.devs.get(dev.id);
    if (!d) {
      d = { dev, name: dev.name || 'Messgerät', on: false }; laser.devs.set(dev.id, d);
      dev.addEventListener('gattserverdisconnected', () => { if (!d.on) return; d.on = false; laserLog(d.name + ' getrennt'); laserState(); laserReconnect(d, 60); });
    }
    if (d.on) { toast(d.name + ' ist schon verbunden'); return; }
    laserLog('Gerät: ' + (dev.name || dev.id));
    for (let i = 1; ; i++) { // der erste Versuch schlägt bei diesen Geräten oft fehl, der zweite klappt
      try { await laserAttach(d, i > 1 ? `verbinde… (${i}. Versuch)` : 'verbinde…'); break; }
      catch (e) { laserLog(`Versuch ${i}: ${e.message}`); if (e.fremd || i >= 5) throw e; await new Promise(r => setTimeout(r, 1200)); }
    }
    toast(d.name + ' verbunden');
  } catch (e) {
    laserState(); laserLog('Fehler: ' + e.name + ' ' + e.message);
    if (e.name !== 'NotFoundError') { frage('Verbindung hat nicht geklappt', [], 'Nochmal', 'Gerät aus- und wieder einschalten und nah ans Tablet halten.\nMeldung: ' + e.message, '').then(r => r && laserConnect(all)); return; }
    if (navigator.bluetooth.getAvailability && !await navigator.bluetooth.getAvailability()) { toast('Bluetooth ist ausgeschaltet – bitte einschalten', 6000); return; }
    if (Date.now() - start < 300) return nurChrome(); // Vorschaufenster brechen die Auswahl sofort selbst ab, so schnell tippt niemand
    if (await frage('Kein Gerät gewählt', [], 'Alle Geräte zeigen', 'War deins nicht in der Liste?\n1. Messgerät einschalten, Bluetooth am Gerät an.\n2. Die alte Aufmaß-App ganz schließen. Ein Gerät, das dort verbunden ist, taucht hier nicht auf.\n3. Der Bosch heißt in der Liste „Unbekanntes Gerät“.', '')) laserConnect(true);
  }
}
function laserAttach(d, text) { // je Gerät nur ein Verbindungsaufbau gleichzeitig, höchstens 15 s
  if (text) laserState(text);
  if (d.lauf) return d.lauf;
  let uhr; const zeit = new Promise((_, nein) => { uhr = setTimeout(() => nein(new Error('Gerät antwortet nicht')), 15000); });
  d.lauf = Promise.race([laserAufbau(d), zeit]).catch(e => { try { d.dev.gatt.disconnect(); } catch {} throw e; }).finally(() => { clearTimeout(uhr); d.lauf = null; });
  return d.lauf;
}
async function laserAufbau(d) {
  const srv = await d.dev.gatt.connect();
  const service = async u => { try { return await srv.getPrimaryService(u); } catch (e) { if (e.name === 'NotFoundError') return null; throw e; } };
  const listen = async (svc, uuid, fn) => {
    const chr = await svc.getCharacteristic(uuid);
    if (d.chr !== chr) chr.addEventListener('characteristicvaluechanged', ev => fn(ev.target.value));
    d.chr = chr; await chr.startNotifications(); return chr;
  };
  let svc;
  if ((svc = await service(GLM_SVC))) {
    d.name = 'Bosch';
    const chr = await listen(svc, GLM_CHR, onLaserData);
    await chr.writeValue(new Uint8Array(GLM_AUTOSYNC));
  } else if ((svc = await service(SOLA_SVC))) {
    d.name = 'Solaflex';
    await listen(svc, SOLA_CHR, onSolaData);
  } else throw Object.assign(new Error('Dieses Gerät kennt die App nicht'), { fremd: true });
  d.on = true; laserLog(d.name + ' verbunden'); laserState();
}
async function laserReconnect(d, tries) {
  for (let i = 0; i < tries && !d.on; i++) { // auch nach dem Einschlafen des Geräts wieder verbinden, etwa 5 Minuten lang
    await new Promise(r => setTimeout(r, i < 5 ? 2000 : 5000));
    if (d.on) return;
    try { await laserAttach(d); } catch (e) { laserLog(d.name + ' Neuverbindung: ' + e.message); laserState(); }
  }
}
function onLaserData(dv) {
  if (dv.byteLength === 4 && dv.getUint8(1) === 0x11) return; // Lebenszeichen alle 1,7 s
  laserLog('Bosch ' + hex(dv));
  if (dv.byteLength < 11 || dv.getUint8(0) !== 0xC0 || dv.getUint8(1) !== 0x55 || dv.getUint8(2) !== 0x10) return;
  const m = dv.getFloat32(7, true);
  if (!(m > 0 && m < 300)) return; // Paket ohne Wert (Laser an)
  if (dv.getUint8(3) >> 2 !== 1) { toast('Bosch steht nicht auf Einzelmessung – Wert nicht übernommen', 5000); return; } // Fläche/Volumen wären keine Länge
  laserLog('Messung ' + (m * 1000).toFixed(1) + ' mm'); applyMeasurement(m * 1000);
}
function onSolaData(dv) {
  const t = new TextDecoder().decode(dv).trim();
  if (!t.startsWith('B ')) return; // laufende Anzeige beim Ausziehen nicht übernehmen
  laserLog('Solaflex ' + t);
  const r = t.match(/^B\s+\S+\s+(\d+(?:\.\d+)?)\s+(\S+)/), f = r && METER[r[2]];
  if (!f) { toast('Solaflex: Wert nicht lesbar (' + t + ')', 5000); return; }
  applyMeasurement(parseFloat(r[1]) * f * 1000);
}

// Messwert -> aktives Feld, danach nächstes leeres Feld bzw. nächste leere Maßlinie
let ziel = null;
const zielDa = () => ziel && document.body.contains(ziel) ? ziel : null;
function aktiv(f) {
  ziel = f || null;
  document.querySelectorAll('.akt').forEach(x => x.classList.remove('akt'));
  if (f) f.closest('.f').classList.add('akt');
}
let letzte = { mm: 0, t: 0 };
function applyMeasurement(mm) {
  if (mm === letzte.mm && Date.now() - letzte.t < 400) return; // dieselbe Meldung doppelt empfangen
  letzte = { mm, t: Date.now() };
  if (document.querySelector('dialog[open]')) { toast('Messung ' + fmtMM(mm) + ' mm nicht übernommen – erst das Fenster schließen', 3500); return; }
  const f = zielDa();
  if (!f) { toast('Messung ' + fmtMM(mm) + ' mm – erst ein Feld oder eine Maßlinie antippen', 3500); return; }
  f.value = fmtMM(mm) + ' mm'; f.dispatchEvent(new Event('change', { bubbles: true })); // Einheit mitgeben, sonst greift die Tastatur-Einstellung
  f.classList.remove('flash'); void f.offsetWidth; f.classList.add('flash');
  weiter(f);
}
function weiter(f) {
  if (f.id === 'skm') { if (sk) sk.naechste(); return; }
  const tl = f.closest('.tl'), alle = [...(tl || document).querySelectorAll(tl ? 'input[data-k]' : '#blatt input[data-k]')], i = alle.indexOf(f);
  const n = alle.slice(i + 1).find(x => !x.value);
  if (n) { aktiv(n); n.closest(tl ? 'td' : '.e').scrollIntoView({ block: 'nearest', inline: 'nearest' }); if (document.activeElement === f || !laserOn().length) n.focus({ preventScroll: true }); }
  else { if (document.activeElement === f) f.blur(); aktiv(null); }
}
// Nedo schreibt wie eine Tastatur: landet im aktiven Feld, auch wenn es nicht angetippt ist
document.addEventListener('keydown', e => {
  if (/^[0-9.,]$/.test(e.key) && zielDa() && !(e.target.closest && e.target.closest('input,textarea,select')) && !document.querySelector('dialog[open]')) { ziel.focus({ preventScroll: true }); ziel.select(); }
});

// ---------- Oberfläche ----------
let p = null, os = [], o = null, sk = null, seite = 'p', tief = 0;
const breit = () => innerWidth > 820;
function vor(s) { // Handy: Spalten nacheinander, Zurück-Taste des Geräts geht eine Ebene hoch
  if ((s === 'sk' || !breit()) && s !== seite) { history.pushState(1, ''); tief++; }
  seite = s; kopf();
}
function zurueck() { if (tief > 0) history.back(); else ebeneHoch(); }
function ebeneHoch() {
  if (sk) { sk.zu(); return; }
  if (seite === 'e') { seite = einVon; malBlatt(); } else if (seite === 'b') { hochladen(o); seite = 'o'; malOrdner(); } else if (seite === 'o') seite = 'p';
  kopf();
}
window.addEventListener('popstate', () => { if (tief > 0) tief--; ebeneHoch(); });
function kopf() {
  document.body.dataset.s = seite;
  $('#title').textContent = seite === 'e' ? 'Einstellungen' : !p || (seite === 'p' && !breit()) ? 'Aufmaß' : p.name + (o && (breit() || seite === 'b') ? ' – ' + o.name : '');
  $('#btnBack').classList.toggle('hidden', !(seite === 'e' || (!breit() && seite !== 'p')));
}

function malProjekte() {
  const q = $('#such').value.trim().toLowerCase();
  const l = P.filter(x => !x.weg && (x.name + ' ' + x.nr + ' ' + x.ort).toLowerCase().includes(q)).sort((a, b) => (b.used || 0) - (a.used || 0) || (b.nr || 0) - (a.nr || 0) || a.name.localeCompare(b.name));
  $('#pl').innerHTML = l.slice(0, 80).map(x => `<button class="z ${p && x.id === p.id ? 'on' : ''}" data-p="${x.id}">${esc(x.name)}<small>${esc([x.nr, x.ort].filter(Boolean).join(', ') || 'ohne Nummer')}</small></button>`).join('')
    + (l.length > 80 ? '<p class="leer">Weitere über die Suche.</p>' : '') + (l.length ? '' : `<p class="leer">${q ? 'Kein Projekt gefunden.' : 'Noch kein Projekt. Leg oben eins an.'}</p>`)
    + (installEvt ? '<div class="neu"><button class="btn sec" id="inst">App installieren</button></div>' : '');
}
const stand = x => (marken.has('o-' + x.id) ? 'nur auf diesem Gerät' : 'abgeglichen') + (x.e.length && !offen(x) ? ', in OneNote' : '');
function malOrdner() {
  if (!p) { $('#ol').innerHTML = '<p class="leer">Wähle ein Projekt.</p>'; return; }
  const alt = $('#oname'), name = alt ? alt.value : '', fokus = alt && document.activeElement === alt;
  $('#ol').innerHTML = `<div class="sph"><h2>Ordner</h2>${p.quelle === 'hand' ? '<button class="x" id="pedit">Projekt ändern</button>' : ''}</div>`
    + os.map(d => `<button class="z ${o && d.id === o.id ? 'on' : ''}" data-o="${d.id}">${esc(d.name)}<small>${d.e.length} ${d.e.length === 1 ? 'Eintrag' : 'Einträge'}, ${stand(d)}</small></button>`).join('')
    + `<div class="neu"><h2>Neuer Ordner</h2><form id="oneu"><input id="oname" placeholder="Eigener Name" aria-label="Name des Ordners" autocomplete="off"><button class="btn">Anlegen</button></form>
       <div class="chips">${Object.keys(ART).map(a => a === 'Tür' ? 'Türen' : a).filter(a => !os.some(d => d.name === a)).map(a => `<button class="chip" data-neu="${a}">${a}</button>`).join('')}</div></div>`;
  if (name) $('#oname').value = name; if (fokus) $('#oname').focus({ preventScroll: true });
}
const linien = b => b.shapes.filter(s => s.t === 'line');
const skText = b => linien(b).filter(s => s.mm != null).map(s => `${s.n} = ${fmtMM(s.mm)}`).join(', ');
const blName = (d, e) => { if (e.name) return e.name; const g = d.e.filter(x => x.t === e.t), n = g.indexOf(e) + 1; return (e.t === 'bild' ? (e.p.bg ? 'Bild' : 'Skizze') : e.t === 'notiz' ? 'Notiz' : BL[e.t].n) + (g.length > 1 ? ' ' + n : ''); };
function hinweise(e) {
  const L = LISTE[e.t];
  if (L) return e.z.filter(z => Object.keys(z.v).length).map(z => [posStart(o, e) + e.z.indexOf(z), L.mass.filter(([k]) => z.v[k] == null && !(L.egal && L.egal(z, k))).map(x => x[1])]).filter(([, f]) => f.length).map(([n, f]) => ['w', `POS ${n}: ${f.join(', ')} fehlt`]);
  const f = BL[e.t].f, v = e.v, out = [];
  const sp = (ks, w) => { const a = ks.map(k => v[k]).filter(Boolean); if (a.length > 1) { const d = Math.max(...a) - Math.min(...a); if (d > 5) out.push(['w', `${w} ${d} mm unterschiedlich, kleinstes Maß ${Math.min(...a)} mm`]); } };
  if (e.t === 'nische') { sp(['Bo', 'Bm', 'Bu'], 'Breite'); sp(['Hl', 'Hm', 'Hr'], 'Höhe'); }
  if ((e.t === 'boden' || e.t === 'raum') && v.L && v.B) out.push(['r', `Fläche ${(v.L * v.B / 1e6).toFixed(2).replace('.', ',')} m², ${e.t === 'boden' ? 'Sockel' : 'Umfang'} ${((2 * (v.L + v.B) - (v.T || 0)) / 1e3).toFixed(2).replace('.', ',')} m`]);
  const fehl = f.filter(([k]) => v[k] == null && !(e.t === 'boden' && k === 'T')).map(x => x[1]);
  if (e.t !== 'frei' && fehl.length && fehl.length < f.length) out.push(['w', 'Fehlt noch: ' + fehl.join(', ')]);
  return out;
}
const hinHtml = e => hinweise(e).map(([a, t]) => `<div class="hin ${a}">${esc(t)}</div>`).join('');
function listeHtml(e) {
  const L = LISTE[e.t], n0 = posStart(o, e), wahl = (z, [k, n, l]) => { const w = z.w[k] || '', alle = [...new Set([...l, ...e.z.map(x => x.w[k]).filter(Boolean)])]; return `<td><select data-w="${k}" aria-label="${n}"><option value="">–</option>${alle.map(x => `<option ${x === w ? 'selected' : ''}>${esc(x)}</option>`).join('')}${EIGENE.includes(k) ? '<option value="+">Eigener…</option>' : ''}</select></td>`; };
  return `<div class="felder kopf"><label class="f">${L.aus}<input data-kf="aus" value="${esc(e.kopf.aus)}"></label><label class="f">Sonder<input data-kf="so" value="${esc(e.kopf.so)}"></label></div>
    <div class="tlr"><table class="tl"><thead><tr><th>POS</th><th>Bezeichnung</th>${L.vor.map(x => `<th>${x[1]}</th>`).join('')}${L.mass.map(x => `<th>${x[1]}</th>`).join('')}${L.nach.map(x => `<th>${x[1]}</th>`).join('')}<th>Info</th><th>Bilder</th><th></th></tr></thead><tbody>
    ${e.z.map((z, i) => `<tr data-r="${z.id}"><td class="pos">${n0 + i}</td><td><input data-tx="bez" aria-label="Bezeichnung" value="${esc(z.bez)}"></td>${L.vor.map(x => wahl(z, x)).join('')}
      ${L.mass.map(([k, n]) => `<td class="f"><input data-k="${k}" inputmode="decimal" autocomplete="off" aria-label="${n}" value="${fmtMM(z.v[k])}"></td>`).join('')}${L.nach.map(x => wahl(z, x)).join('')}
      <td><input data-tx="info" aria-label="Info" value="${esc(z.info)}"></td><td class="bi">${z.b.map(b => `<button data-zb="${b.id}" aria-label="Bild öffnen"><img src="${b.p.png}" alt=""></button>`).join('')}<button class="plus" data-zneub="1">Bild +</button></td><td><button class="x" data-zdel="1" aria-label="${L.ein} löschen">✕</button></td></tr>`).join('')}</tbody></table></div>
    <button class="btn" data-zneu="1">${L.ein === 'Tür' ? 'Nächste' : 'Nächstes'} ${L.ein}</button><div class="hinw">${hinHtml(e)}</div>`;
}
const subText = () => `${esc(p.nr || 'ohne Nummer')}, ${stand(o)}${o.url ? ` · <a href="${esc(o.url)}" target="_blank" rel="noopener">OneNote öffnen</a>` : ''}`;
function malBlatt() {
  aktiv(null); document.body.classList.remove('voll');
  const b = $('#blatt'), l = $('#leiste'); l.innerHTML = '';
  if (!o) { b.innerHTML = p ? `<h1>${esc(p.name)}</h1><p class="leer">${os.length ? 'Wähle einen Ordner.' : 'Noch kein Ordner. Leg einen an, zum Beispiel Küche, oder gib einen eigenen Namen ein.'}</p>` : '<h1>Aufmaß</h1><p class="leer">Wähle ein Projekt oder leg ein neues an.</p>'; return; }
  const liste = o.e.some(e => LISTE[e.t]);
  document.body.classList.toggle('voll', liste && lsGet('voll') !== '0');
  b.innerHTML = `<div class="sph"><h1>${esc(o.name)}</h1>${liste ? `<button class="x nurbreit" id="voll">${lsGet('voll') === '0' ? 'Ganze Breite' : 'Projekte einblenden'}</button>` : ''}<button class="x" id="oedit">Umbenennen</button><button class="x" id="oteil">Teilen</button><button class="x" id="odel">Löschen</button></div><p class="sub" id="sub">${subText()}</p>`
    + (o.e.length ? '' : '<p class="leer">Leeres Blatt. Tippe unten auf ein Aufmaßblatt oder auf Foto und miss los.</p>')
    + o.e.map(e => {
      let c;
      if (e.t === 'notiz') c = `<textarea data-x="1" placeholder="Notiz">${esc(e.x)}</textarea>`;
      else if (e.t === 'bild') c = `<button class="bild" data-bild="1"><img src="${e.p.png}" alt="${esc(blName(o, e))}"><span>Zeichnen und messen</span></button>${skText(e.p) ? `<div class="hin r">${esc(skText(e.p))}</div>` : ''}`;
      else if (LISTE[e.t]) c = listeHtml(e);
      else c = `<div class="felder">${BL[e.t].f.map(([k, n]) => `<label class="f">${n}<span><input data-k="${k}" inputmode="decimal" autocomplete="off" value="${fmtMM(e.v[k])}">mm</span></label>`).join('')}
        ${BL[e.t].ans ? `<label class="f">Anschlag<select data-ans="1"><option value="">–</option>${['links', 'rechts', 'zweiflügelig', 'Schiebetür'].map(x => `<option ${e.ans === x ? 'selected' : ''}>${x}</option>`).join('')}</select></label>` : ''}</div>
        <div class="hinw">${hinHtml(e)}</div><input class="bem" data-x="1" placeholder="Bemerkung" value="${esc(e.x)}">`;
      return `<section class="e" data-e="${e.id}"><div class="k"><input class="nam" data-name="1" aria-label="Bezeichnung" value="${esc(blName(o, e))}"><button class="x" data-del="1">Löschen</button></div>${c}</section>`;
    }).join('');
  l.innerHTML = tasten(o.name).map(t => `<button class="t" data-a="${t}">${BL[t].n}</button>`).join('')
    + `<i></i><label class="t h">Foto<input id="foto" type="file" accept="image/*" capture="environment"></label><label class="t h">Bild laden<input id="galerie" type="file" accept="image/*"></label><button class="t h" data-a="skizze">Skizze</button><button class="t h" data-a="frei">Freies Maß</button><button class="t h" data-a="notiz">Notiz</button>`;
}
async function geaendert(e, d = o) { // Eintrag geändert -> speichern, Stand anzeigen
  if (e) { e.m = Math.max(Date.now(), (e.m || 0) + 1); e.g = GERAET; }
  await oSpeichern(d);
  if (d === o && $('#sub')) $('#sub').innerHTML = subText();
  malOrdner();
}
async function waehleProjekt(id) {
  if (o) hochladen(o);
  p = P.find(x => x.id === id); o = null; os = await ordnerVon(p.id);
  if (breit() && os.length) o = os[0];
  p.used = Date.now(); pSpeichern(p); malProjekte(); malOrdner(); malBlatt(); vor('o');
}
function waehleOrdner(d) { if (o && o !== d) hochladen(o); o = d; malOrdner(); malBlatt(); $('#blatt').scrollTop = 0; vor('b'); }
async function neuerOrdner(name) {
  name = name.trim(); if (!name) { toast('Bitte einen Namen eingeben'); $('#oname').focus(); return; }
  const da = os.find(d => d.name.toLowerCase() === name.toLowerCase()); if (da) return waehleOrdner(da);
  const d = cache({ id: uid(), pid: p.id, name, created: Date.now(), e: [] }); await oSpeichern(d); os.push(d); $('#oname').value = ''; waehleOrdner(d);
}
const zeile = (t, e) => e.z.find(z => z.id === t.closest('tr').dataset.r);
// Bild zu einer POS: Foto, vorhandenes Bild oder leere Skizze
function bildWahl(wo) {
  const dlg = document.createElement('dialog');
  dlg.innerHTML = `<h2>Bild zu POS ${posStart(o, wo.e) + wo.e.z.indexOf(wo.z)}</h2><div class="zeile"><label class="t">Foto<input type="file" accept="image/*" capture="environment"></label><label class="t h">Bild laden<input type="file" accept="image/*"></label><button class="t h" data-leer="1">Skizze</button><button class="btn sec" data-zu="1">Abbrechen</button></div>`;
  dlg.onclose = () => dlg.remove();
  dlg.onclick = ev => { const x = ev.target.dataset; if (x.leer) { dlg.close(); oeffneBild({ p: { bg: null, shapes: [], png: '' } }, false, wo); } else if (x.zu) dlg.close(); };
  dlg.querySelectorAll('input').forEach(i => { i.onchange = async ev => { ev.stopPropagation(); const f = i.files[0]; if (!f) return; dlg.close(); try { const b = await shrink(f); oeffneBild({ p: { bg: b, shapes: [], png: b } }, true, wo); } catch { toast('Bild konnte nicht gelesen werden', 4000); } }; });
  document.body.append(dlg); dlg.showModal();
}
async function neuerEintrag(e) { const x = { id: uid(), x: '', ...e }; o.e.push(x); await geaendert(x); malBlatt(); const el = document.querySelector(`[data-e="${x.id}"]`); el.scrollIntoView({ block: 'nearest' }); return [x, el]; }
async function projektFenster(alt) {
  const r = await frage(alt ? 'Projekt ändern' : 'Neues Projekt', [['name', 'Name', alt ? alt.name : ''], ['nr', 'Projektnummer aus WinWorker (falls bekannt)', alt ? alt.nr : ''], ['ort', 'Ort', alt ? alt.ort : '']]);
  if (!r) return; if (!r.name) { toast('Ohne Namen geht es nicht'); return; }
  const da = r.nr && P.find(x => x.nr === r.nr && x !== alt && !x.weg); if (da) { toast('Diese Nummer gibt es schon: ' + da.name, 4000); if (!alt) waehleProjekt(da.id); return; }
  if (alt) { Object.assign(alt, r); await pGeaendert(alt); malProjekte(); malOrdner(); if (o) malBlatt(); kopf(); return; }
  const n = { id: uid(), ...r, quelle: 'hand', sec: null, team: false, used: Date.now() }; P.push(n); await pGeaendert(n); $('#such').value = ''; waehleProjekt(n.id);
}

document.addEventListener('click', async ev => {
  const t = ev.target.closest('button'); if (!t) return; const D = t.dataset;
  const e = o && t.closest('.e') && o.e.find(x => x.id === t.closest('.e').dataset.e);
  if (D.p) waehleProjekt(D.p);
  else if (D.o) waehleOrdner(os.find(d => d.id === D.o));
  else if (D.neu) neuerOrdner(D.neu);
  else if (t.id === 'pneu') projektFenster();
  else if (t.id === 'pedit') projektFenster(p);
  else if (t.id === 'inst') { const i = installEvt; installEvt = null; i.prompt(); await i.userChoice; malProjekte(); }
  else if (D.a === 'skizze') oeffneBild({ t: 'bild', p: { bg: null, shapes: [], png: '' } });
  else if (D.a === 'notiz') { const [, el] = await neuerEintrag({ t: 'notiz' }); el.querySelector('textarea').focus(); }
  else if (D.a) { const [, el] = await neuerEintrag(LISTE[D.a] ? { t: D.a, kopf: { aus: '', so: '' }, z: [neueZeile()] } : { t: D.a, v: {}, ans: '' }); const f = el.querySelector('input[data-k]'); aktiv(f); if (!laserOn().length) f.focus({ preventScroll: true }); }
  else if (D.bild) oeffneBild(e);
  else if (t.id === 'voll') { lsSet('voll', lsGet('voll') === '0' ? null : '0'); malBlatt(); }
  else if (D.zneu) { const z = neueZeile(e.z[e.z.length - 1]); e.z.push(z); await geaendert(e); malBlatt(); const f = document.querySelector(`[data-r="${z.id}"] input[data-k]`); aktiv(f); f.closest('tr').scrollIntoView({ block: 'center' }); if (!laserOn().length) f.focus({ preventScroll: true }); }
  else if (D.zdel) { const z = zeile(t, e), n = posStart(o, e) + e.z.indexOf(z); if (zeileLeer(z) || await frage(`POS ${n} löschen?`, [], 'Löschen', 'Maße und Bilder dieser POS gehen verloren. Die folgenden rücken auf.')) { e.z.splice(e.z.indexOf(z), 1); await geaendert(e); malBlatt(); } }
  else if (D.zb) { const z = zeile(t, e); oeffneBild(z.b.find(b => b.id === D.zb), false, { e, z }); }
  else if (D.zneub) bildWahl({ e, z: zeile(t, e) });
  else if (D.del) { if (await frage(blName(o, e) + ' löschen?', [], 'Löschen', e.um ? 'In OneNote bleibt der Eintrag stehen.' : 'Das lässt sich nicht rückgängig machen.')) { o.e.splice(o.e.indexOf(e), 1); await geaendert(null); malBlatt(); } }
  else if (t.id === 'oedit') { const r = await frage('Ordner umbenennen', [['name', 'Name', o.name]]); if (r && r.name) { o.name = r.name; await geaendert(null); malBlatt(); kopf(); } }
  else if (t.id === 'odel') { if (await frage(`Ordner „${o.name}“ löschen?`, [], 'Löschen', `${o.e.length} Einträge werden auf allen Geräten gelöscht. Das lässt sich nicht rückgängig machen.`)) { const d = o; d.weg = true; const mk = merke('o-' + d.id, true); await tx(['ordner', 'marke'], 'readwrite', (s, k) => { s.delete(d.id); k.put(mk); }); bald(); os = os.filter(x => x !== d); o = null; malOrdner(); malBlatt(); if (!breit()) zurueck(); else kopf(); } }
  else if (t.id === 'oteil') teilen();
});
document.addEventListener('submit', ev => { if (ev.target.id === 'oneu') { ev.preventDefault(); neuerOrdner($('#oname').value); } });
const imBlatt = ev => { const s = ev.target.closest && ev.target.closest('#blatt .e'); return s && o && o.e.find(x => x.id === s.dataset.e); };
document.addEventListener('focusin', ev => { if (ev.target.matches('#blatt input[data-k]')) aktiv(ev.target); });
document.addEventListener('keydown', ev => { if (ev.key === 'Enter' && ev.target.matches('#blatt input[data-k]')) { ev.preventDefault(); ev.target.dispatchEvent(new Event('change', { bubbles: true })); weiter(ev.target); } });
document.addEventListener('change', async ev => {
  const t = ev.target, D = t.dataset;
  if (t.id === 'foto' || t.id === 'galerie') { const f = t.files[0]; t.value = ''; if (!f) return; try { const d = await shrink(f); oeffneBild({ t: 'bild', p: { bg: d, shapes: [], png: d } }, true); } catch { toast('Bild konnte nicht gelesen werden', 4000); } return; }
  const e = imBlatt(ev); if (!e) return;
  if (LISTE[e.t] && !D.name) {
    if (D.kf) e.kopf[D.kf] = t.value.trim();
    else {
      const z = zeile(t, e);
      if (D.k) { if (t.value === fmtMM(z.v[D.k])) return; const mm = parseMM(t.value, settings.unit); if (mm == null) delete z.v[D.k]; else z.v[D.k] = Math.round(mm); t.value = fmtMM(z.v[D.k]); }
      else if (D.tx) z[D.tx] = t.value.trim();
      else if (D.w) {
        if (t.value === '+') { const r = await frage(D.w === 'ra' ? 'Eigener Raum' : 'Eigener Wert', [['x', 'Name', '']], 'Übernehmen'); if (r && r.x) z.w[D.w] = r.x; await geaendert(e); malBlatt(); return; }
        z.w[D.w] = t.value;
      }
      t.closest('.e').querySelector('.hinw').innerHTML = hinHtml(e);
    }
    return geaendert(e);
  }
  if (D.k) {
    if (t.value === fmtMM(e.v[D.k])) return; // unverändert, nicht erneut umrechnen
    const mm = parseMM(t.value, settings.unit); if (mm == null) delete e.v[D.k]; else e.v[D.k] = Math.round(mm);
    t.value = fmtMM(e.v[D.k]); t.closest('.e').querySelector('.hinw').innerHTML = hinHtml(e);
  } else if (D.ans) e.ans = t.value; else if (D.x) e.x = t.value; else if (D.name) e.name = t.value.trim(); else return;
  geaendert(e);
});

// ---------- Bild und Skizze: Maßlinien ziehen, dann messen ----------
const COLORS = ['#d32f2f', '#111111', '#1565c0', '#ffffff'];
async function oeffneBild(e, sofortSichern, wo) { // wo = { e: Liste, z: Zeile } bei Bildern zu einer POS
  const d = o; // Ordner festhalten
  const wohin = wo ? wo.z.b : d.e, traeger = wo ? wo.e : e;
  if (!wohin.includes(e)) { e.id = uid(); if (!wo) e.x = ''; if (sofortSichern) { wohin.push(e); await geaendert(traeger, d); malBlatt(); } }
  const bild = { bg: e.p.bg, shapes: JSON.parse(JSON.stringify(e.p.shapes)) };
  const box = document.createElement('section'); box.id = 'sk';
  box.innerHTML = `<div class="skt">
      <button class="t h" data-w="line">Maßlinie</button><button class="t h" data-w="edit">Verschieben</button><button class="t h" data-w="pen">Stift</button><button class="t h" data-w="rect">Rechteck</button><button class="t h" data-w="text">Text</button><i></i>
      ${COLORS.map((c, i) => `<button class="sw" data-c="${c}" style="background:${c}" aria-label="Farbe ${['Rot', 'Schwarz', 'Blau', 'Weiß'][i]}"></button>`).join('')}<i></i><button class="t h" id="undo">Rückgängig</button></div>
    <div class="skf"><canvas></canvas></div>
    <div class="skb"><label class="f"><b id="selname"></b><span><input id="skm" inputmode="decimal" autocomplete="off" placeholder="–">mm</span></label>
      <button class="btn del" id="seldel">Löschen</button>${wo ? '<button class="btn del" id="skdel">Bild löschen</button>' : ''}<button class="btn sec" id="skx">Verwerfen</button><button class="btn" id="skok">Fertig</button></div>`;
  document.body.append(box);
  const cv = box.querySelector('canvas'), ctx = cv.getContext('2d'), inp = box.querySelector('#skm');
  const bg = bild.bg ? await new Promise(r => { const im = new Image(); im.onload = () => r(im); im.onerror = () => r(null); im.src = bild.bg; }) : null;
  cv.width = bg ? bg.width : 1600; cv.height = bg ? bg.height : 1000;
  const gr = Math.max(cv.width, cv.height), lw = Math.max(3, gr / 380), fs = Math.max(24, gr / 46);
  const k = () => cv.width / (cv.getBoundingClientRect().width || cv.width); // Bildpunkte je Bildschirmpunkt
  let werkzeug = 'line', farbe = COLORS[0], sel = -1, griff = false, cur = null, zug = null, pid = null, neu = false;
  const hist = [], merken = () => { hist.push(JSON.stringify(bild.shapes)); if (hist.length > 60) hist.shift(); neu = true; }; // für Rückgängig
  const waehleW = w => { werkzeug = w; box.querySelectorAll('[data-w]').forEach(b => b.classList.toggle('on', b.dataset.w === w)); };
  const waehleF = c => { farbe = c; box.querySelectorAll('[data-c]').forEach(b => b.classList.toggle('on', b.dataset.c === c)); };
  const buchstabe = () => { const da = new Set(linien(bild).map(s => s.n)); for (let i = 0; ; i++) { const n = i < 26 ? String.fromCharCode(65 + i) : 'L' + (i + 1); if (!da.has(n)) return n; } };

  function strich(s, hi) { // weißer bzw. dunkler Rand, damit Linien auf jedem Foto lesbar sind
    const zug = () => {
      ctx.beginPath();
      if (s.t === 'pen') s.pts.forEach((q, j) => j ? ctx.lineTo(q[0], q[1]) : ctx.moveTo(q[0], q[1]));
      else if (s.t === 'rect') ctx.rect(Math.min(s.a[0], s.b[0]), Math.min(s.a[1], s.b[1]), Math.abs(s.b[0] - s.a[0]), Math.abs(s.b[1] - s.a[1]));
      else { ctx.moveTo(...s.a); ctx.lineTo(...s.b); const w = Math.atan2(s.b[1] - s.a[1], s.b[0] - s.a[0]) + Math.PI / 2, t = Math.min(fs * 0.55, Math.max(fs * 0.22, Math.hypot(s.b[0] - s.a[0], s.b[1] - s.a[1]) * 0.4)); [s.a, s.b].forEach(q => { ctx.moveTo(q[0] - Math.cos(w) * t, q[1] - Math.sin(w) * t); ctx.lineTo(q[0] + Math.cos(w) * t, q[1] + Math.sin(w) * t); }); }
      ctx.stroke();
    };
    ctx.lineCap = ctx.lineJoin = 'round';
    if (bg || s.c === '#ffffff') { ctx.strokeStyle = s.c === '#ffffff' ? '#444' : 'rgba(255,255,255,.85)'; ctx.lineWidth = lw * 2.1; zug(); }
    ctx.strokeStyle = hi ? '#80BD01' : s.c; ctx.lineWidth = hi ? lw * 2 : lw; zug();
  }
  function schildBox(s) { // Lage der Beschriftung; s.l = von Hand verschoben
    let w = Math.atan2(s.b[1] - s.a[1], s.b[0] - s.a[0]); if (w > Math.PI / 2 + 0.01) w -= Math.PI; else if (w < -Math.PI / 2 + 0.01) w += Math.PI; if (Math.abs(w - Math.PI / 2) < 0.02) w -= Math.PI;
    const text = s.n + ' = ' + (s.mm != null ? fmtMM(s.mm) : '?'), l = s.l || [0, 0]; ctx.font = `bold ${fs}px Arial`;
    return { w, text, b: ctx.measureText(text).width + fs * 0.5, h: fs * 1.2, x: (s.a[0] + s.b[0]) / 2 + l[0] + Math.sin(w) * fs * 1.25, y: (s.a[1] + s.b[1]) / 2 + l[1] - Math.cos(w) * fs * 1.25 };
  }
  function schild(s, hi) {
    const m = schildBox(s); ctx.save(); ctx.translate(m.x, m.y); ctx.rotate(m.w);
    ctx.fillStyle = hi ? 'rgba(214,240,150,.6)' : s.c === '#ffffff' ? 'rgba(0,0,0,.35)' : 'rgba(255,255,255,.35)'; ctx.fillRect(-m.b / 2, -m.h / 2, m.b, m.h);
    ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.lineJoin = 'round'; ctx.lineWidth = fs / 5; // heller Rand um die Zahl statt deckender Fläche
    ctx.strokeStyle = s.c === '#ffffff' ? '#333' : '#fff'; ctx.strokeText(m.text, 0, 0); ctx.fillStyle = s.c; ctx.fillText(m.text, 0, 0); ctx.restore();
  }
  function malen(fertig) {
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
    if (bg) ctx.drawImage(bg, 0, 0);
    else { ctx.strokeStyle = '#e3e6dc'; ctx.lineWidth = 1; ctx.beginPath(); for (let x = 50; x < cv.width; x += 50) { ctx.moveTo(x, 0); ctx.lineTo(x, cv.height); } for (let y = 50; y < cv.height; y += 50) { ctx.moveTo(0, y); ctx.lineTo(cv.width, y); } ctx.stroke(); }
    const alle = cur ? [...bild.shapes, cur] : bild.shapes;
    alle.forEach((s, i) => { if (s.t === 'text') { ctx.font = `bold ${fs}px Arial`; ctx.textBaseline = 'middle'; ctx.textAlign = 'left'; ctx.lineWidth = fs / 5; ctx.lineJoin = 'round'; ctx.strokeStyle = s.c === '#ffffff' ? '#444' : '#fff'; ctx.strokeText(s.s, ...s.p); ctx.fillStyle = s.c; ctx.fillText(s.s, ...s.p); } else strich(s, !fertig && i === sel); });
    alle.forEach((s, i) => { if (s.t === 'line') schild(s, !fertig && i === sel); });
    const g = bild.shapes[sel]; if (!fertig && !cur && g && g.a && (griff || werkzeug === 'edit')) [g.a, g.b].forEach(q => { ctx.beginPath(); ctx.arc(q[0], q[1], 10 * k(), 0, 7); ctx.fillStyle = 'rgba(255,255,255,.55)'; ctx.fill(); ctx.strokeStyle = '#4f7500'; ctx.lineWidth = 3 * k(); ctx.stroke(); });
  }
  function waehle(i, g = false, fokus = true) { // g = Griffe zeigen: Enden, Linie und Beschriftung lassen sich ziehen
    const s = bild.shapes[i], linie = !!s && s.t === 'line'; sel = s ? i : -1; griff = g && !!s;
    box.querySelector('#selname').textContent = linie ? `Maß ${s.n}: ${griff ? 'messen, eintippen oder an den Punkten ziehen' : 'jetzt messen oder eintippen'}` : s ? 'Ziehen zum Verschieben' : werkzeug === 'edit' ? 'Linie, Zahl oder Endpunkt ziehen' : 'Maßlinie ziehen oder antippen, dann messen';
    inp.value = linie ? fmtMM(s.mm) : ''; inp.disabled = !linie; box.querySelector('#seldel').disabled = !s;
    aktiv(linie ? inp : null); if (linie && fokus && !laserOn().length) inp.focus({ preventScroll: true }); malen();
  }
  const pt = ev => { const r = cv.getBoundingClientRect(); return [(ev.clientX - r.left) * cv.width / r.width, (ev.clientY - r.top) * cv.height / r.height]; };
  const abst = (q, a, b) => { const dx = b[0] - a[0], dy = b[1] - a[1], t = Math.max(0, Math.min(1, ((q[0] - a[0]) * dx + (q[1] - a[1]) * dy) / (dx * dx + dy * dy || 1))); return Math.hypot(q[0] - a[0] - t * dx, q[1] - a[1] - t * dy); };
  const abstand = (s, q) => {
    if (s.t === 'line') return abst(q, s.a, s.b);
    if (s.t === 'rect') { const [a, c] = [s.a, s.b], e = [a, [c[0], a[1]], c, [a[0], c[1]]]; return Math.min(...e.map((x, i) => abst(q, x, e[(i + 1) % 4]))); }
    if (s.t === 'pen') return Math.min(...s.pts.slice(1).map((x, i) => abst(q, s.pts[i], x)));
    ctx.font = `bold ${fs}px Arial`; const b = ctx.measureText(s.s).width; return Math.hypot(Math.max(s.p[0] - q[0], 0, q[0] - s.p[0] - b), Math.max(Math.abs(q[1] - s.p[1]) - fs / 2, 0));
  };
  const inSchild = (s, q) => { if (s.t !== 'line') return false; const m = schildBox(s), x = q[0] - m.x, y = q[1] - m.y, c = Math.cos(m.w), n = Math.sin(m.w); return Math.abs(x * c + y * n) <= m.b / 2 && Math.abs(y * c - x * n) <= m.h / 2; };
  function treffer(q, nur, alles, r = 24 * k()) { // -> { i, teil }: a/b = Endpunkt, schild = Beschriftung, ganz = alles
    const kand = bild.shapes.map((s, i) => i).filter(i => nur == null ? alles || bild.shapes[i].t === 'line' : i === nur);
    const ende = i => { const s = bild.shapes[i]; if (!s.a) return null; const da = Math.hypot(q[0] - s.a[0], q[1] - s.a[1]), db = Math.hypot(q[0] - s.b[0], q[1] - s.b[1]); return Math.min(da, db) <= r && Math.min(da, db) < Math.max(da, db) * 0.55 ? (da < db ? 'a' : 'b') : null; };
    const zahl = [...kand].reverse().find(i => inSchild(bild.shapes[i], q)); if (zahl != null && !(sel === zahl && ende(zahl) && abstand(bild.shapes[zahl], q) < fs * 0.5)) return { i: zahl, teil: 'schild' };
    if (kand.includes(sel) && ende(sel)) return { i: sel, teil: ende(sel) };
    let best = null, bd = r; kand.forEach(i => { const x = abstand(bild.shapes[i], q); if (x <= bd) { bd = x; best = i; } });
    return best == null ? null : { i: best, teil: ende(best) || 'ganz' };
  }
  cv.onpointerdown = async ev => {
    ev.preventDefault(); if (cur || zug) return; const q = pt(ev);
    if (werkzeug === 'text') { const r = await frage('Text einfügen', [['s', 'Text', '']], 'Einfügen'); if (r && r.s) { merken(); bild.shapes.push({ t: 'text', p: q, s: r.s, c: farbe }); malen(); } return; }
    pid = ev.pointerId; try { cv.setPointerCapture(pid); } catch {}
    const g = werkzeug === 'edit' ? treffer(q, null, true) : werkzeug === 'line' ? (griff && sel >= 0 && treffer(q, sel)) || treffer(q, null, false, 16 * k()) : null; // auf einer Linie angesetzt = diese Linie anfassen, nie neu zeichnen
    if (g) { zug = { ...g, q, alt: JSON.parse(JSON.stringify(bild.shapes[g.i])), los: false }; return; }
    if (werkzeug === 'edit') { waehle(-1); return; }
    cur = werkzeug === 'pen' ? { t: 'pen', pts: [q], c: farbe } : { t: werkzeug, a: q, b: q, c: farbe, ...(werkzeug === 'line' ? { n: buchstabe(), mm: null } : {}) };
  };
  cv.onpointermove = ev => {
    if (ev.pointerId !== pid) return; const q = pt(ev);
    if (zug) {
      const dx = q[0] - zug.q[0], dy = q[1] - zug.q[1], s = bild.shapes[zug.i], a = zug.alt, plus = p => [p[0] + dx, p[1] + dy];
      if (!zug.los) { if (Math.hypot(dx, dy) < 8 * k()) return; merken(); zug.los = true; if (sel !== zug.i || !griff) waehle(zug.i, true, false); }
      if (zug.teil === 'schild') s.l = plus(a.l || [0, 0]);
      else if (zug.teil === 'ganz') { if (a.pts) s.pts = a.pts.map(plus); else if (a.p) s.p = plus(a.p); else { s.a = plus(a.a); s.b = plus(a.b); } }
      else s[zug.teil] = plus(a[zug.teil]); // Ende ziehen: Länge ändern und drehen
      malen(); return;
    }
    if (!cur) return; if (cur.t === 'pen') cur.pts.push(q); else cur.b = q; malen();
  };
  cv.onpointerup = ev => {
    if (ev.pointerId !== pid) return;
    if (zug) { const z = zug; zug = null; if (!z.los) waehle(z.i, true); else malen(); return; }
    if (!cur) return; const c = cur; cur = null;
    // Antippen = Linie wählen. Die Grenze gilt am Bildschirm (8 Punkte), damit auch kurze Maßlinien bleiben
    if (c.t === 'pen' ? c.pts.length < 3 : Math.hypot(c.b[0] - c.a[0], c.b[1] - c.a[1]) < 8 * k()) { const t = treffer(c.t === 'pen' ? c.pts[0] : c.a); waehle(t ? t.i : -1, true); return; }
    merken(); bild.shapes.push(c); if (c.t === 'line') waehle(bild.shapes.length - 1); else waehle(-1);
  };
  cv.onpointercancel = () => { if (zug && zug.los) { bild.shapes[zug.i] = zug.alt; hist.pop(); } zug = cur = null; malen(); };
  inp.onchange = () => { const s = bild.shapes[sel]; if (!s || s.t !== 'line' || inp.value === fmtMM(s.mm)) return; merken(); const mm = parseMM(inp.value, settings.unit); s.mm = mm == null ? null : Math.round(mm); inp.value = fmtMM(s.mm); malen(); sichern(); };
  inp.onkeydown = ev => { if (ev.key === 'Enter') { ev.preventDefault(); inp.onchange(); weiter(inp); } };
  const vorher = wohin.includes(e) ? { p: e.p } : null;
  async function sichern() { // jeder Messwert liegt sofort auf dem Tablet
    malen(true); e.p = { bg: bild.bg, shapes: JSON.parse(JSON.stringify(bild.shapes)), png: cv.toDataURL('image/jpeg', 0.85) }; malen();
    if (!wohin.includes(e)) wohin.push(e); await geaendert(traeger, d);
  }
  const weg = () => { box.remove(); sk = null; seite = vonSeite; kopf(); if (o) malBlatt(); const el = document.querySelector(wo ? `[data-zb="${e.id}"], [data-r="${wo.z.id}"]` : `[data-e="${e.id}"]`); if (el) el.scrollIntoView({ block: 'nearest', inline: 'nearest' }); };
  box.querySelectorAll('[data-w]').forEach(b => b.onclick = () => { waehleW(b.dataset.w); waehle(-1); });
  box.querySelectorAll('[data-c]').forEach(b => b.onclick = () => waehleF(b.dataset.c));
  box.querySelector('#undo').onclick = () => { if (hist.length) { bild.shapes = JSON.parse(hist.pop()); neu = true; } waehle(-1); };
  box.querySelector('#seldel').onclick = () => { if (sel < 0) return; merken(); bild.shapes.splice(sel, 1); waehle(-1); };
  box.querySelector('#skok').onclick = () => zurueck();
  let verwerfen = false, loeschen = false;
  if (wo) box.querySelector('#skdel').onclick = async () => { if (await frage('Bild löschen?', [], 'Löschen', 'Das lässt sich nicht rückgängig machen.')) { loeschen = true; zurueck(); } };
  box.querySelector('#skx').onclick = async () => { if (neu && !await frage('Zeichnung verwerfen?', [], 'Verwerfen', 'Alles seit dem Öffnen geht verloren, auch die Maße.')) return; verwerfen = true; zurueck(); };
  const vonSeite = seite;
  sk = {
    naechste() { const i = bild.shapes.findIndex(s => s.t === 'line' && s.mm == null); waehle(i); }, // mehrere Linien vorzeichnen, dann der Reihe nach messen
    async zu() {
      inp.onchange();
      if (loeschen) { if (wohin.includes(e)) { wohin.splice(wohin.indexOf(e), 1); await geaendert(traeger, d); } }
      else if (verwerfen) { if (neu) { if (vorher) { e.p = vorher.p; } else if (wohin.includes(e)) wohin.splice(wohin.indexOf(e), 1); await geaendert(wo || vorher ? traeger : null, d); } }
      else if (neu) await sichern();
      weg();
    },
  };
  waehleW('line'); waehleF(farbe); vor('sk'); waehle(-1);
}
function shrink(file, max = 1600) {
  return new Promise((res, rej) => {
    const img = new Image(); img.onerror = rej;
    img.onload = () => { const s = Math.min(1, max / Math.max(img.width, img.height)); const c = document.createElement('canvas'); c.width = img.width * s; c.height = img.height * s; c.getContext('2d').drawImage(img, 0, 0, c.width, c.height); URL.revokeObjectURL(img.src); res(c.toDataURL('image/jpeg', 0.8)); };
    img.src = URL.createObjectURL(file);
  });
}


// ---------- OneNote-Seite: je Ordner eine Seite, neue und geänderte Einträge kommen unten dazu ----------
const TD = 'style="border:1px solid #bbb;padding:4px 8px;font-family:Arial;font-size:11pt"';
function eintragHtml(d, e, bildSrc) {
  const h = `<h3 style="font-family:Arial;color:#4f7500">${esc(blName(d, e))}${e.um ? ` (geändert ${fmtDate(e.m)})` : ''}</h3>`, br = s => esc(s).replace(/\n/g, '<br/>'), pg = s => `<p style="font-family:Arial;font-size:11pt">${s}</p>`;
  if (e.t === 'notiz') return h + pg(br(e.x));
  const L = LISTE[e.t];
  if (L) {
    const n0 = posStart(d, e), sp = ['POS', 'Bezeichnung', ...L.vor.map(x => x[1]), ...L.mass.map(x => x[1]), ...L.nach.map(x => x[1]), 'Info'], zl = (a, f) => `<tr>${a.map(x => `<td ${TD}>${f ? '<b>' + esc(x) + '</b>' : esc(x)}</td>`).join('')}</tr>`;
    return h + (e.kopf.aus ? pg(L.aus + ': <b>' + esc(e.kopf.aus) + '</b>') : '') + (e.kopf.so ? pg('Sonder: ' + esc(e.kopf.so)) : '')
      + `<table style="border-collapse:collapse">${zl(sp, true)}${e.z.map((z, i) => zl([n0 + i, z.bez, ...L.vor.map(x => z.w[x[0]] || ''), ...L.mass.map(x => fmtMM(z.v[x[0]])), ...L.nach.map(x => z.w[x[0]] || ''), z.info])).join('')}</table>` + pg('Maße in mm')
      + (bildSrc === 'inline' ? posBilder(d, e).map(b => b.html(b.png)).join('') : '');
  }
  if (e.t === 'bild') return h + `<img src="${bildSrc}" width="640"/>` + (skText(e.p) ? pg(`<b>${esc(skText(e.p))}</b> mm`) : '');
  return h + `<table style="border-collapse:collapse">${BL[e.t].f.filter(([k]) => e.v[k] != null).map(([k, n]) => `<tr><td ${TD}>${n}</td><td ${TD}><b>${fmtMM(e.v[k])}</b> mm</td></tr>`).join('')}${e.ans ? `<tr><td ${TD}>Anschlag</td><td ${TD}>${esc(e.ans)}</td></tr>` : ''}${hinweise(e).filter(x => x[1].startsWith('Fläche')).map(x => `<tr><td ${TD}>Berechnet</td><td ${TD}>${esc(x[1])}</td></tr>`).join('') || (Object.keys(e.v).length ? '' : `<tr><td ${TD}>noch keine Maße</td></tr>`)}</table>` + (e.x ? pg(br(e.x)) : '');
}
const posBilder = (d, e) => e.z.flatMap((z, i) => z.b.map(b => ({ png: b.p.png, html: src => `<p style="font-family:Arial;font-size:11pt"><b>POS ${posStart(d, e) + i}${z.bez ? ' ' + esc(z.bez) : ''}</b>${skText(b.p) ? ': ' + esc(skText(b.p)) + ' mm' : ''}</p><img src="${src}" width="640"/>` })));
const seitenKopf = (d, q) => `<p style="font-family:Arial;font-size:14pt;color:#80BD01"><b>Schreinerei Patrick Weiss – Aufmaß ${esc(d.name)}</b></p><p style="font-family:Arial;font-size:11pt">Projekt: <b>${esc(q.name)} ${esc(q.nr)}</b><br/>Datum: ${fmtDate(d.created)}${settings.name ? '<br/>Aufgenommen von: ' + esc(settings.name) : ''}</p>`;
const dataUrlBlob = d => { const [h, b] = d.split(','); const bin = atob(b); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return new Blob([u], { type: h.match(/:(.*?);/)[1] }); };

let laeuft = false;
async function hochladen(d, laut, alle = laut) { // von selbst nur, was dieses Gerät geändert hat, sonst läge es doppelt in OneNote
  const q = d && P.find(x => x.id === d.pid), sag = t => { if (laut) toast(t, 5000); return false; };
  if (!d || !q || !offen(d, !alle)) return sag('Alles hochgeladen');
  if (!q.sec) return sag('Dieses Projekt ist noch nicht mit OneNote verbunden');
  if (!navigator.onLine) return sag('Kein Netz – bleibt auf dem Gerät gespeichert');
  if (laeuft) return false;
  await abgleich(); // Seite könnte schon von einem anderen Gerät angelegt sein
  if (laeuft || d.weg) return false;
  laeuft = true;
  const basis = q.team ? '/groups/' + TEAM_ID : '/me';
  try {
    while (offen(d, !alle)) {
      const teil = []; let bilder = 0; // OneNote nimmt je Aufruf nur wenige Bilder an
      for (const e of d.e) if (dran(e, !alle)) { if (LISTE[e.t]) { if (!teil.length) teil.push(e); break; } if (e.t === 'bild' && ++bilder > 4) break; teil.push(e); }
      const fd = new FormData(), m = teil.map(e => e.m), fotos = [];
      const tl = LISTE[teil[0].t] ? teil[0] : null, ab = tl && tl.hoch && tl.hoch.m === tl.m ? tl.hoch.n : 0, alleB = tl ? posBilder(d, tl) : []; // Liste einzeln, Bilder zu je 4
      const inhalt = tl ? (ab ? '' : eintragHtml(d, tl)) + alleB.slice(ab, ab + 4).map(b => { fotos.push(b.png); return b.html('name:bild' + fotos.length); }).join('') : teil.map(e => { if (e.t === 'bild') fotos.push(e.p.png); return eintragHtml(d, e, 'name:bild' + fotos.length); }).join('');
      const anhang = () => fotos.forEach((b, i) => fd.append('bild' + (i + 1), dataUrlBlob(b), `bild${i + 1}.jpg`));
      if (!d.page) {
        fd.append('Presentation', new Blob([`<!DOCTYPE html><html><head><title>Aufmaß ${esc(d.name)}</title></head><body>${seitenKopf(d, q)}${inhalt}</body></html>`], { type: 'text/html' }), 'page.html'); anhang();
        const r = await graph(`${basis}/onenote/sections/${q.sec}/pages`, { method: 'POST', body: fd });
        Object.assign(d, { page: r.id, pageAt: Date.now(), url: r.links && r.links.oneNoteWebUrl ? r.links.oneNoteWebUrl.href : '' });
      } else {
        fd.append('Commands', new Blob([JSON.stringify([{ target: 'body', action: 'append', content: `<div>${inhalt}</div>` }])], { type: 'application/json' }), 'commands.json'); anhang();
        try { await graph(`${basis}/onenote/pages/${d.page}/content`, { method: 'PATCH', body: fd }); }
        catch (e) { // Seite in OneNote gelöscht -> komplett neu anlegen; frische Seiten sind manchmal nur kurz nicht erreichbar
          if (!/^Graph 404/.test(e.message) || Date.now() - d.pageAt < 6e5) throw e;
          d.page = null; d.e.forEach(x => { x.um = null; delete x.hoch; }); continue;
        }
      }
      if (tl && ab + 4 < alleB.length) tl.hoch = { m: m[0], n: ab + 4 }; else
      teil.forEach((e, i) => { e.um = m[i]; }); // während des Uploads geänderte Einträge bleiben offen
      if (!d.weg) await oSpeichern(d);
    }
    if (laut) toast('In OneNote abgelegt: ' + d.name);
    return true;
  } catch (e) { return sag(e.message === 'LOGIN' ? 'Bitte anmelden (Einstellungen)' : e.message); }
  finally { laeuft = false; bald(); if (p && d.pid === p.id && seite !== 'e') { malOrdner(); if (d === o && $('#sub')) $('#sub').innerHTML = subText(); } }
}
async function alleHochladen(laut) {
  if (!navigator.onLine) { if (laut) toast('Kein Netz – bleibt auf dem Gerät gespeichert', 4000); return; }
  let gut = 0, n = 0;
  for (const roh of await tx('ordner', 'readonly', s => s.getAll())) { const d = cache(roh); if (d.weg || !offen(d, !laut) || !(P.find(x => x.id === d.pid) || {}).sec) continue; n++; if (await hochladen(d, false, laut)) gut++; }
  if (laut) toast(n ? `${gut} von ${n} Ordnern hochgeladen` : 'Nichts offen', 4000);
}
async function teilen() {
  const html = `<!DOCTYPE html><html lang="de"><head><meta charset="utf-8"><title>Aufmaß ${esc(o.name)}</title><style>img{max-width:100%;height:auto}</style></head><body>${seitenKopf(o, p)}${o.e.map(e => eintragHtml(o, { ...e, um: null, name: blName(o, e) }, LISTE[e.t] ? 'inline' : e.p && e.p.png)).join('')}</body></html>`;
  const titel = `Aufmaß ${p.name} ${o.name}`, file = new File([html], titel.replace(/[^\wäöüÄÖÜß .-]/g, '_') + '.html', { type: 'text/html' });
  if (navigator.canShare && navigator.canShare({ files: [file] })) { try { await navigator.share({ files: [file], title: titel }); } catch {} }
  else { const u = URL.createObjectURL(file), l = document.createElement('a'); l.href = u; l.download = file.name; l.click(); setTimeout(() => URL.revokeObjectURL(u), 5000); }
}

// ---------- Abgleich zwischen den Geräten: Dateien im Team „Projekte“ ----------
// Daten/o-<id>.json je Ordner, Daten/p-<id>.json je von Hand angelegtem Projekt, Bilder/<prüfsumme>.jpg (ändern sich nie).
// Jedes Gerät merkt sich den zuletzt abgeglichenen Stand („basis“). Daraus ergibt sich, wer was geändert hat:
// verschiedene Felder werden zusammengeführt, beim selben Feld gilt die letzte Änderung. Gelöschtes bleibt als Vermerk { weg: true } stehen.
const ABLAGE = `/groups/${TEAM_ID}/drive/root:/Aufmass-App`;
const BA = new Map();       // Datei -> { id, etag, j }
const REF = new WeakMap();  // Bild -> { bg, png } als Verweise auf Bilddateien
let bekannt = new Set();    // Bilder, die schon im Team liegen
const basisSetzen = (id, etag, j) => { const b = { id, etag, j }; BA.set(id, b); return tx('basis', 'readwrite', s => s.put(b)); };
const markeWeg = (id, m) => m && tx('marke', 'readwrite', s => { const g = s.get(id); g.onsuccess = () => { if (g.result && g.result.t === m.t) { s.delete(id); marken.delete(id); } }; }); // zwischendurch erneut geändert -> Marke bleibt
const kan = x => JSON.stringify(x, (k, v) => v && typeof v === 'object' && !Array.isArray(v) ? Object.fromEntries(Object.keys(v).sort().map(n => [n, v[n]])) : v);
const inhaltVon = x => x && kan({ ...x, m: 0, um: 0, hoch: 0, g: 0 });
const mitId = a => Array.isArray(a) && a.every(x => x && x.id);

// b = letzter gemeinsamer Stand, l = hier, r = im Team, n = hier ist neuer
function mische(b, l, r, n, k) {
  const L = kan(l), R = kan(r), B = kan(b);
  if (L === R || B === R) return l;
  if (B === L) return r;
  if (k !== 'p' && mitId(l) && mitId(r)) return mischeListe(mitId(b) ? b : [], l, r, n);
  if (k !== 'p' && l && r && typeof l === 'object' && typeof r === 'object' && !Array.isArray(l) && !Array.isArray(r)) {
    const out = {};
    for (const f of new Set([...Object.keys(r), ...Object.keys(l)])) { const w = mische(b ? b[f] : undefined, l[f], r[f], n, f); if (w !== undefined) out[f] = w; }
    return out;
  }
  return n ? l : r;
}
function mischeListe(b, l, r, n) {
  const out = [], von = (a, id) => a.find(x => x.id === id);
  for (const x of r) {
    const h = von(l, x.id), v = von(b, x.id);
    if (!h) { if (!v || inhaltVon(x) !== inhaltVon(v)) out.push(x); continue; } // hier gelöscht, außer dort wurde es noch geändert
    const neuer = h.m || x.m ? (h.m || 0) >= (x.m || 0) : n, y = mische(v, h, x, neuer);
    if (h.m && inhaltVon(h) !== inhaltVon(v) && inhaltVon(x) !== inhaltVon(v) && inhaltVon(h) !== inhaltVon(x)) { y.m = Math.max(h.m, x.m || 0) + 1; y.g = GERAET; delete y.hoch; }
    out.push(y);
    const alt = v && v.p; if (h.p && x.p && new Set([kan(h.p), kan(x.p), kan(alt)]).size === 3) out.push({ ...(neuer ? x : h), id: uid() }); // dasselbe Bild an zwei Geräten bearbeitet: beide behalten
  }
  for (const h of l) if (!von(r, h.id)) { const v = von(b, h.id); if (!v || inhaltVon(h) !== inhaltVon(v)) out.push(h); }
  return out;
}

const bilderIn = e => e.flatMap(x => x.p ? [x.p] : x.z ? x.z.flatMap(z => z.b.map(b => b.p)) : []);
async function hashen(d) {
  const ref = async s => s ? '#' + [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)))].slice(0, 16).map(x => x.toString(16).padStart(2, '0')).join('') + (s.startsWith('data:image/png') ? '.png' : '.jpg') : null;
  for (const b of bilderIn(d.e)) if (!REF.has(b)) { const bg = await ref(b.bg); REF.set(b, { bg, png: b.png === b.bg ? bg : await ref(b.png) }); }
}
function packe(d, b) { // Bilder nur als Verweis; pro bleibt so, wie es das erste Gerät geschrieben hat
  const q = P.find(x => x.id === d.pid) || {};
  return { id: d.id, created: d.created, name: d.name, pro: b && b.pro || { id: q.id, name: q.name, nr: q.nr || '', ort: q.ort || '', quelle: q.quelle },
    s: { page: d.page || null, pageAt: d.pageAt || null, url: d.url || '' },
    e: JSON.parse(JSON.stringify(d.e, (k, v) => k === 'p' && v && v.shapes ? { shapes: v.shapes, ...REF.get(v) } : v)) };
}
function einsetzen(d, j, bild) { // vorhandene Objekte weiterverwenden, damit offene Ansichten gültig bleiben
  const liste = (alt, neu) => {
    const l = neu.map(x => {
      const a = alt.find(y => y.id === x.id) || {};
      for (const k in a) if (!(k in x)) delete a[k];
      for (const k in x) {
        if (k === 'z' || k === 'b') a[k] = liste(a[k] || [], x[k]);
        else if (k === 'p') { const r = a.p && REF.get(a.p); if (r && r.bg === x.p.bg && r.png === x.p.png && kan(a.p.shapes) === kan(x.p.shapes)) continue; a.p = { bg: x.p.bg && bild.get(x.p.bg), shapes: x.p.shapes, png: bild.get(x.p.png) || '' }; REF.set(a.p, { bg: x.p.bg, png: x.p.png }); }
        else a[k] = x[k];
      }
      return a;
    });
    alt.splice(0, alt.length, ...l); return alt;
  };
  j = structuredClone(j); d.name = j.name; Object.assign(d, j.s); liste(d.e, j.e);
}
const datei = id => `${ABLAGE}/Daten/${id}.json`;
async function holen(pfad) { // Inhalt über die Kurzzeit-Adresse, der direkte Weg ist im Browser gesperrt
  const it = await graph(pfad), r = await fetch(it['@microsoft.graph.downloadUrl'], { cache: 'no-store' });
  if (!r.ok) throw new Error('Datei nicht lesbar ' + r.status);
  return [it, r];
}
async function schreiben(id, j, etag) { // nur schreiben, wenn sich im Team seit dem Lesen nichts geändert hat
  const it = await graph(`${datei(id)}:/content${etag ? '' : '?@microsoft.graph.conflictBehavior=fail'}`, { method: 'PUT', headers: { 'Content-Type': 'application/json', ...(etag ? { 'If-Match': etag } : {}) }, body: JSON.stringify(j) });
  await basisSetzen(id, it.eTag, j);
}
async function bilderHolen(j, bild) {
  for (const b of bilderIn(j.e)) for (const r of [b.bg, b.png]) if (r && !bild.has(r)) {
    const buf = await (await holen(`${ABLAGE}/Bilder/${r.slice(1)}`))[1].arrayBuffer();
    bild.set(r, await new Promise((res, rej) => { const f = new FileReader(); f.onload = () => res(f.result); f.onerror = rej; f.readAsDataURL(new Blob([buf], { type: r.endsWith('.png') ? 'image/png' : 'image/jpeg' })); }));
    bekannt.add(r);
  }
}
async function bilderSchicken(d) {
  for (const b of bilderIn(d.e)) { const f = REF.get(b); if (f) for (const [r, s] of [[f.bg, b.bg], [f.png, b.png]]) if (r && !bekannt.has(r)) { const bl = dataUrlBlob(s); await graph(`${ABLAGE}/Bilder/${r.slice(1)}:/content`, { method: 'PUT', headers: { 'Content-Type': bl.type }, body: bl }); bekannt.add(r); } }
  await KV.set('bilder', [...bekannt]);
}
const bildSpeicher = d => { const m = new Map(); if (d) for (const b of bilderIn(d.e)) { const r = REF.get(b); if (r) { if (r.bg) m.set(r.bg, b.bg); if (r.png) m.set(r.png, b.png); } } return m; };

let tippt = false; // angefangene Eingabe nicht durch neue Daten stören
document.addEventListener('input', () => { tippt = true; });
['change', 'focusout', 'submit'].forEach(a => document.addEventListener(a, () => { tippt = false; }));
const belegt = id => laeuft || (o && o.id === id && (sk || tippt || document.querySelector('dialog[open]')));

async function abProjekt(id, r, etag, m) {
  const pid = id.slice(2), b = BA.get(id), d = P.find(x => x.id === pid), kurz = x => ({ id: x.id, name: x.name, nr: x.nr || '', ort: x.ort || '', m: x.m || 0 });
  if (!d) {
    if (r) {
      const da = P.find(x => (x.ali || []).includes(pid) || (r.nr && x.nr === r.nr));
      if (da) { da.ali = [...new Set([...(da.ali || []), pid])]; await pSpeichern(da); }
      else { const n = { ...r, quelle: 'hand', sec: null, team: false, used: r.m }; P.push(n); await pSpeichern(n); }
      await basisSetzen(id, etag, r);
    }
    return markeWeg(id, m);
  }
  const l = kurz(d), neu = r ? mische(b && b.j, l, r, l.m >= (r.m || 0)) : l;
  if (kan(neu) !== kan(l)) { Object.assign(d, neu); await pSpeichern(d); }
  if (r) await basisSetzen(id, etag, r);
  if (!r || kan(neu) !== kan(r)) await schreiben(id, neu, r && etag);
  await markeWeg(id, m);
}
async function doppelte() { // dieselbe Projektnummer zweimal -> Ordner zusammenlegen
  for (const a of [...P]) {
    const g = P.includes(a) && a.nr ? P.filter(x => x.nr === a.nr) : []; if (g.length < 2) continue;
    const ziel = g.find(x => x.sec) || g[0];
    for (const w of g) if (w !== ziel) {
      for (const d of await ordnerVon(w.id)) { d.pid = ziel.id; await tx('ordner', 'readwrite', s => s.put(d)); }
      ziel.ali = [...new Set([...(ziel.ali || []), w.id, ...(w.ali || [])])]; ziel.ort = ziel.ort || w.ort; ziel.used = Math.max(ziel.used || 0, w.used || 0);
      await pSpeichern(ziel); await tx('projekte', 'readwrite', s => s.delete(w.id)); P.splice(P.indexOf(w), 1); if (p === w) p = ziel;
    }
  }
}
async function abOrdner(id, r, etag, m) { // -> true, wenn sich hier etwas geändert hat
  const oid = id.slice(2), b = BA.get(id), bj = b && b.j;
  let d = OC.get(oid) || await tx('ordner', 'readonly', s => s.get(oid)); d = d && cache(d); if (d && d.weg) d = null;
  if (!d) {
    if (m && m.weg && r && !r.weg && kan(r) === kan(bj)) { await schreiben(id, { id: oid, name: r.name, weg: true }, etag); await markeWeg(id, m); return; }
    if (!r || r.weg) { if (r) await basisSetzen(id, etag, r); await markeWeg(id, m); return; }
    const bild = new Map(); await bilderHolen(r, bild);
    const q0 = r.pro || {}; let q = P.find(x => x.id === q0.id || (x.ali || []).includes(q0.id)) || P.find(x => q0.nr ? x.nr === q0.nr : q0.quelle === 'onenote' && !x.nr && x.name === q0.name);
    if (!q) { q = { id: q0.id || uid(), name: q0.name || 'Ohne Projekt', nr: q0.nr || '', ort: q0.ort || '', quelle: q0.quelle || 'hand', sec: null, team: false, used: 0 }; P.push(q); }
    q.used = Math.max(q.used || 0, r.created, ...r.e.map(e => e.m || 0)); await pSpeichern(q);
    OC.delete(oid); d = cache({ id: oid, pid: q.id, created: r.created, name: r.name, e: [] }); einsetzen(d, r, bild);
    await tx('ordner', 'readwrite', s => s.put(d)); await basisSetzen(id, etag, r); await markeWeg(id, m);
    if (m && m.weg) toast(`„${d.name}“ wurde inzwischen an einem anderen Gerät geändert und bleibt erhalten`, 6000);
    return true;
  }
  let l, neu, anders = false;
  const bild = new Map();
  for (;;) {
    await hashen(d); bildSpeicher(d).forEach((v, k) => bild.set(k, v));
    if (bilderIn(d.e).some(x => !REF.has(x))) continue;
    d.e.forEach(e => { if (!e.g) e.g = GERAET; });
    l = packe(d, bj);
    if (r && r.weg) { if (kan(l) === kan(bj)) { if (belegt(oid)) throw SPAETER; d.weg = true; await tx('ordner', 'readwrite', s => s.delete(oid)); await basisSetzen(id, etag, r); return true; } neu = l; break; } // dort gelöscht, hier noch geändert: bleibt
    neu = r ? mische(bj, l, r, true) : l;
    if (kan(neu) === kan(l)) break;
    await bilderHolen(neu, bild);
    if (belegt(oid)) throw SPAETER;
    if (d.weg || bilderIn(d.e).some(x => !REF.has(x)) || kan(packe(d, bj)) !== kan(l)) { if (d.weg) return; continue; } // während des Ladens weitergearbeitet
    einsetzen(d, neu, bild); anders = true; await tx('ordner', 'readwrite', s => s.put(d)); break;
  }
  if (r && !r.weg) await basisSetzen(id, etag, r);
  if (!r || r.weg || kan(neu) !== kan(r)) {
    await bilderSchicken(d);
    await hashen(d); neu = packe(d, r && !r.weg ? r : bj); // was inzwischen dazukam, geht gleich mit; fehlende Bilder kommen beim nächsten Lauf
    if (bilderIn(neu.e).some(x => (x.bg && !bekannt.has(x.bg)) || (x.png && !bekannt.has(x.png)))) throw SPAETER;
    await schreiben(id, neu, r && etag);
  }
  await markeWeg(id, m);
  return anders;
}

const SPAETER = new Error('später'), stAb = { t: '' };
let abLauf = null, abUhr = 0;
const bald = (ms = 2500) => { clearTimeout(abUhr); abUhr = setTimeout(abgleich, ms); };
function abgleich() { if (!abLauf) abLauf = abgleichen().finally(() => { abLauf = null; netState(); }); netState(); return abLauf; }
async function abgleichen() {
  if (!navigator.onLine || laeuft) return;
  let anders = false, blatt = false, wieder = false;
  try {
    if (!await KV.get('refresh')) throw new Error('LOGIN');
    const fern = new Map(); let url = `${ABLAGE}/Daten:/children?$select=name,eTag&$top=999`;
    try { while (url) { const r = await graph(url); r.value.forEach(f => { if (/^[op]-\w+\.json$/.test(f.name)) fern.set(f.name.slice(0, -5), f.eTag); }); url = r['@odata.nextLink']; } }
    catch (e) { if (!/^Graph 404/.test(e.message)) throw e; } // Ablage gibt es noch nicht
    const mk = new Map((await tx('marke', 'readonly', s => s.getAll())).map(m => [m.id, m])), dran = new Set(mk.keys());
    fern.forEach((t, id) => { if (!BA.has(id) || BA.get(id).etag !== t) dran.add(id); });
    BA.forEach((b, id) => { if (!fern.has(id) && !b.j.weg) dran.add(id); }); // Datei in Teams gelöscht: wird wiederhergestellt
    for (const id of [...dran].sort((a, b) => (a[0] === 'p' ? 0 : 1) - (b[0] === 'p' ? 0 : 1))) {
      if (id[0] === 'o' && belegt(id.slice(2))) { wieder = true; continue; }
      try {
        let r = null, etag = null; const b = BA.get(id);
        if (fern.has(id)) { if (b && b.etag === fern.get(id)) { r = b.j; etag = b.etag; } else { const [it, x] = await holen(datei(id)); r = await x.json(); etag = it.eTag; } }
        if (id[0] === 'p') { await abProjekt(id, r, etag, mk.get(id)); if (!b || b.j !== r) anders = true; }
        else if (await abOrdner(id, r, etag, mk.get(id))) { anders = true; if (o && o.id === id.slice(2)) blatt = true; }
      } catch (e) {
        if (e === SPAETER || /^Graph (409|412)/.test(e.message)) wieder = true; // gerade von einem anderen Gerät geschrieben
        else throw e;
      }
    }
    await doppelte(); stAb.t = '';
  } catch (e) { stAb.t = e.message === 'LOGIN' ? 'LOGIN' : e.message === 'Kein Netz' || e instanceof TypeError ? 'Netz' : e.message; laserLog('Abgleich: ' + e.message); }
  if (anders) {
    malProjekte(); if (p) os = await ordnerVon(p.id);
    if (o && o.weg) { o = null; blatt = true; toast('Dieser Ordner wurde an einem anderen Gerät gelöscht', 5000); if (seite === 'b' && !breit()) zurueck(); }
    else if (blatt) toast('Von einem anderen Gerät aktualisiert');
    if (blatt && seite !== 'e') blattNeu();
  }
  if (seite !== 'e') { malOrdner(); if (o && $('#sub')) $('#sub').innerHTML = subText(); }
  if (wieder) bald(4000);
}
function blattNeu() { // neu zeichnen, ohne das aktive Feld und die Stelle zu verlieren
  const wo = x => { const D = x && x.dataset, k = D && ['k', 'w', 'tx', 'kf', 'x', 'name', 'ans'].find(a => a in D), e = k && x.closest('#blatt .e'), r = e && x.closest('tr'); return e ? `[data-e="${e.dataset.e}"] ${r ? `[data-r="${r.dataset.r}"] ` : ''}[data-${k}="${D[k]}"]` : null; };
  const z = wo(zielDa()), f = wo(document.activeElement), b = $('#blatt'), y = b.scrollTop, quer = [...document.querySelectorAll('.tlr')].map(t => t.scrollLeft);
  malBlatt(); b.scrollTop = y; document.querySelectorAll('.tlr').forEach((t, i) => { t.scrollLeft = quer[i] || 0; });
  const fe = f && document.querySelector(f); if (fe) fe.focus({ preventScroll: true });
  const ze = z && document.querySelector(z); if (ze) aktiv(ze);
}

// ---------- Einstellungen ----------
let einVon = 'p';
async function malEinstellungen() {
  if (seite !== 'e') { einVon = breit() ? (o ? 'b' : p ? 'o' : 'p') : seite; vor('e'); }
  aktiv(null); $('#leiste').innerHTML = '';
  const at = await KV.get('projectsAt'), rt = await KV.get('refresh');
  $('#blatt').innerHTML = `<div class="sph"><h1>Einstellungen</h1>${breit() ? '<button class="btn sec" id="ezu">Schließen</button>' : ''}</div>
    <section class="e"><label>Aufmaß von<input id="sname" value="${esc(settings.name)}"></label>
      <label>Einheit bei Tastatur und Nedo<select id="sunit">${[['auto', 'automatisch (Komma unter 30 = Meter, sonst mm)'], ['mm', 'immer mm'], ['cm', 'immer cm'], ['m', 'immer Meter']].map(([k, l]) => `<option value="${k}" ${settings.unit === k ? 'selected' : ''}>${l}</option>`).join('')}</select></label></section>
    <section class="e"><h2>Teams und OneNote</h2><p class="sub">${rt ? 'Angemeldet' + (settings.konto ? ' als ' + esc(settings.konto) : '') : 'Nicht angemeldet. Ohne Anmeldung bleiben Aufmaße nur auf diesem Gerät.'}${stAb.t && stAb.t !== 'LOGIN' && stAb.t !== 'Netz' ? ', Abgleich: ' + esc(stAb.t) : ''}${at ? ', Projekte vom ' + new Date(at).toLocaleString('de-DE') : ''}</p>
      <div class="zeile"><button class="btn" id="login">Anmelden</button><button class="btn sec" id="proj">Projekte laden</button><button class="btn sec" id="alles">Alles in OneNote ablegen</button><button class="btn sec" id="logout">Abmelden</button></div></section>
    <section class="e"><h2>Messgeräte</h2><p class="sub">Bosch: messen, der Wert kommt von selbst. Solaflex: ausziehen und Taste drücken. Nedo: als Tastatur koppeln.</p>
      <button class="btn sec" id="lall">Alle Bluetooth-Geräte anzeigen</button><pre class="log" id="laserlog">${esc(laser.log.join('\n')) || '–'}</pre></section>`;
  const an = (id, ev, f) => { const el = $('#' + id); if (el) el[ev] = f; };
  an('ezu', 'onclick', zurueck);
  an('sname', 'onchange', e => { settings.name = e.target.value.trim(); saveSettings(); });
  an('sunit', 'onchange', e => { settings.unit = e.target.value; saveSettings(); });
  an('login', 'onclick', () => login());
  an('proj', 'onclick', () => refreshProjects());
  an('alles', 'onclick', () => alleHochladen(true));
  an('logout', 'onclick', async () => { await KV.set('refresh', null); auth.access = null; settings.konto = ''; await saveSettings(); stAb.t = 'LOGIN'; netState(); malEinstellungen(); });
  an('lall', 'onclick', () => laserConnect(true));
}

// ---------- Start ----------
let installEvt = null;
window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); installEvt = e; malProjekte(); });
window.addEventListener('appinstalled', () => { installEvt = null; toast('App installiert'); malProjekte(); });
$('#pl').insertAdjacentHTML('beforebegin', '<div id="anm" class="neu hidden"><p>Nicht angemeldet. Nach der Anmeldung erscheinen hier alle Projekte.</p><button class="btn" id="banm">Bei Microsoft anmelden</button></div>');
$('#banm').onclick = () => login();
function netState() {
  $('#anm').classList.toggle('hidden', stAb.t !== 'LOGIN');
  const s = $('#stNet'), t = !navigator.onLine || stAb.t === 'Netz' ? 'ohne Netz' : stAb.t === 'LOGIN' ? 'Anmelden' : abLauf ? 'gleicht ab…' : stAb.t ? 'Abgleich gestört' : 'abgeglichen';
  s.textContent = t; s.className = 'pill ' + (t === 'abgeglichen' || t === 'gleicht ab…' ? 'on' : 'busy');
}
$('#stNet').onclick = () => { if (stAb.t === 'LOGIN') { if (sk) toast('Erst die Zeichnung mit „Fertig“ schließen'); else login(); } else { if (stAb.t && stAb.t !== 'Netz') toast(stAb.t, 6000); abgleich(); } };
setInterval(() => { if (!document.hidden && stAb.t !== 'LOGIN') abgleich(); }, 30000);
document.addEventListener('visibilitychange', () => { if (stAb.t !== 'LOGIN') abgleich(); }); // beim Weglegen noch sichern, beim Zurückkommen holen
window.addEventListener('online', async () => { netState(); await refreshProjects(true); await abgleich(); alleHochladen(); });
window.addEventListener('offline', netState);
window.addEventListener('resize', kopf);
$('#btnBack').onclick = zurueck;
$('#btnLaser').onclick = () => laserConnect(false);
$('#btnSet').onclick = () => { if (sk) toast('Erst die Zeichnung mit „Fertig“ schließen'); else if (seite !== 'e') malEinstellungen(); };
$('#such').oninput = malProjekte;

(async () => {
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {}); // Browser soll Aufmaße nicht aufräumen
  await loadSettings(); bekannt = new Set((await KV.get('bilder')) || []);
  (await tx('basis', 'readonly', s => s.getAll())).forEach(b => BA.set(b.id, b)); (await tx('marke', 'readonly', s => s.getAll())).forEach(m => marken.add(m.id));
  P = await tx('projekte', 'readonly', s => s.getAll());
  const n = await umziehen();
  if (n) P = await tx('projekte', 'readonly', s => s.getAll());
  malProjekte(); malOrdner(); malBlatt(); kopf();
  if (n) toast(n + (n === 1 ? ' Aufmaß' : ' Aufmaße') + ' in den neuen Aufbau übernommen', 5000);
  await handleRedirect();
  if (!await KV.get('refresh')) stAb.t = 'LOGIN';
  netState(); if (!navigator.onLine) return;
  try { if (stAb.t !== 'LOGIN') await getToken(); }
  catch (e) { if (e.message === 'LOGIN') { stAb.t = 'LOGIN'; netState(); if (settings.konto && seite === 'p') return login(true); } } // Microsoft hat gerade geantwortet, also ist wirklich Netz da
  if (stAb.t === 'LOGIN') return;
  await refreshProjects(true); await abgleich(); alleHochladen();
})();
