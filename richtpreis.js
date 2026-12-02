'use strict';
/* Richtpreis-Rechner – läuft komplett offline.
   Preise liegen NICHT im Repo (öffentlich), sondern werden als preise.json auf dem Gerät importiert
   und in IndexedDB (KV 'preise') gespeichert. */

const eur = n => Math.round(n).toLocaleString('de-DE') + ' €';
const r100 = n => Math.round(n / 100) * 100;

function preisCalc(P, rp) {
  const zeilen = rp.zeilen.map(z => {
    const k = P.kat.find(x => x.id === z.kat);
    const ep = z.kat === 'frei' ? (+z.ep || 0) : (k ? k.p[z.stufe] : 0);
    return { ...z, name: z.kat === 'frei' ? (z.text || 'Sonstiges') : (k ? k.name : '?'), einheit: z.kat === 'frei' ? 'pausch' : (k ? k.einheit : ''), ep, gp: z.kat === 'frei' ? ep : ep * (+z.menge || 0) };
  });
  const pausch = P.pausch.filter(p => rp.pausch[p.id] ?? p.an).map(p => ({ name: p.name, gp: p.preis }));
  const netto = zeilen.reduce((s, z) => s + z.gp, 0) + pausch.reduce((s, p) => s + p.gp, 0);
  const brutto = netto * (1 + P.mwst / 100);
  const sp = (rp.spanne ?? P.spanne) / 100;
  return { zeilen, pausch, netto, brutto, von: r100(brutto * (1 - sp)), bis: r100(brutto * (1 + sp)) };
}

function preisText(P, rp) {
  const c = preisCalc(P, rp);
  return `Richtpreis ca. ${eur(c.von)} – ${eur(c.bis)} brutto (unverbindlich, genaues Angebot nach Aufmaß)\n` +
    c.zeilen.filter(z => z.gp).map(z => `- ${z.name}${z.kat !== 'frei' ? `: ${String(z.menge).replace('.', ',')} ${z.einheit} (${P.stufen[z.stufe]})` : ''}`).join('\n') +
    (c.pausch.length ? '\n- ' + c.pausch.map(p => p.name).join(', ') : '') + `\nPreisstand ${P.stand}`;
}

async function importPreise(file) {
  try {
    const P = JSON.parse(await file.text());
    if (P.typ !== 'weiss-richtpreise' || !Array.isArray(P.kat)) throw new Error('keine Preisdatei');
    await KV.set('preise', P); toast('Preise vom ' + P.stand + ' übernommen'); render();
  } catch (e) { toast('Datei nicht lesbar: ' + e.message, 4000); }
}

async function renderPreis(v, aid) {
  const P = await KV.get('preise');
  const a = aid ? await A.get(aid) : null;
  $('#title').textContent = 'Richtpreis' + (a ? ' – ' + (projName(a) || 'Aufmaß') : '');
  if (!P) {
    v.innerHTML = `<div class="card"><h2>Noch keine Preise auf dem Gerät</h2>
      <p class="muted">Aus Sicherheitsgründen stecken die Preise nicht in der App. Lade einmal die Datei <b>preise.json</b> (OneDrive → Claude → Richtpreise) und wähle sie hier aus. Danach läuft alles ohne Netz.</p>
      <label>Preisdatei wählen</label><input type="file" id="pf" accept=".json,application/json"></div>`;
    $('#pf').onchange = e => e.target.files[0] && importPreise(e.target.files[0]);
    return;
  }
  const rp = (a && a.richtpreis) || (await KV.get('richtpreisFrei')) || { zeilen: [], pausch: {}, kunde: false };
  rp.zeilen ||= []; rp.pausch ||= {};
  const save = async () => { if (a) { a.richtpreis = rp; a.updated = Date.now(); await A.put(a); } else await KV.set('richtpreisFrei', rp); };
  const c = preisCalc(P, rp);
  const kunde = !!rp.kunde;

  const zeileHtml = (z, i) => {
    const k = P.kat.find(x => x.id === z.kat);
    if (kunde) return `<div class="item"><div class="t"><b>${esc(c.zeilen[i].name)}</b>${z.kat !== 'frei' ? `<div class="muted">${esc(String(z.menge).replace('.', ','))} ${esc(c.zeilen[i].einheit)} · ${esc(P.stufen[z.stufe])}</div>` : ''}</div></div>`;
    return `<div class="card" style="margin:8px 0;background:#fafbf7">
      <div class="row" style="align-items:flex-start"><div style="flex:3"><b>${esc(c.zeilen[i].name)}</b>${k ? `<div class="muted">${esc(k.q || '')}</div>` : ''}</div>
      <button class="btn del small" data-del="${i}" style="flex:0">✕</button></div>
      ${z.kat === 'frei' ? `<div class="row"><div><label>Text</label><input data-f="text" data-i="${i}" value="${esc(z.text || '')}"></div><div><label>Betrag netto €</label><input data-f="ep" data-i="${i}" type="number" inputmode="decimal" value="${esc(z.ep ?? '')}"></div></div>`
      : `<div class="row"><div><label>Menge (${esc(k ? k.einheit : '')})</label><input data-f="menge" data-i="${i}" type="number" inputmode="decimal" step="0.1" value="${esc(z.menge)}"></div>
         <div><label>Ausführung</label><select data-f="stufe" data-i="${i}">${P.stufen.map((s, j) => `<option value="${j}" ${+z.stufe === j ? 'selected' : ''}>${esc(s)} · ${eur(k ? k.p[j] : 0)}/${esc(k ? k.einheit : '')}</option>`).join('')}</select></div></div>`}
      <div class="muted" style="text-align:right;margin-top:6px">${eur(c.zeilen[i].gp)} netto</div></div>`;
  };

  v.innerHTML = `
    <div class="card" style="background:#80BD01;color:#fff;text-align:center">
      <div style="font-size:15px">Richtpreis ${kunde ? '' : '(unverbindlich)'}</div>
      <div style="font-size:clamp(28px,7vw,44px);font-weight:bold;line-height:1.15;margin:6px 0">${c.netto ? eur(c.von) + ' – ' + eur(c.bis) : '–'}</div>
      <div style="font-size:15px">inkl. ${P.mwst} % MwSt.${kunde ? ' · genaues Angebot nach Aufmaß' : ' · netto ' + eur(c.netto)}</div>
    </div>
    <div class="card"><div class="row">
      <button class="btn ${kunde ? '' : 'sec'}" id="kunde">${kunde ? 'Bearbeiten' : 'Kundenansicht'}</button>
      ${a ? '<button class="btn sec" id="ueb">In Aufmaß übernehmen</button>' : ''}
      <button class="btn sec" id="copy">Text kopieren</button></div></div>
    <div class="card ${kunde ? 'list' : ''}"><h2>Leistungen</h2>
      ${rp.zeilen.length ? rp.zeilen.map(zeileHtml).join('') : '<p class="muted">Noch nichts gewählt.</p>'}
      ${kunde ? (c.pausch.length ? `<div class="item"><div class="t muted">${c.pausch.map(p => esc(p.name)).join(' · ')}</div></div>` : '') : `
      <label>Leistung hinzufügen</label>
      <div class="row">${P.kat.map(k => `<button class="btn sec small" data-add="${esc(k.id)}">${esc(k.name.split(',')[0])}</button>`).join('')}<button class="btn sec small" data-add="frei">Freie Position</button></div>`}
    </div>
    ${kunde ? '' : `<div class="card"><h2>Pauschalen</h2>
      ${P.pausch.map(p => `<label style="display:flex;gap:10px;align-items:center;font-size:17px;color:inherit"><input type="checkbox" data-p="${esc(p.id)}" style="width:26px;height:26px" ${(rp.pausch[p.id] ?? p.an) ? 'checked' : ''}> ${esc(p.name)} <span class="muted">· ${eur(p.preis)}</span></label>`).join('')}
      <label>Spanne ± %</label><input id="sp" type="number" inputmode="numeric" value="${esc(rp.spanne ?? P.spanne)}" style="max-width:140px">
    </div>
    <div class="card"><h2>Preise</h2>
      <p class="muted">Preisstand ${esc(P.stand)} · ${esc(P.quelle || '')}</p>
      <label>Neue Preisdatei laden</label><input type="file" id="pf" accept=".json,application/json">
    </div>`}`;

  const rerender = async () => { await save(); render(); };
  $('#kunde').onclick = () => { rp.kunde = !kunde; rerender(); };
  $('#copy').onclick = async () => { try { await navigator.clipboard.writeText(preisText(P, rp)); toast('Kopiert'); } catch { toast('Kopieren nicht möglich'); } };
  if ($('#ueb')) $('#ueb').onclick = async () => {
    const t = preisText(P, rp);
    a.notiz = (a.notiz || '').replace(/\n?Richtpreis ca\.[\s\S]*?Preisstand \S+/, '').trim();
    a.notiz = (a.notiz ? a.notiz + '\n\n' : '') + t;
    await save(); toast('Richtpreis steht in der Aufmaß-Notiz'); back();
  };
  if (kunde) return;
  v.querySelectorAll('[data-add]').forEach(b => b.onclick = () => { rp.zeilen.push({ kat: b.dataset.add, menge: 1, stufe: 1 }); rerender(); });
  v.querySelectorAll('[data-del]').forEach(b => b.onclick = () => { rp.zeilen.splice(+b.dataset.del, 1); rerender(); });
  v.querySelectorAll('[data-f]').forEach(el => el.onchange = () => { const z = rp.zeilen[+el.dataset.i]; const f = el.dataset.f; z[f] = f === 'text' ? el.value : (parseFloat(String(el.value).replace(',', '.')) || 0); rerender(); });
  v.querySelectorAll('[data-p]').forEach(el => el.onchange = () => { rp.pausch[el.dataset.p] = el.checked; rerender(); });
  $('#sp').onchange = e => { rp.spanne = Math.max(0, +e.target.value || 0); rerender(); };
  $('#pf').onchange = e => e.target.files[0] && importPreise(e.target.files[0]);
}
