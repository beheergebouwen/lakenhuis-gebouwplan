// Toegang & Werk (alleen lezen) – badges, sleutels, zenders uit Toegang Beheer en meldingen van Klusploeg / Facilitaire Cel
// voor dit gebouw. Gegevens: SharePoint-site OVM_DATA (eigen rechten van de aangemelde gebruiker). Niets wordt hier gewijzigd.
// Instellingen in config.js: LK_CONFIG.toegang = { locatie, werk: [...zoektermen voor de locatie in de meldingen] }.
(() => {
  const C = window.LK_CONFIG, T = C.toegang || {};
  if (!T.locatie) return;
  const $ = (s, el = document) => el.querySelector(s);
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const dfmt = v => { if (!v) return ''; const d = new Date(v); return isNaN(d) ? String(v) : d.toLocaleDateString('nl-BE', { day: '2-digit', month: '2-digit', year: 'numeric' }); };
  const SITE = '/sites/overmolen.sharepoint.com:/sites/OVM_DATA';
  const LIJST_TOEGANG = 'Master sleutel-badge-zender Power apps';
  const KLUS = '13a4a693-ee4c-4930-8723-c9dbb2677f78', FC = '13f5a5a0-a46d-447b-9a8b-4c95bfd5bb0f';
  const TYPES = { BA: 'Badge', SL: 'Sleutel', ZE: 'Zender', CY: 'Cilinder' };
  const INACTIEF = ['Annulatie', 'Verwijderd', 'Elektronische defect', 'Kapot', 'Verloren', 'Vertrek'];
  let siteId = null, TOE = null, WERK = null, fout = { toe: '', klus: '', fc: '' }, tTOE = 0, tWERK = 0;
  const oud = t => Date.now() - t > 60000;   // opnieuw ophalen als de gegevens ouder zijn dan 1 minuut (wijzigingen uit de apps)

  async function items(listPath) {
    let url = `/sites/${siteId}/lists/${listPath}/items?expand=fields&$top=999`, out = [];
    while (url) { const r = await LK.get(url); out = out.concat(r.value.map(i => i.fields)); url = r['@odata.nextLink']; }
    return out;
  }
  async function laadToegang() {
    if (!siteId) siteId = (await LK.get(SITE)).id;
    const l = await LK.get(`/sites/${siteId}/lists?$filter=${encodeURIComponent(`displayName eq '${LIJST_TOEGANG}'`)}&$select=id`);
    const rows = await items(l.value[0].id);
    const loc = T.locatie.toLowerCase();
    TOE = rows.filter(r => (r.Locatie || '').trim().toLowerCase() === loc && (r.Type || '').toUpperCase() !== 'DE' && r.Status !== 'Verwijderd');
  }
  const matchLoc = v => { const s = String(v || '').toLowerCase(); return (T.werk || [T.locatie]).some(w => s.includes(w.toLowerCase())); };
  async function laadWerk() {
    if (!siteId) siteId = (await LK.get(SITE)).id;
    WERK = [];
    try {
      const k = await items(KLUS);
      for (const f of k) {
        if (!matchLoc(f.Locatie)) continue;
        if (/facilitaire cel/i.test(f.Opvolging || '')) continue;      // die staan in de lijst van de Facilitaire Cel
        WERK.push({ team: 'Klusploeg', titel: f.Title || (f.TypeProbleem || []).join?.(', ') || 'Melding', oms: f.Omschrijving || '', status: f.Status || '', ver: [f.Bouwlaag, f.LokaalNr].filter(Boolean).join(' · '),
                    org: f.Organisatie_x002f_Huurder || '', datum: f.Datum || f.Created, gewijzigd: f.Modified });
      }
    } catch (e) { fout.klus = e.status === 403 ? 'geen toegang tot de lijst van de Klusploeg' : (e.message || e); }
    try {
      const fc = await items(FC);
      for (const f of fc) {
        if (!matchLoc(f.Locatie)) continue;
        WERK.push({ team: 'Facilitaire Cel', titel: f.Title || (f.TypeProbleem || []).join?.(', ') || 'Melding', oms: f.Omschrijving || '', status: f['facilitaire_x0020_cel_x0020_opvo'] || f.Status || '',
                    ver: [f.Bouwlaag, f.LokaalNr].filter(Boolean).join(' · '), org: f.Organisatie_x002f_Huurder || '', datum: f.Datum || f.Created, gewijzigd: f.Modified });
      }
    } catch (e) { fout.fc = (e.status === 403 || e.status === 404) ? 'alleen zichtbaar voor de Facilitaire Cel' : (e.message || e); }
    WERK.sort((a, b) => String(b.datum).localeCompare(String(a.datum)));
  }

  // ---------- opbouw: twee tabbladen en hun pagina's
  function bouw() {
    const tabs = $('#tabs'); if (!tabs || $('#v-toegang')) return;
    tabs.insertAdjacentHTML('beforeend', '<button role="tab" data-v="toegang" aria-selected="false">Toegang</button><button role="tab" data-v="werk" aria-selected="false">Werk</button>');
    const last = [...document.querySelectorAll('section.view')].pop();
    last.insertAdjacentHTML('afterend', `
<section class="view" id="v-toegang" hidden>
  <div class="tablebar"><h2>Toegang <span class="k" style="font-size:13px;font-weight:400;color:var(--muted)">badges, sleutels en zenders – alleen lezen (Toegang Beheer, ${esc(T.locatie)})</span></h2>
    <select id="tgType" aria-label="Type"><option value="">Alle types</option><option value="BA">Badges</option><option value="SL">Sleutels</option><option value="ZE">Zenders</option></select>
    <select id="tgOrg" aria-label="Organisatie"><option value="">Alle organisaties</option></select>
    <label><input type="checkbox" id="tgInact"> ook inactieve</label>
    <input type="search" id="tgQ" placeholder="Zoeken…" aria-label="Zoeken in toegang">
    <button class="btn" id="tgExp">Exporteer (CSV)</button></div>
  <div class="cards" id="tgCards"></div>
  <div class="tscroll"><table id="tTg"></table></div>
</section>
<section class="view" id="v-werk" hidden>
  <div class="tablebar"><h2>Werk <span class="k" style="font-size:13px;font-weight:400;color:var(--muted)">meldingen Klusploeg en Facilitaire Cel – alleen lezen</span></h2>
    <select id="wkTeam" aria-label="Team"><option value="">Beide teams</option><option>Klusploeg</option><option>Facilitaire Cel</option></select>
    <select id="wkStatus" aria-label="Status"><option value="">Alle statussen</option><option value="open">Nog niet afgerond</option></select>
    <input type="search" id="wkQ" placeholder="Zoeken…" aria-label="Zoeken in werk">
    <button class="btn" id="wkExp">Exporteer (CSV)</button></div>
  <div class="cards" id="wkCards"></div>
  <div id="wkNote" class="k" style="color:var(--muted);margin:-6px 0 8px"></div>
  <div class="tscroll"><table id="tWk"></table></div>
</section>`);
    tabs.addEventListener('click', async e => {
      const v = e.target.closest('button')?.dataset.v;
      if (v === 'toegang' && (!TOE || oud(tTOE))) { if (!TOE) $('#tTg').innerHTML = '<tbody><tr><td>Laden uit Toegang Beheer…</td></tr></tbody>'; fout.toe = ''; try { await laadToegang(); } catch (er) { fout.toe = er.status === 403 ? 'geen toegang tot de lijst van Toegang Beheer' : (er.message || er); TOE = TOE || []; } tTOE = Date.now(); toonToegang(); }
      if (v === 'werk' && (!WERK || oud(tWERK))) { if (!WERK) $('#tWk').innerHTML = '<tbody><tr><td>Meldingen laden…</td></tr></tbody>'; fout.klus = fout.fc = ''; await laadWerk(); tWERK = Date.now(); toonWerk(); }
    });
    for (const id of ['#tgType', '#tgOrg', '#tgInact', '#tgQ']) $(id).addEventListener('input', toonToegang);
    for (const id of ['#wkTeam', '#wkStatus', '#wkQ']) $(id).addEventListener('input', toonWerk);
    $('#tgExp').onclick = () => csv('toegang.csv', ['Type', 'Naam', 'Organisatie', 'Code', 'Status', 'Datum', 'Opmerking'], tgRijen().map(r => [TYPES[(r.Type || '').toUpperCase()] || r.Type, r.Naam, r.Organisatie, code(r), r.Status, dfmt(r.Datum), r.Opmerking]));
    $('#wkExp').onclick = () => csv('werk.csv', ['Team', 'Melding', 'Omschrijving', 'Status', 'Verdieping', 'Organisatie', 'Gemeld op', 'Laatst gewijzigd'], wkRijen().map(w => [w.team, w.titel, w.oms, w.status, w.ver, w.org, dfmt(w.datum), dfmt(w.gewijzigd)]));
  }
  const code = r => r.BadgeCode || r.StickerCode || r.Sleutelnummer || '';
  function tgRijen() {
    const t = $('#tgType').value, o = $('#tgOrg').value, ina = $('#tgInact').checked, q = $('#tgQ').value.trim().toLowerCase();
    return (TOE || []).filter(r => (!t || (r.Type || '').toUpperCase() === t) && (!o || r.Organisatie === o) && (ina || !INACTIEF.includes(r.Status))
      && (!q || [r.Naam, r.Organisatie, code(r), r.Opmerking, r.Status].join(' ').toLowerCase().includes(q)))
      .sort((a, b) => (a.Type || '').localeCompare(b.Type || '') || (a.Organisatie || '').localeCompare(b.Organisatie || '') || (a.Naam || '').localeCompare(b.Naam || ''));
  }
  function toonToegang() {
    if (fout.toe) { $('#tTg').innerHTML = `<tbody><tr><td>⚠ ${esc(fout.toe)}</td></tr></tbody>`; $('#tgCards').innerHTML = ''; return; }
    const sel = $('#tgOrg'), cur = sel.value, orgs = [...new Set((TOE || []).map(r => r.Organisatie).filter(Boolean))].sort();
    sel.innerHTML = '<option value="">Alle organisaties</option>' + orgs.map(o => `<option ${o === cur ? 'selected' : ''}>${esc(o)}</option>`).join('');
    const act = (TOE || []).filter(r => !INACTIEF.includes(r.Status)), n = t => act.filter(r => (r.Type || '').toUpperCase() === t).length;
    const per = {}; act.forEach(r => { per[r.Organisatie || '–'] = (per[r.Organisatie || '–'] || 0) + 1; });
    $('#tgCards').innerHTML = [['Badges', n('BA')], ['Sleutels', n('SL')], ['Zenders', n('ZE')]].map(([k, v]) => `<div class="card"><span class="k">${k} (actief)</span><span class="v">${v}</span></div>`).join('') +
      `<div class="card"><span class="k">Per organisatie</span><span class="k" style="color:var(--ink)">${Object.entries(per).sort((a, b) => b[1] - a[1]).map(([o, v]) => `${esc(o)}: <b>${v}</b>`).join(' · ') || '–'}</span></div>`;
    const rows = tgRijen();
    $('#tTg').innerHTML = `<thead><tr><th>Type</th><th>Naam</th><th>Organisatie</th><th>Badge- / sleutelnr</th><th>Status</th><th>Datum</th><th>Opmerking</th></tr></thead><tbody>` +
      (rows.map(r => `<tr><td>${esc(TYPES[(r.Type || '').toUpperCase()] || r.Type)}</td><td>${esc(r.Naam)}</td><td>${esc(r.Organisatie)}</td><td class="mono">${esc(code(r))}</td><td>${esc(r.Status || '')}</td><td class="mono">${esc(dfmt(r.Datum))}</td><td class="wrap">${esc(r.Opmerking)}</td></tr>`).join('') || '<tr><td colspan="7">Niets gevonden.</td></tr>') + '</tbody>';
  }
  const AF = /afgerond/i;
  function wkRijen() {
    const t = $('#wkTeam').value, s = $('#wkStatus').value, q = $('#wkQ').value.trim().toLowerCase();
    return (WERK || []).filter(w => (!t || w.team === t) && (!s || (s === 'open' ? !AF.test(w.status) : w.status === s)) && (!q || [w.titel, w.oms, w.org, w.ver, w.status].join(' ').toLowerCase().includes(q)));
  }
  function toonWerk() {
    const VAST = ['Nieuw', 'Bezig', 'In behandeling', 'Wachten op externe partij', 'Afgerond'];
    const sel = $('#wkStatus'), cur = sel.value, st = [...VAST, ...[...new Set((WERK || []).map(w => w.status).filter(Boolean))].filter(s => !VAST.includes(s)).sort()];
    sel.innerHTML = '<option value="">Alle statussen</option><option value="open">Nog niet afgerond</option>' + st.map(s => `<option ${s === cur ? 'selected' : ''}>${esc(s)}</option>`).join('');
    if (cur) sel.value = cur;
    const all = WERK || [], open = all.filter(w => !AF.test(w.status));
    const c = (k, v, s) => `<div class="card"><span class="k">${k}</span><span class="v">${v}</span>${s ? `<span class="k">${s}</span>` : ''}</div>`;
    $('#wkCards').innerHTML = c('Nog niet afgerond', open.length, `Klusploeg ${open.filter(w => w.team === 'Klusploeg').length} · Facilitaire Cel ${open.filter(w => w.team !== 'Klusploeg').length}`) +
      c('Afgerond', all.length - open.length) + c('Totaal meldingen', all.length);
    $('#wkNote').textContent = [fout.klus && 'Klusploeg: ' + fout.klus, fout.fc && 'Facilitaire Cel: ' + fout.fc].filter(Boolean).join(' · ');
    const rows = wkRijen();
    const kl = s => AF.test(s) ? 'color:var(--ok, #2e7d32)' : /nieuw/i.test(s) ? 'color:var(--bad, #c62828)' : 'color:#b26a00';
    $('#tWk').innerHTML = `<thead><tr><th>Team</th><th>Melding</th><th>Status</th><th>Verdieping</th><th>Organisatie</th><th>Gemeld op</th><th>Laatst gewijzigd</th></tr></thead><tbody>` +
      (rows.map(w => `<tr><td>${esc(w.team)}</td><td class="wrap"><b>${esc(w.titel)}</b>${w.oms ? `<br><span class="k" style="color:var(--muted)">${esc(String(w.oms).replace(/<[^>]+>/g, ' ').slice(0, 220))}</span>` : ''}</td><td style="${kl(w.status)};font-weight:600">${esc(w.status)}</td><td>${esc(w.ver)}</td><td>${esc(w.org)}</td><td class="mono">${esc(dfmt(w.datum))}</td><td class="mono">${esc(dfmt(w.gewijzigd))}</td></tr>`).join('') || '<tr><td colspan="7">Geen meldingen gevonden.</td></tr>') + '</tbody>';
  }
  function csv(name, head, rows) {
    const q = v => { const s = String(v ?? ''); return /[;"\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['﻿' + [head, ...rows].map(r => r.map(q).join(';')).join('\r\n')], { type: 'text/csv;charset=utf-8' }));
    a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', bouw); else bouw();
})();
