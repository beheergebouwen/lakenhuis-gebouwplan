
(() => {
let ORGS = [];   // from SharePoint list LK_Organisaties (name + colour)
const USES = ['Verhuurbaar', 'Gemeenschappelijk', 'Technisch / berging', 'Buitenruimte'];
const USEV = { 'Verhuurbaar': '--v', 'Gemeenschappelijk': '--g', 'Technisch / berging': '--t', 'Buitenruimte': '--x' };
const USEC = { 'Verhuurbaar': 'u-v', 'Gemeenschappelijk': 'u-g', 'Technisch / berging': 'u-t', 'Buitenruimte': 'u-x' };
const SRCS = ['Op plan', 'Berekend uit maten', 'Te meten', 'Gemeten'];
const LOCKS = ['', 'Cilinder', 'Badgelezer', 'Cilinder + badgelezer', 'Codeklavier', 'Geen slot', 'Onbekend'];
const $ = (s, el = document) => el.querySelector(s);
const css = v => getComputedStyle(document.documentElement).getPropertyValue(v).trim();
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const eur = n => (n == null || isNaN(n)) ? '–' : n.toLocaleString('nl-BE', { style: 'currency', currency: 'EUR' });
const m2f = n => (n == null || n === '' || isNaN(n)) ? '–' : Number(n).toLocaleString('nl-BE', { maximumFractionDigits: 1 }) + ' m²';
const short = c => String(c).replace(/^LK-/, '');
const orgColor = o => { const x = ORGS.find(g => g.name === o); return x ? x.color : null; };

let GEO, canWrite = true; const IMG = {};
// ---------- bezetting (wie zat waar, van wanneer tot wanneer)
let OCC = [], COSTS = [], VOS = [], IMPS = [];                                    // {_id, room, org, from, to, note}  (datums YYYY-MM-DD, leeg = onbekend / lopend)
const ymd = d => new Intl.DateTimeFormat('en-CA', { timeZone: 'Europe/Brussels' }).format(d);
const dnum = s => Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10)) / 864e5;
const addDays = (s, n) => new Date((dnum(s) + n) * 864e5).toISOString().slice(0, 10);
const dfmt = s => s ? s.slice(8, 10) + '/' + s.slice(5, 7) + '/' + s.slice(0, 4) : '';
let peil = ymd(new Date());
const occOf = code => OCC.filter(o => o.room === code).sort((a, b) => (b.from || '').localeCompare(a.from || ''));
const isOpen = (o, d) => (!o.from || o.from <= d) && (!o.to || o.to >= d);
function orgAt(code, d) { const o = occOf(code).find(o => isOpen(o, d)); return o ? o.org : ''; }
function orgOf(r) { if (!r) return ''; return OCC.some(o => o.room === r.code) ? orgAt(r.code, peil) : (r.org || ''); }
function orgDays(r, a, b) {                      // dagen per organisatie binnen [a, b]
  const out = {}; const rows = occOf(r.code);
  if (!rows.length) { if (r.org) out[r.org] = dnum(b) - dnum(a) + 1; return out; }
  for (const o of rows) { const s = Math.max(dnum(a), o.from ? dnum(o.from) : -1e9), e = Math.min(dnum(b), o.to ? dnum(o.to) : 1e9); if (e >= s) out[o.org] = (out[o.org] || 0) + e - s + 1; }
  return out;
}
function istaPeriod() { return pdates(S.settings.period) || { from: peil.slice(0, 4) + '-01-01', to: peil.slice(0, 4) + '-12-31' }; }
let per = null;
// ---------- Ista per periode: elke Ista-afrekening (bv. 01/03/2025 – 28/02/2026) heeft eigen kost, units en meterstanden
let PERIODS = [], READS = {}, CURP = '', CORR = [], READS_OK = false, CORR_OK = false;
const pdates = t => { const m = String(t || '').match(/(\d\d)\/(\d\d)\/(\d{4}).*?(\d\d)\/(\d\d)\/(\d{4})/); return m ? { from: `${m[3]}-${m[2]}-${m[1]}`, to: `${m[6]}-${m[5]}-${m[4]}` } : null; };
const pkeyOf = t => { const d = pdates(t); return d ? d.from.slice(0, 4) + '-' + d.to.slice(0, 4) : String(t || '').trim() || 'zonder periode'; };
const curP = () => PERIODS.find(p => p.pkey === CURP) || null;
const isLegacy = pk => { const p = PERIODS.find(x => x.pkey === pk); return !!p && p.key === 'ista' && !Object.keys(READS[pk] || {}).length; };
function rd(m, pk) { const r = READS[pk] && READS[pk][m.nr]; if (r) return r; return isLegacy(pk) && Number(m.units) ? { units: Number(m.units), note: '' } : null; }   // oude manier: verbruik stond in LK_IstaMeters
const hasReads = pk => Object.values(S.meters).some(m => Number(rd(m, pk)?.units) > 0);
function applyCur() { const p = curP(); S.settings = p ? { ...p } : { period: '', heatCost: 0, totalUnits: 0, rentTotal: 0, meterCount: 0 }; for (const m of Object.values(S.meters)) { const r = rd(m, CURP); m.u = r ? Number(r.units) || 0 : 0; m.rn = r ? r.note || '' : ''; } }
const S = { rooms: {}, doors: {}, meters: {}, settings: {} };      // seed baseline overlaid with live docs
let floor = 'f2', sel = null, zoom = 1;
try { const t = localStorage.getItem('lk.floor'); if (t) floor = t; } catch (e) {}

// ---------- data
function setStatus(kind, text) { $('#dot').className = 'dot ' + kind; $('#statusText').textContent = text; }
async function boot() {
  GEO = await fetch('geo.json?t=' + Date.now(), { cache: 'no-store' }).then(r => r.json());
  if (!GEO.floors.some(f => f.id === floor)) floor = 'f2';
  setStatus('', 'Aanmelden bij Microsoft 365…');
  const me = await LK.login(); if (!me) return;            // redirecting to login
  $('#who').textContent = me.name; $('#logout').hidden = false; $('#logout').onclick = () => LK.logout();
  setStatus('', 'Gegevens laden uit SharePoint…');
  await reload(true);
  buildStatic(); renderAll();
  await Promise.all(GEO.floors.map(async f => { try { IMG[f.id] = await LK.image(f.img); } catch (e) { IMG[f.id] = ''; } }));
  renderPlan();
  setStatus('live', 'Verbonden met SharePoint · ' + new Date().toLocaleTimeString('nl-BE', { hour: '2-digit', minute: '2-digit' }));
  setInterval(() => { if (!document.hidden && !document.activeElement?.closest('form,select,input,textarea')) reload().then(() => renderAll(true)); }, 60000);
}
async function reload(first) {
  const [rooms, doors, meters, orgs, settings, occ, costs, vo, imp, rent, idx, reads, corr, ixs] = await Promise.all(['rooms', 'doors', 'meters', 'orgs', 'settings', 'occ', 'costs', 'vo', 'imp', 'rent', 'idx', 'reads', 'corr', 'ixs'].map(k => LK.load(k).catch(() => null)));
  CORR = (corr || []).filter(x => x.cid && x.field); CORR_OK = !!corr;
  IXS = (ixs || []).filter(x => x.key && (x.building || 'Lakenhuis') === BLD); IXS_OK = !!ixs;
  READS = {}; READS_OK = !!reads; for (const r of reads || []) if (r.nr && r.pkey) (READS[r.pkey] || (READS[r.pkey] = {}))[r.nr] = r;
  COSTS = costs || []; VOS = (vo || []).filter(v => v.org); IMPS = imp || [];
  RENT = (rent || []).filter(r => r.org); IDX_ITEMS = (idx || []).filter(x => x.month && x.value !== ''); IDX = Object.fromEntries(IDX_ITEMS.map(x => [x.month, Number(x.value)]));
  // index.json wordt elke dag automatisch bijgewerkt vanuit Statbel (GitHub Action); ontbrekende maanden aanvullen + bewaren in LK_Index
  try { const j = await (await fetch('index.json?t=' + Date.now(), { cache: 'no-store' })).json(); IDX_AUTO = j.index2013 || {}; IDX_UPD = j.bijgewerkt || ''; } catch (e) { IDX_AUTO = {}; }
  for (const [k, v] of Object.entries(IDX_AUTO)) if (!(k in IDX)) IDX[k] = Number(v);
  syncIdx(); syncIxs();
  OCC = (occ || []).filter(o => o.room && o.org);
  if (!rooms) { setStatus('ro', 'Lijsten niet gevonden'); const n = $('#notice'); n.hidden = false; n.textContent = 'De SharePoint-lijsten bestaan nog niet. Laat IT eenmalig setup/ uitvoeren (zie handleiding).'; throw new Error('no lists'); }
  S.rooms = Object.fromEntries(rooms.map(r => [r.code, r])); S.doors = Object.fromEntries(doors.map(d => [d.code, d]));
  S.meters = Object.fromEntries(meters.map(m => [m.nr, m]));
  ORGS = (orgs || []).filter(o => o.name).map(o => ({ _id: o._id, name: o.name, color: o.color || '#e6e2d6', type: o.type || 'Huurder' })).sort((a, b) => a.name.localeCompare(b.name));
  PERIODS = (settings || []).filter(x => x.key === 'ista' || /^ista:/.test(x.key || '')).map(x => { const o = { ...x, pkey: pkeyOf(x.period), ...(pdates(x.period) || {}) }; for (const k of ['heatCost', 'totalUnits', 'rentTotal', 'meterCount']) o[k] = Number(o[k]) || 0; return o; }).sort((a, b) => (a.from || '').localeCompare(b.from || ''));
  if (!PERIODS.some(p => p.pkey === CURP)) { const w = PERIODS.filter(p => hasReads(p.pkey)); CURP = (w[w.length - 1] || PERIODS[PERIODS.length - 1] || {}).pkey || ''; }
  applyCur();
  { const rr = (settings || []).find(x => x.key === 'regels'); RULES_ID = rr ? rr._id : null; try { RULES = JSON.parse(rr && rr.rules || '{}'); } catch (e) { RULES = {}; } }
  { const gg = (settings || []).find(x => x.key === 'genegeerd'); IGN_ID = gg ? gg._id : null; try { IGN = new Set(JSON.parse(gg && gg.rules || '[]')); } catch (e) { IGN = new Set(); } }
  if (!per) { const y = +peil.slice(0, 4) - 1; per = { from: y + '-01-01', to: y + '-12-31' }; }   // standaard: vorig kalenderjaar
  if (!first) setStatus('live', 'Verbonden met SharePoint · ' + new Date().toLocaleTimeString('nl-BE', { hour: '2-digit', minute: '2-digit' }));
}
async function save(col, id, body) {
  const kind = col; const cur = col === 'occ' ? body : (S[col][id] || {});
  const obj = { ...body, _id: cur._id };
  try { await LK.save(kind, obj); if (col === 'occ') body._id = obj._id; }
  catch (e) { if (e.status === 403 || e.status === 401) { const er = new Error('geen bewerkrechten op de SharePoint-lijst'); er.code = 'permission_denied'; throw er; } throw e; }
  setStatus('live', 'Opgeslagen in SharePoint · ' + new Date().toLocaleTimeString('nl-BE', { hour: '2-digit', minute: '2-digit' }));
}

// ---------- derived
const m2 = r => (r.m2meas != null && r.m2meas !== '') ? Number(r.m2meas) : (r.m2plan != null ? Number(r.m2plan) : null);
const price = () => S.settings.totalUnits ? S.settings.heatCost / S.settings.totalUnits : 0;
const rent = () => S.settings.meterCount ? S.settings.rentTotal / S.settings.meterCount : 0;
const meterCost = m => (m.u || 0) * price() + rent();
function metersOf(code) { return Object.values(S.meters).filter(m => m.room === code); }
function roomOf(code) { return S.rooms[code]; }
function floorLabel(id) { return GEO.floors.find(f => f.id === id)?.label || id; }

// ---------- static UI
function buildStatic() {
  const fr = $('#floors');
  fr.innerHTML = GEO.floors.map(f => `<button data-f="${f.id}" aria-pressed="${f.id === floor}"><b>${esc(f.label)}</b><span>${esc(f.sub)}</span></button>`).join('');
  fr.onclick = e => { const b = e.target.closest('button'); if (!b) return; floor = b.dataset.f; sel = null; try { localStorage.setItem('lk.floor', floor); } catch (er) {} renderPlan(); renderPanel(); };
  const fopts = '<option value="">Alle verdiepingen</option>' + GEO.floors.map(f => `<option value="${f.id}">${esc(f.label)}</option>`).join('');
  $('#rFloor').innerHTML = fopts; $('#dFloor').innerHTML = fopts;
  $('#rOrg').innerHTML = '<option value="">Alle organisaties</option><option value="-">Zonder organisatie</option>' + ORGS.map(o => `<option>${esc(o.name)}</option>`).join('');
  ['#rFloor', '#rOrg', '#rQ'].forEach(s => $(s).oninput = renderRooms);
  ['#dFloor', '#dQ'].forEach(s => $(s).oninput = renderDoors);
  $('#q').oninput = renderPlan; $('#showDoors').onchange = renderPlan;
  $('#zIn').onclick = () => { zoom = Math.min(3, zoom * 1.25); applyZoom(); };
  $('#zOut').onclick = () => { zoom = Math.max(0.5, zoom / 1.25); applyZoom(); };
  $('#zFit').onclick = () => { zoom = 1; applyZoom(); };
  $('#peil').value = peil; $('#peil').onchange = e => { if (e.target.value) { peil = e.target.value; renderAll(); } };
  $('#pFrom').value = per.from; $('#pTo').value = per.to;
  const setPer = () => setPeriod($('#pFrom').value, $('#pTo').value);
  $('#pFrom').onchange = setPer; $('#pTo').onchange = setPer;
  yearSel('#pYear');
  $('#expOcc').onclick = () => exportCsv('Lakenhuis_bezetting.csv', ['ruimtecode', 'ruimte', 'organisatie', 'van', 'tot', 'opmerking'],
    [...OCC].sort((a, b) => a.room.localeCompare(b.room) || (a.from || '').localeCompare(b.from || '')).map(o => [o.room, roomOf(o.room)?.name || '', o.org, dfmt(o.from) || 'onbekend', dfmt(o.to) || 'lopend', o.note]));
  $('#tabs').onclick = e => { const b = e.target.closest('button'); if (!b) return; showView(b.dataset.v); };
  $('#legend').innerHTML = USES.map(u => `<span><i style="border-color:var(${USEV[u]})"></i>${u}</span>`).join('') +
    ORGS.map(o => `<span><i style="border-color:transparent;background:${o.color}"></i>${esc(o.name)}</span>`).join('');
  $('#expRooms').onclick = () => exportCsv('Lakenhuis_ruimten.csv', ['code', 'verdieping', 'ruimte', 'gebruik', 'organisatie', 'm2_plan', 'bron', 'm2_gemeten', 'ok', 'ista_meters', 'verwarming_eur', 'opmerking'],
    Object.values(S.rooms).sort((a, b) => a.code.localeCompare(b.code)).map(r => { const ms = metersOf(r.code); return [r.code, floorLabel(r.floor), r.name, r.use, orgOf(r), r.m2plan ?? '', r.src, r.m2meas ?? '', r.ok ? 'ja' : 'nee', ms.map(m => m.nr).join(' '), ms.reduce((s, m) => s + meterCost(m), 0).toFixed(2), r.note]; }));
  $('#expDoors').onclick = () => exportCsv('Lakenhuis_deuren.csv', ['code', 'verdieping', 'van', 'naar', 'type', 'maat', 'slot_badge', 'sleutel_cilinder', 'gecontroleerd', 'opmerking'],
    Object.values(S.doors).sort((a, b) => a.code.localeCompare(b.code)).map(d => [d.code, floorLabel(d.floor), d.fr, d.to, d.type, d.size, d.lock, d.key, d.checked ? 'ja' : 'nee', d.note]));
  $('#expIsta').onclick = () => exportCsv('Lakenhuis_ista_' + (CURP || 'periode') + '.csv', ['ista_periode', 'meternummer', 'ista_unit', 'ista_ruimte', 'verbruik_eenheden', 'ruimtecode', 'ruimte', 'organisatie', 'verwarming_eur', 'huur_meter_eur', 'totaal_eur', 'opmerking_periode', 'opmerking_meter'],
    Object.values(S.meters).map(m => { const r = roomOf(m.room) || {}; return [S.settings.period || '', m.nr, m.unit, m.istaRoom, String(m.u || 0).replace('.', ','), m.room, r.name || '', orgOf(r) || '', ((m.u || 0) * price()).toFixed(2), rent().toFixed(2), meterCost(m).toFixed(2), m.rn || '', m.note || '']; }));
}
function refreshOrgUI() {
  const cur = $('#rOrg').value;
  $('#rOrg').innerHTML = '<option value="">Alle organisaties</option><option value="-">Zonder organisatie</option>' + ORGS.map(o => `<option>${esc(o.name)}</option>`).join('');
  $('#rOrg').value = cur;
  $('#legend').innerHTML = USES.map(u => `<span><i style="border-color:var(${USEV[u]})"></i>${u}</span>`).join('') +
    ORGS.map(o => `<span><i style="border-color:transparent;background:${o.color}"></i>${esc(o.name)}</span>`).join('');
}
async function saveOrg(o, msgEl) {
  try { await LK.save('orgs', o); if (msgEl) { msgEl.className = 'saved'; msgEl.textContent = 'Opgeslagen'; }
    const orgs = await LK.load('orgs'); ORGS = orgs.filter(x => x.name).map(x => ({ _id: x._id, name: x.name, color: x.color || '#e6e2d6', type: x.type || 'Huurder' })).sort((a, b) => a.name.localeCompare(b.name));
    refreshOrgUI(); renderAll(true); }
  catch (e) { if (msgEl) { msgEl.className = 'err'; msgEl.textContent = 'Niet opgeslagen: ' + (e.status === 403 ? 'geen bewerkrechten.' : e.message); } }
}
function showView(v) {
  document.querySelectorAll('#tabs button').forEach(b => b.setAttribute('aria-selected', b.dataset.v === v));
  document.querySelectorAll('section.view').forEach(s => s.hidden = s.id !== 'v-' + v);
}
async function exportCsv(name, head, rows) {
  const q = v => { const s = String(v ?? ''); return /[;"\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
  const csv = '﻿' + [head, ...rows].map(r => r.map(q).join(';')).join('\r\n');
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' })); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
}

// ---------- plan
function applyZoom() { const svg = $('#sheet svg'), sh = $('#sheet'); if (!svg) return; const F = GEO.floors.find(f => f.id === floor); const fitH = Math.max(340, sh.clientHeight - 2), fitW = sh.clientWidth - 2; const base = Math.min(fitW, fitH * F.w / F.h); svg.style.width = (base * zoom) + 'px'; svg.style.margin = zoom <= 1 ? '0 auto' : '0'; }
addEventListener('resize', () => applyZoom());
function renderPlan() {
  document.querySelectorAll('#floors button').forEach(b => b.setAttribute('aria-pressed', b.dataset.f === floor));
  const F = GEO.floors.find(f => f.id === floor);
  const q = $('#q').value.trim().toLowerCase();
  let g = '';
  for (const [id, geo] of Object.entries(GEO.rooms)) {
    if (geo.floor !== floor) continue;
    if (geo.out) { g += `<path class="n out" d="${geo.poly.map(p => 'M' + p.replace(/ /g, 'L') + 'Z').join('')}" fill="${css('--x')}" stroke="${css('--x')}" style="pointer-events:none"/>`; continue; }
    const isRef = !!geo.ref; const code = isRef ? geo.ref : id;
    const r = roomOf(code) || {};
    const stroke = css(USEV[r.use] || '--t');
    const fill = isRef ? css('--ovm') : (orgColor(orgOf(r)) || stroke);
    const hit = !q || [code, r.name, orgOf(r)].join(' ').toLowerCase().includes(q);
    const d = geo.poly.map(p => 'M' + p.replace(/ /g, 'L') + 'Z').join('');
    const lbl = short(code) + (isRef ? '*' : '');
    const tw = lbl.length * 11.6 + 14;
    g += `<g class="room${sel === code ? ' sel' : ''}${hit ? '' : ' dim'}" data-code="${esc(code)}" tabindex="0" role="button" aria-label="${esc(code + ' ' + (r.name || ''))}">
      <path class="${(orgColor(orgOf(r)) || isRef) ? 'o' : 'n'}" d="${d}" fill="${fill}" stroke="${stroke}" ${isRef ? 'stroke-dasharray="10 7"' : ''}/>
      <g class="lbl"><rect x="${geo.lbl[0] - tw / 2}" y="${geo.lbl[1] - 15}" width="${tw}" height="30" rx="6" stroke="${stroke}" stroke-width="2.5" fill="${orgColor(orgOf(r)) || '#fff'}"/>
      <text x="${geo.lbl[0]}" y="${geo.lbl[1] + 7}" text-anchor="middle" fill="${stroke}" style="stroke:none">${esc(lbl)}</text></g></g>`;
  }
  if (F.lift) g += `<g class="lbl"><rect x="${F.lift[0] - 30}" y="${F.lift[1] - 15}" width="60" height="30" rx="6" stroke="${css('--g')}" stroke-width="2.5"/><text x="${F.lift[0]}" y="${F.lift[1] + 7}" text-anchor="middle" fill="${css('--g')}" style="stroke:none">LIFT</text></g>`;
  if ($('#showDoors').checked) for (const [id, dg] of Object.entries(GEO.doors)) {
    if (dg.floor !== floor) continue; const t = 'D-' + short(id.replace(/^D-/, '')).replace(/^/, ''); const lab = id; const w = lab.length * 8.6 + 10;
    g += `<g class="door"><rect x="${dg.pt[0] - w / 2}" y="${dg.pt[1] - 11}" width="${w}" height="22" rx="3"/><text x="${dg.pt[0]}" y="${dg.pt[1] + 5}" text-anchor="middle">${esc(lab)}</text></g>`;
  }
  $('#sheet').innerHTML = `<svg viewBox="0 0 ${F.w} ${F.h}" role="img" aria-label="Plan ${esc(F.label)}"><image href="${IMG[F.id] || ''}" width="${F.w}" height="${F.h}"/>${g}</svg>`;
  applyZoom();
  $('#sheet svg').onclick = e => { const el = e.target.closest('.room'); if (el) select(el.dataset.code); };
  $('#sheet svg').onkeydown = e => { if ((e.key === 'Enter' || e.key === ' ') && e.target.closest('.room')) { e.preventDefault(); select(e.target.closest('.room').dataset.code); } };
}
function select(code) {
  const r = roomOf(code); if (!r) return;
  if (r.floor !== floor) { floor = r.floor; }
  sel = code; showView('plan'); renderPlan(); renderPanel();
  if (window.innerWidth < 860) $('#panel').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

// ---------- panel
function renderPanel() {
  const P = $('#panel');
  if (!sel || !roomOf(sel)) { P.innerHTML = `<p class="empty">Klik op een ruimte in het plan om de gegevens te zien en aan te passen.</p>${floorSummary()}`; return; }
  const r = roomOf(sel), ms = metersOf(sel), doors = Object.values(S.doors).filter(d => (d.fr + ' / ' + d.to).split(' / ').includes(sel));
  const heat = ms.reduce((s, m) => s + meterCost(m), 0);
  const dis = canWrite ? '' : 'disabled';
  P.innerHTML = `
    <div><h2><span class="mono">${esc(r.code)}</span>${esc(r.name)}</h2>
      <div class="chips" style="margin-top:6px"><span class="chip ${USEC[r.use] || ''}">${esc(r.use)}</span><span class="chip">${esc(floorLabel(r.floor))}</span>
      ${orgOf(r) ? `<span class="chip" style="background:${orgColor(orgOf(r)) || 'var(--paper)'};color:#1d2328">${esc(orgOf(r))}</span>` : ''}
      ${r.ok ? '<span class="chip okc">Gecontroleerd</span>' : (r.src === 'Te meten' && r.m2meas == null ? '<span class="chip warn">Te meten</span>' : '')}</div></div>
    <div class="occbox"><div class="sub">Bezetting (historiek)</div>
      ${occOf(r.code).length ? `<div class="occlist">${occOf(r.code).map(o => `<div class="occitem${isOpen(o, peil) ? ' now' : ''}" data-id="${esc(o._id)}">
        <div class="occorg"><span class="swatch" style="background:${orgColor(o.org)}"></span>${esc(o.org)}${isOpen(o, peil) ? ' <span class="chip okc" style="font-size:11px">nu</span>' : ''}${canWrite ? '<button type="button" class="occdel" title="Deze bezetting verwijderen" aria-label="Verwijderen">✕</button><span class="occconf" hidden>Verwijderen? <button type="button" class="btn occyes">Ja</button> <button type="button" class="btn occno">Nee</button></span>' : ''}</div>
        <div class="two"><label>Van<input type="date" data-k="from" value="${esc(o.from)}" ${dis}></label><label>Tot<input type="date" data-k="to" value="${esc(o.to)}" ${dis}></label></div></div>`).join('')}</div>
        <p class="empty" style="margin:4px 0 0;font-size:12px">Leeg 'Van' = datum onbekend · leeg 'Tot' = loopt nog.</p>` : '<p class="empty" style="margin:0;font-size:13px">Nog geen bezetting geregistreerd.</p>'}
      ${canWrite ? `<form class="edit" id="fOcc" style="margin-top:8px"><div class="two"><div class="row"><label for="oOrg">Nieuwe bezetting / vertrek</label><select id="oOrg">${[...ORGS].sort((a, b) => (b.name === 'De Overmolen') - (a.name === 'De Overmolen')).map(o => `<option ${o.name === 'De Overmolen' ? 'value="De Overmolen"' : ''}>${o.name === 'De Overmolen' ? 'Vertrek → terug naar De Overmolen' : esc(o.name)}</option>`).join('')}</select></div>
        <div class="row"><label for="oDate">Vanaf datum</label><input type="date" id="oDate" value="${peil}" required></div></div>
        <div class="btns"><button class="btn primary" type="submit">Registreren</button><span id="oMsg"></span></div></form>` : ''}</div>
    <form class="edit" id="fRoom">
      <div class="row"><label for="fName">Ruimte</label><input id="fName" value="${esc(r.name)}" ${dis}></div>
      <div class="two"><div class="row"><label for="fUse">Gebruik</label><select id="fUse" ${dis}>${USES.map(u => `<option ${u === r.use ? 'selected' : ''}>${u}</option>`).join('')}</select></div>
      <div class="row"><label>Organisatie op ${dfmt(peil)}</label><div style="padding:7px 0">${orgOf(r) ? `<span class="swatch" style="background:${orgColor(orgOf(r))}"></span>${esc(orgOf(r))}` : '<span class="empty">– leeg –</span>'}</div></div></div>
      <div class="two"><div class="row"><label for="fM2p">m² plan</label><input id="fM2p" class="mono" inputmode="decimal" value="${r.m2plan ?? ''}" ${dis}></div>
      <div class="row"><label for="fM2m">m² gemeten</label><input id="fM2m" class="mono" inputmode="decimal" value="${r.m2meas ?? ''}" ${dis}></div></div>
      <div class="two"><div class="row"><label for="fSrc">Bron</label><select id="fSrc" ${dis}>${SRCS.map(s => `<option ${s === r.src ? 'selected' : ''}>${s}</option>`).join('')}</select></div>
      <div class="row"><label>&nbsp;</label><label class="check" for="fOk"><input type="checkbox" id="fOk" ${r.ok ? 'checked' : ''} ${dis}> Gecontroleerd (OK)</label></div></div>
      <div class="row"><label for="fNote">Opmerking</label><textarea id="fNote" ${dis}>${esc(r.note)}</textarea></div>
      <div class="btns">${canWrite ? '<button class="btn primary" type="submit">Opslaan</button>' : '<span class="empty" style="font-size:12px">Alleen lezen</span>'}<span id="fMsg"></span></div>
    </form>
    <div><div class="sub">Ista-meters (${ms.length})</div>
      ${ms.length ? `<ul class="mini">${ms.map(m => `<li><span class="mono">${esc(m.nr)}</span><span>${(m.u || 0).toLocaleString('nl-BE')} units</span><span class="num">${eur(meterCost(m))}</span></li>`).join('')}
        <li><b>Verwarming ${esc(S.settings.period)}</b><b class="num">${eur(heat)}</b></li></ul>` : '<p class="empty" style="margin:0;font-size:13px">Nog geen meter gekoppeld. Koppel meters in de tab Ista-meters.</p>'}</div>
    <div><div class="sub">Deuren (${doors.length})</div>${doors.length ? `<ul class="mini">${doors.map(d => `<li><span class="mono">${esc(d.code)}</span><span>${esc(d.fr === sel ? '→ ' + d.to : '← ' + d.fr)}</span><span>${d.checked ? '✓' : ''}</span></li>`).join('')}</ul>` : '<p class="empty" style="margin:0;font-size:13px">Geen deuren gekoppeld.</p>'}</div>
    ${r.oldCode ? `<p class="empty" style="margin:0;font-size:12px">Oude code: ${esc(r.oldCode)}${r.updatedAt ? ' · gewijzigd ' + new Date(r.updatedAt).toLocaleString('nl-BE') : ''}</p>` : ''}`;
  const P2 = $('#panel');
  const occTable = P2.querySelector('.occlist');
  if (occTable) occTable.onclick = async e => {
    const item = e.target.closest('.occitem'); if (!item) return;
    const conf = item.querySelector('.occconf'), del = item.querySelector('.occdel');
    if (e.target.closest('.occdel')) { conf.hidden = false; del.hidden = true; return; }
    if (e.target.closest('.occno')) { conf.hidden = true; del.hidden = false; return; }
    if (e.target.closest('.occyes')) {
      const o = OCC.find(x => String(x._id) === item.dataset.id); if (!o) return;
      try { await LK.remove('occ', o._id); OCC = OCC.filter(x => x !== o); await syncRoomOrg(r); setStatus('live', 'Bezetting verwijderd · ' + new Date().toLocaleTimeString('nl-BE', { hour: '2-digit', minute: '2-digit' })); renderAll(true); renderPanel(); }
      catch (er) { setStatus('ro', 'Niet verwijderd: ' + (er.status === 403 ? 'geen bewerkrechten' : er.message)); }
    }
  };
  if (occTable) occTable.onchange = async e => {
    const inp = e.target.closest('input[data-k]'); if (!inp) return; const o = OCC.find(x => String(x._id) === inp.closest('.occitem').dataset.id);
    const next = { ...o, [inp.dataset.k]: inp.value };
    if (next.from && next.to && next.to < next.from) { inp.style.outline = '2px solid var(--bad)'; setStatus('ro', "'Tot' ligt vóór 'Van'"); return; }
    try { await save('occ', o._id, next); Object.assign(o, next); syncRoomOrg(r); renderAll(true); } catch (er) { inp.style.outline = '2px solid var(--bad)'; setStatus('ro', 'Niet opgeslagen: ' + (er.code || er.message)); }
  };
  if ($('#fOcc')) $('#fOcc').onsubmit = async e => {
    e.preventDefault(); const msg = $('#oMsg'); const D = $('#oDate').value, org = $('#oOrg').value || 'De Overmolen'; if (!D) return;
    const open = occOf(r.code).filter(o => isOpen(o, D));
    if (!org && !open.length) { msg.className = 'err'; msg.textContent = 'Op die datum zit er niemand.'; return; }
    if (org && open.some(o => o.org === org)) { msg.className = 'err'; msg.textContent = org + ' zit hier al op die datum.'; return; }
    if (open.some(o => o.from && o.from > addDays(D, -1))) { msg.className = 'err'; msg.textContent = 'Een bezetting start op die dag zelf. Pas de datums in de tabel aan.'; return; }
    if (OCC.some(o => o.room === r.code && o.from && o.from > D) && org) { msg.className = 'err'; msg.textContent = 'Er is al een latere bezetting. Pas de datums in de tabel aan.'; return; }
    try {
      msg.className = ''; msg.textContent = 'Opslaan…';
      for (const o of open) { const next = { ...o, to: addDays(D, -1) }; await save('occ', o._id, next); Object.assign(o, next); }
      if (org) { const row = { room: r.code, org, from: D, to: '', note: '' }; await save('occ', null, row); OCC.push(row); }
      await syncRoomOrg(r); msg.className = 'saved'; msg.textContent = 'Geregistreerd'; renderAll(true); renderPanel();
    } catch (er) { msg.className = 'err'; msg.textContent = 'Niet opgeslagen: ' + (er.code === 'permission_denied' ? 'geen bewerkrechten.' : (er.message || er.code)); }
  };
  $('#fRoom').onsubmit = async e => {
    e.preventDefault(); const msg = $('#fMsg');
    const num = v => { const t = String(v).trim().replace(',', '.'); return t === '' ? null : (isNaN(+t) ? NaN : +t); };
    const p = num($('#fM2p').value), mm = num($('#fM2m').value);
    if (Number.isNaN(p) || Number.isNaN(mm)) { msg.className = 'err'; msg.textContent = 'm² moet een getal zijn (bv. 18,5).'; return; }
    const body = { ...r, name: $('#fName').value.trim(), use: $('#fUse').value, m2plan: p, m2meas: mm, src: mm != null ? 'Gemeten' : $('#fSrc').value, ok: $('#fOk').checked, note: $('#fNote').value.trim() };
    try { msg.className = ''; msg.textContent = 'Opslaan…'; await save('rooms', r.code, body); S.rooms[r.code] = body; msg.className = 'saved'; msg.textContent = 'Opgeslagen'; renderAll(true); }
    catch (er) { msg.className = 'err'; msg.textContent = 'Niet opgeslagen: ' + (er.code === 'permission_denied' ? 'geen bewerkrechten.' : (er.message || er.code || 'fout')); }
  };
}
async function syncRoomOrg(r) {
  const now = orgAt(r.code, ymd(new Date()));
  if ((r.org || '') !== now) { const body = { ...r, org: now }; try { await save('rooms', r.code, body); S.rooms[r.code] = body; } catch (e) {} }
}
function floorSummary() {
  const rs = Object.values(S.rooms).filter(r => r.floor === floor);
  const tot = rs.reduce((s, r) => s + (m2(r) || 0), 0), todo = rs.filter(r => m2(r) == null).length;
  const byOrg = {}; rs.forEach(r => { if (orgOf(r)) byOrg[orgOf(r)] = (byOrg[orgOf(r)] || 0) + (m2(r) || 0); });
  return `<div><div class="sub">${esc(floorLabel(floor))}</div><dl class="kv"><dt>Ruimten</dt><dd>${rs.length}</dd><dt>Gekende m²</dt><dd class="mono">${m2f(tot)}</dd><dt>Nog te meten</dt><dd>${todo}</dd></dl></div>
    ${Object.keys(byOrg).length ? `<div><div class="sub">Per organisatie</div><ul class="mini">${Object.entries(byOrg).map(([o, v]) => `<li><span><span class="swatch" style="background:${orgColor(o)}"></span>${esc(o)}</span><span class="mono">${m2f(v)}</span></li>`).join('')}</ul></div>` : ''}`;
}

// ---------- tables
function renderRooms() {
  const f = $('#rFloor').value, o = $('#rOrg').value, q = $('#rQ').value.trim().toLowerCase();
  const rs = Object.values(S.rooms).filter(r => (!f || r.floor === f) && (!o || (o === '-' ? !orgOf(r) : orgOf(r) === o)) && (!q || [r.code, r.name, orgOf(r), r.note].join(' ').toLowerCase().includes(q)))
    .sort((a, b) => GEO.floors.findIndex(x => x.id === a.floor) - GEO.floors.findIndex(x => x.id === b.floor) || a.code.localeCompare(b.code));
  $('#tRooms').innerHTML = `<thead><tr><th>Code</th><th>Ruimte</th><th>Gebruik</th><th>Organisatie</th><th class="num">m² plan</th><th>Bron</th><th class="num">m² gemeten</th><th>OK</th><th class="num">Ista</th><th class="num">Verwarming</th></tr></thead><tbody>` +
    rs.map(r => { const ms = metersOf(r.code); return `<tr class="click" data-code="${esc(r.code)}"><td class="mono">${esc(r.code)}</td><td class="wrap">${esc(r.name)}</td><td><span class="chip ${USEC[r.use] || ''}">${esc(r.use)}</span></td>
      <td>${orgOf(r) ? `<span class="swatch" style="background:${orgColor(orgOf(r))}"></span>${esc(orgOf(r))}` : '<span class="empty">–</span>'}</td><td class="num mono">${r.m2plan ?? ''}</td>
      <td style="color:${r.src === 'Te meten' && r.m2meas == null ? 'var(--bad)' : 'inherit'}">${esc(r.src)}</td><td class="num mono">${r.m2meas ?? ''}</td><td>${r.ok ? '✓' : ''}</td><td class="num">${ms.length || ''}</td><td class="num mono">${ms.length ? eur(ms.reduce((s, m) => s + meterCost(m), 0)) : ''}</td></tr>`; }).join('') + '</tbody>';
  $('#tRooms').onclick = e => { const tr = e.target.closest('tr.click'); if (tr) select(tr.dataset.code); };
}
function renderDoors() {
  const f = $('#dFloor').value, q = $('#dQ').value.trim().toLowerCase(); const dis = canWrite ? '' : 'disabled';
  const ds = Object.values(S.doors).filter(d => (!f || d.floor === f) && (!q || [d.code, d.fr, d.to, d.type, d.note, d.key].join(' ').toLowerCase().includes(q)))
    .sort((a, b) => GEO.floors.findIndex(x => x.id === a.floor) - GEO.floors.findIndex(x => x.id === b.floor) || a.code.localeCompare(b.code));
  $('#tDoors').innerHTML = `<thead><tr><th>Code</th><th>Van</th><th>Naar</th><th>Type</th><th>Maat</th><th>Slot / badge</th><th>Sleutel- / cilindernr</th><th>OK</th><th>Opmerking</th></tr></thead><tbody>` +
    ds.map(d => `<tr data-code="${esc(d.code)}"><td class="mono">${esc(d.code)}</td><td class="mono">${esc(d.fr)}</td><td class="mono">${esc(d.to)}</td><td>${esc(d.type)}</td><td class="mono">${esc(d.size)}</td>
      <td><select data-f="lock" ${dis} aria-label="Slot ${esc(d.code)}">${LOCKS.map(l => `<option ${l === (d.lock || '') ? 'selected' : ''} value="${esc(l)}">${l || '–'}</option>`).join('')}</select></td>
      <td><input data-f="key" ${dis} value="${esc(d.key)}" class="mono" style="width:120px;padding:4px 6px;border:1px solid var(--line);border-radius:4px;background:var(--paper)" aria-label="Sleutel ${esc(d.code)}"></td>
      <td><input type="checkbox" data-f="checked" ${d.checked ? 'checked' : ''} ${dis} aria-label="Gecontroleerd ${esc(d.code)}"></td><td class="wrap">${esc(d.note)}</td></tr>`).join('') + '</tbody>';
  $('#tDoors').onchange = async e => {
    const el = e.target.closest('[data-f]'); if (!el) return; const code = el.closest('tr').dataset.code; const d = S.doors[code];
    const body = { ...d, [el.dataset.f]: el.type === 'checkbox' ? el.checked : el.value.trim() };
    try { await save('doors', code, body); S.doors[code] = body; } catch (er) { el.style.outline = '2px solid var(--bad)'; setStatus('ro', 'Niet opgeslagen: ' + (er.code || er.message)); }
  };
}
// getal uit invoer: "39.584,70", "39584,70", "39584.70" → 39584.7
const pnum = v => { let s = String(v ?? '').trim().replace(/[\s€]/g, ''); if (!s) return 0;
  if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.'); else if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, ''); return Number(s) || 0; };
function renderIsta() {
  const st = S.settings, P0 = curP(); $('#istaPeriod').textContent = P0 ? 'Ista-periode ' + (st.period || P0.pkey) : 'Nog geen Ista-periode';
  const ms = Object.values(S.meters); const linked = ms.filter(m => m.room).length;
  const totUnits = ms.reduce((s, m) => s + (m.u || 0), 0);
  const nf = v => v ? String(v).replace('.', ',') : '';
  const inp = (id, v, w) => `<input id="${id}" value="${v}" style="width:${w}px;padding:3px 6px;border:1px solid var(--line);border-radius:4px;background:var(--paper)">`;
  const psel = `<select id="iSel" aria-label="Ista-periode" style="font-weight:600">${PERIODS.length ? PERIODS.slice().reverse().map(p => `<option value="${esc(p.pkey)}"${p.pkey === CURP ? ' selected' : ''}>${esc(p.pkey)}${p.period ? ' (' + esc(p.period) + ')' : ''}${hasReads(p.pkey) ? '' : ' – nog leeg'}</option>`).join('') : '<option value="">– geen –</option>'}</select>`;
  $('#istaCards').innerHTML = `
    <div class="card"><span class="k">Ista-periode</span><span>${psel}</span>
      <span class="k">Elk jaar een nieuwe periode met nieuwe cijfers van Ista. Oude periodes blijven bewaard.</span>
      ${canWrite ? `<details id="iNewBox"><summary class="k" style="cursor:pointer;color:var(--accent)">+ Nieuwe periode</summary>
        <div style="display:flex;gap:6px;flex-wrap:wrap;margin-top:6px;align-items:center"><label class="k">Van <input type="date" id="iNF"></label><label class="k">Tot <input type="date" id="iNT"></label><button class="btn" id="iNAdd" style="font-size:12px">Maak periode</button></div></details>` : ''}</div>` +
    (canWrite && P0 ? `
    <div class="card"><span class="k">Gegevens van deze periode (aanpassen en Enter)</span>
      <span class="k">Periode ${inp('iPer', esc(st.period || ''), 190)}</span>
      <span class="k">Verwarmingskost € ${inp('iCost', nf(st.heatCost), 100)}</span>
      <span class="k">Units totaal ${inp('iUnits', nf(st.totalUnits), 110)} <button class="btn" id="iSum" title="Som van het verbruik van alle meters overnemen" style="font-size:11px">= som meters (${totUnits.toLocaleString('nl-BE')})</button></span>
      <span class="k">${price().toLocaleString('nl-BE', { maximumFractionDigits: 6 })} € per unit${st.totalUnits && Math.abs(st.totalUnits - totUnits) > 1 ? ` · <b class="err">units totaal ≠ som meters</b>` : ''}</span></div>` : `
    <div class="card"><span class="k">Verwarmingskost (Ista, incl. btw)</span><span class="v">${eur(st.heatCost)}</span><span class="k">${Number(st.totalUnits || 0).toLocaleString('nl-BE')} units · ${price().toLocaleString('nl-BE', { maximumFractionDigits: 6 })} €/unit</span></div>`) + `
    <div class="card"><span class="k">Meters gekoppeld aan een ruimte</span><span class="v">${linked} / ${ms.length}</span><div class="bar"><span style="width:${ms.length ? linked / ms.length * 100 : 0}%;background:var(--accent)"></span></div><span class="k">Huur kostenverdelers: ${eur(st.rentTotal)} (${st.meterCount || 0} meters)</span></div>`;
  const opts = r => '<option value="">– kies ruimte –</option>' + GEO.floors.map(f => `<optgroup label="${esc(f.label)}">` + Object.values(S.rooms).filter(x => x.floor === f.id).sort((a, b) => a.code.localeCompare(b.code))
    .map(x => `<option value="${esc(x.code)}" ${x.code === r ? 'selected' : ''}>${esc(x.code)} · ${esc(x.name)}</option>`).join('') + '</optgroup>').join('');
  const dis = canWrite ? '' : 'disabled', ed = canWrite && P0;
  $('#tIsta').innerHTML = `<thead><tr><th>Meternr</th><th>Unit</th><th>Ruimte (Ista)</th><th class="num">Verbruik ${esc(CURP)}</th><th>Ruimte in gebouw</th><th>Organisatie</th><th class="num">Verwarming</th><th class="num">Totaal</th><th>Opmerking ${esc(CURP)}</th><th>Opmerking meter (vast)</th></tr></thead><tbody>` +
    ms.sort((a, b) => String(a.nr).localeCompare(String(b.nr))).map(m => { const r = roomOf(m.room); return `<tr data-nr="${esc(m.nr)}"><td class="mono">${esc(m.nr)}</td><td class="mono">${esc(m.unit)}</td><td>${esc(m.istaRoom)}</td>
      <td class="num mono">${ed ? `<input class="ivu" inputmode="decimal" value="${m.u ? String(m.u).replace('.', ',') : ''}" placeholder="0" aria-label="Verbruik meter ${esc(m.nr)}" style="width:96px;text-align:right">` : (m.u || 0).toLocaleString('nl-BE')}</td><td><select ${dis} aria-label="Ruimte voor meter ${esc(m.nr)}" style="${m.room ? '' : 'border-color:var(--bad)'}">${opts(m.room)}</select>${r ? ` <button class="btn" data-go="${esc(r.code)}" style="padding:2px 8px;font-size:12px">plan</button>` : ''}</td>
      <td>${orgOf(r) ? `<span class="swatch" style="background:${orgColor(orgOf(r))}"></span>${esc(orgOf(r))}` : (r ? '<span class="empty">–</span>' : '')}</td>
      <td class="num mono">${eur((m.u || 0) * price())}</td><td class="num mono">${eur(meterCost(m))}</td>
      <td class="wrap">${ed ? `<input class="inote" value="${esc(m.rn || '')}" placeholder="bv. schatting" aria-label="Opmerking ${esc(CURP)} meter ${esc(m.nr)}" style="width:100%;min-width:170px;font-size:12px">` : esc(m.rn)}</td>
      <td class="wrap">${canWrite ? `<input class="imnote" value="${esc(m.note || '')}" placeholder="opmerking" aria-label="Vaste opmerking meter ${esc(m.nr)}" style="width:100%;min-width:170px;font-size:12px;color:var(--muted)">` : esc(m.note)}</td></tr>`; }).join('') +
    `</tbody><tfoot><tr><th colspan="3">Totaal</th><th class="num mono">${totUnits.toLocaleString('nl-BE')}</th><th colspan="2"></th><th class="num mono">${eur(totUnits * price())}</th><th class="num mono">${eur(ms.reduce((s, m) => s + meterCost(m), 0))}</th><th colspan="2"></th></tr></tfoot>`;
  const fail = (el, er) => { if (el) el.style.outline = '2px solid var(--bad)'; setStatus('ro', 'Niet opgeslagen: ' + (er.code || er.message)); };
  $('#tIsta').onchange = async e => {
    const tr = e.target.closest('tr'); if (!tr || !tr.dataset.nr) return; const nr = tr.dataset.nr;
    const iv = e.target.closest('input.ivu'), nt = e.target.closest('input.inote'), mn = e.target.closest('input.imnote');
    if (iv || nt) { try { await saveRead(nr, iv ? { units: pnum(iv.value) } : { note: nt.value.trim() }); PSC = {}; if (iv) renderAll(true); } catch (er) { fail(iv || nt, er); } return; }
    if (mn) { const body = { ...S.meters[nr], note: mn.value.trim() }; try { await save('meters', nr, body); S.meters[nr].note = body.note; } catch (er) { fail(mn, er); } return; }
    const s = e.target.closest('select'); if (!s) return; const body = { ...S.meters[nr], room: s.value };
    try { await save('meters', nr, body); S.meters[nr].room = s.value; PSC = {}; renderAll(true); } catch (er) { fail(s, er); } };
  $('#tIsta').onclick = e => { const b = e.target.closest('[data-go]'); if (b) select(b.dataset.go); };
  $('#iSel').onchange = () => { CURP = $('#iSel').value; applyCur(); renderAll(true); };
  if (!canWrite) { $('#istaNew').innerHTML = ''; return; }
  { const last = PERIODS[PERIODS.length - 1]; if (last && last.to) { $('#iNF').value = addDays(last.to, 1); const t = addDays(last.to, 1); $('#iNT').value = addDays((+t.slice(0, 4) + 1) + t.slice(4), -1); } }
  $('#iNAdd').onclick = async () => {
    const f = $('#iNF').value, t = $('#iNT').value; if (!f || !t || t < f) { setStatus('ro', 'Kies een geldige periode (van – tot)'); return; }
    const period = dfmt(f) + ' – ' + dfmt(t), pk = pkeyOf(period);
    if (PERIODS.some(p => p.pkey === pk)) { setStatus('ro', 'Periode ' + pk + ' bestaat al'); return; }
    const prev = PERIODS[PERIODS.length - 1] || {}, o = { key: 'ista:' + pk, period, heatCost: 0, totalUnits: 0, rentTotal: prev.rentTotal || 0, meterCount: prev.meterCount || 0 };
    try { await LK.save('settings', o); PERIODS.push({ ...o, pkey: pk, from: f, to: t }); PERIODS.sort((a, b) => (a.from || '').localeCompare(b.from || '')); CURP = pk; applyCur(); PSC = {}; renderAll(true); setStatus('live', 'Nieuwe Ista-periode ' + pk + ' gemaakt – vul de cijfers van Ista in'); }
    catch (er) { setStatus('ro', 'Periode niet gemaakt: ' + er.message); }
  };
  if (!P0) { $('#istaNew').innerHTML = '<span class="empty">Maak eerst een Ista-periode (kaart links boven).</span>'; return; }
  const saveSet = async ch => { const p = curP(), o = { _id: p._id, key: p.key, ...ch };
    try { await LK.save('settings', o); Object.assign(p, ch); if (ch.period) { const d = pdates(ch.period); if (d) Object.assign(p, d); } applyCur(); PSC = {}; renderAll(true); } catch (er) { setStatus('ro', 'Ista-gegevens niet opgeslagen: ' + er.message); } };
  $('#iPer').onchange = () => { const v = $('#iPer').value.trim(); if (pkeyOf(v) !== CURP) { setStatus('ro', 'De jaren van de periode kunnen niet veranderen – maak een nieuwe periode'); $('#iPer').value = S.settings.period || ''; return; } saveSet({ period: v }); };
  $('#iCost').onchange = () => saveSet({ heatCost: pnum($('#iCost').value) });
  $('#iUnits').onchange = () => saveSet({ totalUnits: pnum($('#iUnits').value) });
  $('#iSum').onclick = () => saveSet({ totalUnits: Math.round(totUnits * 100) / 100 });
  $('#istaNew').innerHTML = `<b>Meter toevoegen</b>
    <input id="nNr" placeholder="Meternummer" style="width:120px"> <input id="nUnit" placeholder="Ista-groep (bv. 0016)" style="width:140px">
    <input id="nIr" placeholder="Ruimte volgens Ista" style="width:150px"> <select id="nRoom">${opts('')}</select>
    <input id="nUnits" inputmode="decimal" placeholder="Verbruik ${esc(CURP)}" style="width:130px"> <input id="nNote" placeholder="Opmerking (bv. schatting)" style="width:200px">
    <button class="btn" id="nAdd">Toevoegen</button>`;
  $('#nAdd').onclick = async () => {
    const nr = $('#nNr').value.trim(); if (!nr) { setStatus('ro', 'Vul het meternummer in'); return; }
    if (S.meters[nr]) { setStatus('ro', 'Meter ' + nr + ' bestaat al – pas het verbruik aan in de tabel'); return; }
    const o = { nr, unit: $('#nUnit').value.trim(), istaRoom: $('#nIr').value.trim(), room: $('#nRoom').value, note: '' };
    try { await LK.save('meters', o); S.meters[nr] = o; const u = pnum($('#nUnits').value), n = $('#nNote').value.trim(); if (u || n) await saveRead(nr, { units: u, note: n }); applyCur(); PSC = {}; renderAll(true); setStatus('live', 'Meter ' + nr + ' toegevoegd'); }
    catch (er) { setStatus('ro', 'Meter niet toegevoegd: ' + (er.status === 403 ? 'geen bewerkrechten' : er.message)); }
  };
}
// meterstand van de gekozen periode bewaren (LK_IstaStanden); oude periode eerst volledig overzetten
async function saveRead(nr, ch) {
  if (!READS_OK) { const e = new Error('lijst LK_IstaStanden ontbreekt'); throw e; }
  const pk = CURP; if (!pk) throw new Error('geen Ista-periode gekozen');
  if (isLegacy(pk)) { const rows = Object.values(S.meters).filter(m => Number(m.units) || m.nr === nr).map(m => ({ nr: m.nr, pkey: pk, units: Number(m.units) || 0, note: '' }));
    await LK.batch(rows.map(o => ({ kind: 'reads', op: 'add', obj: o })));
    READS[pk] = {}; for (const r of await LK.load('reads') || []) if (r.nr && r.pkey) (READS[r.pkey] || (READS[r.pkey] = {}))[r.nr] = r; }
  const cur = (READS[pk] || {})[nr], o = { ...(cur || { nr, pkey: pk, units: 0, note: '' }), ...ch };
  await LK.save('reads', o); (READS[pk] || (READS[pk] = {}))[nr] = o; applyCur();
  setStatus('live', 'Opgeslagen in SharePoint · ' + new Date().toLocaleTimeString('nl-BE', { hour: '2-digit', minute: '2-digit' }));
}
function orgUse(n) {
  const has = s => String(s || '').split(' + ').includes(n), u = [];
  const c = (k, l) => l && u.push(l + ' ' + k);
  c('ruimte(n)', Object.values(S.rooms).filter(r => r.org === n).length);
  c('bezettingslijn(en)', OCC.filter(o => o.org === n).length);
  c('huurlijn(en)', RENT.filter(r => r.org === n).length);
  c('kost(en)', COSTS.filter(x => has(x.org)).length);
  c('voorschot(ten)', VOS.filter(v => v.org === n).length);
  return u;
}
function bindOrgColors() {
  $('#tOrgs').onclick = async e => {
    const b = e.target.closest('.odel'); if (!b) return; const o = ORGS.find(x => x.name === b.closest('tr').dataset.org); if (!o) return;
    const u = orgUse(o.name);
    if (o.type === 'Eigenaar') { setStatus('ro', o.name + ' is de eigenaar en kan niet verwijderd worden'); return; }
    if (u.length) { setStatus('ro', o.name + ' niet verwijderd: nog gekoppeld aan ' + u.join(', ') + '. Vertrekt de huurder? Geef dan een einddatum (Tot) in Bezetting en Huur & index.'); return; }
    if (!confirm('Organisatie ' + o.name + ' verwijderen?')) return;
    try { await LK.remove('orgs', o._id); ORGS = ORGS.filter(x => x !== o); refreshOrgUI(); renderAll(true); setStatus('live', o.name + ' verwijderd'); }
    catch (er) { setStatus('ro', 'Niet verwijderd: ' + (er.status === 403 ? 'geen bewerkrechten.' : er.message)); }
  };
  $('#tOrgs').onchange = e => { const inp = e.target.closest('input.ocol'); if (!inp) return; const o = ORGS.find(x => x.name === inp.closest('tr').dataset.org); if (o) saveOrg({ ...o, color: inp.value }, null); };
}
function renderOrgs() {
  bindOrgColors();
  const A = per.from, B = per.to, P = dnum(B) - dnum(A) + 1;
  const I = istaPeriod(), IP = dnum(I.to) - dnum(I.from) + 1;
  const rs = Object.values(S.rooms);
  const priv = rs.filter(r => r.use === 'Verhuurbaar'), common = rs.filter(r => r.use === 'Gemeenschappelijk');
  const privTot = priv.reduce((s, r) => s + (m2(r) || 0), 0), comTot = common.reduce((s, r) => s + (m2(r) || 0), 0);
  const unmeasured = rs.filter(r => (r.use === 'Verhuurbaar' || r.use === 'Gemeenschappelijk') && m2(r) == null).length;
  const acc = {}; const A0 = n => acc[n] || (acc[n] = { m2d: 0, heat: 0, rooms: new Set() });
  for (const r of priv) for (const [o, d] of Object.entries(orgDays(r, A, B))) { A0(o).m2d += (m2(r) || 0) * d; A0(o).rooms.add(r.code); }
  for (const m of Object.values(S.meters)) { const r = roomOf(m.room); if (!r) continue; for (const [o, d] of Object.entries(orgDays(r, I.from, I.to))) A0(o).heat += meterCost(m) * d / IP; }
  const rows = ORGS.map(o => { const a = acc[o.name] || { m2d: 0, heat: 0, rooms: new Set() }; const avg = a.m2d / P, share = privTot ? avg / privTot : 0;
    return { o, n: a.rooms.size, now: rs.filter(r => orgOf(r) === o.name).length, avg, share, com: share * comTot, heat: a.heat }; });
  const occAvg = rows.reduce((s, x) => s + x.avg, 0), vacant = Math.max(0, privTot - occAvg);
  $('#orgCards').innerHTML = `<div class="card"><span class="k">Periode</span><span class="v" style="font-size:20px">${dfmt(A)} – ${dfmt(B)}</span><span class="k">${P} dagen · m² gewogen per dag bezetting</span></div>
    <div class="card"><span class="k">Verhuurbare m² (gekend)</span><span class="v">${m2f(privTot)}</span><span class="k">Gemeenschappelijk: ${m2f(comTot)}</span></div>
    <div class="card"><span class="k">Gemiddelde leegstand in periode</span><span class="v">${m2f(vacant)}</span><span class="k">${privTot ? (vacant / privTot * 100).toFixed(1) : 0}% van verhuurbaar</span></div>
    <div class="card"><span class="k">Ruimten zonder m²</span><span class="v">${unmeasured}</span><span class="k">Totalen zijn pas volledig na opmeting.</span></div>`;
  const dis = canWrite ? '' : 'disabled';
  $('#orgNew').innerHTML = canWrite ? `<b>Nieuwe organisatie</b>
    <input id="noName" placeholder="Naam (bv. Brussel Helpt vzw)" aria-label="Naam" style="flex:1 1 220px">
    <label>Kleur <input type="color" id="noColor" value="#c9e4f5"></label>
    <select id="noType" aria-label="Soort"><option>Huurder</option><option>Eigenaar</option><option>Partner</option></select>
    <button class="btn primary" id="noAdd">Toevoegen</button><span id="noMsg"></span>` : '';
  if (canWrite) $('#noAdd').onclick = async () => {
    const name = $('#noName').value.trim(), msg = $('#noMsg');
    if (!name) { msg.className = 'err'; msg.textContent = 'Geef een naam in.'; return; }
    if (ORGS.some(o => o.name.toLowerCase() === name.toLowerCase())) { msg.className = 'err'; msg.textContent = 'Deze organisatie bestaat al.'; return; }
    msg.className = ''; msg.textContent = 'Opslaan…';
    await saveOrg({ name, color: $('#noColor').value, type: $('#noType').value }, msg);
  };
  $('#tOrgs').innerHTML = `<thead><tr><th>Organisatie</th><th class="num">Ruimten in periode</th><th class="num">Nu (${dfmt(peil)})</th><th class="num">Gem. privatief m²</th><th>Aandeel</th><th class="num">Aandeel gemeensch. m²</th><th class="num">Totaal m²</th><th class="num">Verwarming Ista ${esc(S.settings.period || '')}</th>${canWrite ? '<th></th>' : ''}</tr></thead><tbody>` +
    rows.map(x => `<tr data-org="${esc(x.o.name)}"><td><input type="color" class="ocol" value="${esc(x.o.color)}" ${dis} title="Kleur wijzigen" aria-label="Kleur ${esc(x.o.name)}"> ${esc(x.o.name)} <span class="empty" style="font-size:11px">${esc(x.o.type || '')}</span></td><td class="num">${x.n}</td><td class="num">${x.now}</td><td class="num mono">${m2f(x.avg)}</td>
      <td style="min-width:140px"><div class="bar"><span style="width:${(x.share * 100).toFixed(1)}%;background:${x.o.color}"></span></div><span class="mono" style="font-size:12px">${(x.share * 100).toFixed(2)}%</span></td>
      <td class="num mono">${m2f(x.com)}</td><td class="num mono">${m2f(x.avg + x.com)}</td><td class="num mono">${x.heat ? eur(x.heat) : '–'}</td>${canWrite ? `<td>${x.o.type === 'Eigenaar' ? '' : `<button class="occdel odel" title="${orgUse(x.o.name).length ? 'Kan niet: nog gekoppeld aan ' + esc(orgUse(x.o.name).join(', ')) : 'Organisatie verwijderen'}"${orgUse(x.o.name).length ? ' style="opacity:.35"' : ''}>✕</button>`}</td>` : ''}</tr>`).join('') +
    `</tbody><tfoot><tr><th>Leegstand</th><th></th><th></th><th class="num mono">${m2f(vacant)}</th><th class="mono" style="font-size:12px">${privTot ? (vacant / privTot * 100).toFixed(2) : 0}%</th><th></th><th></th><th></th>${canWrite ? '<th></th>' : ''}</tr></tfoot>`;
}
// ---------- bezetting per periode (tijdlijn + tabel)
// jaarkeuze (kalenderjaar) in Organisaties, Bezetting en Afrekening
function yearSel(id) { const el = $(id); if (!el) return; const y0 = +peil.slice(0, 4); el.innerHTML = '<option value="">anders</option>' + [y0 + 1, y0, y0 - 1, y0 - 2, y0 - 3].map(y => `<option>${y}</option>`).join(''); el.onchange = () => { if (el.value) setPeriod(el.value + '-01-01', el.value + '-12-31'); }; syncYears(); }
function syncYears() { const y = per && per.from.slice(5) === '01-01' && per.to.slice(5) === '12-31' && per.from.slice(0, 4) === per.to.slice(0, 4) ? per.from.slice(0, 4) : ''; ['#pYear', '#bYear', '#aYear'].forEach(i => { if ($(i)) $(i).value = y; }); }
function setPeriod(a, b) {
  if (!a || !b || a > b) return; per = { from: a, to: b };
  for (const [f, t] of [['#pFrom', '#pTo'], ['#bFrom', '#bTo'], ['#aFrom', '#aTo']]) { if ($(f)) { $(f).value = a; $(t).value = b; } }
  syncYears();
  renderOrgs(); renderOcc(); renderAfr();
}
function bindOcc() {
  if (bindOcc.done) return; bindOcc.done = true;
  $('#bFrom').onchange = $('#bTo').onchange = () => setPeriod($('#bFrom').value, $('#bTo').value);
  yearSel('#bYear');
  ['#bOrg', '#bFloor'].forEach(x => $(x).oninput = renderOcc);
  $('#bExp').onclick = () => { const rows = occRows(); exportCsv('Lakenhuis_bezetting_' + per.from + '_' + per.to + '.csv', ['ruimtecode', 'ruimte', 'verdieping', 'organisatie', 'van', 'tot', 'dagen_in_periode', 'm2', 'm2_dagen', 'gemiddelde_m2_periode'],
    rows.map(x => [x.r.code, x.r.name, floorLabel(x.r.floor), x.o.org, dfmt(x.o.from) || 'onbekend', dfmt(x.o.to) || 'lopend', x.days, x.m2 ?? '', (x.m2 * x.days || 0).toFixed(1), x.m2 != null ? (x.m2 * x.days / x.P).toFixed(2) : ''])); };
}
function occRows() {
  const A = per.from, B = per.to, P = dnum(B) - dnum(A) + 1, fo = $('#bOrg').value, ff = $('#bFloor').value, out = [];
  for (const o of OCC) {
    const r = roomOf(o.room); if (!r) continue;
    if (fo && o.org !== fo) continue; if (ff && r.floor !== ff) continue;
    const s0 = Math.max(dnum(A), o.from ? dnum(o.from) : -1e9), e0 = Math.min(dnum(B), o.to ? dnum(o.to) : 1e9);
    if (e0 < s0) continue;
    out.push({ o, r, s0, e0, days: e0 - s0 + 1, P, m2: m2(r) });
  }
  return out.sort((a, b) => GEO.floors.findIndex(f => f.id === a.r.floor) - GEO.floors.findIndex(f => f.id === b.r.floor) || a.r.code.localeCompare(b.r.code) || a.s0 - b.s0);
}
function renderOcc() {
  if (!per) return; bindOcc();
  const cur = [$('#bOrg').value, $('#bFloor').value];
  $('#bOrg').innerHTML = '<option value="">Alle organisaties</option>' + ORGS.map(o => `<option>${esc(o.name)}</option>`).join(''); $('#bOrg').value = cur[0];
  $('#bFloor').innerHTML = '<option value="">Alle verdiepingen</option>' + GEO.floors.map(f => `<option value="${f.id}">${esc(f.label)}</option>`).join(''); $('#bFloor').value = cur[1];
  $('#bFrom').value = per.from; $('#bTo').value = per.to;
  const rows = occRows(), A = dnum(per.from), P = dnum(per.to) - A + 1;
  // summary per organisation
  const sum = {}; rows.forEach(x => { const k = x.o.org; sum[k] = sum[k] || { days: 0, m2d: 0, rooms: new Set() }; sum[k].m2d += (x.m2 || 0) * x.days; sum[k].rooms.add(x.r.code); });
  $('#occCards').innerHTML = `<div class="card"><span class="k">Periode</span><span class="v" style="font-size:20px">${dfmt(per.from)} – ${dfmt(per.to)}</span><span class="k">${P} dagen · ${rows.length} bezettingen</span></div>` +
    Object.entries(sum).sort((a, b) => b[1].m2d - a[1].m2d).map(([k, v]) => `<div class="card"><span class="k"><span class="swatch" style="background:${orgColor(k) || '#ddd'}"></span>${esc(k)}</span><span class="v">${m2f(v.m2d / P)}</span><span class="k">gem. m² in periode · ${v.rooms.size} ruimte(n)</span></div>`).join('');
  // timeline
  const months = []; { let d = new Date(per.from + 'T00:00:00Z'); d.setUTCDate(1); while (d.toISOString().slice(0, 10) <= per.to) { const iso = d.toISOString().slice(0, 10); const x = Math.max(0, (dnum(iso) - A) / P * 100); months.push(`<span style="left:${x}%">${['jan','feb','mrt','apr','mei','jun','jul','aug','sep','okt','nov','dec'][d.getUTCMonth()]}${d.getUTCMonth() === 0 ? ' ' + d.getUTCFullYear() : ''}</span>`); d.setUTCMonth(d.getUTCMonth() + 1); } }
  const byRoom = {}; rows.forEach(x => (byRoom[x.r.code] = byRoom[x.r.code] || []).push(x));
  const pp = dnum(peil) >= A && dnum(peil) <= A + P - 1 ? `<i class="peilline" style="left:${(dnum(peil) - A + 0.5) / P * 100}%" title="Peildatum ${dfmt(peil)}"></i>` : '';
  $('#occTimeline').innerHTML = rows.length ? `<div class="tl-head"><div class="tl-l">Ruimte</div><div class="tl-r">${months.join('')}${pp}</div></div>` + Object.entries(byRoom).map(([code, xs]) => {
    const r = roomOf(code);
    return `<div class="tl-row" data-code="${esc(code)}"><div class="tl-l"><span class="mono">${esc(short(code))}</span> <span class="empty">${esc(r.name)}</span></div><div class="tl-r">${pp}` + xs.map(x => {
      const l = (x.s0 - A) / P * 100, w = x.days / P * 100;
      return `<b class="bar" style="left:${l}%;width:${w}%;background:${orgColor(x.o.org) || '#ddd'}" title="${esc(x.o.org)}: ${dfmt(x.o.from) || 'onbekend'} – ${dfmt(x.o.to) || 'lopend'} (${x.days} d in periode)">${w > 12 ? esc(x.o.org) : ''}</b>`;
    }).join('') + '</div></div>';
  }).join('') : '<p class="empty">Geen bezetting in deze periode.</p>';
  $('#occTimeline').onclick = e => { const row = e.target.closest('.tl-row'); if (row) select(row.dataset.code); };
  // table
  $('#tOcc').innerHTML = `<thead><tr><th>Code</th><th>Ruimte</th><th>Verdieping</th><th>Organisatie</th><th>Van</th><th>Tot</th><th class="num">Dagen in periode</th><th class="num">m²</th><th class="num">Gem. m² periode</th></tr></thead><tbody>` +
    rows.map(x => `<tr class="click" data-code="${esc(x.r.code)}"><td class="mono">${esc(x.r.code)}</td><td class="wrap">${esc(x.r.name)}</td><td>${esc(floorLabel(x.r.floor))}</td>
      <td><span class="swatch" style="background:${orgColor(x.o.org) || '#ddd'}"></span>${esc(x.o.org)}</td><td class="mono">${dfmt(x.o.from) || '<span class="empty">onbekend</span>'}</td><td class="mono">${dfmt(x.o.to) || '<span class="empty">lopend</span>'}</td>
      <td class="num mono">${x.days}</td><td class="num mono">${x.m2 != null ? m2f(x.m2) : '–'}</td><td class="num mono">${x.m2 != null ? m2f(x.m2 * x.days / P) : '–'}</td></tr>`).join('') + '</tbody>';
  $('#tOcc').onclick = e => { const tr = e.target.closest('tr.click'); if (tr) select(tr.dataset.code); };
}
// ---------- afrekening: kostenposten + verdeelsleutels
const CATS = ['Water (algemene meter)', 'Elektriciteit algemeen', 'Elektriciteit eigen meter', 'Gas / verwarming', 'Ista – opname/beheer', 'Schoonmaak', 'Herstelling / onderhoud', 'Lift', 'Keuringen / brandveiligheid', 'Verzekering', 'Afval', 'Telefoon / internet', 'Huur / huurvermindering', 'Andere'];
const KEYS = ['m² × dagen bezetting', 'Ista-verbruik', 'Gelijke delen (huurders)', 'Rechtstreeks aan één organisatie', 'Eigen m² + gemeensch. naar aanwezigen (m²)', 'Eigen m² + gemeensch. naar aanwezigen (gelijk)', 'Bezette m² (leegstand niet aangerekend)'];
const WAIT = 'Wacht op Ista-verdeling';   // gas (sleutel Ista-verbruik) zolang er geen verbruik is ingevuld
const KDEF = KEYS[6];   // standaardsleutel voor huurlasten
// gemeenschappelijk deel: per dag verdeeld over wie die dag een verhuurbare ruimte gebruikt (naar m² of gelijk); niemand aanwezig → De Overmolen
let PSC = {}, SIMKEY = '';
const keyOf = c => SIMKEY && c.key !== KEYS[3] ? SIMKEY : (c.key || KDEF);
function orgOnDay(r, day) { const rows = occOf(r.code); if (!rows.length) return r.org || ''; const o = rows.find(o => isOpen(o, day)); return o ? o.org : ''; }
function presentShares(A, B, equal, noOvm) {
  const ck = A + B + equal + !!noOvm; if (PSC[ck]) return PSC[ck];
  const out = {}, priv = Object.values(S.rooms).filter(r => r.use === 'Verhuurbaar');
  for (let d = dnum(A); d <= dnum(B); d++) {
    const day = new Date(d * 864e5).toISOString().slice(0, 10), w = {};
    for (const r of priv) { const o = orgOnDay(r, day); if (o && !(noOvm && o === 'De Overmolen')) w[o] = equal ? 1 : (w[o] || 0) + (m2(r) || 0); }
    const T = Object.values(w).reduce((a, b) => a + b, 0);
    if (T > 0) for (const [o, v] of Object.entries(w)) out[o] = (out[o] || 0) + v / T; else out['De Overmolen'] = (out['De Overmolen'] || 0) + 1;
  }
  return (PSC[ck] = out);   // som = aantal dagen
}
// Ista-verdeling binnen [A, B] met de meterstanden van één Ista-periode
// De Overmolen betaalt geen gas: ruimten op haar naam, leegstand en haar deel van de gemeenschappelijke ruimten tellen niet mee;
// het volledige bedrag gaat naar de huurders, naar hun eigen Ista-verbruik (gemeenschappelijke meters: huurders aanwezig, naar m²)
const OVM = 'De Overmolen';
function istaW(pk, A, B) {
  const P = dnum(B) - dnum(A) + 1, w = {};
  for (const m of Object.values(S.meters)) {
    const r = roomOf(m.room), u = Number(rd(m, pk)?.units) || 0; if (!r || !u) continue;
    if (r.use === 'Verhuurbaar') { for (const [o, d] of Object.entries(orgDays(r, A, B))) if (o !== OVM) w[o] = (w[o] || 0) + u * d / P; }
    else for (const [o, s] of Object.entries(presentShares(A, B, false, true))) if (o !== OVM) w[o] = (w[o] || 0) + u * s / P;
  }
  return w;
}
// welke Ista-periode(s) gelden voor [A, B]; dagen zonder Ista-periode → dichtstbijzijnde periode (fb = terugval)
function istaSegs(A, B) {
  const ps = PERIODS.filter(p => p.from && p.to && hasReads(p.pkey)); if (!ps.length) return [];
  const segs = [];
  for (const p of ps) { const a = p.from > A ? p.from : A, b = p.to < B ? p.to : B; if (a <= b) segs.push({ p, a, b, fb: false }); }
  segs.sort((x, y) => x.a.localeCompare(y.a));
  const gaps = []; let cur = A;
  for (const g of segs) { if (g.a > cur) gaps.push([cur, addDays(g.a, -1)]); if (addDays(g.b, 1) > cur) cur = addDays(g.b, 1); }
  if (cur <= B) gaps.push([cur, B]);
  for (const [a, b] of gaps) { const near = ps.slice().sort((x, y) => Math.min(Math.abs(dnum(x.from) - dnum(b)), Math.abs(dnum(x.to) - dnum(a))) - Math.min(Math.abs(dnum(y.from) - dnum(b)), Math.abs(dnum(y.to) - dnum(a))))[0]; segs.push({ p: near, a, b, fb: true }); }
  return segs.sort((x, y) => x.a.localeCompare(y.a));
}
const istaInfo = (A, B) => istaSegs(A, B).map(g => `${g.fb ? '⚠ ' : ''}${dfmt(g.a)}–${dfmt(g.b)}: Ista ${g.p.pkey}${g.fb ? ' (geen Ista-cijfers voor deze dagen, verdeeld zoals Ista ' + g.p.pkey + ')' : ''}`).join(' · ');
const eur2 = n => (Math.round(n * 100) / 100).toLocaleString('nl-BE', { style: 'currency', currency: 'EUR' });
function weights(key, A, B, org) {
  const P = dnum(B) - dnum(A) + 1, w = {};
  if (key === KEYS[3]) {   // één of meer organisaties ("A + B"); bij meerdere: verdeeld naar hun bezette m², anders gelijk
    const sel = String(org || '').split(' + ').map(s => s.trim()).filter(Boolean); if (sel.length < 2) { if (sel[0]) w[sel[0]] = 1; return w; }
    const ps = presentShares(A, B, false, true); let s = 0; for (const o of sel) { w[o] = ps[o] || 0; s += w[o]; } if (!s) for (const o of sel) w[o] = 1; return w;
  }
  if (key === KEYS[1]) {   // per Ista-periode die de kost overlapt: verbruik van die periode, gewogen naar het aantal dagen
    const segs = istaSegs(A, B); if (!segs.length) return { [WAIT]: 1 };   // nog geen Ista-verbruik ingevuld: niet verdelen
    for (const g of segs) { const ws = istaW(g.p.pkey, g.a, g.b), T = Object.values(ws).reduce((x, y) => x + y, 0), d = dnum(g.b) - dnum(g.a) + 1; if (T > 0) for (const [o, v] of Object.entries(ws)) w[o] = (w[o] || 0) + d * v / T; }
    if (Object.values(w).reduce((a, b) => a + b, 0) > 0) return w;
    // geen verbruik bij huurders: terugval op bezette m² (zonder De Overmolen); niemand aanwezig → wachten
    for (const [o, s] of Object.entries(presentShares(A, B, false, true))) if (o !== OVM) w[o] = (w[o] || 0) + s;
    return Object.values(w).reduce((a, b) => a + b, 0) > 0 ? w : { [WAIT]: 1 };
  }
  if (key === KEYS[6] || key === KEYS[1]) {   // bezette m²: alles over wie er die dag is (naar m²); ruimten op naam van De Overmolen / leegstand betalen niets. Ook terugval voor Ista zonder gekoppelde meters
    for (const [o, s] of Object.entries(presentShares(A, B, false, true))) w[o] = (w[o] || 0) + s;
    return w;
  }
  if (key === KEYS[4] || key === KEYS[5]) {   // eigen m² (leegstand → De Overmolen) + gemeenschappelijke m² naar aanwezigen
    const priv = Object.values(S.rooms).filter(r => r.use === 'Verhuurbaar'), comm = Object.values(S.rooms).filter(r => r.use === 'Gemeenschappelijk');
    const Vm = priv.reduce((a, r) => a + (m2(r) || 0), 0), Gm = comm.reduce((a, r) => a + (m2(r) || 0), 0), pf = Vm + Gm ? Vm / (Vm + Gm) : 1;
    let used = 0; for (const r of priv) for (const [o, d] of Object.entries(orgDays(r, A, B))) { const v = (m2(r) || 0) * d; w[o] = (w[o] || 0) + pf * v / (Vm * P || 1); used += v; }
    if (Vm * P > used) w['De Overmolen'] = (w['De Overmolen'] || 0) + pf * (Vm * P - used) / (Vm * P);
    for (const [o, s] of Object.entries(presentShares(A, B, key === KEYS[5]))) w[o] = (w[o] || 0) + (1 - pf) * s / P;
    return w;
  }
  if (key === KEYS[2]) {
    const huur = new Set(ORGS.filter(o => o.type !== 'Eigenaar').map(o => o.name));
    for (const r of Object.values(S.rooms)) for (const [o, d] of Object.entries(orgDays(r, A, B))) if (huur.has(o)) w[o] = Math.max(w[o] || 0, d / P);
    return w;
  }
  // m² × dagen (verhuurbare ruimten); niet-bezette m²-dagen gaan naar De Overmolen
  let tot = 0;
  for (const r of Object.values(S.rooms)) { if (r.use !== 'Verhuurbaar') continue; const a = m2(r) || 0; tot += a * P; for (const [o, d] of Object.entries(orgDays(r, A, B))) w[o] = (w[o] || 0) + a * d; }
  const used = Object.values(w).reduce((a, b) => a + b, 0); if (tot > used) w['De Overmolen'] = (w['De Overmolen'] || 0) + (tot - used);
  return w;
}
// deel van een kost dat in de gekozen periode valt (pro rata dagen)
function ovl(c) {
  const A = c.from && c.from > per.from ? c.from : per.from, B = c.to && c.to < per.to ? c.to : per.to;
  const d = Math.max(0, dnum(B) - dnum(A) + 1), tot = c.from && c.to ? dnum(c.to) - dnum(c.from) + 1 : d;
  return { A, B, f: tot > 0 ? Math.min(1, d / tot) : 1 };
}
// bedragen uit Exact zijn excl. btw; De Overmolen kan de btw niet aftrekken → btw-% (c.vat) komt erbovenop
const gross = c => (Number(c.amount) || 0) * (1 + (Number(c.vat) || 0) / 100);
const amtIn = c => gross(c) * ovl(c).f;
function split(c) {
  const { A, B, f } = ovl(c), w = weights(keyOf(c), A, B, c.org), T = Object.values(w).reduce((a, b) => a + b, 0), amt = gross(c) * f, out = {};
  if (T > 0) for (const [o, v] of Object.entries(w)) out[o] = amt * v / T;
  return out;
}
function costsInPeriod() { return COSTS.filter(c => (!c.to || c.to >= per.from) && (!c.from || c.from <= per.to)).sort((a, b) => (a.cat || '').localeCompare(b.cat || '') || (a.from || '').localeCompare(b.from || '')); }
function bindAfr() {
  if (bindAfr.done) return; bindAfr.done = true;
  $('#aFrom').onchange = $('#aTo').onchange = () => setPeriod($('#aFrom').value, $('#aTo').value);
  $('#aSim').innerHTML = '<option value="">Sleutel per kostenlijn</option>' + KEYS.filter(k => k !== KEYS[3]).map(k => `<option>${esc(k)}</option>`).join('');
  $('#aSim').onchange = () => { SIMKEY = $('#aSim').value; PSC = {}; renderAfr(); };
  yearSel('#aYear');
  $('#aPrint').onclick = () => { document.body.classList.add('print-afr'); window.print(); setTimeout(() => document.body.classList.remove('print-afr'), 500); };
  $('#aPdf').onclick = () => orgPdf($('#aPdfOrg').value);
  $('#aExp').onclick = () => { PSC = {}; const cs = costsInPeriod(), orgs = afrOrgs(cs);
    exportCsv('Lakenhuis_afrekening_' + per.from + '_' + per.to + '.csv', ['categorie', 'omschrijving', 'leverancier', 'factuur', 'meter', 'van', 'tot', 'bedrag excl. btw', 'btw %', 'bedrag incl. btw', 'sleutel', ...orgs],
      cs.map(c => { const sp = split(c); return [c.cat, c.desc, c.supplier, c.invoice || c.entry, c.meter, dfmt(c.from), dfmt(c.to), ((Number(c.amount) || 0) * ovl(c).f).toFixed(2), Number(c.vat) || 0, amtIn(c).toFixed(2), c.key + (c.org ? ' (' + c.org + ')' : ''), ...orgs.map(o => (sp[o] || 0).toFixed(2))]; })); };
}
// huurprijs en indexatie (ter info) onderaan de afrekening – telt niet mee in de afrekening
function rentInfo(o) {
  const D = peil, lines = RENT.filter(r => r.org === o && r.from && (r.from <= D || r.from <= per.to) && (!r.to || r.to >= per.from));
  if (!lines.length) return '';
  const r2 = v => Math.round(v * 100) / 100, ix = v => Number(v).toLocaleString('nl-BE', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  let tot = 0;
  const rows = lines.map(r => {
    const act = r.from <= D && (!r.to || r.to >= D), n = rentNow(r, D), now = r2(n.rent || 0); if (act) tot += now;
    const lab = (r.note ? r.note.split(/[.;]/)[0] : 'Contract vanaf ' + dfmt(r.from)) + (Number(r.m2) ? ` (${String(r.m2).replace('.', ',')} m²)` : '');
    const how = n.last ? (n.last.rent == null ? `index ${ymName(n.last.idxMonth)} ontbreekt nog` : `sinds ${dfmt(n.last.date)}: ${eur2(r.base)} × <b>${ix(n.last.idx)}</b> (index ${ymName(n.last.idxMonth)}) ÷ <b>${ix(rentBaseIdx(r))}</b> (startindex)`) : `basishuur sinds ${dfmt(r.from)}, nog niet geïndexeerd`;
    const st = rentSteps(r, per.to <= D ? per.to : D).filter(s => s.date >= per.from && s.date <= per.to && s.rent != null);
    const inP = st.length ? 'Indexatie in deze periode: ' + st.map(s => `${dfmt(s.date)} → ${eur2(r2(s.rent))}`).join(', ') : '';
    const nx = act ? rentNext(r, D) : '', nxt = nx ? `Volgende indexatie: ${dfmt(nx)} (index ${ymName(prevYm(nx))})` : (r.to ? 'Contract beëindigd op ' + dfmt(r.to) : '');
    return `<tr${act ? '' : ' style="opacity:.6"'}><td>${esc(lab)}<br><span class="sml">${how}</span>${inP ? `<br><span class="sml">${esc(inP)}</span>` : ''}${nxt ? `<br><span class="sml">${esc(nxt)}</span>` : ''}</td><td class="num">${act ? eur2(now) + ' / maand' : '–'}</td></tr>`;
  }).join('');
  return `<div class="rentbox" style="margin-top:16px;max-width:560px;border:1.5px solid #2f6f9f;border-left:6px solid #2f6f9f;border-radius:6px;background:#eef5fb;padding:10px 14px 6px;-webkit-print-color-adjust:exact;print-color-adjust:exact;break-inside:avoid">
    <h2 style="margin:0 0 6px;color:#2f6f9f">Huurprijs en indexatie (ter info)</h2><table class="sum" style="width:100%;background:transparent"><tbody>${rows}</tbody>${lines.filter(r => r.from <= D && (!r.to || r.to >= D)).length > 1 ? `<tfoot><tr><th>Huidige huur per maand (${dfmt(D)})</th><th class="num">${eur2(r2(tot))}</th></tr></tfoot>` : ''}</table>
    <p class="pf" style="margin-top:6px">Huur geïndexeerd volgens de gezondheidsindex, basis 2013 (Statbel): basishuur × nieuwe index ÷ oorspronkelijke index. Dit deel is enkel ter info en telt niet mee in de afrekening hierboven.</p></div>`;
}
// afrekening per organisatie: één pagina per organisatie, via afdrukken → "Opslaan als PDF"
function orgPdf(sel) {
  PSC = {}; const cs = costsInPeriod(), vo = {};
  VOS.filter(v => v.date && v.date >= per.from && v.date <= per.to).forEach(v => { vo[v.org] = (vo[v.org] || 0) + (Number(v.amount) || 0); });
  const all = afrOrgs(cs).filter(o => o !== WAIT), list = sel ? [sel] : [...all, ...Object.keys(vo).filter(o => !all.includes(o))];
  if (!list.length) { setStatus('ro', 'Geen organisaties met kosten in deze periode'); return; }
  const today = dfmt(new Date().toISOString().slice(0, 10));
  $('#afrPdf').innerHTML = list.map(o => {
    const rows = cs.map(c => ({ c, sh: split(c)[o] || 0 })).filter(x => Math.abs(x.sh) >= 0.005), sh = rows.reduce((a, x) => a + x.sh, 0), vt = rows.reduce((a, x) => a + x.sh * (Number(x.c.vat) || 0) / (100 + (Number(x.c.vat) || 0)), 0), v = vo[o] || 0, sal = sh - v, cat = {};
    rows.forEach(x => { const k = x.c.cat || 'Overige'; cat[k] = (cat[k] || 0) + x.sh; });
    return `<section class="orgpdf"><div class="ph"><div>Lakenhuis · VZW De Overmolen<h1>Afrekening gebouwkosten</h1>Periode ${dfmt(per.from)} – ${dfmt(per.to)}</div><div style="text-align:right">Organisatie<h1>${esc(o)}</h1>Opgemaakt op ${today}</div></div>
      ${SIMKEY ? `<p><b>Simulatie</b> – alle kostenlijnen (behalve 'Rechtstreeks') berekend met "${esc(SIMKEY)}". Geen definitieve afrekening.</p>` : ''}
      <h2>Overzicht</h2><table class="sum"><tbody><tr><td>Aandeel in de kosten (incl. btw)</td><td class="num">${eur2(sh)}</td></tr><tr><td style="padding-left:16px;font-size:90%">waarvan btw</td><td class="num" style="font-size:90%">${eur2(vt)}</td></tr><tr><td>Betaalde voorschotten</td><td class="num">${v ? eur2(v) : '–'}</td></tr></tbody>
      <tfoot><tr><th>${sal > 0.005 ? 'Te betalen' : sal < -0.005 ? 'Terug te krijgen' : 'Saldo'}</th><th class="num">${eur2(Math.abs(sal))}</th></tr></tfoot></table>
      ${rentInfo(o)}
      ${rows.length && window.LKChart ? LKChart.block(rows.map(x => ({ cat: x.c.cat, key: keyOf(x.c), sh: x.sh })), KEYS) : ''}
      ${rows.length ? `<h2>Per categorie</h2><table class="sum"><tbody>${Object.entries(cat).map(([k, n]) => `<tr><td>${esc(k)}</td><td class="num">${eur2(n)}</td></tr>`).join('')}</tbody></table>
      <h2>Detail kostenposten</h2><table><thead><tr><th>Categorie</th><th>Omschrijving</th><th>Periode</th><th class="num">Bedrag</th><th>Verdeelsleutel</th><th class="num">Uw aandeel</th></tr></thead><tbody>` +
        rows.map(({ c, sh }) => `<tr><td>${esc(c.cat)}</td><td>${esc(c.desc)}${c.supplier || c.invoice ? `<br><span class="sml">${esc([c.supplier, c.invoice && 'factuur ' + c.invoice].filter(Boolean).join(' · '))}</span>` : ''}</td><td style="white-space:nowrap">${dfmt(ovl(c).A)} – ${dfmt(ovl(c).B)}</td><td class="num">${eur2(amtIn(c))}</td><td>${esc(SIMKEY && c.key !== KEYS[3] ? SIMKEY : c.key || KDEF)}${keyOf(c) === KEYS[1] && PERIODS.length ? '<br><span class="sml">' + esc(istaInfo(ovl(c).A, ovl(c).B).replace(/⚠ /g, '')) + '</span>' : ''}</td><td class="num">${eur2(sh)}</td></tr>`).join('') +
        `</tbody><tfoot><tr><th colspan="5">Totaal aandeel</th><th class="num">${eur2(sh)}</th></tr></tfoot></table>` : '<p>Geen kosten aangerekend in deze periode.</p>'}
      <p class="pf">Bedragen incl. btw (niet aftrekbaar voor De Overmolen). Bedragen = deel van elke kostenpost dat in de periode valt, verdeeld volgens de vermelde sleutel. Voorschotten = betalingen met boekdatum in de periode.</p></section>`;
  }).join('');
  const t = document.title; document.title = 'Lakenhuis_afrekening_' + (sel || 'alle_organisaties').replace(/[^\w-]+/g, '_') + '_' + per.from + '_' + per.to;
  document.body.classList.add('print-org'); window.print();
  setTimeout(() => { document.body.classList.remove('print-org'); document.title = t; }, 500);
}
function afrOrgs(cs) { const set = new Set(); cs.forEach(c => Object.keys(split(c)).forEach(o => set.add(o))); return [...ORGS.map(o => o.name).filter(n => set.has(n)), ...[...set].filter(n => !ORGS.some(o => o.name === n))]; }
function renderAfr() {
  if (!per || !$('#v-afr')) return; bindAfr(); bindImport(); bindCorr(); PSC = {};
  const li = IMPS.slice().sort((a, b) => (b._id | 0) - (a._id | 0))[0];
  $('#afrLog').innerHTML = li ? `Laatste import: <b>${esc(li.file)}</b> op ${esc(li.at)} (boekdatum ${dfmt(li.from)} – ${dfmt(li.to)}, ${li.added || 0} nieuw, ${li.changed || 0} bijgewerkt, ${li.removed || 0} verwijderd) · ${IMPS.length} import(s) in totaal` : 'Nog geen import uit Exact.';
  $('#aFrom').value = per.from; $('#aTo').value = per.to;
  const dis = canWrite;
  $('#afrNew').innerHTML = dis ? `<b>Nieuwe kostenpost</b>
    <select id="cCat" aria-label="Categorie">${CATS.map(c => `<option>${c}</option>`).join('')}</select>
    <input id="cDesc" placeholder="Omschrijving (bv. Sibelga factuur Q1)" style="flex:2 1 200px" aria-label="Omschrijving">
    <input id="cAmt" placeholder="Bedrag € excl. btw" inputmode="decimal" style="width:140px" aria-label="Bedrag"><label>btw <select id="cVat"><option value="0">0% / incl.</option><option value="6">6%</option><option value="21">21%</option></select></label>
    <label>Van <input type="date" id="cFrom" value="${per.from}"></label><label>Tot <input type="date" id="cTo" value="${per.to}"></label>
    <select id="cKey" aria-label="Verdeelsleutel">${KEYS.map(k => `<option${k === KDEF ? ' selected' : ''}>${k}</option>`).join('')}</select>
    <select id="cOrg" aria-label="Organisatie" hidden>${ORGS.map(o => `<option>${esc(o.name)}</option>`).join('')}</select>
    <input id="cSup" placeholder="Leverancier" style="width:140px" aria-label="Leverancier"><input id="cInv" placeholder="Factuurnr" style="width:110px" aria-label="Factuurnummer"><input id="cMeter" placeholder="Meter / EAN" style="width:120px" aria-label="Meter">
    <button class="btn primary" id="cAdd">Toevoegen</button><span id="cMsg"></span>` : '';
  if (dis) {
    const sync = () => { $('#cOrg').hidden = $('#cKey').value !== KEYS[3]; };
    $('#cCat').onchange = () => { const v = $('#cCat').value; $('#cKey').value = v === 'Gas / verwarming' ? KEYS[1] : v === 'Elektriciteit eigen meter' ? KEYS[3] : KDEF; sync(); };
    $('#cKey').onchange = sync;
    $('#cAdd').onclick = async () => {
      const msg = $('#cMsg'), amt = Number(String($('#cAmt').value).replace(/\s/g, '').replace(',', '.'));
      if (!$('#cDesc').value.trim() || !isFinite(amt) || !$('#cAmt').value) { msg.className = 'err'; msg.textContent = 'Geef omschrijving en bedrag in.'; return; }
      if ($('#cFrom').value > $('#cTo').value) { msg.className = 'err'; msg.textContent = "'Tot' ligt vóór 'Van'."; return; }
      const c = { desc: $('#cDesc').value.trim(), cat: $('#cCat').value, amount: amt, vat: Number($('#cVat').value) || 0, from: $('#cFrom').value, to: $('#cTo').value, key: $('#cKey').value, org: $('#cKey').value === KEYS[3] ? $('#cOrg').value : '', supplier: $('#cSup').value.trim(), invoice: $('#cInv').value.trim(), meter: $('#cMeter').value.trim(), note: '' };
      try { msg.className = ''; msg.textContent = 'Opslaan…'; await LK.save('costs', c); COSTS.push(c); renderAfr(); setStatus('live', 'Kostenpost opgeslagen · ' + new Date().toLocaleTimeString('nl-BE', { hour: '2-digit', minute: '2-digit' })); }
      catch (e) { msg.className = 'err'; msg.textContent = 'Niet opgeslagen: ' + (e.status === 403 ? 'geen bewerkrechten.' : e.message); }
    };
  }
  const cs = costsInPeriod(), orgs = afrOrgs(cs), tot = {}; let total = 0, totVat = 0;
  cs.forEach(c => { const sp = split(c); total += amtIn(c); totVat += amtIn(c) - (Number(c.amount) || 0) * ovl(c).f; for (const [o, v] of Object.entries(sp)) tot[o] = (tot[o] || 0) + v; });
  const vo = {}; VOS.filter(v => v.date && v.date >= per.from && v.date <= per.to).forEach(v => { vo[v.org] = (vo[v.org] || 0) + (Number(v.amount) || 0); });
  const sorgs = [...orgs, ...Object.keys(vo).filter(o => !orgs.includes(o))].filter(o => o !== WAIT);
  const saldo = o => (tot[o] || 0) - (vo[o] || 0);
  const po = $('#aPdfOrg').value; $('#aPdfOrg').innerHTML = '<option value="">Alle organisaties</option>' + sorgs.map(o => `<option>${esc(o)}</option>`).join(''); $('#aPdfOrg').value = sorgs.includes(po) ? po : '';
  $('#afrSimNote').hidden = !SIMKEY; $('#afrSimNote').textContent = SIMKEY ? `Simulatie: alle kostenlijnen (behalve 'Rechtstreeks') berekend met "${SIMKEY}". Niets wordt opgeslagen – zet terug op 'Sleutel per kostenlijn' voor de echte afrekening.` : '';
  $('#afrCards').innerHTML = `<div class="card"><span class="k">Periode</span><span class="v" style="font-size:20px">${dfmt(per.from)} – ${dfmt(per.to)}</span><span class="k">${cs.length} kostenposten</span></div>
    <div class="card"><span class="k">Totale kosten (incl. btw)</span><span class="v">${eur2(total)}</span><span class="k">excl. btw ${eur2(total - totVat)} · btw ${eur2(totVat)}</span></div>` +
    (tot[WAIT] ? `<div class="card warnc"><span class="k">${WAIT}</span><span class="v">${eur2(tot[WAIT])}</span><span class="k">gas: nog niet aangerekend. Vul het Ista-verbruik in (tab Ista-meters), dan wordt het automatisch verdeeld.</span></div>` : '') +
    sorgs.map(o => `<div class="card"><span class="k"><span class="swatch" style="background:${orgColor(o) || '#ddd'}"></span>${esc(o)}</span><span class="v">${eur2(tot[o] || 0)}</span><span class="k">${total ? ((tot[o] || 0) / total * 100).toFixed(1) : 0}% van totaal${vo[o] ? ` · voorschot ${eur2(vo[o])}<br><b class="${saldo(o) > 0 ? 'err' : 'saved'}">${saldo(o) > 0 ? 'te betalen ' + eur2(saldo(o)) : 'terug ' + eur2(-saldo(o))}</b>` : ''}</span></div>`).join('');
  $('#tSaldo').innerHTML = sorgs.length ? `<thead><tr><th>Organisatie</th><th class="num">Aandeel kosten</th><th class="num">Betaalde voorschotten</th><th class="num">Saldo</th><th></th></tr></thead><tbody>` +
    sorgs.map(o => `<tr><td><span class="swatch" style="background:${orgColor(o) || '#ddd'}"></span>${esc(o)}</td><td class="num mono">${eur2(tot[o] || 0)}</td><td class="num mono">${vo[o] ? eur2(vo[o]) : '–'}</td><td class="num mono"><b>${eur2(saldo(o))}</b></td><td>${o === 'De Overmolen' ? '<span class="empty">eigen deel / leegstand</span>' : saldo(o) > 0.005 ? '<span class="err">te betalen</span>' : saldo(o) < -0.005 ? '<span class="saved">terug te krijgen</span>' : ''}</td></tr>`).join('') +
    `</tbody><tfoot><tr><th>Totaal</th><th class="num mono">${eur2(sorgs.reduce((a, o) => a + (tot[o] || 0), 0))}</th><th class="num mono">${eur2(Object.values(vo).reduce((a, b) => a + b, 0))}</th><th class="num mono">${eur2(sorgs.reduce((a, o) => a + saldo(o), 0))}</th><th></th></tr></tfoot>` : '';
  { const V = voGrid(VOS, per.from, per.to), stc = { ok: '', anders: 'background:#fff3cd', mist: 'background:#fde2e1', niet: 'color:#aaa', later: 'color:#aaa' };
    $('#tVo').innerHTML = V.rows.length ? `<thead><tr><th>Organisatie</th>${V.months.map(m => `<th class="num">${MON[+m.slice(5, 7) - 1]}</th>`).join('')}<th class="num">Gewoonlijk</th></tr></thead><tbody>` +
      V.rows.map(r => `<tr><td><span class="swatch" style="background:${orgColor(r.o) || '#ddd'}"></span>${esc(r.o)}</td>${r.cells.map(c => `<td class="num mono" style="font-size:12px;${stc[c.st]}" title="${c.st === 'mist' ? 'Ruimte bezet, geen voorschot' : c.st === 'later' ? 'Nog niet geïmporteerd' : c.st === 'niet' ? 'Geen ruimte die maand' : ''}">${c.st === 'mist' ? '<b class="err">ontbreekt</b>' : c.st === 'later' ? '·' : c.st === 'niet' ? '–' : eur2(c.p).replace(/\s?€/, '')}</td>`).join('')}<td class="num mono">${eur2(r.usual)}</td></tr>`).join('') + '</tbody>' : '<tbody><tr><td class="empty">Nog geen voorschotten in deze periode.</td></tr></tbody>';
    $('#voGaps').innerHTML = V.gaps.length ? `<b class="err">Na te vragen bij de boekhouder (${V.gaps.length}):</b> ${V.gaps.map(g => esc(gapText(g))).join(' · ')}` : (V.rows.length ? '<span class="saved">✓ Alle voorschotten aanwezig' + (V.last && V.last < per.to.slice(0, 7) ? ' t.e.m. ' + moName(V.last) : '') + '</span>' : '');
    const rk = Object.entries(RULES);
    $('#rulesBox').innerHTML = rk.length ? `<summary>Geleerde keuzes bij import (${rk.length})</summary><ul class="mini" style="margin-top:6px">${rk.map(([k, r]) => `<li><span>${esc(r.sup || k)} · ${esc(k.split('|')[1])}: ${r.on === false ? '<b>niet in afrekening</b>' : esc([r.cat, r.key, r.org].filter(Boolean).join(' · '))}</span>${canWrite ? `<button class="occdel rdel" data-k="${esc(k)}" title="Vergeten">✕</button>` : ''}</li>`).join('')}</ul>` : '<summary>Geleerde keuzes bij import (0)</summary><p class="empty" style="font-size:12px">Wijzig je bij een Exact-lijn de categorie of sleutel, of verwijder je ze, dan doet de app dat bij de volgende import automatisch voor die leverancier.</p>';
    $('#rulesBox').onclick = async e => { const b = e.target.closest('.rdel'); if (!b) return; delete RULES[b.dataset.k]; await saveRules(); renderAfr(); };
  }
  $('#tAfr').innerHTML = cs.length ? `<thead><tr><th>Categorie</th><th>Omschrijving</th><th>Periode</th><th class="num">Bedrag</th><th>Sleutel</th>${orgs.map(o => `<th class="num"><span class="swatch" style="background:${orgColor(o) || '#ddd'}"></span>${esc(o)}</th>`).join('')}<th></th></tr></thead><tbody>` +
    cs.map(c => { const sp = split(c); return `<tr data-id="${esc(c._id)}"><td class="${corrTd(c, ['cat', 'del'])}">${canWrite ? `<select class="ce" data-f="cat">${[...new Set([...CATS, c.cat || ''])].filter(Boolean).map(x => `<option${x === c.cat ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select>` : esc(c.cat)}${corrMark(c, ['cat'])}</td><td class="wrap ${corrTd(c, ['desc'])}">${canWrite ? `<input class="ce" data-f="desc" value="${esc(c.desc || '')}" aria-label="Omschrijving" style="width:100%;min-width:220px;font-size:13px">` : esc(c.desc)}${corrMark(c, ['desc'])}${c.supplier || c.invoice || c.meter || c.entry || c.gl ? `<br><span class="empty" style="font-size:11px">${esc([c.supplier, c.invoice && 'factuur ' + c.invoice, c.entry && 'boekstuk ' + c.entry, c.gl, c.meter && 'meter ' + c.meter].filter(Boolean).join(' · '))}</span>` : ''}${c.cu && !/^huurpat$/i.test(c.cu) ? '<br><span class="imp-warn">⚠ geen HUURPAT in Exact</span>' : ''}</td>
      <td class="mono ${corrTd(c, ['from', 'to'])}" style="font-size:12px;white-space:nowrap">${canWrite ? `<input type="date" class="ce" data-f="from" value="${c.from || ''}"><br><input type="date" class="ce" data-f="to" value="${c.to || ''}">` : dfmt(c.from) + '<br>' + dfmt(c.to)}${corrMark(c, ['from', 'to'])}</td><td class="num mono ${corrTd(c, ['vat'])}">${corrMark(c, ['vat'])}${eur2(amtIn(c))}<br><span class="empty" style="font-size:10px">excl. ${eur2(Number(c.amount) || 0)} + btw ${canWrite ? `<select class="ce" data-f="vat" style="font-size:10px;padding:0">${[0, 6, 21].map(v => `<option value="${v}"${v === (Number(c.vat) || 0) ? ' selected' : ''}>${v}%</option>`).join('')}</select>` : (Number(c.vat) || 0) + '%'} = ${eur2(amtIn(c) - (Number(c.amount) || 0) * ovl(c).f)}${ovl(c).f < 0.9999 ? ` · ${Math.round(ovl(c).f * 100)}%` : ''}</span></td><td class="${corrTd(c, ['key', 'org'])}" style="font-size:12px">${corrMark(c, ['key', 'org'])}${canWrite ? `<select class="ce" data-f="key">${KEYS.map(k => `<option${k === (c.key || KDEF) ? ' selected' : ''}>${esc(k)}</option>`).join('')}</select>${c.key === KEYS[3] ? `<div style="margin-top:4px;line-height:1.5">${ORGS.map(o => `<span class="ochk" style="display:block;white-space:nowrap"><input type="checkbox" class="ce" data-f="orgs" value="${esc(o.name)}"${String(c.org || '').split(' + ').includes(o.name) ? ' checked' : ''} aria-label="${esc(o.name)}"> ${esc(o.name)}</span>`).join('')}${String(c.org || '').includes(' + ') ? '<span class="empty" style="font-size:10px">verdeeld naar bezette m²</span>' : ''}</div>` : ''}` : esc(c.key) + (c.org ? '<br><b>' + esc(c.org) + '</b>' : '')}${SIMKEY && c.key !== KEYS[3] ? '<br><span class="imp-warn">simulatie: ' + esc(SIMKEY) + '</span>' : ''}${keyOf(c) === KEYS[1] && PERIODS.length ? `<br><span class="${/⚠/.test(istaInfo(ovl(c).A, ovl(c).B)) ? 'imp-warn' : 'empty'}" style="font-size:10px">${esc(istaInfo(ovl(c).A, ovl(c).B))}</span>` : ''}</td>
      ${orgs.map(o => `<td class="num mono">${sp[o] ? eur2(sp[o]) : '–'}</td>`).join('')}<td>${canWrite ? '<button class="occdel cdel" title="Verwijderen">✕</button>' : ''}</td></tr>`; }).join('') +
    `</tbody><tfoot><tr><th colspan="3">Totaal</th><th class="num mono">${eur2(total)}</th><th></th>${orgs.map(o => `<th class="num mono">${eur2(tot[o] || 0)}</th>`).join('')}<th></th></tr></tfoot>` : '<tbody><tr><td class="empty">Nog geen kostenposten in deze periode. Voeg ze hierboven toe.</td></tr></tbody>';
  renderCorr();
  $('#tAfr').onchange = async e => {
    const el = e.target.closest('.ce'); if (!el) return; const tr = el.closest('tr'), c = COSTS.find(x => String(x._id) === tr.dataset.id); if (!c) return;
    let f = el.dataset.f; const patch = { _id: c._id, [f]: f === 'vat' ? Number(el.value) : el.value };
    if (f === 'orgs') { delete patch.orgs; f = 'org'; patch.org = [...tr.querySelectorAll('input[data-f="orgs"]:checked')].map(x => x.value).join(' + '); if (!patch.org) { setStatus('ro', 'Kies minstens één organisatie'); renderAfr(); return; } }
    if (f === 'key') { patch.org = el.value === KEYS[3] ? (c.org || 'De Overmolen') : ''; }
    if (f === 'cat') { /* enkel categorie */ }
    if (f === 'desc') { patch.desc = el.value.trim(); if (!patch.desc) { setStatus('ro', 'Omschrijving mag niet leeg zijn'); renderAfr(); return; } }
    if ((f === 'from' && el.value > (c.to || '9')) || (f === 'to' && el.value < (c.from || '0'))) { setStatus('ro', "'Tot' ligt vóór 'Van' – niet opgeslagen"); renderAfr(); return; }
    const before = { ...c };
    try { await LK.save('costs', patch); Object.assign(c, patch); PSC = {}; if (c.src === 'Exact' && /cat|key|org/.test(f)) { learn(c, { cat: c.cat, key: c.key, org: c.key === KEYS[3] ? c.org : '' }); saveRules(); }
      const kv = o => (o.key || KDEF) + (o.key === KEYS[3] && o.org ? ': ' + o.org : ''); for (const k of Object.keys(patch)) if (!['_id', 'key', 'org'].includes(k) && String(before[k] ?? '') !== String(c[k] ?? '')) await logCorr(c, k, before[k], c[k]); if ('key' in patch || 'org' in patch) await logCorr(c, 'key', kv(before), kv(c));
      renderAfr(); setStatus('live', 'Kostenpost aangepast · herberekend · ' + new Date().toLocaleTimeString('nl-BE', { hour: '2-digit', minute: '2-digit' })); }
    catch (er) { setStatus('ro', 'Niet opgeslagen: ' + (er.status === 403 ? 'geen bewerkrechten' : er.message)); renderAfr(); }
  };
  $('#tAfr').onclick = async e => {
    const b = e.target.closest('.cdel'); if (!b) return; const tr = b.closest('tr');
    if (!tr.dataset.confirm) { tr.dataset.confirm = 1; b.textContent = 'Zeker?'; b.style.width = 'auto'; return; }
    const c = COSTS.find(x => String(x._id) === tr.dataset.id); if (!c) return;
    try { await LK.remove('costs', c._id); COSTS = COSTS.filter(x => x !== c); await logCorr(c, 'del', 'in de afrekening', 'verwijderd uit de afrekening'); if (c.src === 'Exact') { learn(c, { on: false }); saveRules(); } renderAfr(); } catch (er) { setStatus('ro', 'Niet verwijderd: ' + er.message); }
  };
}
// ---------- correcties voor de boekhouding: elke wijziging aan een Exact-lijn wordt bewaard (oud → nieuw, wie, wanneer, reden)
// rood = nog aan te passen in Exact · groen = de boekhouder heeft "Aangepast in Exact" aangevinkt
const CF = { desc: 'Omschrijving', cat: 'Categorie', from: 'Periode van', to: 'Periode tot', vat: 'Btw', key: 'Verdeelsleutel', org: 'Organisatie / eigenaar of huurder', del: 'Niet in de afrekening (geen huurderskost)' };
const cfv = (f, v) => v === '' || v == null ? '(leeg)' : /^(from|to)$/.test(f) ? dfmt(v) : f === 'vat' ? v + '%' : String(v);
const nowTxt = () => { const d = new Date(); return ymd(d) + ' ' + d.toLocaleTimeString('nl-BE', { hour: '2-digit', minute: '2-digit' }); };
const corrOf = (c, fs) => CORR.filter(x => x.cid === String(c._id) && (!fs || fs.includes(x.field)));
function corrMark(c, fs) {
  const L = corrOf(c, fs); if (!L.length) return '';
  const open = L.some(x => !x.done), t = L.map(x => `${CF[x.field] || x.field}: ${cfv(x.field, x.old)} → ${cfv(x.field, x.new)}${x.done ? ' · aangepast in Exact' : ' · nog aan te passen in Exact'}`).join('\n');
  return ` <button class="cmk ${open ? 'open' : 'done'}" data-cid="${esc(c._id)}" title="${esc(t)}" aria-label="Correctie bekijken">${open ? '●' : '✓'}</button>`;
}
const corrTd = (c, fs) => { const L = corrOf(c, fs); return L.length ? (L.some(x => !x.done) ? 'c-open' : 'c-done') : ''; };
async function logCorr(c, f, oldV, newV) {
  if (!CORR_OK || c.src !== 'Exact') return;
  oldV = oldV == null ? '' : String(oldV); newV = newV == null ? '' : String(newV);
  const ex = CORR.find(x => x.cid === String(c._id) && x.field === f && !x.done);
  try {
    if (ex) { if (newV === ex.old) { await LK.remove('corr', ex._id); CORR = CORR.filter(x => x !== ex); } else { ex.new = newV; ex.who = $('#who').textContent; ex.at = nowTxt(); await LK.save('corr', { _id: ex._id, new: newV, who: ex.who, at: ex.at }); } return; }
    if (oldV === newV) return;
    const o = { cid: String(c._id), desc: `${c.desc || ''} · ${eur2(Number(c.amount) || 0)} excl. btw${c.bdate ? ' · boekdatum ' + dfmt(c.bdate) : ''}`.slice(0, 250), entry: c.entry || c.invoice || '', field: f, old: oldV, new: newV, reason: '', who: $('#who').textContent, at: nowTxt(), done: false, doneBy: '', doneAt: '' };
    await LK.save('corr', o); CORR.push(o);
  } catch (er) { setStatus('ro', 'Correctie niet bewaard: ' + er.message); }
}
async function setCorr(x, ch) {
  try { await LK.save('corr', { _id: x._id, ...ch }); Object.assign(x, ch); setStatus('live', 'Correctie bewaard · ' + nowTxt().slice(11)); }
  catch (er) { setStatus('ro', 'Niet bewaard: ' + (er.status === 403 ? 'geen rechten op LK_Correcties' : er.message)); throw er; }
}
const corrRow = (x, pop) => `<tr data-k="${esc(x._id)}" class="${x.done ? 'c-done' : 'c-open'}">
  <td><span class="check" title="Aanvinken als dit in Exact is aangepast"><input type="checkbox" class="cdone"${x.done ? ' checked' : ''} aria-label="Aangepast in Exact"> ${x.done ? 'Aangepast in Exact' : '<b>Nog aanpassen</b>'}</span>${x.done && x.doneBy ? `<br><span class="empty" style="font-size:11px">${esc(x.doneBy)} · ${esc(x.doneAt)}</span>` : ''}</td>
  ${pop ? '' : `<td class="wrap">${esc(x.desc)}${x.entry ? `<br><span class="empty" style="font-size:11px">boekstuk ${esc(x.entry)}</span>` : ''}</td>`}
  <td><b>${esc(CF[x.field] || x.field)}</b></td><td class="mono">${esc(cfv(x.field, x.old))}</td><td class="mono"><b>${esc(cfv(x.field, x.new))}</b></td>
  <td><input class="creason" value="${esc(x.reason || '')}" placeholder="Waarom? (reden)" style="width:100%;min-width:160px;font-size:12px"></td>
  <td style="font-size:12px">${esc(x.who)}<br><span class="empty">${esc(x.at)}</span><br><button class="btn cdelc" title="Alleen deze correctie verwijderen. De wijziging in de afrekening blijft." style="padding:1px 7px;font-size:11px;margin-top:4px">✕ Verwijderen</button></td></tr>`;
async function corrChange(e) {
  const tr = e.target.closest('tr[data-k]'); if (!tr) return; const x = CORR.find(y => String(y._id) === tr.dataset.k); if (!x) return;
  try {
    if (e.target.classList.contains('cdone')) await setCorr(x, e.target.checked ? { done: true, doneBy: $('#who').textContent, doneAt: nowTxt() } : { done: false, doneBy: '', doneAt: '' });
    else if (e.target.classList.contains('creason')) await setCorr(x, { reason: e.target.value.trim() });
  } catch (er) {}
  renderAfr(); if (!$('#corrPop').hidden) openCorr($('#corrPop').dataset.cid);
}
function openCorr(cid) {
  const c = COSTS.find(x => String(x._id) === String(cid)), L = CORR.filter(x => x.cid === String(cid)), pop = $('#corrPop');
  if (!L.length) { pop.hidden = true; return; }
  pop.dataset.cid = cid; pop.hidden = false;
  pop.innerHTML = `<div style="display:flex;justify-content:space-between;gap:12px;align-items:start"><div><b>Correcties</b><br><span class="empty" style="font-size:12px">${esc(c ? c.desc : L[0].desc)}</span></div><button class="btn" id="corrClose" style="padding:2px 10px">✕</button></div>
    <table style="margin-top:8px"><thead><tr><th>Status</th><th>Wat</th><th>Was (Exact)</th><th>Wordt</th><th>Reden</th><th>Door</th></tr></thead><tbody>${L.map(x => corrRow(x, true)).join('')}</tbody></table>
    <p class="empty" style="font-size:12px;margin:8px 0 0">Rood = nog aan te passen in Exact. De boekhouder vinkt "Aangepast in Exact" aan → groen.</p>`;
  $('#corrClose').onclick = () => { pop.hidden = true; };
  pop.onchange = corrChange;
}
function renderCorr() {
  if (!$('#tCorr')) return;
  if (!CORR_OK) { $('#corrInfo').innerHTML = '<span class="imp-warn">De lijst LK_Correcties bestaat nog niet in SharePoint.</span>'; $('#tCorr').innerHTML = ''; return; }
  const f = $('#corrF').value || 'open', L = CORR.filter(x => f === 'alle' || (f === 'open' ? !x.done : x.done)).sort((a, b) => (a.done - b.done) || String(b.at).localeCompare(String(a.at)));
  const nO = CORR.filter(x => !x.done).length, nD = CORR.length - nO;
  $('#corrInfo').innerHTML = `<b class="${nO ? 'err' : 'saved'}" style="font-size:13px">${nO} nog aan te passen in Exact</b> · <span class="saved" style="font-size:13px">${nD} aangepast</span>`;
  $('#tCorr').innerHTML = L.length ? `<thead><tr><th>Status</th><th>Kostenpost</th><th>Wat</th><th>Was (Exact)</th><th>Wordt</th><th>Reden</th><th>Door</th></tr></thead><tbody>${L.map(x => corrRow(x, false)).join('')}</tbody>` : `<tbody><tr><td class="empty">${f === 'open' ? 'Geen open correcties. ✓' : 'Geen correcties.'}</td></tr></tbody>`;
  $('#tCorr').onchange = corrChange;
}
function bindCorr() {
  if (bindCorr.done || !$('#corrF')) return; bindCorr.done = true;
  $('#corrF').onchange = renderCorr;
  $('#corrCsv').onclick = () => exportCsv('Lakenhuis_correcties_boekhouding_' + ymd(new Date()) + '.csv', ['status', 'kostenpost', 'boekstuk', 'wat', 'was (Exact)', 'wordt', 'reden', 'door', 'datum', 'aangepast in Exact door', 'aangepast op'],
    CORR.slice().sort((a, b) => (a.done - b.done) || String(a.at).localeCompare(String(b.at))).map(x => [x.done ? 'aangepast in Exact' : 'nog aanpassen', x.desc, x.entry, CF[x.field] || x.field, cfv(x.field, x.old), cfv(x.field, x.new), x.reason, x.who, x.at, x.doneBy, x.doneAt]));
  $('#corrPdf').onclick = () => {
    const f = $('#corrF').value || 'open', L = CORR.filter(x => f === 'alle' || (f === 'open' ? !x.done : x.done)).sort((a, b) => (a.done - b.done) || String(a.at).localeCompare(String(b.at)));
    $('#afrPdf').innerHTML = `<section class="orgpdf"><div class="ph"><div>Lakenhuis · VZW De Overmolen<h1>Correcties voor de boekhouding</h1>Graag aanpassen in Exact Online</div><div style="text-align:right">Opgemaakt op ${dfmt(ymd(new Date()))}<br>door ${esc($('#who').textContent)}<br>${L.filter(x => !x.done).length} open · ${L.filter(x => x.done).length} aangepast</div></div>
      <p>Bij het nakijken van de afrekening zijn deze boekingen aangepast. Pas ze ook aan in Exact. Daarna vinkt u in de app <b>"Aangepast in Exact"</b> aan (tab Afrekening → Correcties voor de boekhouding).</p>
      <table><thead><tr><th>Status</th><th>Kostenpost</th><th>Wat</th><th>Was (Exact)</th><th>Wordt</th><th>Reden</th><th>Door / datum</th></tr></thead><tbody>${L.map(x => `<tr><td style="color:${x.done ? '#1b7f3b' : '#b00020'};font-weight:700">${x.done ? '✓ aangepast' + (x.doneBy ? '<br><span class="sml">' + esc(x.doneBy) + ' ' + esc(x.doneAt) + '</span>' : '') : '● aanpassen'}</td><td>${esc(x.desc)}${x.entry ? '<br><span class="sml">boekstuk ' + esc(x.entry) + '</span>' : ''}</td><td>${esc(CF[x.field] || x.field)}</td><td>${esc(cfv(x.field, x.old))}</td><td><b>${esc(cfv(x.field, x.new))}</b></td><td>${esc(x.reason || '')}</td><td class="sml">${esc(x.who)}<br>${esc(x.at)}</td></tr>`).join('') || '<tr><td colspan="7">Geen correcties.</td></tr>'}</tbody></table>
      <p class="pf">Rood = nog aan te passen in Exact · groen = aangepast. Lijst uit de app Lakenhuis Gebouwplan (SharePoint-lijst LK_Correcties).</p></section>`;
    const t = document.title; document.title = 'Lakenhuis_correcties_boekhouding_' + ymd(new Date());
    document.body.classList.add('print-org'); window.print(); setTimeout(() => { document.body.classList.remove('print-org'); document.title = t; }, 500);
  };
  document.addEventListener('click', async e => {
    const dl = e.target.closest('.cdelc');
    if (dl) { const x = CORR.find(y => String(y._id) === dl.closest('tr[data-k]').dataset.k); if (!x || !confirm('Deze correctie verwijderen?\n\n' + (CF[x.field] || x.field) + ': ' + cfv(x.field, x.old) + ' → ' + cfv(x.field, x.new) + '\n\nDe wijziging in de afrekening blijft.')) return;
      try { await LK.remove('corr', x._id); CORR = CORR.filter(y => y !== x); setStatus('live', 'Correctie verwijderd · ' + nowTxt().slice(11)); } catch (er) { setStatus('ro', 'Niet verwijderd: ' + (er.status === 403 ? 'geen rechten' : er.message)); }
      renderAfr(); if (!$('#corrPop').hidden) openCorr($('#corrPop').dataset.cid); return; }
    const b = e.target.closest('.cmk'); if (b) { e.preventDefault(); openCorr(b.dataset.cid); return; }
    const td = e.target.closest('#tAfr td.c-open, #tAfr td.c-done'); if (td && !e.target.closest('select,input,option,button')) openCorr(td.closest('tr').dataset.id); });
}
// ---------- import Exact Online (export "FinTransactionSearch": CSV/TXT, tab of ; gescheiden, UTF-16 of UTF-8)
const ORG_ALIAS = [[/accolage/i, 'Accolage'], [/huisartsenkring|\bbhak\b/i, 'BHAK'], [/ondersteuningsplan|^d\.?o\.?p\.?$/i, 'DOP'], [/huis voor gezondheid/i, 'Huis voor Gezondheid'], [/kenniscentrum|\bwwz\b/i, 'Kenniscentrum WWZ'], [/overmolen/i, 'De Overmolen']];
let ORGMAP = {}; try { ORGMAP = JSON.parse(localStorage.getItem('lk.orgmap') || '{}'); } catch (e) {}
function orgFromDesc(d) { return /\bd\.?\s?o\.?\s?p\b/i.test(d || '') ? mapOrg('DOP') : mapOrg(d); }
function mapOrg(n) {
  if (!n) return ''; if (ORGMAP[n]) return ORGMAP[n];
  const exact = ORGS.find(x => x.name.toLowerCase() === n.toLowerCase()); if (exact) return exact.name;
  for (const [re, v] of ORG_ALIAS) if (re.test(n)) { const o = ORGS.find(x => x.name.toLowerCase() === v.toLowerCase()); return o ? o.name : v; }
  return '';
}
const HDR = { date: ['EntryDate', 'Boekdatum', 'Datum'], entry: ['EntryNumber', 'Boekstuknummer', 'Boekstuk'], journal: ['JournalCodeDescriptionCode', 'Dagboek', 'Dagboekcode'],
  journalName: ['JournalCodeDescriptionDescription', 'Dagboek omschrijving'], gl: ['GLAccountCodeDescriptionCode', 'Grootboekrekening', 'Grootboek'],
  glName: ['GLAccountCodeDescriptionDescription', 'Grootboekrekening omschrijving'], desc: ['Description', 'Omschrijving'], rel: ['AccountCodeNameDescription', 'Relatie', 'Naam'],
  amount: ['AmountDC', 'Bedrag', 'Bedrag DC'], cc: ['CostCenterCodeDescriptionDescription', 'Kostenplaats'], period: ['ReportingYearPeriod', 'Boekperiode', 'Periode'], cu: ['CostUnitCodeDescriptionCode', 'Kostendrager'], vat: ['VATCode', 'Btw-code', 'Btw code'] };
function decodeFile(buf) {
  const b = new Uint8Array(buf);
  if (b[0] === 0xFF && b[1] === 0xFE) return new TextDecoder('utf-16le').decode(buf);
  if (b[0] === 0xFE && b[1] === 0xFF) return new TextDecoder('utf-16be').decode(buf);
  return new TextDecoder('utf-8').decode(buf).replace(/^\uFEFF/, '');
}
function parseDelim(t) {
  const first = t.split(/\r?\n/, 1)[0], sep = ['\t', ';', ','].map(s => [s, first.split(s).length]).sort((a, b) => b[1] - a[1])[0][0];
  const rows = []; let row = [], f = '', q = false;
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (q) { if (c === '"') { if (t[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += c; }
    else if (c === '"') q = true; else if (c === sep) { row.push(f); f = ''; }
    else if (c === '\n' || c === '\r') { if (c === '\r' && t[i + 1] === '\n') i++; row.push(f); rows.push(row); row = []; f = ''; }
    else f += c;
  }
  if (f || row.length) { row.push(f); rows.push(row); }
  return rows.filter(r => r.some(x => x.trim() !== '')).map(r => r.map(x => x.trim()));
}
const numNL = s => { s = String(s).replace(/[\s\u00a0€]/g, ''); if (!s) return 0; if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.'); return Number(s) || 0; };
const isoD = (y, m, d) => `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
const lastDay = (y, m) => new Date(Date.UTC(+y, +m, 0)).getUTCDate();
const toIso = s => { const m = String(s).match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/); if (m) return isoD(m[3], m[2], m[1]); const k = String(s).match(/^(\d{4})-(\d\d)-(\d\d)/); return k ? k[0] : ''; };
const vatRate = code => { const s = String(code || '').trim().toUpperCase(); if (!s) return null; if (/^0/.test(s)) return 0; if (/^A?5|21/.test(s)) return 21; if (/^A?1$|^6/.test(s)) return 6; return null; };
const okP = (a, b) => a && b && !isNaN(dnum(a)) && !isNaN(dnum(b)) && a <= b && dnum(b) - dnum(a) <= 400;
function periodOf(desc, date) {
  let m = desc.match(/\((\d\d)-(\d\d)-(\d{4})\s*-\s*(\d\d)-(\d\d)-(\d{4})\)/);
  if (m) { const a = isoD(m[3], m[2], m[1]), b = isoD(m[6], m[5], m[4]); if (okP(a, b)) return [a, b, 'uit omschrijving']; }
  m = desc.match(/\b(20\d\d)(0[1-9]|1[0-2])([0-3]\d)\s*-\s*(20\d\d)(0[1-9]|1[0-2])([0-3]\d)\b/);
  if (m) { const a = isoD(m[1], m[2], m[3]), b = isoD(m[4], m[5], m[6]); if (okP(a, b)) return [a, b, 'uit omschrijving']; }
  m = desc.match(/\b(20\d\d)(0[1-9]|1[0-2])\s*-\s*(20\d\d)(0[1-9]|1[0-2])\b/);
  if (m) { const a = isoD(m[1], m[2], 1), b = isoD(m[3], m[4], lastDay(m[3], m[4])); if (okP(a, b)) return [a, b, 'uit omschrijving']; }
  m = desc.match(/\b(\d\d)(0[1-9]|1[0-2])([0-3]\d)\s*-\s*(\d\d)(0[1-9]|1[0-2])([0-3]\d)\b/);
  if (m) { const a = isoD(2000 + +m[1], m[2], m[3]), b = isoD(2000 + +m[4], m[5], m[6]); if (okP(a, b)) return [a, b, 'uit omschrijving']; }
  const y = date.slice(0, 4), mo = date.slice(5, 7);
  return [isoD(y, mo, 1), isoD(y, mo, lastDay(y, mo)), 'maand van boekdatum'];
}
// Kost telt in de boekingsperiode van Exact (ReportingYearPeriod, bv. "2026 - 4"), niet pro rata volgens de omschrijving.
// Zo telt een overboeking/toerekening van de boekhouder in het juiste jaar en wordt niets dubbel geteld.
function bookPer(l) {
  const m = String(l.per || '').match(/(20\d\d)\D+(\d{1,2})(?!\d)/);
  let y = l.date.slice(0, 4), mo = l.date.slice(5, 7), src = 'maand van boekdatum';
  if (m && +m[2] >= 1 && +m[2] <= 12) { y = m[1]; mo = String(+m[2]).padStart(2, '0'); src = 'boekperiode Exact'; }
  const d = periodOf(l.desc, l.date);
  return [isoD(y, mo, 1), isoD(y, mo, lastDay(y, mo)), src + ' ' + y + '-' + mo + (d[2] === 'uit omschrijving' ? ' · omschr. ' + d[0] + ' → ' + d[1] : '')];
}
function catKey(gl, desc, rel) {
  const d = (desc + ' ' + rel).toLowerCase(); let cat = 'Andere', key = KDEF, org = '', warn = '';
  if (/hovenier|passerstr|sint-joris|cellebroers/.test(desc.toLowerCase())) return { cat: 'Andere', key: KEYS[3], org: 'De Overmolen', warn: 'Andere locatie? → De Overmolen' };
  switch (gl.slice(0, 4)) {
    case '6101': cat = 'Schoonmaak'; break;
    case '6104': cat = /poets|ramen|\biss\b|schoonma|opkuis/.test(d) ? 'Schoonmaak' : /afval|container|propret/.test(d) ? 'Afval' : 'Herstelling / onderhoud'; break;
    case '6105': cat = /lift|pareyn/.test(d) ? 'Lift' : 'Herstelling / onderhoud'; break;
    case '6107': cat = 'Keuringen / brandveiligheid'; break;
    case '6108': cat = 'Herstelling / onderhoud'; break;
    case '6110': cat = 'Huur / huurvermindering'; key = KEYS[3]; org = 'De Overmolen'; warn = 'Huur – niet verdelen'; break;
    case '6115': cat = 'Afval'; break;
    case '6121': cat = 'Water (algemene meter)'; break;
    case '6122': if (/\bista\b/.test(d)) { cat = 'Ista – opname/beheer'; } else { cat = 'Gas / verwarming'; key = KEYS[1]; } break;   // Ista-facturen = gewone huurlasten
    case '6123': cat = 'Elektriciteit algemeen'; break;
    case '6125': cat = 'Telefoon / internet'; break;
    case '6141': cat = 'Verzekering'; break;
  }
  return { cat, key, org, warn };
}
// ---------- slim importeren: HUURPAT, geleerde keuzes, ontbrekende voorschotten
const OWNER_RE = /\bepb\b|schilder|verfwerk|\bgsm\b|smartphone|huurvermindering|renovatie|investering/i;
let RULES = {}, RULES_ID = null;
// lijnen die je bij een vorige import NIET in de afrekening nam: worden bij een volgende import niet opnieuw als 'nieuw' getoond
let IGN = new Set(), IGN_ID = null;
const ignKey = u => String(u || '').replace(/^EX:/, '');
const ruleKey = c => { const s = String(c.supplier || '').toLowerCase().replace(/\b(nv|bv|sa|srl|bvba|vzw|n\.v\.|s\.a\.)\b/g, '').replace(/[^a-z]/g, '').slice(0, 30); return (s || String(c.desc || '').toLowerCase().replace(/[^a-z]/g, '').slice(0, 30)) + '|' + String(c.gl || '').slice(0, 4); };
function applyRules(costs) {
  for (const c of costs) { const r = RULES[ruleKey(c)]; if (!r) continue;
    if (r.cat) c.cat = r.cat; if (r.key) c.key = r.key; if (r.key === KEYS[3]) c.org = r.org || c.org || 'De Overmolen'; if ('on' in r) c.on = r.on;
    c.warn = (c.warn ? c.warn + ' · ' : '') + '✓ zoals je vorige keer koos' + (r.on === false ? ' (niet in afrekening)' : ''); c.learned = true; }
}
function learn(c, ch) { const k = ruleKey(c); RULES[k] = { ...(RULES[k] || {}), ...ch, sup: c.supplier || c.desc, at: ymd(new Date()) }; }
async function saveRules() {
  const o = { key: 'regels', rules: JSON.stringify(RULES) }; if (RULES_ID) o._id = RULES_ID;
  try { await LK.save('settings', o); RULES_ID = o._id; } catch (e) { setStatus('ro', 'Geleerde keuze niet bewaard: ' + e.message); }
}
const MON = ['jan', 'feb', 'mrt', 'apr', 'mei', 'jun', 'jul', 'aug', 'sep', 'okt', 'nov', 'dec'];
// per huurder: welke maanden had er een voorschot moeten zijn (ruimte bezet die maand) en zijn er geen?
function voGrid(vos, from, to) {
  const all = vos.filter(v => v.date).map(v => v.date.slice(0, 7)).sort(), last = all[all.length - 1] || '';
  const months = []; for (let y = +from.slice(0, 4), m = +from.slice(5, 7); isoD(y, m, 1) <= to; m === 12 ? (y++, m = 1) : m++) months.push(isoD(y, m, 1).slice(0, 7));
  const orgs = ORGS.filter(o => !/overmolen/i.test(o.name)).map(o => o.name), rows = [], gaps = [];
  for (const o of orgs) {
    const paid = {}; vos.filter(v => v.org === o && v.date >= from && v.date <= to).forEach(v => { const k = v.date.slice(0, 7); paid[k] = (paid[k] || 0) + (Number(v.amount) || 0); });
    const amts = Object.values(paid).map(a => Math.round(a * 100) / 100), cnt = {}; amts.forEach(a => cnt[a] = (cnt[a] || 0) + 1);
    const usual = +(Object.entries(cnt).sort((a, b) => b[1] - a[1])[0] || [0])[0];
    const cells = months.map(mo => { const A = mo + '-01', B = mo + '-' + lastDay(mo.slice(0, 4), mo.slice(5, 7));
      const exp = OCC.some(x => x.org === o && (!x.from || x.from <= B) && (!x.to || x.to >= A)), p = paid[mo] || 0;
      const st = mo > last ? 'later' : p ? (usual && Math.abs(p - usual) > 0.5 ? 'anders' : 'ok') : exp ? 'mist' : 'niet';
      if (st === 'mist') gaps.push({ org: o, mo, usual }); if (st === 'anders') gaps.push({ org: o, mo, usual, paid: p });
      return { mo, st, p }; });
    if (cells.some(c => c.st !== 'niet' && c.st !== 'later') || cells.some(c => c.st === 'mist')) rows.push({ o, usual, cells });
  }
  return { months, rows, gaps, last };
}
const moName = mo => MON[+mo.slice(5, 7) - 1] + ' ' + mo.slice(0, 4);
const gapText = g => g.paid != null ? `${g.org} ${moName(g.mo)}: ${eur2(g.paid)} i.p.v. ${eur2(g.usual)}` : `${g.org} ${moName(g.mo)}: geen voorschot`;
function parseExact(text) {
  const rows = parseDelim(text); if (rows.length < 2) throw new Error('Leeg bestand.');
  const h = rows[0].map(x => x.toLowerCase()), ix = {};
  for (const [k, names] of Object.entries(HDR)) { const i = names.map(n => h.indexOf(n.toLowerCase())).find(i => i >= 0); ix[k] = i == null ? -1 : i; }
  const need = ['date', 'entry', 'gl', 'desc', 'amount'].filter(k => ix[k] < 0);
  if (need.length) throw new Error('Kolommen niet gevonden (' + need.join(', ') + '). Gevonden kolommen: ' + rows[0].join(' | '));
  const get = (r, k) => ix[k] >= 0 ? (r[ix[k]] || '') : '';
  const lines = rows.slice(1).map(r => ({ date: toIso(get(r, 'date')), entry: get(r, 'entry'), journal: get(r, 'journal'), journalName: get(r, 'journalName'), gl: get(r, 'gl'), glName: get(r, 'glName'),
    desc: get(r, 'desc'), rel: get(r, 'rel'), amount: numNL(get(r, 'amount')), cc: get(r, 'cc'), per: get(r, 'period'), cu: get(r, 'cu').trim(), vat: get(r, 'vat').trim() })).filter(l => l.date && l.entry);
  const groups = {}; for (const l of lines) (groups[l.entry + '|' + l.gl] = groups[l.entry + '|' + l.gl] || []).push(l);
  for (const [k, ls] of Object.entries(groups)) { ls.sort((a, b) => a.desc.localeCompare(b.desc) || a.amount - b.amount); ls.forEach((l, i) => { l.uid = 'EX:' + k + '|' + (i + 1); }); }
  const costs = [], vos = [], info = {};
  for (const l of lines) {
    const amt = Math.round(l.amount * 100) / 100;
    if (/^6/.test(l.gl)) {
      const [from, to, psrc] = bookPer(l), ck = catKey(l.gl, l.desc, l.rel);
      costs.push({ uid: l.uid, entry: l.entry, bdate: l.date, gl: (l.gl + ' ' + l.glName).trim(), desc: l.desc || l.glName, supplier: l.rel, amount: amt, from, to, psrc, cat: ck.cat, key: ck.key, org: ck.org, warn: ck.warn, src: 'Exact', invoice: '', meter: '', note: '', cu: l.cu, vat: vatRate(l.vat), vcode: l.vat });
      const c = costs[costs.length - 1];
      if (ix.cu >= 0 && !/^huurpat$/i.test(l.cu)) { c.on = false; c.warn = (c.warn ? c.warn + ' · ' : '') + 'Geen HUURPAT in Exact' + (l.cu ? ' (' + l.cu + ')' : '') + ' → eigenaarskost, niet in afrekening (vink aan om toch mee te nemen)'; }
      else if (OWNER_RE.test(l.desc + ' ' + l.glName) || l.gl.startsWith('6110')) c.warn = (c.warn ? c.warn + ' · ' : '') + 'HUURPAT, maar lijkt een eigenaarskost – vraag na bij de boekhouder';
    } else if (l.gl === '702000' && /^huur$/i.test(l.journal)) {
      // correctie van een vorig jaar (bv. "AHL lakenhuis 2022") is geen voorschot van dit jaar
      const oldY = (l.desc.match(/\b20\d\d\b/g) || []).some(y => +y < +l.date.slice(0, 4));
      if (oldY) { const k = 'Niet meegeteld: correctie vorig jaar · ' + l.desc + (l.rel ? ' (' + l.rel + ')' : ''); info[k] = info[k] || { n: 0, sum: 0 }; info[k].n++; info[k].sum += amt; continue; }
      // geen relatie in Exact: huurder uit de omschrijving halen (bv. "Huurlasten burelen D.O.P")
      vos.push({ uid: l.uid, entry: l.entry, date: l.date, rel: l.rel || l.desc, org: mapOrg(l.rel) || orgFromDesc(l.desc), amount: -amt, desc: l.desc, src: 'Exact' });
    } else { const k = (l.journalName || l.journal) + ' · ' + l.gl + ' ' + l.glName; info[k] = info[k] || { n: 0, sum: 0 }; info[k].n++; info[k].sum += amt; }
  }
  // lijn zonder periode in de omschrijving: neem de periode van een andere lijn van hetzelfde boekstuk
  // btw: code uit Exact (5/A5/5I = 21%, 1/A1 = 6%, 0 = 0%); niet-aftrekbare btw al apart geboekt → niets bijtellen; geen code → zoals andere facturen van dezelfde leverancier
  for (const c of costs) { c.vsrc = c.vat == null ? '' : 'btw-code ' + c.vcode; }
  for (const c of costs) if (/niet[\s-]*aftr/i.test(c.desc)) { c.vat = 0; c.vsrc = 'niet-aftrekbare btw, al geboekt'; costs.filter(x => x !== c && x.entry === c.entry && x.gl === c.gl).forEach(x => { x.vat = 0; x.vsrc = 'btw al apart geboekt (zie boekstuk)'; }); }
  const coded = costs.filter(x => x.vsrc.startsWith('btw-code'));
  const modeOf = arr => { const n = {}; arr.forEach(x => n[x.vat] = (n[x.vat] || 0) + 1); const e = Object.entries(n).sort((a, b) => b[1] - a[1])[0]; return e ? +e[0] : null; };
  for (const c of costs) if (c.vat == null) {
    const g4 = c.gl.slice(0, 4), s = modeOf(coded.filter(x => c.supplier && x.supplier === c.supplier && x.gl.slice(0, 4) === g4)), g = s == null ? modeOf(coded.filter(x => x.gl.slice(0, 4) === g4)) : null;
    if (s != null) { c.vat = s; c.vsrc = 'geen code · zoals andere facturen ' + c.supplier; } else if (g != null) { c.vat = g; c.vsrc = 'geen code · zoals rekening ' + g4; }
    else { c.vat = 0; c.vsrc = 'geen btw-code'; c.warn = (c.warn ? c.warn + ' · ' : '') + 'Btw-code onbekend – kies het btw-% (0/6/21)'; }
  }
  for (const c of costs) delete c.vcode;
  // (vroeger: periode uit omschrijving overnemen van hetzelfde boekstuk – vervangen door boekingsperiode Exact)
  const dates = lines.map(l => l.date).sort();
  return { lines, costs, vos, info, from: dates[0], to: dates[dates.length - 1], cc: [...new Set(lines.map(l => l.cc).filter(Boolean))] };
}
// boekhouder heeft gecorrigeerd: lijn staat niet meer op HUURPAT (→ eigenaarskost) of is weg uit Exact → uit de afrekening, correctie automatisch groen
const isHp = s => /^huurpat$/i.test(String(s || '').trim());
const hasOpenCorr = o => CORR.some(x => x.cid === String(o._id) && !x.done);
function diffImport(P) {
  const R = { cAdd: [], cIgn: [], cSame: [], cChg: [], cDel: [], cOwn: [], vAdd: [], vSame: [], vChg: [], vDel: [] };
  const inR = d => d && d >= P.from && d <= P.to;
  const ec = new Map(COSTS.filter(c => c.uid).map(c => [c.uid, c])), seenC = new Set();
  for (const c of P.costs) { seenC.add(c.uid); const o = ec.get(c.uid);
    if (!o && IGN.has(ignKey(c.uid))) R.cIgn.push(c); else if (!o) R.cAdd.push(c); else if (isHp(o.cu) && c.cu && !isHp(c.cu)) R.cOwn.push({ n: c, o, on: true }); else if (Math.abs((Number(o.amount) || 0) - c.amount) > 0.004 || ((o.desc || '') !== c.desc && !CORR.some(x => x.cid === String(o._id) && x.field === 'desc')) || (o.supplier || '') !== c.supplier || (o.vat === '' || o.vat == null) && c.vat) R.cChg.push({ n: c, o, on: true }); else R.cSame.push(c); }
  // enkel als het bestand zelf kostenlijnen bevat; nooit standaard aangevinkt (gebruiker beslist)
  if (P.costs.length) for (const o of COSTS) if (o.src === 'Exact' && o.uid && !seenC.has(o.uid) && inR(o.bdate)) R.cDel.push({ o, on: hasOpenCorr(o) });
  const ev = new Map(VOS.filter(v => v.uid).map(v => [v.uid, v])), seenV = new Set();
  for (const v of P.vos) { seenV.add(v.uid); const o = ev.get(v.uid);
    if (!o) R.vAdd.push(v); else if (Math.abs((Number(o.amount) || 0) - v.amount) > 0.004 || (o.desc || '') !== v.desc) R.vChg.push({ n: v, o, on: true }); else R.vSame.push(v); }
  if (P.vos.length) for (const o of VOS) if (o.src === 'Exact' && o.uid && !seenV.has(o.uid) && inR(o.date)) R.vDel.push({ o, on: false });
  R.cAdd.forEach(c => { c.on = c.on !== false; });
  return R;
}
let IMP = null;   // {file, P, R}
function bindImport() {
  if (bindImport.done) return; bindImport.done = true;
  $('#aImp').onclick = () => $('#aImpFile').click();
  $('#aImpFile').onchange = async e => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    const box = $('#afrImp'); box.hidden = false; box.innerHTML = '<p>Bestand lezen…</p>';
    try { const P = parseExact(decodeFile(await f.arrayBuffer())); applyRules(P.costs); const R = diffImport(P); R.cAdd.forEach(c => { c.hid = c.on === false; }); IMP = { file: f, P, R, learned: {} }; renderImport(); }
    catch (er) { box.innerHTML = `<div class="occbox"><b class="err">Import mislukt:</b> ${esc(er.message)} <button class="btn" id="impX">Sluiten</button></div>`; $('#impX').onclick = () => { box.hidden = true; }; }
  };
}
function impChecks(P, R) {
  const L = [];
  const noHp = P.costs.filter(c => /Geen HUURPAT/.test(c.warn || '')), own = P.costs.filter(c => /lijkt een eigenaarskost/.test(c.warn || ''));
  if (noHp.length) L.push(`<b>${noHp.length} kostenlijn(en) zonder HUURPAT</b> (${eur2(noHp.reduce((s, c) => s + c.amount, 0))}) staan uit. Moet een ervan toch in de afrekening? Vink aan en vraag de boekhouder HUURPAT toe te voegen.`);
  if (own.length) L.push(`<b>${own.length} lijn(en) met HUURPAT die op een eigenaarskost lijken:</b> ${own.map(c => esc(c.entry + ' ' + c.desc) + ' (' + eur2(c.amount) + ')').join(' · ')}`);
  if (P.vos.length) { const g = voGrid([...VOS, ...R.vAdd], P.from, P.to).gaps; if (g.length) L.push(`<b>Voorschotten om na te vragen:</b> ${g.map(x => esc(gapText(x))).join(' · ')}`); }
  const ln = P.costs.filter(c => c.learned).length; if (ln) L.push(`${ln} lijn(en) automatisch ingevuld zoals je vorige keer koos.`);
  return L.length ? `<div class="imp-map" style="display:block"><b class="imp-warn">Controle boekhouding</b><ul style="margin:4px 0 0 18px;padding:0;font-size:13px">${L.map(x => '<li>' + x + '</li>').join('')}</ul></div>` : '';
}
function renderImport() {
  const box = $('#afrImp'); if (!IMP) { box.hidden = true; box.innerHTML = ''; return; }
  const { file, P, R } = IMP, sum = a => a.reduce((s, x) => s + (Number(x.amount) || 0), 0);
  const unmapped = [...new Set(P.vos.filter(v => !v.org).map(v => v.rel))];
  const opt = (arr, v) => arr.map(x => `<option${x === v ? ' selected' : ''}>${esc(x)}</option>`).join('');
  const orgNames = ORGS.map(o => o.name);
  const cRow = (c, i, kind) => `<tr class="${kind}" data-i="${i}" data-k="${kind}">
    <td><input type="checkbox" class="ion" ${c.on !== false ? 'checked' : ''}></td><td class="mono" style="font-size:12px">${dfmt(c.bdate)}<br>${esc(c.entry)}</td>
    <td class="wrap">${esc(c.desc)}<br><span class="empty" style="font-size:11px">${esc(c.supplier)} · ${esc(c.gl)}</span>${c.warn ? `<br><span class="imp-warn">⚠ ${esc(c.warn)}</span>` : ''}</td>
    <td class="num mono">${eur2(c.amount)}<br><select class="ivat" style="font-size:11px">${[0, 6, 21].map(v => `<option value="${v}"${v === c.vat ? ' selected' : ''}>+ btw ${v}%</option>`).join('')}</select><br><span class="empty" style="font-size:10px">${esc(c.vsrc || '')}</span></td>
    <td><select class="icat">${opt(CATS, c.cat)}</select></td>
    <td><select class="ikey">${opt(KEYS, c.key)}</select><select class="iorg" ${c.key === KEYS[3] ? '' : 'hidden'}>${opt(orgNames, c.org)}</select></td>
    <td style="white-space:nowrap"><input type="date" class="ifrom" value="${c.from}"><br><input type="date" class="ito" value="${c.to}"><br><span class="empty" style="font-size:10px">${esc(c.psrc || '')}</span></td></tr>`;
  const infoRows = Object.entries(P.info).sort((a, b) => b[1].n - a[1].n).map(([k, v]) => `<li><span>${esc(k)}</span><span class="mono">${v.n} lijnen · ${eur2(v.sum)}</span></li>`).join('');
  const vByOrg = {}; [...R.vAdd, ...R.vSame, ...R.vChg.map(x => x.n)].forEach(v => { const k = v.org || '(' + v.rel + ')'; vByOrg[k] = (vByOrg[k] || 0) + v.amount; });
  box.innerHTML = `<div class="occbox imp">
    <div class="imp-head"><b>Import Exact: ${esc(file.name)}</b> <span class="chip">${P.lines.length} lijnen</span> <span class="chip">boekdatum ${dfmt(P.from)} – ${dfmt(P.to)}</span>${P.cc.length ? `<span class="chip">kostenplaats: ${esc(P.cc.join(', '))}</span>` : ''}</div>
    <div class="cards imp-cards">
      <div class="card"><span class="k">Kosten (6xxxxx)</span><span class="v">${eur2(sum(P.costs))}</span><span class="k">${P.costs.length} lijnen</span></div>
      <div class="card"><span class="k">Huurderslasten nieuw</span><span class="v">${R.cAdd.filter(c => !c.hid).length}</span><span class="k">${eur2(sum(R.cAdd.filter(c => !c.hid)))}${R.cAdd.some(c => c.hid) ? ` · ${R.cAdd.filter(c => c.hid).length} eigenaarskosten verborgen` : ''}</span></div>
      <div class="card"><span class="k">Al aanwezig</span><span class="v">${R.cSame.length + R.vSame.length}</span><span class="k">ongewijzigd, overgeslagen${R.cIgn.length ? ` · ${R.cIgn.length} eerder niet opgenomen` : ''}</span></div>
      <div class="card ${R.cChg.length + R.vChg.length ? 'warnc' : ''}"><span class="k">Gewijzigd in Exact</span><span class="v">${R.cChg.length + R.vChg.length}</span></div>
      <div class="card ${R.cDel.length + R.vDel.length ? 'badc' : ''}"><span class="k">Niet meer in Exact</span><span class="v">${R.cDel.length + R.vDel.length}</span></div>
      <div class="card"><span class="k">Voorschotten (702000 · HUUR)</span><span class="v">${eur2(sum(P.vos))}</span><span class="k">${P.vos.length} lijnen · ${R.vAdd.length} nieuw</span></div>
    </div>
    ${impChecks(P, R)}
    ${unmapped.length ? `<div class="imp-map"><b class="imp-warn">Koppel deze huurders aan een organisatie:</b>${unmapped.map(n => `<label>${esc(n)} → <select class="imap" data-n="${esc(n)}"><option value="">– kies –</option>${opt(orgNames, '')}</select></label>`).join('')}</div>` : ''}
    ${R.cChg.length ? `<h3>Gewijzigd in Exact (${R.cChg.length})</h3><div class="tscroll"><table class="imp-t"><thead><tr><th>Bijwerken</th><th>Boekstuk</th><th>Omschrijving</th><th class="num">Oud</th><th class="num">Nieuw</th></tr></thead><tbody>${R.cChg.map((x, i) => `<tr class="chg" data-i="${i}" data-k="cChg"><td><input type="checkbox" class="ion" ${x.on ? 'checked' : ''}></td><td class="mono">${esc(x.n.entry)}</td><td class="wrap">${esc(x.o.desc)}${x.o.desc !== x.n.desc ? '<br>→ ' + esc(x.n.desc) : ''}</td><td class="num mono">${eur2(Number(x.o.amount) || 0)}</td><td class="num mono">${eur2(x.n.amount)}</td></tr>`).join('')}</tbody></table></div><p class="empty" style="font-size:12px">Bij bijwerken veranderen enkel bedrag, omschrijving, leverancier en grootboek. Jouw categorie, sleutel en periode blijven.</p>` : ''}
    ${R.cOwn.length ? `<h3>Gecorrigeerd door de boekhouder – nu eigenaarskost (${R.cOwn.length})</h3><div class="tscroll"><table class="imp-t"><thead><tr><th>Uit afrekening</th><th>Boekstuk</th><th>Omschrijving</th><th class="num">Bedrag</th><th>Correctie</th></tr></thead><tbody>${R.cOwn.map((x, i) => `<tr class="del" data-i="${i}" data-k="cOwn"><td><input type="checkbox" class="ion" ${x.on ? 'checked' : ''}></td><td class="mono">${esc(x.o.entry)}</td><td class="wrap">${esc(x.o.desc)}<br><span class="empty" style="font-size:11px">kostendrager in Exact: ${esc(x.o.cu || '–')} → ${esc(x.n.cu)}</span></td><td class="num mono">${eur2(Number(x.o.amount) || 0)}</td><td>${hasOpenCorr(x.o) ? '<b class="saved">rood → groen</b>' : '–'}</td></tr>`).join('')}</tbody></table></div><p class="empty" style="font-size:12px">Deze lijnen staan in Exact niet meer op HUURPAT. Ze gaan uit de afrekening; een open correctie wordt automatisch "Aangepast in Exact" (groen).</p>` : ''}
    ${R.cDel.length ? `<h3>Niet meer in Exact (${R.cDel.length})</h3><div class="tscroll"><table class="imp-t"><thead><tr><th>Verwijderen</th><th>Boekstuk</th><th>Omschrijving</th><th class="num">Bedrag</th></tr></thead><tbody>${R.cDel.map((x, i) => `<tr class="del" data-i="${i}" data-k="cDel"><td><input type="checkbox" class="ion" ${x.on ? 'checked' : ''}></td><td class="mono">${esc(x.o.entry)}</td><td class="wrap">${esc(x.o.desc)}${hasOpenCorr(x.o) ? '<br><b class="saved" style="font-size:11px">gecorrigeerd door de boekhouder → correctie wordt groen</b>' : ''}</td><td class="num mono">${eur2(Number(x.o.amount) || 0)}</td></tr>`).join('')}</tbody></table></div>` : ''}
    ${R.cAdd.length ? `<h3>Nieuwe huurderslasten (${R.cAdd.filter(c => !c.hid).length}) <span class="empty" style="font-size:12px;font-weight:400">– controleer categorie, sleutel en periode; vinkje uit = niet importeren</span></h3>
      <div class="tscroll imp-scroll"><table class="imp-t"><thead><tr><th></th><th>Boekdatum / stuk</th><th>Omschrijving</th><th class="num">Bedrag</th><th>Categorie</th><th>Sleutel</th><th>Periode</th></tr></thead><tbody>${R.cAdd.map((c, i) => c.hid ? '' : cRow(c, i, 'cAdd')).join('') || '<tr><td colspan="7" class="empty">Geen nieuwe huurderslasten.</td></tr>'}</tbody></table></div>
      ${R.cAdd.some(c => c.hid) ? `<details class="imp-hid" style="margin-top:8px"><summary><b>${R.cAdd.filter(c => c.hid).length} eigenaarskosten / lijnen zonder HUURPAT</b> (${eur2(sum(R.cAdd.filter(c => c.hid)))}) – verborgen, niet in afrekening. <span class="empty">Klik om te tonen; vink aan om toch mee te nemen.</span></summary>
        <div class="tscroll imp-scroll"><table class="imp-t"><tbody>${R.cAdd.map((c, i) => c.hid ? cRow(c, i, 'cAdd') : '').join('')}</tbody></table></div></details>` : ''}` : ''}
    ${R.cIgn.length ? `<details style="margin-top:8px"><summary>${R.cIgn.length} lijnen die je bij een vorige import niet opnam (${eur2(sum(R.cIgn))}) – overgeslagen</summary><p style="font-size:13px;margin:6px 0">Deze lijnen blijven buiten de afrekening. <button class="btn" id="impIgn">Toch tonen om te kiezen</button></p></details>` : ''}
    ${P.vos.length ? `<h3>Voorschotten per organisatie (in dit bestand)</h3><ul class="mini imp-vo">${Object.entries(vByOrg).sort((a, b) => b[1] - a[1]).map(([k, v]) => `<li><span>${esc(k)}</span><span class="mono">${eur2(v)}</span></li>`).join('')}</ul>` : ''}
    ${infoRows ? `<details style="margin-top:10px"><summary>Niet geïmporteerd (ter info): huur, vorige afrekening, balansrekeningen</summary><ul class="mini" style="margin-top:6px">${infoRows}</ul></details>` : ''}
    <div class="btns" style="margin-top:12px"><button class="btn primary" id="impGo">Opslaan in SharePoint</button><button class="btn" id="impX">Annuleren</button><span id="impMsg"></span></div>
  </div>`;
  const arr = k => k === 'cAdd' ? R.cAdd : k === 'cChg' ? R.cChg : k === 'cOwn' ? R.cOwn : R.cDel;
  box.onchange = e => {
    const t = e.target;
    if (t.classList.contains('imap')) { if (t.value) { ORGMAP[t.dataset.n] = t.value; try { localStorage.setItem('lk.orgmap', JSON.stringify(ORGMAP)); } catch (er) {} [...P.vos].forEach(v => { if (v.rel === t.dataset.n) v.org = t.value; }); renderImport(); } return; }
    const tr = t.closest('tr[data-k]'); if (!tr) return; const it = arr(tr.dataset.k)[+tr.dataset.i];
    if (t.classList.contains('ion')) { it.on = t.checked; if (tr.dataset.k === 'cAdd') IMP.learned[ruleKey(it)] = { c: it, ch: { ...(IMP.learned[ruleKey(it)] || {}).ch, on: t.checked } }; }
    if (tr.dataset.k === 'cAdd' && /icat|ikey|iorg/.test(t.className)) setTimeout(() => { IMP.learned[ruleKey(it)] = { c: it, ch: { ...(IMP.learned[ruleKey(it)] || {}).ch, cat: it.cat, key: it.key, org: it.key === KEYS[3] ? it.org : '' } }; });
    const c = it; if (tr.dataset.k !== 'cAdd') return;
    if (t.classList.contains('icat')) { c.cat = t.value; c.key = t.value === 'Gas / verwarming' ? KEYS[1] : t.value === 'Elektriciteit eigen meter' || t.value === 'Huur / huurvermindering' ? KEYS[3] : KDEF; renderImport(); }
    if (t.classList.contains('ikey')) { c.key = t.value; if (c.key === KEYS[3] && !c.org) c.org = 'De Overmolen'; tr.querySelector('.iorg').hidden = c.key !== KEYS[3]; }
    if (t.classList.contains('iorg')) c.org = t.value;
    if (t.classList.contains('ivat')) c.vat = Number(t.value);
    if (t.classList.contains('ifrom')) c.from = t.value;
    if (t.classList.contains('ito')) c.to = t.value;
  };
  $('#impX').onclick = () => { IMP = null; renderImport(); };
  if ($('#impIgn')) $('#impIgn').onclick = () => { R.cIgn.forEach(c => { c.hid = true; c.on = false; R.cAdd.push(c); }); R.cIgn = []; renderImport(); };
  $('#impGo').onclick = () => saveImport();
}
async function saveImport() {
  const { file, P, R } = IMP, msg = $('#impMsg'), btn = $('#impGo');
  if (P.vos.some(v => !v.org)) { msg.className = 'err'; msg.textContent = 'Koppel eerst alle huurders aan een organisatie.'; return; }
  if (R.cAdd.some(c => c.on && c.from > c.to)) { msg.className = 'err'; msg.textContent = "Een periode heeft 'Tot' vóór 'Van'."; return; }
  const ops = [];
  for (const c of R.cAdd) if (c.on) { const o = { ...c }; delete o.on; delete o.psrc; delete o.warn; delete o.learned; delete o.vsrc; delete o.hid; if (o.key !== KEYS[3]) o.org = ''; ops.push({ kind: 'costs', op: 'add', obj: o }); }
  for (const x of R.cChg) if (x.on) ops.push({ kind: 'costs', op: 'upd', obj: { _id: x.o._id, vat: (x.o.vat === '' || x.o.vat == null) ? x.n.vat : Number(x.o.vat), amount: x.n.amount, desc: CORR.some(y => y.cid === String(x.o._id) && y.field === 'desc') ? x.o.desc : x.n.desc, supplier: x.n.supplier, gl: x.n.gl, entry: x.n.entry, bdate: x.n.bdate } });
  for (const x of R.cDel) if (x.on) ops.push({ kind: 'costs', op: 'del', obj: { _id: x.o._id } });
  for (const x of R.cOwn) if (x.on) ops.push({ kind: 'costs', op: 'del', obj: { _id: x.o._id } });
  const fixed = [...R.cDel, ...R.cOwn].filter(x => x.on).map(x => String(x.o._id)), stamp0 = nowTxt();
  for (const y of CORR) if (!y.done && fixed.includes(y.cid)) ops.push({ kind: 'corr', op: 'upd', obj: { _id: y._id, done: true, doneBy: 'Automatisch bij import Exact', doneAt: stamp0 } });
  for (const v of R.vAdd) ops.push({ kind: 'vo', op: 'add', obj: v });
  for (const x of R.vChg) if (x.on) ops.push({ kind: 'vo', op: 'upd', obj: { _id: x.o._id, amount: x.n.amount, desc: x.n.desc, org: x.n.org, date: x.n.date } });
  for (const x of R.vDel) if (x.on) ops.push({ kind: 'vo', op: 'del', obj: { _id: x.o._id } });
  btn.disabled = true; msg.className = '';
  try {
    if (ops.length) await LK.batch(ops, (a, b) => { msg.textContent = `Opslaan… ${a}/${b}`; });
    msg.textContent = 'Origineel bestand bewaren…';
    const stamp = new Date().toISOString().slice(0, 19).replace(/[:T]/g, '-');
    let note = '';
    try { await LK.uploadFile(`${window.LK_CONFIG.importFolder}/${stamp}_${file.name}`, file); note = 'Bestand: ' + window.LK_CONFIG.importFolder + '/' + stamp + '_' + file.name; } catch (er) { note = 'Bestand niet bewaard: ' + er.message; }
    const n = k => ops.filter(o => o.op === k).length;
    try { await LK.save('imp', { file: file.name, at: new Date().toLocaleString('nl-BE'), from: P.from, to: P.to, lines: P.lines.length, added: n('add'), changed: ops.filter(o => o.op === 'upd' && o.kind === 'costs').length, removed: n('del'), who: $('#who').textContent, note }); } catch (er) { note += ' · log niet bewaard: ' + er.message; }
    if (Object.keys(IMP.learned || {}).length) { for (const { c, ch } of Object.values(IMP.learned)) learn(c, ch); await saveRules(); }
    { let chg = false; for (const x of R.cOwn) { const k = ignKey(x.o.uid); if (x.on && k && !IGN.has(k)) { IGN.add(k); chg = true; } } for (const c of R.cAdd) { const k = ignKey(c.uid); if (!k) continue; if (c.on === false && !IGN.has(k)) { IGN.add(k); chg = true; } else if (c.on !== false && IGN.delete(k)) chg = true; }
      if (chg) { const o = { key: 'genegeerd', rules: JSON.stringify([...IGN]) }; if (IGN_ID) o._id = IGN_ID; try { await LK.save('settings', o); IGN_ID = o._id; } catch (er) { note += ' · niet-opgenomen lijnen niet onthouden: ' + er.message; } } }
    await reload(); IMP = null; renderAll(true);
    setStatus('live', `Import klaar: ${n('add')} nieuw · ${n('upd')} bijgewerkt · ${n('del')} verwijderd`);
    const box = $('#afrImp'); box.hidden = false; box.innerHTML = `<div class="occbox"><b class="saved">✓ Import opgeslagen</b> – ${n('add')} nieuw · ${n('upd')} bijgewerkt · ${n('del')} verwijderd. <span class="empty">${esc(note)}</span> <button class="btn" id="impX">Sluiten</button></div>`;
    $('#impX').onclick = () => { box.hidden = true; };
  } catch (er) { btn.disabled = false; msg.className = 'err'; msg.textContent = 'Niet (volledig) opgeslagen: ' + (er.status === 403 ? 'geen bewerkrechten.' : er.message) + ' Herlaad en importeer opnieuw: wat al bewaard is wordt herkend.'; }
}
let raf = 0;
// ---------- Huur & index (huurprijs en indexatie, gezondheidsindex basis 2013 – Statbel)
let RENT = [], IDX = {};
const ym = d => d.slice(0, 7);
const prevYm = s => { let y = +s.slice(0, 4), m = +s.slice(5, 7) - 1; if (!m) { y--; m = 12; } return y + '-' + String(m).padStart(2, '0'); };
const MONTHS = ['januari', 'februari', 'maart', 'april', 'mei', 'juni', 'juli', 'augustus', 'september', 'oktober', 'november', 'december'];
const ymName = s => MONTHS[+s.slice(5, 7) - 1] + ' ' + s.slice(0, 4);
const fmtIdx = v => v == null || v === '' ? '?' : Number(v).toLocaleString('nl-BE', { minimumFractionDigits: 2 });
// basisindex: ingevuld, anders index van de maand vóór 'Van'
const rentBaseIdx = r => (r.baseIdx !== '' && r.baseIdx != null) ? Number(r.baseIdx) : IDX[prevYm(r.from)];
// addendum ('Addendum bij' = hoofdcontract): wordt samen met het hoofdcontract geïndexeerd, in dezelfde maand
const rentPar = r => r && r.parent ? RENT.find(x => x !== r && String(x._id) === String(r.parent) && !x.parent) || null : null;
const rentIdxMonth = r => { const p = rentPar(r) || r; return Number(p.idxMonth) || +(p.from || r.from).slice(5, 7); };
// alle indexaties van een contractlijn tot datum D: elke verjaardag (1e van de indexmaand) na 'Van'
function rentSteps(r, D) {
  const out = [], bi = rentBaseIdx(r), m = rentIdxMonth(r); if (!r.from) return out;
  for (let y = +r.from.slice(0, 4); y <= +D.slice(0, 4); y++) {
    const A = isoD(y, m, 1); if (A <= r.from || A > D || (r.to && A > r.to)) continue;
    const im = prevYm(A), iv = IDX[im];
    out.push({ date: A, idxMonth: im, idx: iv, rent: iv && bi ? Number(r.base) * iv / bi : null });
  }
  return out;
}
function rentNow(r, D) {
  const st = rentSteps(r, D), last = st[st.length - 1];
  return { last, rent: last ? last.rent : Number(r.base) || 0, missing: last && last.rent == null };
}
function rentNext(r, D) {
  const m = rentIdxMonth(r); let y = +D.slice(0, 4); let A = isoD(y, m, 1); if (A <= D) A = isoD(y + 1, m, 1);
  if (A <= r.from) A = isoD(+r.from.slice(0, 4) + 1, m, 1);
  return A;
}
// ---------- Indexatiebrief (PDF + Outlook-concept)
function letterData(org, D, today) {
  const lines = RENT.filter(r => r.org === org && r.from && r.from <= D && (!r.to || r.to >= D));
  let A = ''; lines.forEach(r => { const n = rentNow(r, D); if (n.last && n.last.date > A) A = n.last.date; });
  if (!A) return null;
  const rows = lines.map(r => {
    const st = rentSteps(r, D), i = st.findIndex(s => s.date === A), s = st[i];
    if (!s) return { r, changed: false, now: rentNow(r, D).rent };
    return { r, changed: true, s, bi: rentBaseIdx(r), old: i > 0 ? st[i - 1].rent : Number(r.base), now: s.rent };
  });
  if (rows.some(x => x.changed && x.now == null)) return { org, A, missing: true };
  const r2 = v => Math.round(v * 100) / 100;
  const total = r2(rows.reduce((s, x) => s + r2(x.now || 0), 0));
  const diffM = r2(rows.filter(x => x.changed).reduce((s, x) => s + r2(x.now) - r2(x.old), 0));
  const t = today || ymd(new Date());
  const nM = Math.max(0, (+t.slice(0, 4) - +A.slice(0, 4)) * 12 + (+t.slice(5, 7) - +A.slice(5, 7)) + 1);
  const email = (lines.find(x => x.email) || {}).email || '';
  return { org, A, rows, total, diffM, nM, diffTot: r2(diffM * nM), email, today: t };
}
function letterPdf(L) {
  const doc = new window.jspdf.jsPDF({ unit: 'mm', format: 'a4' });
  const e = v => '€ ' + Number(v).toLocaleString('nl-BE', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const ix = v => Number(v).toLocaleString('nl-BE', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  let y = 22; const X = 22, W = 166;
  const p = (s, o = {}) => { doc.setFont('helvetica', o.b ? 'bold' : 'normal'); doc.setFontSize(o.s || 11); const ls = doc.splitTextToSize(s, o.w || W); doc.text(ls, o.x || X, y, o.r ? { align: 'right' } : undefined); y += ls.length * (o.lh || 5.4); };
  p('VZW De Overmolen', { b: 1, s: 13 }); p('Boekhouding', { s: 10 });
  y = 55; const ad = ['Lakensestraat 76', '1000 Brussel']; p(L.org, { b: 1, x: 118, w: 70 }); ad.forEach(a => p(a, { x: 118, w: 70 }));
  y = 85; p('Brussel, ' + dfmt(L.today));
  y += 6; p('Betreft: indexatie huurprijs – ' + ymName(L.A.slice(0, 7)), { b: 1 });
  y += 4; p('Geachte,');
  y += 2; p(`Vanaf ${ymName(L.A.slice(0, 7))} werd de huur aangepast aan de nieuwe index. Deze aanpassing werd berekend volgens onderstaande formule (gezondheidsindex, basis 2013):`);
  y += 2; p('Basishuurprijs × nieuwe index ÷ oorspronkelijke index', { b: 1 });
  y += 3;
  L.rows.filter(x => x.changed).forEach(x => {
    if (L.rows.length > 1) p((x.r.note ? x.r.note : 'Contract vanaf ' + dfmt(x.r.from)) + (Number(x.r.m2) ? ` (${String(x.r.m2).replace('.', ',')} m2)` : ''), { s: 10 });
    p(`${e(x.r.base)} × ${ix(x.s.idx)} (${ymName(x.s.idxMonth)}) ÷ ${ix(x.bi)} = ${e(x.now)} per maand`, { b: 1, x: X + 6 });
    p(`Vorige huur: ${e(x.old)} per maand`, { s: 10, x: X + 6 }); y += 2;
  });
  L.rows.filter(x => !x.changed).forEach(x => { p(`${x.r.note || 'Contract vanaf ' + dfmt(x.r.from)}: ongewijzigd ${e(x.now)} per maand`, { s: 10 }); y += 1; });
  y += 1; doc.setDrawColor(150); doc.line(X, y, X + W, y); y += 6;
  p(`Nieuwe huur per maand: ${e(L.total)}`, { b: 1 });
  if (L.nM > 0 && L.diffM > 0) p(`Verschil per maand: ${e(L.diffM)} – voor ${L.nM} maand(en) (${ymName(L.A.slice(0, 7))} t.e.m. ${ymName(L.today.slice(0, 7))}): ${e(L.diffTot)}`, { s: 10 });
  y += 5; p('Gelieve Uw bestendige opdracht aan te passen aan de nieuwe huur, en het verschil van de vorige maand(en) apart over te schrijven.');
  y += 3; p('Rekeningnummer IBAN: BE92 0682 4007 4623'); p('BTW-nr: BE 0447.508.015');
  y += 8; p('Met vriendelijke groeten,'); y += 10; p('Boekhouding VZW De Overmolen', { b: 1 });
  return doc;
}
async function sendLetter(org, btn) {
  const L = letterData(org, peil);
  if (!L) { setStatus('ro', org + ': nog geen indexatie vóór ' + dfmt(peil)); return; }
  if (L.missing) { setStatus('ro', org + ': index ontbreekt – vul eerst de index in'); return; }
  btn.disabled = true; const old = btn.textContent; btn.textContent = '…';
  try {
    if (!window.jspdf) await new Promise((ok, no) => { const s = document.createElement('script'); s.src = 'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js'; s.onload = ok; s.onerror = () => no(new Error('PDF-bibliotheek niet geladen')); document.head.appendChild(s); });
    const doc = letterPdf(L), name = `Indexatie huur ${org} ${L.A.slice(0, 7)}.pdf`.replace(/[\\/:*?"<>|]/g, '-');
    const b64 = doc.output('datauristring').split(',')[1];
    const e = v => '€ ' + Number(v).toLocaleString('nl-BE', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    const html = `<p>Geachte,</p><p>In bijlage vindt u de brief over de indexatie van de huur vanaf ${ymName(L.A.slice(0, 7))}.</p><p>Nieuwe huur per maand: <b>${e(L.total)}</b>.</p><p>Gelieve uw bestendige opdracht aan te passen en het verschil van de vorige maand(en) apart over te schrijven op BE92 0682 4007 4623.</p><p>Met vriendelijke groeten,<br>Boekhouding VZW De Overmolen</p>`;
    let m;
    try { m = await LK.mailDraft({ to: L.email, subject: `Indexatie huur ${org} – ${ymName(L.A.slice(0, 7))}`, html, att: [{ name, b64 }] }); }
    catch (er) { doc.save(name); throw new Error('Outlook-concept niet gemaakt (' + er.message + '). De PDF is gedownload.'); }
    if (m && m.webLink) window.open(m.webLink, '_blank', 'noopener');
    setStatus('live', 'Concept in Outlook gemaakt voor ' + org + (L.email ? '' : ' – vul nog het e-mailadres in'));
  } catch (er) { setStatus('ro', er.message); }
  finally { btn.disabled = false; btn.textContent = old; }
}
function renderHuur() {
  if (!$('#tHuur')) return;
  const D = peil, act = RENT.filter(r => r.org && r.from && r.from <= D && (!r.to || r.to >= D));
  const tot = act.reduce((s, r) => s + (rentNow(r, D).rent || 0), 0);
  const soon = RENT.filter(r => r.org && (!r.to || r.to >= D)).map(r => ({ r, A: rentNext(r, D) })).filter(x => (new Date(x.A) - new Date(D)) / 864e5 <= 62);
  const lastIdx = Object.keys(IDX).sort().pop();
  $('#huurCards').innerHTML = `
    <div class="card"><span class="k">Huur per maand (peildatum ${dfmt(D)})</span><span class="v">${eur2(tot)}</span><span class="k">${act.length} lopende contractlijnen</span></div>
    <div class="card"><span class="k">Laatste index (Statbel, basis 2013)</span><span class="v">${lastIdx ? fmtIdx(IDX[lastIdx]) : '–'}</span><span class="k">${lastIdx ? ymName(lastIdx) : 'nog geen index'} · bron: Statbel (gezondheidsindex)</span></div>
    ${(() => { const need = prevYm(ymd(new Date())); return IDX[need] ? '' : `<div class="card" style="border-color:var(--warn)"><span class="k">⚠ Index ontbreekt</span><span class="v" style="font-size:18px">${ymName(need)}</span><span class="k">Statbel publiceert de index eind van de maand. Zoek de gezondheidsindex (basis 2013) op en vul hem onderaan in. <a href="https://statbel.fgov.be/nl/themas/consumptieprijsindex/gezondheidsindex" target="_blank" rel="noopener">Statbel openen</a></span></div>`; })()}
    <div class="card"><span class="k">Indexatie binnen 2 maanden</span><span class="v">${soon.length}</span><span class="k">${soon.map(x => esc(x.r.org) + ' – ' + dfmt(x.A) + (IDX[prevYm(x.A)] ? '' : ' <span class="err">(index ' + ymName(prevYm(x.A)) + ' nodig)</span>')).join('<br>') || '–'}</span></div>`;
  const orgOpt = sel => ORGS.filter(o => o.type !== 'Eigenaar').map(o => `<option${o.name === sel ? ' selected' : ''}>${esc(o.name)}</option>`).join('');
  const byFrom = (a, b) => (a.from || '').localeCompare(b.from || '');
  const mains = RENT.filter(r => !rentPar(r)).sort((a, b) => a.org.localeCompare(b.org) || byFrom(a, b)), rows = [];
  mains.forEach(m => { rows.push(m); RENT.filter(x => rentPar(x) === m).sort(byFrom).forEach(x => rows.push(x)); });
  const isOn = r => r.from && r.from <= D && (!r.to || r.to >= D);
  const lastOf = {}; rows.forEach((r, i) => { lastOf[r.org] = i; });
  const subRow = org => { const ls = rows.filter(r => r.org === org && isOn(r)); if (ls.length < 2) return '';
    const t = ls.reduce((s, r) => s + Math.round((rentNow(r, D).rent || 0) * 100) / 100, 0), m2 = ls.reduce((s, r) => s + (Number(r.m2) || 0), 0);
    return `<tr class="hsub" style="background:var(--paper2,#f4f3ef)"><td colspan="7" style="text-align:right"><b>Totaal ${esc(org)}</b> <span class="empty">(${ls.length} lopende lijnen)</span></td><td class="num mono"><b>${eur2(t)}</b></td><td></td><td class="num mono">${m2 ? String(Math.round(m2 * 100) / 100).replace('.', ',') : ''}</td><td class="num mono">${m2 ? eur2(t * 12 / m2) : '–'}</td><td></td></tr>`; };
  const parSel = r => { const ms = mains.filter(m => m !== r && m.org === r.org); if (!canWrite || (!ms.length && !rentPar(r))) return '';
    return `<br><label style="font-size:11px">Addendum bij <select class="he" data-f="parent" style="font-size:11px;max-width:190px"><option value="">— (hoofdcontract)</option>${ms.map(m => `<option value="${m._id}"${String(r.parent) === String(m._id) ? ' selected' : ''}>${esc((m.note ? m.note.split(/[.;:]/)[0] : 'Contract') + ' · vanaf ' + dfmt(m.from))}</option>`).join('')}</select></label>`; };
  const inp = (r, f, v, w, t) => canWrite ? `<input class="he" data-f="${f}" ${t ? `type="${t}"` : 'inputmode="decimal"'} value="${esc(v ?? '')}" style="width:${w}px">` : esc(v ?? '');
  const firstOf = new Set();
  $('#tHuur').innerHTML = `<thead><tr><th>Organisatie</th><th>Van</th><th>Tot</th><th class="num">Basishuur / maand</th><th class="num">Basisindex</th><th>Indexatie in</th><th>Laatste indexatie</th><th class="num">Huur nu / maand</th><th>Volgende</th><th class="num">m² contract</th><th class="num">€/m² per jaar</th><th></th></tr></thead><tbody>` +
    (rows.map((r, ri) => {
      const par = rentPar(r), bi = rentBaseIdx(r), n = rentNow(r, D), nx = rentNext(r, D), steps = rentSteps(r, D), on = r.from <= D && (!r.to || r.to >= D);
      const hist = steps.filter(s => s.date >= '2025-01-01').map(s => `${dfmt(s.date)}: ${eur2(Number(r.base))} × ${fmtIdx(s.idx)} ÷ ${fmtIdx(bi)} = <b>${s.rent == null ? '? (index ' + ymName(s.idxMonth) + ' ontbreekt)' : eur2(s.rent)}</b>`).join('<br>');
      return `<tr data-id="${r._id}"${on ? '' : ' style="opacity:.55"'}><td${par ? ' style="padding-left:22px"' : ''}>${par ? '<span class="empty">↳ addendum · </span>' : ''}<span class="swatch" style="background:${orgColor(r.org) || '#ddd'}"></span>${esc(r.org)}${r.note ? `<br><span class="empty" style="font-size:11px">${esc(r.note)}</span>` : ''}${canWrite && on ? `<br><input class="he" data-f="email" type="email" placeholder="e-mail huurder" value="${esc(r.email || '')}" style="width:170px;font-size:11px">${firstOf.has(r.org) ? '' : (firstOf.add(r.org), ' <button class="btn hbrief" style="font-size:11px" title="Indexatiebrief als PDF in een Outlook-concept">✉ Brief</button>')}` : ''}${parSel(r)}</td>
      <td>${inp(r, 'from', r.from, 125, 'date')}</td><td>${inp(r, 'to', r.to, 125, 'date')}</td>
      <td class="num mono">${inp(r, 'base', r.base, 90)}</td>
      <td class="num mono">${inp(r, 'baseIdx', r.baseIdx, 60)}<br><span class="empty" style="font-size:10px">${r.baseIdx === '' || r.baseIdx == null ? (bi ? 'auto: ' + fmtIdx(bi) + ' (' + ymName(prevYm(r.from)) + ')' : '⚠ index ' + ymName(prevYm(r.from)) + ' ontbreekt') : ''}</span></td>
      <td>${par ? `${MONTHS[rentIdxMonth(r) - 1]}<br><span class="empty" style="font-size:10px">zoals hoofdcontract</span>` : canWrite ? `<select class="he" data-f="idxMonth">${MONTHS.map((mn, i) => `<option value="${i + 1}"${i + 1 === rentIdxMonth(r) ? ' selected' : ''}>${mn}</option>`).join('')}</select>` : MONTHS[rentIdxMonth(r) - 1]}</td>
      <td class="mono" style="font-size:12px">${n.last ? dfmt(n.last.date) + '<br>index ' + ymName(n.last.idxMonth) + ': ' + fmtIdx(n.last.idx) : '<span class="empty">nog geen</span>'}</td>
      <td class="num mono"><b>${n.missing ? '<span class="err">index ontbreekt</span>' : eur2(n.rent)}</b>${hist ? `<details style="font-size:11px;text-align:left"><summary>historiek</summary>${hist}</details>` : ''}</td>
      <td class="mono" style="font-size:12px">${dfmt(nx)}<br><span class="empty">index ${ymName(prevYm(nx))}${IDX[prevYm(nx)] ? ': ' + fmtIdx(IDX[prevYm(nx)]) : ''}</span></td>
      <td class="num mono">${inp(r, 'm2', r.m2, 60)}</td>
      <td class="num mono">${Number(r.m2) > 0 ? eur2(n.rent * 12 / Number(r.m2)) : '–'}</td>
      <td>${canWrite ? '<button class="occdel hdel" title="Verwijderen">✕</button>' : ''}</td></tr>` + (lastOf[r.org] === ri ? subRow(r.org) : '');
    }).join('') || '<tr><td colspan="12" class="empty">Nog geen contracten. Voeg ze hierboven toe: basishuur + datum vanaf wanneer die geldt (begin contract, of de huur op 01/01/2025).</td></tr>') + '</tbody>';
  $('#huurNew').innerHTML = canWrite ? `<b>Nieuwe contractlijn</b>
    <select id="hOrg">${orgOpt('')}</select>
    <label>Addendum bij <select id="hPar"><option value="">— (nieuw hoofdcontract)</option>${mains.filter(m => !m.to || m.to >= D).map(m => `<option value="${m._id}">${esc(m.org + ' · ' + (m.note ? m.note.split(/[.;:]/)[0] : 'contract') + ' · vanaf ' + dfmt(m.from))}</option>`).join('')}</select></label>
    <label>Van <input type="date" id="hFrom" value="2025-01-01"></label>
    <input id="hBase" placeholder="Basishuur € / maand" inputmode="decimal" style="width:150px">
    <input id="hIdx" placeholder="Basisindex (leeg = auto)" inputmode="decimal" style="width:170px">
    <label>Indexatie in <select id="hMon">${MONTHS.map((mn, i) => `<option value="${i + 1}">${mn}</option>`).join('')}</select></label>
    <input id="hM2" placeholder="m² contract" inputmode="decimal" style="width:100px">
    <input id="hNote" placeholder="Opmerking (bv. addendum 2025)" style="width:200px">
    <button class="btn primary" id="hAdd">Toevoegen</button><span id="hMsg"></span>` : '';
  const num = v => { const s = String(v ?? '').replace(/\s/g, '').replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.'); return s === '' ? null : Number(s); };
  if (canWrite) $('#hPar').onchange = () => { const m = RENT.find(x => String(x._id) === $('#hPar').value); $('#hMon').disabled = !!m; if (m) { $('#hOrg').value = m.org; $('#hMon').value = rentIdxMonth(m); } };
  if (canWrite) $('#hAdd').onclick = async () => {
    const pm = RENT.find(x => String(x._id) === $('#hPar').value);
    const o = { org: pm ? pm.org : $('#hOrg').value, ...(pm ? { parent: Number(pm._id) } : {}), from: $('#hFrom').value, to: '', base: num($('#hBase').value), baseIdx: num($('#hIdx').value), idxMonth: Number($('#hMon').value), m2: num($('#hM2').value), note: $('#hNote').value.trim() };
    if (!o.org || !o.from || !(o.base > 0)) { $('#hMsg').className = 'err'; $('#hMsg').textContent = 'Organisatie, Van en basishuur zijn verplicht'; return; }
    try { await LK.save('rent', o); RENT.push(o); renderHuur(); setStatus('live', 'Contractlijn opgeslagen · ' + new Date().toLocaleTimeString('nl-BE', { hour: '2-digit', minute: '2-digit' })); }
    catch (e) { $('#hMsg').className = 'err'; $('#hMsg').textContent = 'Niet opgeslagen: ' + e.message; }
  };
  $('#tHuur').onchange = async e => {
    const el = e.target.closest('.he'); if (!el) return; const r = RENT.find(x => String(x._id) === el.closest('tr').dataset.id); if (!r) return;
    const f = el.dataset.f, v = f === 'email' ? el.value.trim() : /from|to/.test(f) ? el.value : f === 'idxMonth' ? Number(el.value) : num(el.value);
    if (f === 'from' && !v) { renderHuur(); return; }
    try { await LK.save('rent', { _id: r._id, [f]: v }); r[f] = v ?? ''; renderHuur(); setStatus('live', 'Contractlijn aangepast · herberekend'); }
    catch (er) { el.style.outline = '2px solid var(--bad)'; setStatus('ro', 'Niet opgeslagen: ' + er.message); }
  };
  $('#tHuur').onclick = async e => {
    const lb = e.target.closest('.hbrief'); if (lb) { const r = RENT.find(x => String(x._id) === lb.closest('tr').dataset.id); if (r) sendLetter(r.org, lb); return; }
    const b = e.target.closest('.hdel'); if (!b) return; const r = RENT.find(x => String(x._id) === b.closest('tr').dataset.id); if (!r) return;
    if (!confirm('Contractlijn ' + r.org + ' (vanaf ' + dfmt(r.from) + ') verwijderen?')) return;
    try { await LK.remove('rent', r._id); RENT = RENT.filter(x => x !== r); renderHuur(); } catch (er) { setStatus('ro', 'Niet verwijderd: ' + er.message); }
  };
  // indexlijst
  const ks = Object.keys(IDX).sort().reverse();
  renderIxs();
  { const ia = $('#idxAuto'); if (ia) ia.textContent = 'automatisch via Statbel · dagelijks gecontroleerd' + (IDX_UPD ? ' · laatst bijgewerkt ' + dfmt(IDX_UPD) : ''); }
  $('#tIdx').innerHTML = `<thead><tr><th>Maand</th><th class="num">Gezondheidsindex (2013 = 100)</th></tr></thead><tbody>` + ks.slice(0, 24).map(k => `<tr><td>${ymName(k)}</td><td class="num mono">${fmtIdx(IDX[k])}</td></tr>`).join('') + '</tbody>';
  $('#idxNew').innerHTML = canWrite ? `<b>Index toevoegen</b> <input type="month" id="iMon"> <input id="iVal" placeholder="bv. 141,91" inputmode="decimal" style="width:100px"> <button class="btn" id="iAdd">Opslaan</button> <a href="https://statbel.fgov.be/nl/themas/consumptieprijsindex/gezondheidsindex" target="_blank" rel="noopener">Statbel</a> <span id="iMsg"></span>` : '';
  if (canWrite) $('#iAdd').onclick = async () => {
    const m = $('#iMon').value, v = num($('#iVal').value); if (!m || !(v > 0)) { $('#iMsg').className = 'err'; $('#iMsg').textContent = 'Maand en index invullen'; return; }
    try { const ex = IDX_ITEMS.find(x => x.month === m); const o = { ...(ex ? { _id: ex._id } : {}), month: m, value: v, src: 'Manueel' }; await LK.save('idx', o); if (!ex) IDX_ITEMS.push(o); else ex.value = v; IDX[m] = v; renderHuur(); }
    catch (e) { $('#iMsg').className = 'err'; $('#iMsg').textContent = 'Niet opgeslagen: ' + e.message; }
  };
}
// ---------- Indexaties voor de boekhouding (gedeelde lijst OVM_Indexaties, kolom Gebouw): nieuwe huur na indexatie → Power Automate mailt de boekhouder bij elke nieuwe lijn
let IXS = [], IXS_OK = false, ixsBusy = false;
const BLD = window.LK_CONFIG.building || 'Lakenhuis';
const r2e = v => Math.round(v * 100) / 100;
async function syncIxs() {
  if (!canWrite || !IXS_OK || ixsBusy) return;
  const today = ymd(new Date()), from = addDays(today, -45), to = addDays(today, 62), want = new Map();
  for (const r of RENT) for (const s of rentSteps(r, to)) if (s.date >= from && s.rent != null) want.set(BLD + '|' + r.org + '|' + s.date, { org: r.org, A: s.date });
  const have = new Set(IXS.map(x => x.key)), add = [];
  for (const [k, w] of want) {
    if (have.has(k)) continue; const L = letterData(w.org, w.A, today); if (!L || L.missing || L.A !== w.A) continue;
    const ch = L.rows.filter(x => x.changed); if (!ch.length) continue;
    const details = ch.map(x => `Contract vanaf ${dfmt(x.r.from)}${x.r.parent ? ' (addendum)' : ''}: ${eur2(Number(x.r.base))} × ${fmtIdx(x.s.idx)} (index ${ymName(x.s.idxMonth)}) ÷ ${fmtIdx(x.bi)} = ${eur2(x.now)} per maand (was ${eur2(x.old)})`).join('\n');
    const link = location.origin + location.pathname, oldT = r2e(L.total - L.diffM), tr = (a, b) => `<tr><td style="padding:3px 12px 3px 0">${a}</td><td style="padding:3px 0">${b}</td></tr>`;
    const subject = `Indexatie huur ${BLD} – ${w.org} vanaf ${dfmt(w.A)}`;
    const mail = `<p>Beste,</p><p>Door de nieuwe gezondheidsindex verandert de huur van <b>${esc(w.org)}</b> in <b>${esc(BLD)}</b>.</p><table style="border-collapse:collapse">${tr('Gebouw', '<b>' + esc(BLD) + '</b>')}${tr('Organisatie', '<b>' + esc(w.org) + '</b>')}${tr('Vanaf', '<b>' + dfmt(w.A) + '</b>')}${tr('Oude huur per maand', eur2(oldT))}${tr('Nieuwe huur per maand', '<b>' + eur2(L.total) + '</b>')}${tr('Verschil per maand', eur2(L.diffM))}</table><p><b>Berekening</b><br>${esc(details).replace(/\n/g, '<br>')}</p><p>Wil je de huurfactuur aanpassen in Exact? Vink daarna "Verwerkt" aan in de app (tab Huur &amp; index):<br><a href="${link}">${link}</a></p><p>Met vriendelijke groeten,<br>Patrimoniumbeheer – VZW De Overmolen</p>`;
    add.push({ key: k, building: BLD, org: w.org, date: dfmt(w.A), old: oldT, new: L.total, diff: L.diffM, details, subject, mail, done: false, doneBy: '', doneAt: '' });
  }
  if (!add.length) return; ixsBusy = true;
  try { for (const o of add) { await LK.save('ixs', o); IXS.push(o); } setStatus('live', add.length + ' nieuwe indexatie(s) gemeld aan de boekhouding'); if (!$('#v-huur').hidden) renderHuur(); }
  catch (e) { console.warn('LK_Indexaties niet bijgewerkt', e); } finally { ixsBusy = false; }
}
function renderIxs() {
  const t = $('#tIxs'); if (!t) return;
  if (!IXS_OK) { t.innerHTML = '<tbody><tr><td class="imp-warn">De lijst OVM_Indexaties bestaat nog niet in SharePoint.</td></tr></tbody>'; return; }
  const L = IXS.slice().sort((a, b) => (a.done - b.done) || String(b.key.split('|').pop()).localeCompare(String(a.key.split('|').pop())));
  $('#ixsInfo').innerHTML = `<b class="${L.some(x => !x.done) ? 'err' : 'saved'}" style="font-size:13px">${L.filter(x => !x.done).length} nog te verwerken</b> · <span class="saved" style="font-size:13px">${L.filter(x => x.done).length} verwerkt</span>`;
  t.innerHTML = L.length ? `<thead><tr><th>Status</th><th>Organisatie</th><th>Vanaf</th><th class="num">Oude huur / maand</th><th class="num">Nieuwe huur / maand</th><th class="num">Verschil</th><th>Berekening</th></tr></thead><tbody>${L.map(x => `<tr data-k="${esc(x._id)}" class="${x.done ? 'c-done' : 'c-open'}">
    <td><span class="check"><input type="checkbox" class="ixdone"${x.done ? ' checked' : ''} aria-label="Verwerkt door de boekhouding"> ${x.done ? 'Verwerkt' : '<b>Te verwerken</b>'}</span>${x.done && x.doneBy ? `<br><span class="empty" style="font-size:11px">${esc(x.doneBy)} · ${esc(x.doneAt)}</span>` : ''}</td>
    <td><b>${esc(x.org)}</b></td><td class="mono">${esc(x.date)}</td><td class="num mono">${eur2(Number(x.old) || 0)}</td><td class="num mono"><b>${eur2(Number(x.new) || 0)}</b></td><td class="num mono">${eur2(Number(x.diff) || 0)}</td>
    <td class="wrap" style="font-size:12px;white-space:pre-line">${esc(x.details)}</td></tr>`).join('')}</tbody>` : '<tbody><tr><td class="empty">Nog geen indexaties gemeld. Een nieuwe lijn komt hier vanzelf als een nieuwe index er is.</td></tr></tbody>';
  t.onchange = async e => {
    const cb = e.target.closest('input.ixdone'); if (!cb) return; const x = IXS.find(y => String(y._id) === cb.closest('tr').dataset.k); if (!x) return;
    const ch = cb.checked ? { done: true, doneBy: $('#who').textContent, doneAt: nowTxt() } : { done: false, doneBy: '', doneAt: '' };
    try { await LK.save('ixs', { _id: x._id, ...ch }); Object.assign(x, ch); } catch (er) { setStatus('ro', 'Niet bewaard: ' + (er.status === 403 ? 'geen rechten op OVM_Indexaties' : er.message)); }
    renderIxs();
  };
}
let IDX_ITEMS = [], IDX_AUTO = {}, IDX_UPD = '', idxSyncing = false;
// nieuwe Statbel-maanden ook in de SharePoint-lijst LK_Index zetten (enkel wie mag schrijven)
async function syncIdx() {
  if (!canWrite || idxSyncing) return; const have = new Set(IDX_ITEMS.map(x => x.month));
  const add = Object.entries(IDX_AUTO).filter(([k]) => !have.has(k)).map(([k, v]) => ({ kind: 'idx', op: 'add', obj: { month: k, value: Number(v), src: 'Statbel (automatisch)' } }));
  if (!add.length) return; idxSyncing = true;
  try { await LK.batch(add); add.forEach(a => IDX_ITEMS.push(a.obj)); } catch (e) { console.warn('LK_Index niet bijgewerkt', e); } finally { idxSyncing = false; }
}
function renderAll(keepPanel) {
  cancelAnimationFrame(raf);
  raf = requestAnimationFrame(() => { renderPlan(); if (!keepPanel || !document.activeElement?.closest('#panel')) renderPanel(); renderRooms(); renderDoors(); renderIsta(); renderOrgs(); renderOcc(); renderAfr(); renderHuur(); });
}
boot().catch(e => { if (e.message === 'no lists') return; console.error(e); setStatus('ro', 'Laden mislukt'); $('#notice').hidden = false; $('#notice').textContent = 'Het plan kon niet geladen worden: ' + (e.message || e) + '. Herlaad de pagina of meld je opnieuw aan.'; });
})();
