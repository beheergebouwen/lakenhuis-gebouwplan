// "Per €100"-grafieken voor de afrekening per organisatie (PDF).
// Blok 1: verdeling per kostencategorie (cirkel met pijlen). Blok 2: verdeling per verdeelsleutel (kruis met 4 vakken).
// Alleen SVG: blijft scherp in "Opslaan als PDF", geen externe bibliotheek nodig.
(function () {
  const BLUE = '#1f5f8b', ARROW = '#8cc4e3', CARD = '#eaf2f8', INK = '#1d2328', MUTED = '#8a959c';
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const n1 = v => v.toLocaleString('nl-BE', { minimumFractionDigits: 1, maximumFractionDigits: 1 });

  // Lijnpictogrammen (24×24, lijndikte 1.6)
  const ICON = {
    water: 'M12 3c3 4 6.5 7.6 6.5 11.2a6.5 6.5 0 0 1-13 0C5.5 10.6 9 7 12 3z',
    bolt: 'M13 2 4.5 13.5H11L10 22l8.5-11.5H12z',
    meter: 'M12 20.5a8.5 8.5 0 1 1 0-17 8.5 8.5 0 0 1 0 17zM12 12l4-4M7.5 16h9',
    flame: 'M12 3c.8 3.6 5.5 5.6 5.5 10.6a5.5 5.5 0 0 1-11 0c0-2.6 1.4-4 2.2-6.2 1.6 1 2.3 2.6 2.3 4.4C12 9 11.2 6 12 3z',
    clip: 'M9 3.5h6v3H9zM7 5H5v15.5h14V5h-2M8 11h8M8 15h5',
    broom: 'M15.5 3 11 12.5M6.5 12.5h9l-1 8.5h-7zM9.5 16.5v3M12.5 16.5v3',
    wrench: 'M14.7 6.3a4 4 0 0 0-5.4 5.2L3.5 17.3l3.2 3.2 5.8-5.8a4 4 0 0 0 5.2-5.4l-2.5 2.5-2.6-.6-.6-2.6z',
    lift: 'M5 3h14v18H5zM9 9.5l3-3 3 3M9 14.5l3 3 3-3',
    shield: 'M12 3l7.5 3v5.5c0 4.8-3.3 8-7.5 9.5-4.2-1.5-7.5-4.7-7.5-9.5V6zM8.7 12l2.3 2.3 4.3-4.6',
    umbrella: 'M3 12a9 9 0 0 1 18 0zM12 12v6.5a2 2 0 0 1-4 0M12 3v-.5',
    bin: 'M4 6.5h16M9 6.5V4h6v2.5M6 6.5 7 21h10l1-14.5M10 10.5v7M14 10.5v7',
    wifi: 'M2.5 9a14 14 0 0 1 19 0M5.5 12.5a9.5 9.5 0 0 1 13 0M8.7 16a5 5 0 0 1 6.6 0M12 19.5v.01',
    house: 'M3 11.5 12 4l9 7.5M5.5 10v10.5h13V10M10 20.5V15h4v5.5',
    folder: 'M3 6h6l2 2.2h10V19H3z',
    grid: 'M4 4h16v16H4zM4 10h16M10 4v16',
    people: 'M8 11a3 3 0 1 0 0-6 3 3 0 0 0 0 6zM16.5 11a3 3 0 1 0 0-6 3 3 0 0 0 0 6zM2.5 20c0-3 2.6-5 5.5-5s5.5 2 5.5 5M14.5 15.3c3.3-.6 7 1.2 7 4.7',
    target: 'M3.5 12h12.5M12 7.5l4.5 4.5-4.5 4.5M20.5 4v16'
  };
  const CAT_ICON = {
    'Water (algemene meter)': 'water', 'Elektriciteit algemeen': 'bolt', 'Elektriciteit eigen meter': 'meter',
    'Gas / verwarming': 'flame', 'Ista – opname/beheer': 'clip', 'Schoonmaak': 'broom', 'Herstelling / onderhoud': 'wrench',
    'Lift': 'lift', 'Keuringen / brandveiligheid': 'shield', 'Verzekering': 'umbrella', 'Afval': 'bin',
    'Telefoon / internet': 'wifi', 'Huur / huurvermindering': 'house', 'Andere': 'folder'
  };
  const icon = (k, x, y, s = 1) => `<path transform="translate(${x} ${y}) scale(${s})" d="${ICON[k] || ICON.folder}" fill="none" stroke="${BLUE}" stroke-width="${1.6 / s}" stroke-linecap="round" stroke-linejoin="round"/>`;

  // Bedragen → per €100, afgerond op 0,1 zodat het totaal precies 100,0 is (grootste rest). Negatieve bedragen tellen niet mee.
  function per100(entries) {
    const pos = entries.filter(e => e.v > 0.005), tot = pos.reduce((a, e) => a + e.v, 0);
    if (tot <= 0) return [];
    const raw = pos.map(e => ({ ...e, t: e.v / tot * 1000 })), out = raw.map(e => ({ ...e, p: Math.floor(e.t) }));
    let rest = 1000 - out.reduce((a, e) => a + e.p, 0);
    out.map((e, i) => i).sort((a, b) => (raw[b].t - Math.floor(raw[b].t)) - (raw[a].t - Math.floor(raw[a].t))).forEach(i => { if (rest > 0) { out[i].p++; rest--; } });
    return out.map(e => ({ ...e, p: e.p / 10 })).sort((a, b) => b.p - a.p);
  }
  // naam in maximaal 2 regels (knippen bij " / " of spatie)
  function wrap(s) {
    if (s.length <= 16) return [s];
    for (const sep of [' / ', ' – ']) { const i = s.indexOf(sep); if (i > 0) return [s.slice(0, i + 2).trim(), s.slice(i + 3)]; }
    const m = s.lastIndexOf(' ', 16); return m > 0 ? [s.slice(0, m), s.slice(m + 1)] : [s];
  }
  const textW = (s, px) => s.length * px * 0.56;

  function coins(cx, cy, s = 1) {
    const one = (x, y) => `<ellipse cx="${x}" cy="${y + 5 * s}" rx="${22 * s}" ry="${8 * s}" fill="#9ccbe6" stroke="${BLUE}" stroke-width="1.2"/><ellipse cx="${x}" cy="${y}" rx="${22 * s}" ry="${8 * s}" fill="#d8ecf7" stroke="${BLUE}" stroke-width="1.2"/>`;
    let g = `<ellipse cx="${cx + 6 * s}" cy="${cy + 26 * s}" rx="${52 * s}" ry="${12 * s}" fill="#cfe3f0"/>`;
    for (let i = 4; i >= 0; i--) g += one(cx - 16 * s, cy + (8 - i * 7) * s);
    for (let i = 2; i >= 0; i--) g += one(cx + 20 * s, cy + (16 - i * 7) * s);
    return g;
  }
  const head = id => `<defs><marker id="${id}" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M1 1 9 5 1 9" fill="none" stroke="${ARROW}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></marker></defs>`;
  const card = (w, h) => `<rect x="1" y="1" width="${w - 2}" height="${h - 2}" rx="18" fill="${CARD}"/>`;
  const amount = (x, y, p, size, anchor, muted) => `<text x="${x}" y="${y}" text-anchor="${anchor}" fill="${muted ? MUTED : BLUE}" font-family="Archivo, Arial, sans-serif" font-weight="700"><tspan font-size="${size * 0.42}" dy="${-size * 0.45}">€</tspan><tspan font-size="${size}" dx="2" dy="${size * 0.45}">${n1(p)}</tspan></text>`;

  // Blok 1: cirkel per categorie
  let uid = 0;
  function radial(items) {
    const d = per100(items); if (!d.length) return '';
    const W = 760, H = 500, cx = W / 2, cy = 240, rx = 228, ry = 172, id = 'lkah' + (++uid);
    let g = '';
    d.forEach((e, i) => {
      const a = -Math.PI / 2 + (i / d.length) * Math.PI * 2, s = Math.sin(a), c = Math.cos(a);
      const x0 = cx + c * 92, y0 = cy + s * 62, x1 = cx + c * (rx - 14), y1 = cy + s * (ry - 10);
      const mx = (x0 + x1) / 2 - s * 18, my = (y0 + y1) / 2 + c * 10;
      g += `<path d="M${x0.toFixed(1)} ${y0.toFixed(1)} Q${mx.toFixed(1)} ${my.toFixed(1)} ${x1.toFixed(1)} ${y1.toFixed(1)}" fill="none" stroke="${ARROW}" stroke-width="1.6" marker-end="url(#${id})"/>`;
      const lines = wrap(e.k), numW = 14 + textW(n1(e.p), 24), bw = 30 + Math.max(numW, ...lines.map(l => textW(l, 12.5)));
      const tx = cx + c * rx, ty = cy + s * ry;
      let bx, by;
      if (Math.abs(c) < 0.3) { bx = tx - bw / 2; by = s < 0 ? ty - 30 - lines.length * 15 : ty + 18; }
      else { bx = c > 0 ? tx + 8 : tx - 8 - bw; by = ty - 14; }
      g += icon(CAT_ICON[e.k] || 'folder', bx, by + 2) + amount(bx + 30, by + 22, e.p, 24, 'start');
      lines.forEach((l, j) => { g += `<text x="${bx + 30}" y="${by + 40 + j * 15}" font-size="12.5" fill="${INK}" font-family="IBM Plex Sans, Arial, sans-serif">${esc(l)}</text>`; });
    });
    return `<svg class="p100" viewBox="0 0 ${W} ${H}" role="img" aria-label="Verdeling per €100 per categorie">${head(id)}${card(W, H)}${g}${coins(cx, cy - 22, 1)}
      <text x="${cx}" y="${cy + 38}" text-anchor="middle" fill="${BLUE}" font-family="Archivo, Arial, sans-serif"><tspan font-size="15">per </tspan><tspan font-size="13" dy="-7">€</tspan><tspan font-size="26" font-weight="600" dy="7">100</tspan></text></svg>`;
  }

  // Blok 2: kruis met 4 vakken (vaste volgorde)
  function quad(items) {
    const d = per100(items), W = 760, H = 250, cx = W / 2, cy = 142, id = 'lkah' + (++uid);
    const val = k => (d.find(e => e.k === k) || { p: 0 }).p;
    const Q = [['Volgens m² en bezetting', 'grid', -1, -1], ['Volgens Ista-verbruik', 'meter', 1, -1], ['Gelijke delen', 'people', -1, 1], ['Rechtstreeks aan uw organisatie', 'target', 1, 1]];
    let g = `<line x1="${cx}" y1="62" x2="${cx}" y2="${H - 14}" stroke="${INK}" stroke-width="1.2"/><line x1="40" y1="${cy}" x2="${W - 40}" y2="${cy}" stroke="${INK}" stroke-width="1.2"/>`;
    Q.forEach(([k, ic, sx, sy]) => {
      const p = val(k), y = cy + sy * 44, lines = wrap(k), mu = p <= 0;
      const ax = cx + sx * 52, ay = cy + sy * 16, bx = cx + sx * 74, by = cy + sy * 30;
      g += `<path d="M${ax} ${ay} L${bx} ${by}" stroke="${ARROW}" stroke-width="1.6" marker-end="url(#${id})"/>`;
      const numX = cx + sx * 90, numW = 16 + textW(n1(p), 30), icX = sx > 0 ? numX + numW + 14 : numX - numW - 42, lx = sx > 0 ? icX + 40 : icX - 12;
      g += amount(numX, y + 11, p, 30, sx > 0 ? 'start' : 'end', mu) + icon(ic, icX, y - 18, 1.2);
      lines.forEach((l, j) => { g += `<text x="${lx}" y="${y - (lines.length - 1) * 8 + 4 + j * 16}" text-anchor="${sx > 0 ? 'start' : 'end'}" font-size="13" fill="${mu ? MUTED : INK}" font-family="IBM Plex Sans, Arial, sans-serif">${esc(l)}</text>`; });
    });
    return `<svg class="p100" viewBox="0 0 ${W} ${H}" role="img" aria-label="Verdeling per €100 per verdeelsleutel">${head(id)}${card(W, H)}${g}${coins(cx, cy - 12, 0.7)}
      <text x="${cx}" y="42" text-anchor="middle" fill="${BLUE}" font-family="Archivo, Arial, sans-serif"><tspan font-size="15">per </tspan><tspan font-size="13" dy="-7">€</tspan><tspan font-size="26" font-weight="600" dy="7">100</tspan></text></svg>`;
  }

  // Verdeelsleutels → 4 groepen van blok 2
  function keyGroup(key, keys) {
    if (key === keys[1]) return 'Volgens Ista-verbruik';
    if (key === keys[2]) return 'Gelijke delen';
    if (key === keys[3]) return 'Rechtstreeks aan uw organisatie';
    return 'Volgens m² en bezetting';
  }

  // rows = [{cat, key, sh}] van één organisatie → HTML met beide blokken
  function block(rows, keys) {
    const cat = {}, grp = {}; let neg = 0;
    rows.forEach(r => { cat[r.cat || 'Andere'] = (cat[r.cat || 'Andere'] || 0) + r.sh; const k = keyGroup(r.key, keys); grp[k] = (grp[k] || 0) + r.sh; });
    const ce = Object.entries(cat).map(([k, v]) => ({ k, v }));
    ce.filter(e => e.v < -0.005).forEach(e => { neg += e.v; });
    const r = radial(ce); if (!r) return '';
    const fmt = v => (Math.round(v * 100) / 100).toLocaleString('nl-BE', { style: 'currency', currency: 'EUR' });
    return `<div class="p100wrap"><h2>Waar gaat uw geld naartoe? – per €100</h2><div class="p100t">Verdeling per categorie</div>${r}
      <div class="p100t">Verdeling per verdeelsleutel</div>${quad(Object.entries(grp).map(([k, v]) => ({ k, v })))}
      <p class="pf" style="margin-top:6px">Per €100 van uw aandeel in de kosten (incl. btw), afgerond op 10 cent.${neg < -0.005 ? ` Verminderingen (${fmt(neg)}) zijn niet in de grafiek opgenomen; ze staan wel in de tabellen.` : ''}</p></div>`;
  }

  window.LKChart = { block, per100 };
})();
