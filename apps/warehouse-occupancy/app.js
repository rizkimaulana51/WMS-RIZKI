'use strict';
/* Warehouse Occupancy - semua logika dalam satu file. Diproses di browser (SheetJS untuk baca/tulis Excel). */

// ================= PENGATURAN (ubah di sini) =================
const LIMIT = { 'Lantai 1': 50, 'Lantai 2': 30, 'EXT': 50 };   // Merah = roll >= batas, Hijau = 1..batas-1, Abu = kosong
const LIMIT_RACK = { 'Lantai 2|H': 25 };                        // batas khusus per rak
const DEAD_DAYS = 365;                                          // deadstock = umur lebih dari ini (hari)
const COL = { loc: 'Location', motif: 'Product/Name', lot: 'Lot/Serial Number', date: 'Incoming Date',
  cont: 'Nomor Container', qty: 'Quantity', unit: 'Unit of Measure' };
const OUT = 'Di luar peta';
const AREAS = ['Lantai 1', 'Lantai 2', 'Area Khusus', 'EXT', OUT];

// ================= MASTER LOKASI =================
const CELLS = new Map();          // id -> sel;  id = "layer|key"
const mk = (layer, key, display, label, area, rack = null, up = false) => {
  const c = { id: `${layer}|${key}`, layer, key, display, label, area, rack, up, order: CELLS.size };
  CELLS.set(c.id, c); return c;
};

function floorRows(f) {   // Lantai 1: A 1-24, B-G 1-22 (+2 underpass), H 4-26. Lantai 2: A-G 1-24, H 4-26
  return [...'ABCDEFGH'].map(r => {
    const cells = [];
    for (let n = r === 'H' ? 4 : 1; n <= (r === 'H' ? 26 : 24); n++) {
      const up = f === 1 && 'BCDEFG'.includes(r) && n > 22;
      cells.push(up ? mk(`floor1`, `${r}_UP${n - 22}`, `${r} UP${n - 22}`, `UP${n - 22}`, 'Lantai 1', r, true)
                    : mk(`floor${f}`, `${r}_${n}_${f}`, `${r} ${n}.${f}`, `${n}.${f}`, `Lantai ${f}`, r));
    }
    return { name: r, lead: r === 'H' ? 3 : 0, cells };
  });
}
const FLOORS = { floor1: floorRows(1), floor2: floorRows(2) };

const sp = (key, display, area, label = display) => mk('special', key, display, label, area);
const KHUSUS = [
  { name: 'Area', cells: [sp('QUARANTINE', 'QUARANTINE', 'Area Khusus'), sp('STG_IN', 'STAGING INBOUND', 'Area Khusus'), sp('STG_OUT', 'STAGING OUTBOND', 'Area Khusus')] },
  { name: 'MD Quarantine', cells: [[1, 1], [1, 2], [2, 1], [2, 2]].map(([a, b]) => sp(`MDQ_${a}_${b}`, `MD QUARANTINE ${a}.${b}`, 'Area Khusus')) },
  { name: 'Ex Behandle', cells: [[3, 1], [3, 2]].map(([a, b]) => sp(`HEB_${a}_${b}`, `H ${a}.${b} EX BEHANDLE`, 'Area Khusus')) },
  ...[1, 2].map(a => ({ name: `EXT Racking ${a}`, cells: [1, 2].map(b => sp(`EXTR_${a}_${b}`, `EXT RACKING ${a}.${b}`, 'Area Khusus')) })),
];
const EXT_LAYOUT = [[1, 1, 6], [1, 2, 6], [1, 3, 6], [1, 4, 6], [1, 5, 6], [2, 1, 4], [2, 2, 4], [2, 3, 4], [2, 4, 4], [2, 5, 4], [2, 6, 4], [2, 7, 4],
  [3, 1, 3], [3, 2, 6], [3, 3, 6], [3, 4, 6], [3, 5, 4], [3, 6, 6], [4, 1, 3], [4, 2, 6], [4, 3, 6], [4, 4, 6], [4, 5, 6], [4, 6, 3]];
const EXT = EXT_LAYOUT.map(([a, b, n]) => ({ name: `EXT ${a}.${b}`,
  cells: Array.from({ length: n }, (_, i) => sp(`EXT_${a}_${b}_${i + 1}`, `EXT ${a}.${b}.${i + 1}`, 'EXT', `${a}.${b}.${i + 1}`)) }));

const limitOf = c => LIMIT_RACK[`${c.area}|${c.rack}`] ?? LIMIT[c.area] ?? null;

// ================= PARSER LOKASI =================
function locate(raw) {
  const loc = String(raw ?? '').trim().toUpperCase();
  if (!loc) return { s: 'empty' };
  const last = loc.split('|').pop().trim(); let m, id = null;
  const STD = { 'PRGS QUARANTINE': 'QUARANTINE', 'PRGS STAGING INBOUND': 'STG_IN', 'PRGS STAGING OUTBOND': 'STG_OUT' };
  if (STD[last]) id = `special|${STD[last]}`;
  else if ((m = /^PRGS\s+EXT\s+RACKING\s+(\d+)\.(\d+)$/.exec(last))) id = `special|EXTR_${+m[1]}_${+m[2]}`;
  else if ((m = /^PRGS\s+MD\s+QUARANTINE\s+(\d+)\.(\d+)$/.exec(last))) id = `special|MDQ_${+m[1]}_${+m[2]}`;
  else if ((m = /^PRGS\s+H\s+(\d+)\.(\d+)\s+EX\s+BEHANDLE$/.exec(last))) id = `special|HEB_${+m[1]}_${+m[2]}`;
  else if ((m = /^PRGS\s+EXT\s+(\d+)\.(\d+)\.(\d+)$/.exec(last))) id = `special|EXT_${+m[1]}_${+m[2]}_${+m[3]}`;
  else if ((m = /PRGS\s+([B-G])\s+UNDERPASS\s+(\d+)\.(\d+)/.exec(loc))) { if (+m[3] === 1) id = `floor1|${m[1]}_UP${+m[2]}`; }
  else if ((m = /PRGS\s+([A-H])\s+(\d+)\.(\d+)/.exec(loc))) { if ([1, 2].includes(+m[3])) id = `floor${m[3]}|${m[1]}_${+m[2]}_${+m[3]}`; }
  if (id && CELLS.has(id)) return { s: 'ok', cell: CELLS.get(id) };
  return { s: /PRGS\s+H\s+[1-3]\.\d+/.test(loc) ? 'ignored' : 'unmapped', raw: String(raw).trim() };
}

// ================= TANGGAL =================
const utc = (y, m, d) => Date.UTC(y, m, d) / 86400000 + 25569;     // nomor seri hari ala Excel (aman zona waktu)
function toDay(v) {
  if (v == null || v === '') return null;
  if (v instanceof Date) return isNaN(v) ? null : utc(v.getFullYear(), v.getMonth(), v.getDate());
  if (typeof v === 'number') return v >= 20000 && v < 80000 ? Math.floor(v) : null;
  const s = String(v).trim(); let m;
  if ((m = /^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})/.exec(s))) return utc(+m[3], +m[2] - 1, +m[1]);   // 31/12/2025
  if ((m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s))) return utc(+m[1], +m[2] - 1, +m[3]);                  // 2025-12-31
  return null;
}
const todayDay = () => { const d = new Date(); return utc(d.getFullYear(), d.getMonth(), d.getDate()); };

// ================= PEMROSESAN =================
const S = { stock: new Map(), dead: [], stats: null, cells: [], relokasi: [], kpi: 0, kpiAreas: {}, summary: null, filter: 'all', query: '', tab: 'floor1', file: '',
  rArea: new Set(), rRack: new Set(), rText: '', rSort: 'default', rOff: new Set() };   // filter relokasi

function analyze(rows) {
  const cols = Object.keys(rows[0]);
  const dateCol = cols.includes(COL.date) ? COL.date
    : cols.find(c => /date|tanggal|masuk/i.test(c) && rows.filter(r => toDay(r[c]) !== null).length / rows.length >= .8) || null;
  const today = todayDay();
  const st = { rows: rows.length, used: 0, ignored: 0, empty: 0, unmapped: 0, noDate: 0, dateCol, samples: new Map(), deadOutside: 0 };
  const stock = new Map(), dead = [];
  const txt = v => (v == null ? '' : String(v).trim());

  for (const r of rows) {
    const L = locate(r[COL.loc]);
    const d = dateCol ? toDay(r[dateCol]) : null;
    const days = d === null ? null : Math.max(today - d, 0);
    if (days === null) st.noDate++;
    const item = { lot: txt(r[COL.lot]) || '-', motif: txt(r[COL.motif]) || '(Tanpa nama motif)', days, dead: days !== null && days > DEAD_DAYS,
      cont: txt(r[COL.cont]), qty: Number.isFinite(+r[COL.qty]) && r[COL.qty] !== null && r[COL.qty] !== '' ? +r[COL.qty] : null, unit: txt(r[COL.unit]) };

    if (item.dead) {
      const ok = L.s === 'ok';
      dead.push({ ...item, area: ok ? L.cell.area : OUT, loc: ok ? L.cell.display : (L.raw || '(Tanpa lokasi)'), order: ok ? L.cell.order : 1e6 });
      if (!ok) st.deadOutside++;
    }
    if (L.s !== 'ok') {
      st[L.s]++;
      if (L.s === 'unmapped') st.samples.set(L.raw, (st.samples.get(L.raw) || 0) + 1);
      continue;
    }
    if (!stock.has(L.cell.id)) stock.set(L.cell.id, []);
    stock.get(L.cell.id).push(item);
    st.used++;
  }
  st.samples = [...st.samples].sort((a, b) => b[1] - a[1]).slice(0, 8);
  dead.sort((a, b) => AREAS.indexOf(a.area) - AREAS.indexOf(b.area) || a.order - b.order || a.motif.localeCompare(b.motif) || a.lot.localeCompare(b.lot));
  Object.assign(S, { stock, dead, stats: st });
  compute();
}

function compute() {
  const agg = {}, relokasi = [];
  S.cells = [...CELLS.values()].map(c => {
    const items = S.stock.get(c.id) || [], roll = items.length, limit = limitOf(c);
    const tone = limit === null ? (roll ? 'blue' : 'gray') : roll >= limit ? 'red' : roll > 0 ? 'green' : c.up ? 'up' : 'gray';
    const pct = limit === null ? null : roll === 0 ? 100 : Math.min(roll * 100 / limit, 100);
    const o = { ...c, items, roll, limit, tone, pct, dead: items.filter(i => i.dead).length, motifs: new Set(items.map(i => i.motif)).size };
    if (!c.up) {   // underpass bukan master lokasi
      const a = agg[c.area] ||= { n: 0, roll: 0, red: 0, green: 0, gray: 0, filled: 0, pct: 0 };
      a.n++; a.roll += roll; if (pct !== null) a.pct += pct;
      a[tone === 'blue' ? 'filled' : tone === 'up' ? 'gray' : tone]++;
      if (tone === 'green') relokasi.push(o);
    }
    return o;
  });
  S.byId = new Map(S.cells.map(c => [c.id, c]));
  S.agg = agg;
  S.relokasi = relokasi.sort((a, b) => AREAS.indexOf(a.area) - AREAS.indexOf(b.area) || a.roll - b.roll || a.display.localeCompare(b.display, 'id', { numeric: true }));
  const sop = Object.keys(LIMIT).filter(k => agg[k]);       // Area Khusus tidak ikut KPI
  const n = sop.reduce((s, k) => s + agg[k].n, 0);
  S.kpi = n ? Math.round(sop.reduce((s, k) => s + agg[k].pct, 0) / n * 10) / 10 : 0;
  S.kpiAreas = Object.fromEntries(sop.map(k => [k, Math.round(agg[k].pct / agg[k].n * 10) / 10]));
  S.kpiCells = n;
  S.summary = { roll: agg['Lantai 1'].roll + agg['Lantai 2'].roll, r1: agg['Lantai 1'].roll, r2: agg['Lantai 2'].roll,
    red: sop.reduce((s, k) => s + agg[k].red, 0), green: sop.reduce((s, k) => s + agg[k].green, 0), gray: sop.reduce((s, k) => s + agg[k].gray, 0),
    deadMap: S.cells.reduce((s, c) => s + c.dead, 0) };
}

// ================= TAMPILAN =================
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt = n => Number(n).toLocaleString('id-ID');
const pc = n => n.toFixed(1).replace('.', ',') + '%';
const toast = (m) => { const t = $('#toast'); t.textContent = m; t.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => (t.hidden = true), 4000); };

function cellBtn(c, label) {
  const tip = `${c.display}: ${c.roll} roll${c.limit ? ` dari target ${c.limit}` : ''}${c.dead ? ` · ${c.dead} deadstock` : ''}`;
  return `<button class="cell" data-id="${esc(c.id)}" data-t="${c.tone}" data-dead="${c.dead ? 1 : 0}" title="${esc(tip)}" aria-label="${esc(tip)}"><small>${esc(label ?? c.label)}</small><b>${c.roll}</b></button>`;
}

function render() {
  const s = S.summary, st = S.stats, by = S.byId;
  $('#kpi').textContent = pc(S.kpi);
  $('#meters').innerHTML = Object.entries(S.kpiAreas).map(([k, v]) => `<div class="meter"><span>${k}</span><div class="bar2"><i style="width:${v}%"></i></div><b>${pc(v)}</b></div>`).join('') +
    `<p class="label" style="margin-top:10px">Rata-rata target tercapai di ${fmt(S.kpiCells)} lokasi</p>`;
  const tiles = [['#3aa0ff', 'Roll di Lantai 1 & 2', fmt(s.roll), `L1 ${fmt(s.r1)} · L2 ${fmt(s.r2)}`], ['#fb7185', 'Merah', s.red, 'Sudah capai batas SOP'],
    ['#34d399', 'Hijau', s.green, 'Perlu relokasi'], ['#7a789f', 'Kosong', s.gray, 'Belum terisi'],
    ['#ffa45c', 'Deadstock', fmt(S.dead.length), `${fmt(s.deadMap)} di peta · ${fmt(st.deadOutside)} di luar peta`]];
  $('#stats').innerHTML = tiles.map(([c, k, v, sub]) => `<article class="glass stat" style="--c:${c}"><span>${k}</span><b>${v}</b><small>${sub}</small></article>`).join('');

  $('#filters').innerHTML = [['all', 'Semua'], ['red', 'Merah'], ['green', 'Hijau'], ['empty', 'Kosong'], ['dead', 'Deadstock']]
    .map(([id, l]) => `<button class="chip" data-f="${id}" aria-pressed="${S.filter === id}">${l}</button>`).join('') +
    `<span>Merah = roll ≥ batas (L1 ${LIMIT['Lantai 1']}, L2 ${LIMIT['Lantai 2']}, rak H L2 ${LIMIT_RACK['Lantai 2|H']}, EXT ${LIMIT.EXT}) · biru = area khusus tanpa batas SOP</span>`;

  $('#tabs').innerHTML = [['floor1', 'Lantai 1'], ['floor2', 'Lantai 2'], ['special', 'Area Khusus & EXT'], ['relokasi', 'Relokasi', S.relokasi.length], ['dead', 'Deadstock', S.dead.length]]
    .map(([id, l, n]) => `<button class="tab" data-tab="${id}" aria-selected="${S.tab === id}">${l}${n !== undefined ? `<small>${fmt(n)}</small>` : ''}</button>`).join('');

  for (const f of ['floor1', 'floor2']) {
    const a = S.agg[`Lantai ${f.slice(-1)}`];
    $(`#p-${f}`).innerHTML = `<article class="glass card"><div class="card-head"><h2>Lantai ${f.slice(-1)}</h2>
      <span><b>${a.n}</b> lokasi · <b>${a.red}</b> merah · <b>${a.green}</b> hijau · <b>${a.gray}</b> kosong · <b>${fmt(a.roll)}</b> roll · KPI <b>${pc(S.kpiAreas[`Lantai ${f.slice(-1)}`])}</b></span></div>
      <div class="scroll"><div class="map"><i></i>${Array.from({ length: 26 }, (_, i) => `<i class="colno">${i + 1}</i>`).join('')}${
      FLOORS[f].map(r => `<span class="rack">${r.name}</span>${'<i class="gap"></i>'.repeat(r.lead)}${r.cells.map(c => cellBtn(by.get(c.id))).join('')}${'<i class="gap"></i>'.repeat(26 - r.lead - r.cells.length)}`).join('')
    }</div></div></article>`;
  }

  const block = (title, rows, areaName) => {
    const a = S.agg[areaName];
    return `<article class="glass card"><div class="card-head"><h2>${title}</h2><span><b>${a.red + a.green + a.filled}</b> dari <b>${a.n}</b> lokasi terisi · <b>${fmt(a.roll)}</b> roll${
      S.kpiAreas[areaName] !== undefined ? ` · KPI <b>${pc(S.kpiAreas[areaName])}</b>` : ' · tidak masuk KPI SOP'}</span></div>
      ${rows.map(r => `<div class="group"><span>${esc(r.name)}</span><div class="cells">${r.cells.map(c => cellBtn(by.get(c.id), areaName === 'EXT' ? c.label : c.display)).join('')}</div></div>`).join('')}</article>`;
  };
  $('#p-special').innerHTML = block('Area khusus (quarantine, staging, EXT racking)', KHUSUS, 'Area Khusus') + block('EXT staging outbond', EXT, 'EXT');

  renderRelokasi(); renderDead(); renderInfo(); applyFilter(); showTab(S.tab);
}

// ----- Relokasi: filter, urutan, pilih lokasi -----
const AREAS_REL = ['Lantai 1', 'Lantai 2', 'EXT'];
const RACK_LIST = [...'ABCDEFGH'];

/** "A1.1, a 2.1  B 3.1" -> ['A 1.1','A 2.1','B 3.1'] (urutan ketikan dipertahankan, tanpa duplikat). */
function parseList(txt) {
  const out = [], re = /EXT\s*(\d+)\.(\d+)\.(\d+)|\b([A-H])\s*(\d+)\.(\d+)\b/gi;
  let m;
  while ((m = re.exec(txt))) out.push(m[1] ? `EXT ${+m[1]}.${+m[2]}.${+m[3]}` : `${m[4].toUpperCase()} ${+m[5]}.${+m[6]}`);
  return [...new Set(out)];
}
function motifSummary(c) {
  const m = new Map(); c.items.forEach(i => m.set(i.motif, (m.get(i.motif) || 0) + 1));
  const arr = [...m].sort((a, b) => b[1] - a[1]);
  return arr.slice(0, 4).map(([n, k]) => `${n} (${k})`).join(', ') + (arr.length > 4 ? ` +${arr.length - 4} motif lagi` : '');
}

/** Daftar relokasi setelah filter. Bila ada daftar ketikan, urutan mengikuti ketikan. */
function relView() {
  let rows = S.relokasi.slice();
  if (S.rArea.size) rows = rows.filter(c => S.rArea.has(c.area));
  if (S.rRack.size) rows = rows.filter(c => S.rRack.has(c.rack));
  const list = parseList(S.rText), missing = [];
  if (list.length) {
    const pos = new Map(list.map((d, i) => [d, i]));
    for (const d of list) {
      const rel = S.relokasi.find(c => c.display === d), cell = [...S.byId.values()].find(c => c.display === d);
      if (!cell) missing.push(`${d} (tidak ada di master)`);
      else if (!rel) missing.push(`${d} (${cell.tone === 'red' ? 'sudah penuh/merah' : cell.tone === 'blue' ? 'area khusus' : 'kosong'})`);
      else if (!rows.includes(rel)) missing.push(`${d} (tersaring filter area/rak)`);
    }
    rows = rows.filter(c => pos.has(c.display)).sort((a, b) => pos.get(a.display) - pos.get(b.display));
  } else if (S.rSort === 'name') rows.sort((a, b) => a.display.localeCompare(b.display, 'id', { numeric: true }));
  else if (S.rSort === 'asc') rows.sort((a, b) => a.roll - b.roll || a.display.localeCompare(b.display, 'id', { numeric: true }));
  else if (S.rSort === 'desc') rows.sort((a, b) => b.roll - a.roll || a.display.localeCompare(b.display, 'id', { numeric: true }));
  return { rows, list, missing };
}
const relSelected = () => relView().rows.filter(c => !S.rOff.has(c.id));

function renderRelokasi() {
  if (!S.relokasi.length) { $('#p-relokasi').innerHTML = '<article class="glass card"><p class="empty">Seluruh lokasi sudah sesuai SOP. Tidak ada yang perlu direlokasi.</p></article>'; return; }
  const chips = (arr, attr) => arr.map(a => `<button class="chip" data-${attr}="${a}" aria-pressed="false">${a}</button>`).join('');
  $('#p-relokasi').innerHTML = `<article class="glass card">
    <div class="rfilter">
      <div class="rline"><span class="label">Area</span><div class="chips">${chips(AREAS_REL, 'ra')}</div></div>
      <div class="rline"><span class="label">Rak</span><div class="chips">${chips(RACK_LIST, 'rk')}</div></div>
      <div class="rline top"><label class="label" for="rText">Lokasi tertentu</label>
        <div class="rtext"><textarea id="rText" rows="2" placeholder="Contoh: A 1.1, A 2.1, B 3.1, B 4.1"></textarea>
        <small>Hasil diurutkan sesuai urutan yang Anda ketik. Pisahkan dengan koma, spasi, atau baris baru.</small><small id="rNote"></small></div></div>
      <div class="rline"><label class="label" for="rSort">Urutan</label>
        <select id="rSort"><option value="default">Bawaan (area, roll terkecil)</option><option value="name">Nama lokasi (A-Z)</option><option value="asc">Roll sedikit ke banyak</option><option value="desc">Roll banyak ke sedikit</option></select>
        <button class="chip" data-rreset>Reset filter</button></div>
    </div>
    <div class="row"><p id="rCount"></p><div style="display:flex;gap:10px;flex-wrap:wrap">
      <button class="btn" data-dl="relokasi-pdf">Download PDF</button><button class="btn quiet" data-dl="relokasi">Download Excel</button></div></div>
    <div id="rTable"></div></article>`;
  updateRelokasi();
}

function updateRelokasi() {
  if (!$('#rTable')) return;
  const { rows, list, missing } = relView(), sel = rows.filter(c => !S.rOff.has(c.id));
  $('#rCount').innerHTML = `<b>${sel.length}</b> dari ${rows.length} lokasi akan didownload <span style="color:var(--faint)">(total perlu relokasi: ${S.relokasi.length})</span>`;
  document.querySelectorAll('[data-ra]').forEach(b => b.setAttribute('aria-pressed', S.rArea.has(b.dataset.ra)));
  document.querySelectorAll('[data-rk]').forEach(b => b.setAttribute('aria-pressed', S.rRack.has(b.dataset.rk)));
  $('#rSort').disabled = list.length > 0;
  $('#rNote').innerHTML = list.length ? `${list.length - missing.length} dari ${list.length} lokasi ditemukan.${missing.length ? '<br>Tidak masuk: ' + esc(missing.join('; ')) : ''}` : '';
  document.querySelectorAll('[data-dl^="relokasi"]').forEach(b => (b.disabled = !sel.length));
  $('#rTable').innerHTML = rows.length ? `<div class="wrap"><table><thead><tr><th><input type="checkbox" id="rAll" aria-label="Pilih semua" ${sel.length === rows.length ? 'checked' : ''}></th><th>No</th><th>Area</th><th>Lokasi</th><th class="n">Roll</th><th class="n">Motif</th><th class="n">Batas</th><th>Isi lokasi</th></tr></thead><tbody>${
    rows.map((c, i) => `<tr><td><input type="checkbox" class="rchk" data-id="${esc(c.id)}" aria-label="Pilih ${esc(c.display)}" ${S.rOff.has(c.id) ? '' : 'checked'}></td><td>${i + 1}</td><td>${c.area}</td>
      <td><button class="link" data-open="${esc(c.id)}">${esc(c.display)}</button></td><td class="n">${c.roll}</td><td class="n">${c.motifs}</td><td class="n">${c.limit}</td>
      <td class="isi">${esc(motifSummary(c))}</td></tr>`).join('')}</tbody></table></div>` : '<p class="empty">Tidak ada lokasi yang cocok dengan filter.</p>';
}

function relFilterText() {
  const p = [];
  if (S.rArea.size) p.push('Area: ' + [...S.rArea].join(', '));
  if (S.rRack.size) p.push('Rak: ' + [...S.rRack].join(', '));
  const l = parseList(S.rText);
  if (l.length) p.push(`Lokasi dipilih (${l.length}): ${l.join(', ')}`);
  return p.length ? p.join(' | ') : 'Semua area';
}

function downloadPdf(rows) {
  if (!window.jspdf) return toast('Library PDF gagal dimuat. Periksa koneksi internet lalu muat ulang halaman.');
  const doc = new window.jspdf.jsPDF({ unit: 'pt', format: 'a4' }), now = new Date(), p2 = n => String(n).padStart(2, '0');
  const stamp = `${p2(now.getDate())}-${p2(now.getMonth() + 1)}-${now.getFullYear()} ${p2(now.getHours())}:${p2(now.getMinutes())}`;
  doc.setFont('helvetica', 'bold'); doc.setFontSize(15); doc.text('DAFTAR LOKASI PRIORITAS RELOKASI', 36, 44);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(9); doc.setTextColor(90);
  doc.text(`Dicetak: ${stamp}   |   Total: ${rows.length} lokasi   |   File: ${S.file}`, 36, 60);
  const filt = doc.splitTextToSize(`Filter: ${relFilterText()}`, 523);
  doc.text(filt, 36, 74);
  doc.autoTable({
    startY: 80 + filt.length * 10,
    head: [['Selesai', 'No', 'Area', 'Lokasi', 'Roll', 'Motif', 'Batas', 'Isi lokasi (motif, jumlah roll)']],
    body: rows.map((c, i) => ['', i + 1, c.area, c.display, c.roll, c.motifs, c.limit, motifSummary(c)]),
    styles: { fontSize: 8.5, cellPadding: 4, lineColor: [190, 196, 210], lineWidth: .4, textColor: 40 },
    headStyles: { fillColor: [53, 64, 96], textColor: 255, halign: 'center' },
    alternateRowStyles: { fillColor: [244, 246, 250] },
    columnStyles: { 0: { cellWidth: 38 }, 1: { cellWidth: 26, halign: 'center' }, 2: { cellWidth: 50 }, 3: { cellWidth: 58, fontStyle: 'bold' },
      4: { cellWidth: 32, halign: 'right' }, 5: { cellWidth: 34, halign: 'right' }, 6: { cellWidth: 34, halign: 'right' } },
    margin: { left: 36, right: 36, bottom: 40 },
  });
  const n = doc.internal.getNumberOfPages();
  for (let i = 1; i <= n; i++) { doc.setPage(i); doc.setFontSize(8); doc.setTextColor(120); doc.text(`Halaman ${i} dari ${n}`, 559, 818, { align: 'right' }); }
  doc.save(`Daftar_Relokasi_${now.getFullYear()}${p2(now.getMonth() + 1)}${p2(now.getDate())}.pdf`);
}

function renderDead() {
  const q = (S.deadQ || '').toLowerCase();
  const rows = S.dead.filter(d => !q || `${d.loc} ${d.motif} ${d.lot} ${d.cont}`.toLowerCase().includes(q));
  const groups = [];
  for (const d of rows) { const g = groups[groups.length - 1]; if (g && g.area === d.area && g.loc === d.loc) g.items.push(d); else groups.push({ area: d.area, loc: d.loc, items: [d] }); }
  const total = it => { const t = {}; it.forEach(i => { if (i.qty !== null) t[i.unit] = (t[i.unit] || 0) + i.qty; }); return Object.entries(t).map(([u, v]) => `${fmt(Math.round(v * 100) / 100)} ${u}`.trim()).join(' + '); };
  const shown = groups.slice(0, 300);
  const keep = document.activeElement && document.activeElement.id === 'deadQ';
  $('#p-dead').innerHTML = `<article class="glass card"><div class="row"><p><b>${fmt(rows.length)}</b> roll di <b>${fmt(groups.length)}</b> lokasi · umur lebih dari ${DEAD_DAYS} hari sejak tanggal masuk</p>
    <div style="display:flex;gap:10px;flex-wrap:wrap"><input id="deadQ" type="search" placeholder="Filter lokasi, motif, barcode" value="${esc(S.deadQ || '')}">
    <button class="btn" data-dl="dead" ${S.dead.length ? '' : 'disabled'}>Download Excel deadstock</button></div></div>
    ${shown.map(g => `<details class="g"><summary><span>${esc(g.area)}</span><b>${esc(g.loc)}</b><em>${g.items.length} roll · ${esc(total(g.items) || '-')}</em></summary>
      <div class="wrap" style="max-height:300px;margin:0 8px 8px"><table><thead><tr><th>Barcode</th><th>Nama motif</th><th>Container</th><th class="n">Qty</th><th>Satuan</th></tr></thead><tbody>${
        g.items.map(i => `<tr><td>${esc(i.lot)}</td><td>${esc(i.motif)}</td><td>${esc(i.cont)}</td><td class="n">${i.qty === null ? '' : fmt(i.qty)}</td><td>${esc(i.unit)}</td></tr>`).join('')}</tbody></table></div></details>`).join('')}
    ${groups.length > shown.length ? `<p class="empty">Menampilkan ${shown.length} dari ${groups.length} lokasi. Gunakan filter atau download Excel untuk melihat semuanya.</p>` : ''}
    ${!groups.length ? '<p class="empty">Tidak ada barang deadstock.</p>' : ''}</article>`;
  if (keep) { const el = $('#deadQ'); el.focus(); el.setSelectionRange(el.value.length, el.value.length); }
}

function renderInfo() {
  const st = S.stats;
  $('#info').innerHTML = `<summary>Detail pembacaan data</summary><div class="body">
    <div><h3>Baris data</h3><div>Total baris<b>${fmt(st.rows)}</b></div><div>Masuk peta<b>${fmt(st.used)}</b></div><div>Lokasi kosong<b>${fmt(st.empty)}</b></div>
      <div>Diabaikan (rak H nomor 1-3)<b>${fmt(st.ignored)}</b></div><div>Di luar master lokasi<b>${fmt(st.unmapped)}</b></div></div>
    <div><h3>Umur barang</h3><div>Kolom tanggal<b>${esc(st.dateCol || 'tidak ditemukan')}</b></div><div>Tanggal tidak terbaca<b>${fmt(st.noDate)}</b></div><div>Batas deadstock<b>&gt; ${DEAD_DAYS} hari</b></div></div>
    <div><h3>Lokasi di luar master (terbanyak)</h3>${st.samples.map(([l, n]) => `<div><span>${esc(l)}</span><b>${fmt(n)}</b></div>`).join('') || 'Tidak ada.'}</div></div>`;
}

function applyFilter() {
  const q = S.query.trim().toLowerCase(), terms = q.split(/\s+/).filter(Boolean);
  const hit = new Set();
  if (q.length >= 2) for (const c of S.cells) if (terms.every(t => `${c.display} ${c.items.map(i => i.motif + ' ' + i.lot).join(' ')}`.toLowerCase().includes(t))) hit.add(c.id);
  document.querySelectorAll('.cell').forEach(el => {
    const c = S.byId.get(el.dataset.id);
    let ok = S.filter === 'all' || (S.filter === 'red' && c.tone === 'red') || (S.filter === 'green' && c.tone === 'green') ||
      (S.filter === 'empty' && (c.tone === 'gray' || c.tone === 'up')) || (S.filter === 'dead' && c.dead > 0);
    if (q.length >= 2) ok = ok && hit.has(c.id);
    el.classList.toggle('dim', !ok);
  });
  document.querySelectorAll('[data-f]').forEach(b => b.setAttribute('aria-pressed', b.dataset.f === S.filter));
  S.hits = q.length >= 2 ? hit.size : null;
}

function showTab(id) {
  S.tab = id;
  document.querySelectorAll('.tab').forEach(b => b.setAttribute('aria-selected', b.dataset.tab === id));
  document.querySelectorAll('.panel').forEach(p => (p.hidden = p.id !== `p-${id}`));
  $('#filters').hidden = !['floor1', 'floor2', 'special'].includes(id);
}

function openModal(id) {
  const c = S.byId.get(id), m = $('#modal');
  const groups = new Map();
  c.items.forEach(i => { if (!groups.has(i.motif)) groups.set(i.motif, []); groups.get(i.motif).push(i); });
  const maxDays = c.items.reduce((a, i) => (i.days !== null && i.days > a ? i.days : a), -1);
  const stats = [['Roll', fmt(c.roll)], ['Target SOP', c.limit ?? '-'], ['Tercapai', c.pct === null ? '-' : pc(c.pct)], ['Motif', c.motifs], ['Deadstock', c.dead], ['Umur tertua', maxDays >= 0 ? `${fmt(maxDays)} hari` : '-']];
  m.innerHTML = `<div class="m-head"><div><h2>${esc(c.display)}</h2><p>${c.area}${c.rack ? ` · rak ${c.rack}` : ''}</p></div><button class="x" data-close aria-label="Tutup">✕</button></div>
    <div class="m-stats">${stats.map(([k, v]) => `<div><small>${k}</small><b>${esc(v)}</b></div>`).join('')}</div>
    <div class="m-body">${c.items.length ? [...groups].sort((a, b) => b[1].length - a[1].length).map(([name, list], i) => {
      const lots = list.slice().sort((a, b) => (b.days ?? -1) - (a.days ?? -1)).slice(0, 300);
      return `<details class="g" ${i === 0 || groups.size <= 2 ? 'open' : ''}><summary><b>${esc(name)}</b>${list.some(x => x.dead) ? `<span class="badge">${list.filter(x => x.dead).length} deadstock</span>` : ''}<em>${list.length} roll</em></summary>
        <div class="wrap" style="margin:0 8px 8px;max-height:300px"><table><thead><tr><th>Barcode</th><th class="n">Umur</th><th>Status</th></tr></thead><tbody>${
          lots.map(x => `<tr><td>${esc(x.lot)}</td><td class="n">${x.days === null ? '-' : fmt(x.days) + ' hari'}</td><td>${x.dead ? '<span class="badge">Deadstock</span>' : '<span style="color:var(--dim)">Normal</span>'}</td></tr>`).join('')}</tbody></table></div></details>`;
    }).join('') : '<p class="empty">Lokasi ini kosong.</p>'}</div>`;
  if (!m.open) m.showModal();
}

// ================= EXPORT EXCEL =================
function save(aoa, widths, sheet, name) {
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = widths.map(w => ({ wch: w }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, sheet);
  const d = new Date(), p = n => String(n).padStart(2, '0');
  XLSX.writeFile(wb, `${name}_${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}.xlsx`);
}
function download(kind) {
  if (kind === 'relokasi-pdf' || kind === 'relokasi') {
    const rows = relSelected();
    if (!rows.length) return toast('Tidak ada lokasi yang dipilih untuk didownload.');
    if (kind === 'relokasi-pdf') return downloadPdf(rows);
    save([['No', 'Area', 'Nama Lokasi', 'Total Roll', 'Total Motif', 'Batas Minimum SOP', 'Status', 'Isi lokasi'],
      ...rows.map((c, i) => [i + 1, c.area, c.display, c.roll, c.motifs, c.limit, 'Perlu Relokasi', motifSummary(c)])], [6, 14, 20, 12, 12, 18, 16, 60], 'Lokasi Relokasi', 'Daftar_Lokasi_Prioritas_Relokasi');
  } else {
    if (!S.dead.length) return toast('Tidak ada barang deadstock untuk diekspor.');
    save([['Area', 'Lokasi', 'Barcode', 'Nama Motif', 'Nomor Container', 'Qty', 'Satuan', 'Umur (hari)'],
      ...S.dead.map(d => [d.area, d.loc, d.lot, d.motif, d.cont, d.qty, d.unit, d.days])], [14, 22, 20, 40, 18, 10, 9, 12], 'Deadstock', 'Deadstock_Per_Lokasi');
  }
}

// ================= UPLOAD & EVENT =================
const error = m => { const e = $('#error'); e.textContent = m; e.hidden = false; };
async function loadFile(file) {
  $('#error').hidden = true;
  if (!file) return;
  if (!/\.(xlsx|xlsm|xls)$/i.test(file.name)) return error('Format file harus Excel (.xlsx, .xlsm, atau .xls).');
  if (typeof XLSX === 'undefined') return error('Library Excel gagal dimuat. Periksa koneksi internet lalu muat ulang halaman.');
  try {
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    let rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: null, raw: true });
    if (!rows.length) return error('File kosong. Pastikan data ada di sheet pertama dengan header di baris pertama.');
    rows = rows.map(r => Object.fromEntries(Object.entries(r).map(([k, v]) => [k.trim(), v])));
    if (!(COL.loc in rows[0])) return error(`Kolom '${COL.loc}' tidak ditemukan. Cek header di baris pertama file.`);
    analyze(rows);
  } catch (e) { console.error(e); return error('File tidak bisa diproses. Pastikan file Excel tidak rusak dan tidak diberi password.'); }
  Object.assign(S, { filter: 'all', query: '', deadQ: '', tab: 'floor1', file: file.name, rArea: new Set(), rRack: new Set(), rText: '', rSort: 'default', rOff: new Set() });
  $('#search').value = '';
  $('#start').hidden = true; $('#app').hidden = false;
  $('#fileName').hidden = false; $('#fileName').textContent = `${file.name} · ${fmt(S.stats.rows)} baris`; $('#pickLabel').textContent = 'Ganti file';
  render();
}

$('#file').addEventListener('change', e => { loadFile(e.target.files[0]); e.target.value = ''; });
['dragover', 'drop'].forEach(t => window.addEventListener(t, e => { e.preventDefault(); if (t === 'drop' && e.dataTransfer.files[0]) loadFile(e.dataTransfer.files[0]); }));

document.addEventListener('click', e => {
  const t = e.target;
  const cell = t.closest('.cell'); if (cell) return openModal(cell.dataset.id);
  const open = t.closest('[data-open]'); if (open) return openModal(open.dataset.open);
  const tab = t.closest('[data-tab]'); if (tab) return showTab(tab.dataset.tab);
  const f = t.closest('[data-f]'); if (f) { S.filter = f.dataset.f; return applyFilter(); }
  const dl = t.closest('[data-dl]'); if (dl) return download(dl.dataset.dl);
  const tg = (set, key) => (set.has(key) ? set.delete(key) : set.add(key), updateRelokasi());
  const ra = t.closest('[data-ra]'); if (ra) return tg(S.rArea, ra.dataset.ra);
  const rk = t.closest('[data-rk]'); if (rk) return tg(S.rRack, rk.dataset.rk);
  if (t.closest('[data-rreset]')) { Object.assign(S, { rArea: new Set(), rRack: new Set(), rText: '', rSort: 'default', rOff: new Set() }); $('#rText').value = ''; $('#rSort').value = 'default'; return updateRelokasi(); }
  if (t.closest('[data-close]') || t === $('#modal')) $('#modal').close();
});
$('#search').addEventListener('input', e => {
  S.query = e.target.value; applyFilter();
  if (S.query.trim().length >= 2) {   // lompat ke tab peta yang berisi hasil pertama
    const first = S.cells.find(c => document.querySelector(`.cell[data-id="${CSS.escape(c.id)}"]:not(.dim)`));
    if (first) { const tab = first.layer === 'special' ? 'special' : first.layer; if (!['floor1', 'floor2', 'special'].includes(S.tab) || !document.querySelector(`#p-${S.tab} .cell:not(.dim)`)) showTab(tab); }
    else if (S.hits === 0) toast('Tidak ada lokasi yang cocok.');
  }
});
document.addEventListener('input', e => { if (e.target.id === 'deadQ') { S.deadQ = e.target.value; clearTimeout(S.dt); S.dt = setTimeout(renderDead, 200); } });

document.addEventListener('input', e => { if (e.target.id === 'rText') { S.rText = e.target.value; clearTimeout(S.rt); S.rt = setTimeout(updateRelokasi, 150); } });
document.addEventListener('change', e => {
  const t = e.target;
  if (t.id === 'rSort') { S.rSort = t.value; updateRelokasi(); }
  else if (t.classList.contains('rchk')) { t.checked ? S.rOff.delete(t.dataset.id) : S.rOff.add(t.dataset.id); updateRelokasi(); }
  else if (t.id === 'rAll') { relView().rows.forEach(c => (t.checked ? S.rOff.delete(c.id) : S.rOff.add(c.id))); updateRelokasi(); }
});


// ================= DATABASE BERSAMA (diunggah sekali di Dashboard) =================
WMSDB.useInModule({
  load: (file) => loadFile(file),
  clear: () => {
    $('#start').hidden = false; $('#app').hidden = true;
    $('#fileName').hidden = true; $('#pickLabel').textContent = 'Pilih file Excel';
  },
});
