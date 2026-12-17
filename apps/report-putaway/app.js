(() => {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const SIGN_KEY = 'wms_putaway_sign_v1';

  const state = {
    fileName: '',
    rows: [],                 // { container, product, source, dest, meter, lot, status, date }
    hasStatus: false,
    containers: [],           // { name, roll, meter }
    selected: new Set(),
  };

  /* ---------------- util ---------------- */
  const fmt = (n) => Number(n || 0).toLocaleString('id-ID', { maximumFractionDigits: 2 });
  const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const pad = (n) => String(n).padStart(2, '0');
  const fmtDate = (d) => `${pad(d.getDate())}/${pad(d.getMonth() + 1)}/${d.getFullYear()}`;

  let toastTimer;
  function toast(msg, ms = 2200) {
    const el = $('toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.remove('show'), ms);
  }

  function showError(msg) {
    const box = $('errorBox');
    box.textContent = msg;
    box.hidden = !msg;
  }

  /* ---------------- baca Excel ---------------- */
  // Nama kolom hasil export Odoo panjang ("Move Line Nosuggest/Transfer/Source Location"),
  // jadi dikenali dari ujung/isi namanya.
  function detectColumns(keys) {
    const L = keys.map((k) => ({ k, l: String(k).toLowerCase().trim() }));
    const pick = (fn) => (L.find((x) => fn(x.l)) || {}).k;
    const container = pick((l) => l.includes('nomor container')) || pick((l) => l.endsWith('/container') || l === 'container');
    return {
      container,
      lot: pick((l) => l.endsWith('lot/serial number') && !l.includes('container')),
      product: pick((l) => l.endsWith('product/name') || l === 'product' || l.endsWith('/product') || l === 'product name'),
      source: pick((l) => l.includes('source location')),
      dest: pick((l) => l.includes('destination location')),
      meter: pick((l) => l.endsWith('/done') || l === 'done' || l.includes('quantity done')),
      date: pick((l) => l.includes('date of transfer') || l.endsWith('/date')),
      status: pick((l) => l.endsWith('/status') || l === 'status'),
    };
  }

  const toNum = (v) => {
    if (typeof v === 'number') return v;
    const n = parseFloat(String(v ?? '').replace(/,/g, ''));
    return Number.isFinite(n) ? n : 0;
  };
  const toDate = (v) => {
    if (v instanceof Date && !isNaN(v)) return v;
    if (typeof v === 'number') { const d = new Date(Math.round((v - 25569) * 86400 * 1000)); return isNaN(d) ? null : d; }
    const d = new Date(v);
    return isNaN(d) ? null : d;
  };

  function loadFile(file) {
    showError('');
    if (!file) return;
    if (!window.XLSX) { showError('Library Excel gagal dimuat. Periksa koneksi internet lalu muat ulang halaman.'); return; }
    const reader = new FileReader();
    reader.onerror = () => showError('File tidak bisa dibaca.');
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array', cellDates: true });
        const json = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
        if (!json.length) { showError('File terbaca tetapi tidak ada baris data.'); return; }

        const col = detectColumns(Object.keys(json[0]));
        const need = { container: 'Nomor Container', product: 'Product/Name', source: 'Source Location', dest: 'Destination Location', meter: 'Done' };
        const missing = Object.keys(need).filter((k) => !col[k]).map((k) => need[k]);
        if (missing.length) { showError('Kolom tidak ditemukan: ' + missing.join(', ') + '. Pastikan file adalah export stock picking.'); return; }

        state.rows = json.map((r) => ({
          container: String(r[col.container] ?? '').trim() || '(Tanpa container)',
          product: String(r[col.product] ?? '').trim() || '(Tanpa nama)',
          source: String(r[col.source] ?? '').trim(),
          dest: String(r[col.dest] ?? '').trim(),
          meter: toNum(r[col.meter]),
          lot: col.lot ? String(r[col.lot] ?? '').trim() : '',
          status: col.status ? String(r[col.status] ?? '').trim().toLowerCase() : '',
          date: col.date ? toDate(r[col.date]) : null,
        }));
        state.hasStatus = !!col.status && state.rows.some((r) => r.status);
        state.fileName = file.name;
        state.selected = new Set();
        $('fileName').textContent = `${file.name} · ${state.rows.length.toLocaleString('id-ID')} baris`;
        $('fileBox').hidden = false;
        $('uploadView').hidden = true;
        $('workView').hidden = false;
        $('doneOnlyBox').hidden = !state.hasStatus;
        refreshContainers();
        toast(`${state.rows.length.toLocaleString('id-ID')} baris dimuat`);
      } catch (err) {
        console.error(err);
        showError('Gagal membaca file. Pastikan formatnya .xlsx / .xls / .csv yang valid.');
      }
    };
    reader.readAsArrayBuffer(file);
  }

  const activeRows = () => (state.hasStatus && $('doneOnly').checked ? state.rows.filter((r) => r.status === 'done') : state.rows);

  /* ---------------- dropdown container ---------------- */
  function refreshContainers() {
    const map = new Map();
    for (const r of activeRows()) {
      const c = map.get(r.container) || { name: r.container, roll: 0, meter: 0 };
      c.roll++; c.meter += r.meter;
      map.set(r.container, c);
    }
    state.containers = [...map.values()].sort((a, b) => a.name.localeCompare(b.name, 'id', { numeric: true }));
    // buang pilihan yang sudah tidak ada
    state.selected = new Set([...state.selected].filter((n) => map.has(n)));
    if (state.containers.length === 1) state.selected = new Set([state.containers[0].name]);
    renderList();
    renderLabel();
    renderReport();
  }

  function renderLabel() {
    const n = state.selected.size;
    $('msLabel').textContent = n === 0
      ? `Pilih container… (${state.containers.length} tersedia)`
      : n === 1 ? [...state.selected][0] : `${n} container dipilih`;
  }

  function renderList() {
    const q = $('msSearch').value.trim().toLowerCase();
    const list = state.containers.filter((c) => c.name.toLowerCase().includes(q));
    $('msList').innerHTML = list.length
      ? list.map((c) => `
        <li><label class="ms-item">
          <input type="checkbox" data-c="${esc(c.name)}" ${state.selected.has(c.name) ? 'checked' : ''}>
          <span class="ms-name">${esc(c.name)}</span>
          <span class="ms-meta">${fmt(c.roll)} roll · ${fmt(c.meter)} m</span>
        </label></li>`).join('')
      : '<li class="ms-none">Container tidak ditemukan</li>';
  }

  function setOpen(open) {
    $('msPanel').hidden = !open;
    $('msBtn').setAttribute('aria-expanded', String(open));
    if (open) { $('msSearch').value = ''; renderList(); $('msSearch').focus(); }
  }

  $('msBtn').addEventListener('click', () => setOpen($('msPanel').hidden));
  document.addEventListener('click', (e) => { if (!$('ms').contains(e.target)) setOpen(false); });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') setOpen(false); });
  $('msSearch').addEventListener('input', renderList);
  $('msList').addEventListener('change', (e) => {
    const cb = e.target.closest('input[data-c]');
    if (!cb) return;
    const name = cb.getAttribute('data-c');
    if (cb.checked) state.selected.add(name); else state.selected.delete(name);
    renderLabel(); renderReport();
  });
  $('msAll').addEventListener('click', () => {
    const q = $('msSearch').value.trim().toLowerCase();
    state.containers.filter((c) => c.name.toLowerCase().includes(q)).forEach((c) => state.selected.add(c.name));
    renderList(); renderLabel(); renderReport();
  });
  $('msNone').addEventListener('click', () => { state.selected.clear(); renderList(); renderLabel(); renderReport(); });
  $('doneOnly').addEventListener('change', refreshContainers);

  /* ---------------- pivot ---------------- */
  // Container -> Product -> Source -> Destination ; Qty Roll = jumlah baris (lot), Qty Meter = jumlah Done
  function buildPivot() {
    const chosen = state.containers.map((c) => c.name).filter((n) => state.selected.has(n));
    const groups = chosen.map((name) => {
      const map = new Map();
      for (const r of activeRows()) {
        if (r.container !== name) continue;
        const key = [r.product, r.source, r.dest].join('||');
        const g = map.get(key) || { product: r.product, source: r.source, dest: r.dest, roll: 0, meter: 0 };
        g.roll++; g.meter += r.meter;
        map.set(key, g);
      }
      const lines = [...map.values()].sort((a, b) =>
        a.product.localeCompare(b.product, 'id') || a.source.localeCompare(b.source, 'id') || a.dest.localeCompare(b.dest, 'id', { numeric: true }));
      return {
        name, lines,
        roll: lines.reduce((s, l) => s + l.roll, 0),
        meter: lines.reduce((s, l) => s + l.meter, 0),
      };
    });
    return {
      groups,
      roll: groups.reduce((s, g) => s + g.roll, 0),
      meter: groups.reduce((s, g) => s + g.meter, 0),
    };
  }

  function dateRange(names) {
    const ds = activeRows().filter((r) => names.includes(r.container) && r.date).map((r) => r.date.getTime());
    if (!ds.length) return '';
    const a = new Date(Math.min(...ds)), b = new Date(Math.max(...ds));
    return fmtDate(a) === fmtDate(b) ? `Tanggal transfer: ${fmtDate(a)}` : `Tanggal transfer: ${fmtDate(a)} – ${fmtDate(b)}`;
  }

  function reportTitle(pv) {
    const names = pv.groups.map((g) => g.name);
    return 'REPORT PUTAWAY ' + (names.length <= 3 ? names.join(', ') : `${names.length} CONTAINER`);
  }

  /* ---------------- tampilan laporan ---------------- */
  function renderReport() {
    const card = $('reportCard');
    const pv = buildPivot();
    $('pdfBtn').disabled = pv.groups.length === 0;
    if (!pv.groups.length) {
      card.innerHTML = '<div class="pw-empty">Pilih container di atas untuk menampilkan laporannya.</div>';
      return;
    }
    const multi = pv.groups.length > 1;
    let body = '';
    for (const g of pv.groups) {
      g.lines.forEach((l, i) => {
        body += `<tr class="${i === 0 ? 'grp-first' : ''}">
          <td class="cont">${i === 0 ? esc(g.name) : ''}</td>
          <td>${esc(l.product)}</td><td>${esc(l.source)}</td><td>${esc(l.dest)}</td>
          <td class="num">${fmt(l.roll)}</td><td class="num">${fmt(l.meter)}</td></tr>`;
      });
      if (multi) body += `<tr class="sub"><td colspan="4">Subtotal ${esc(g.name)}</td><td class="num">${fmt(g.roll)}</td><td class="num">${fmt(g.meter)}</td></tr>`;
    }
    const sub = dateRange(pv.groups.map((g) => g.name));
    card.innerHTML = `
      <h2 class="rep-title">${esc(reportTitle(pv))}</h2>
      <p class="rep-sub">${esc(sub)}</p>
      <div class="rep-wrap"><table class="rep-table">
        <thead><tr><th>Nomor Container</th><th>Product</th><th>Source Location</th><th>Destination Location</th><th class="num">Qty Roll</th><th class="num">Qty Meter</th></tr></thead>
        <tbody>${body}</tbody>
        <tfoot><tr><td colspan="4">Total Keseluruhan</td><td class="num">${fmt(pv.roll)}</td><td class="num">${fmt(pv.meter)}</td></tr></tfoot>
      </table></div>
      <div class="rep-sign">
        <div>Dibuat oleh<div class="line">${esc($('madeBy').value.trim())}</div></div>
        <div>Diketahui oleh<div class="line">${esc($('knownBy').value.trim())}</div></div>
      </div>`;
  }

  /* nama penandatangan: diingat di browser */
  try {
    const s = JSON.parse(localStorage.getItem(SIGN_KEY) || '{}');
    $('madeBy').value = s.made || '';
    $('knownBy').value = s.known || '';
  } catch (e) { /* abaikan */ }
  const onSign = () => {
    try { localStorage.setItem(SIGN_KEY, JSON.stringify({ made: $('madeBy').value, known: $('knownBy').value })); } catch (e) { /* abaikan */ }
    renderReport();
  };
  $('madeBy').addEventListener('input', onSign);
  $('knownBy').addEventListener('input', onSign);

  /* ---------------- export PDF ---------------- */
  const ORI_KEY = 'wms_putaway_ori_v1';
  let orientation = 'landscape';
  try { if (localStorage.getItem(ORI_KEY) === 'portrait') orientation = 'portrait'; } catch (e) { /* abaikan */ }
  function setOrientation(o, save) {
    orientation = o;
    $('oriL').setAttribute('aria-pressed', String(o === 'landscape'));
    $('oriP').setAttribute('aria-pressed', String(o === 'portrait'));
    if (save) { try { localStorage.setItem(ORI_KEY, o); } catch (e) { /* abaikan */ } }
  }
  setOrientation(orientation, false);
  $('oriL').addEventListener('click', () => setOrientation('landscape', true));
  $('oriP').addEventListener('click', () => setOrientation('portrait', true));

  // Lebar kolom dihitung dari teks sebenarnya agar baris tidak terlipat selama masih muat di kertas.
  // Sisa lebar dibagi ke kolom Product / Source / Destination sehingga tabel selalu selebar area cetak.
  function computeWidths(doc, pv, fs, availW) {
    const PADH = 10;
    const tw = (t, style) => { doc.setFont('helvetica', style); doc.setFontSize(fs); return doc.getTextWidth(String(t)); };
    const heads = ['Nomor Container', 'Product', 'Source Location', 'Destination Location', 'Qty Roll', 'Qty Meter'];
    const nat = heads.map((h) => tw(h, 'bolditalic'));
    const min = heads.map((h) => Math.max(...h.split(' ').map((x) => tw(x, 'bolditalic'))));
    // kolom angka & container: judul boleh turun baris, jadi lebar alami = isi sel
    [0, 4, 5].forEach((i) => { nat[i] = min[i]; });
    const bump = (i, t, style) => { nat[i] = Math.max(nat[i], tw(t, style)); min[i] = Math.max(min[i], ...String(t).split(/\s+/).map((x) => tw(x, style))); };
    for (const g of pv.groups) {
      bump(0, g.name, 'bold');
      for (const l of g.lines) { bump(1, l.product, 'normal'); bump(2, l.source, 'normal'); bump(3, l.dest, 'normal'); bump(4, fmt(l.roll), 'normal'); bump(5, fmt(l.meter), 'normal'); }
      bump(4, fmt(g.roll), 'bold'); bump(5, fmt(g.meter), 'bold');
    }
    bump(4, fmt(pv.roll), 'bold'); bump(5, fmt(pv.meter), 'bold');
    for (let i = 0; i < 6; i++) { nat[i] += PADH + 1; min[i] += PADH + 1; }

    const total = nat.reduce((a, b) => a + b, 0);
    const flex = [1, 2, 3];
    const widths = nat.slice();
    let wrapped = false;
    if (total <= availW) {
      const extra = availW - total, base = flex.reduce((a, i) => a + nat[i], 0);
      flex.forEach((i) => { widths[i] += extra * nat[i] / base; });
    } else {
      wrapped = true;
      const need = total - availW;
      const room = flex.reduce((a, i) => a + (nat[i] - min[i]), 0);
      const k = room > 0 ? Math.min(1, need / room) : 0;
      flex.forEach((i) => { widths[i] -= (nat[i] - min[i]) * k; });
      const left = need - room * k;                    // masih kurang -> kolom lain ikut menyempit (kata bisa terpotong; dideteksi pemeriksa)
      if (left > 0) { const sum = widths.reduce((a, b) => a + b, 0); widths.forEach((w, i) => { widths[i] = w * (sum - left) / sum; }); }
    }
    return { widths, wrapped };
  }

  // Menggambar judul + tabel ke `doc` dengan ukuran huruf `fs` dan jarak baris `pad`.
  function drawReport(doc, pv, fs, pad, probe) {
    const W = doc.internal.pageSize.getWidth();
    const M = 28;
    const multi = pv.groups.length > 1;
    const sub = dateRange(pv.groups.map((g) => g.name));
    const titleSize = Math.min(24, 13 + fs * 0.7);

    doc.setFont('helvetica', 'bold'); doc.setFontSize(titleSize); doc.setTextColor(20);
    doc.text(reportTitle(pv), W / 2, M + titleSize * 0.6, { align: 'center' });
    let y = M + titleSize * 0.6 + 6;
    if (sub) {
      doc.setFont('helvetica', 'normal'); doc.setFontSize(Math.max(9, fs * 0.8)); doc.setTextColor(110);
      doc.text(sub, W / 2, y + 12, { align: 'center' });
      y += 18;
    }

    const head = [['Nomor Container', 'Product', 'Source Location', 'Destination Location', 'Qty Roll', 'Qty Meter']];
    const body = [];
    const subRows = new Set();
    for (const g of pv.groups) {
      g.lines.forEach((l, i) => body.push([i === 0 ? g.name : '', l.product, l.source, l.dest, fmt(l.roll), fmt(l.meter)]));
      if (multi) { subRows.add(body.length); body.push([{ content: 'Subtotal ' + g.name, colSpan: 4 }, fmt(g.roll), fmt(g.meter)]); }
    }
    const foot = [[{ content: 'Total Keseluruhan', colSpan: 4 }, fmt(pv.roll), fmt(pv.meter)]];

    const { widths, wrapped } = computeWidths(doc, pv, fs, W - 2 * M);

    doc.autoTable({
      startY: y + 12,
      head, body, foot,
      theme: 'plain',
      tableWidth: 'auto',                       // selebar area kertas (di dalam margin)
      styles: { font: 'helvetica', fontSize: fs, cellPadding: { top: pad, bottom: pad, left: 5, right: 5 }, textColor: 20, overflow: 'linebreak', valign: 'middle' },
      headStyles: { fillColor: [208, 216, 230], textColor: 20, fontStyle: 'bolditalic' },
      footStyles: { fillColor: [208, 216, 230], textColor: 20, fontStyle: 'bold' },
      columnStyles: {
        0: { cellWidth: widths[0], fontStyle: 'bold' },
        1: { cellWidth: widths[1] },
        2: { cellWidth: widths[2] },
        3: { cellWidth: widths[3] },
        4: { cellWidth: widths[4], halign: 'right' },
        5: { cellWidth: widths[5], halign: 'right' },
      },
      didParseCell: (d) => {
        if ((d.section === 'head' || d.section === 'foot') && d.column.index >= 4) d.cell.styles.halign = 'right';
        if (d.section === 'body' && subRows.has(d.row.index)) {
          d.cell.styles.fontStyle = 'bold';
          d.cell.styles.fillColor = [236, 240, 247];
          if (d.column.index >= 4) d.cell.styles.halign = 'right';
        }
      },
      didDrawCell: (d) => {
        if (probe && !probe.broken) {            // ada kata yang lebih lebar dari selnya? (akan terpotong di tengah kata)
          const raw = d.cell.raw && typeof d.cell.raw === 'object' ? d.cell.raw.content : d.cell.raw;
          if (raw) {
            const st = d.cell.styles;
            doc.setFont('helvetica', st.fontStyle || 'normal'); doc.setFontSize(st.fontSize || fs);
            const inner = d.cell.width - d.cell.padding('horizontal');
            if (String(raw).split(/\s+/).some((w) => doc.getTextWidth(w) > inner + 0.8)) probe.broken = true;
          }
        }
        if (d.section === 'foot') {            // garis tegas di atas Total Keseluruhan
          doc.setDrawColor(30); doc.setLineWidth(1.1);
          doc.line(d.cell.x, d.cell.y, d.cell.x + d.cell.width, d.cell.y);
        }
        if (d.section === 'body' && d.column.index === 0 && d.cell.raw !== '' && d.row.index > 0 && !subRows.has(d.row.index)) {
          doc.setDrawColor(150); doc.setLineWidth(0.5);   // pemisah antar container
          doc.line(d.cell.x, d.cell.y, W - M, d.cell.y);
        }
      },
      margin: { left: M, right: M, top: M + 6, bottom: 40 },
      showFoot: 'lastPage',
      rowPageBreak: 'avoid',
    });
    return { pages: doc.internal.getNumberOfPages(), endY: doc.lastAutoTable.finalY, fs, wrapped, broken: !!(probe && probe.broken) };
  }

  const SIG_H = 150;   // tinggi ruang tanda tangan

  // Pilih ukuran huruf & jarak baris TERBESAR yang masih membuat seluruh laporan muat dalam 1 halaman.
  // Jika laporan terlalu panjang untuk 1 halaman, pakai ukuran nyaman dibaca dan lanjut ke halaman berikutnya.
  function chooseLayout(pv, ori) {
    const { jsPDF } = window.jspdf;
    const H = ori === 'landscape' ? 595.28 : 841.89;
    const run = (fs, pad) => {
      const t = new jsPDF({ orientation: ori, unit: 'pt', format: 'a4' });
      return drawReport(t, pv, fs, pad, { broken: false });
    };
    const fits = (fs, pad) => { const r = run(fs, pad); return !r.broken && r.pages === 1 && r.endY + SIG_H <= H - 40; };

    const sizes = [16, 15, 14, 13, 12, 11, 10.5, 10, 9.5, 9, 8.5, 8];
    const pads = [16, 14, 12, 10, 8, 7, 6, 5, 4, 3];
    const tryFit = (noWrap) => sizes.find((f) => {
      const r = run(f, 3);
      return !r.broken && (!noWrap || !r.wrapped) && r.pages === 1 && r.endY + SIG_H <= H - 40;
    });
    // laporan yang muat 1 halaman: pakai huruf TERBESAR yang muat (lokasi panjang boleh turun 2 baris)
    const fs = tryFit(false);
    if (fs) return { fs, pad: pads.find((p) => fits(fs, p)) || 3 };

    // terlalu panjang untuk 1 halaman: huruf terbesar yang nyaman dibaca, tanpa lipatan bila mungkin
    const multiSizes = [11, 10.5, 10, 9.5, 9, 8.5, 8];
    const multi = multiSizes.find((f) => { const r = run(f, 4.5); return !r.broken && !r.wrapped; })
      || multiSizes.find((f) => !run(f, 4.5).broken) || 8;
    return { fs: multi, pad: 4.5 };
  }

  function exportPdf() {
    const pv = buildPivot();
    if (!pv.groups.length) return;
    if (!window.jspdf || !window.jspdf.jsPDF) { toast('Library PDF gagal dimuat. Periksa koneksi internet.', 3500); return; }

    const { jsPDF } = window.jspdf;
    const ori = orientation;
    const L = chooseLayout(pv, ori);
    const doc = new jsPDF({ orientation: ori, unit: 'pt', format: 'a4' });
    const W = doc.internal.pageSize.getWidth();
    const H = doc.internal.pageSize.getHeight();
    const M = 28;
    const r = drawReport(doc, pv, L.fs, L.pad);

    // tanda tangan
    let y = r.endY + 34;
    if (y + SIG_H - 34 > H - 40) { doc.addPage(); y = M + 40; }
    const made = $('madeBy').value.trim(), known = $('knownBy').value.trim();
    const sfs = Math.min(13, Math.max(10, L.fs));
    const lw = (W - 2 * M) * (ori === 'landscape' ? 0.22 : 0.3);
    const lx = M + (W - 2 * M) * (ori === 'landscape' ? 0.12 : 0.05);
    const rx = W - M - lw - (W - 2 * M) * (ori === 'landscape' ? 0.12 : 0.05);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(sfs); doc.setTextColor(20);
    doc.text('Dibuat oleh', lx + lw / 2, y, { align: 'center' });
    doc.text('Diketahui oleh', rx + lw / 2, y, { align: 'center' });
    const ly = y + 66;
    doc.setDrawColor(30); doc.setLineWidth(0.9);
    doc.line(lx, ly, lx + lw, ly); doc.line(rx, ly, rx + lw, ly);
    doc.setFont('helvetica', 'bold');
    if (made) doc.text(made, lx + lw / 2, ly + sfs + 4, { align: 'center' });
    if (known) doc.text(known, rx + lw / 2, ly + sfs + 4, { align: 'center' });

    const pages = doc.internal.getNumberOfPages();
    for (let p = 1; p <= pages; p++) {
      doc.setPage(p); doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5); doc.setTextColor(120);
      doc.text(`Halaman ${p} / ${pages}`, W / 2, H - 18, { align: 'center' });
      doc.text('Dicetak ' + fmtDate(new Date()), W - M, H - 18, { align: 'right' });
    }

    const names = pv.groups.map((g) => g.name);
    const fname = 'Report-Putaway-' + (names.length <= 3 ? names.join('_') : names.length + '-container') + '-' + ori + '.pdf';
    doc.save(fname.replace(/[^\w.\-]+/g, '_'));
    toast(`PDF ${ori === 'landscape' ? 'landscape' : 'portrait'} diunduh`);
  }
  $('pdfBtn').addEventListener('click', exportPdf);

  /* ---------------- upload ---------------- */
  const drop = $('drop');
  $('fileInput').addEventListener('change', (e) => { loadFile(e.target.files[0]); e.target.value = ''; });
  ['dragenter', 'dragover'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
  drop.addEventListener('drop', (e) => loadFile(e.dataTransfer.files[0]));
  $('changeBtn').addEventListener('click', () => {
    $('workView').hidden = true; $('uploadView').hidden = false; $('fileBox').hidden = true;
    state.rows = []; state.selected = new Set(); setOpen(false); showError('');
  });
})();
