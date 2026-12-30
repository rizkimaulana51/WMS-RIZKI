/* =========================================================
   WMSDB — database stock quant bersama.
   Diunggah SEKALI di Dashboard, disimpan di IndexedDB browser,
   lalu otomatis dipakai oleh Report Daily, Warehouse Occupancy
   dan Barcode Scanning. Data tidak dikirim ke server mana pun.
   ========================================================= */
(function () {
  'use strict';

  var DB_NAME = 'wms-hub-shared';
  var STORE = 'files';
  var KEY = 'stockquant';
  var CHANNEL = 'wms-hub-shared-db';

  var dbp = null;
  function open() {
    if (!dbp) {
      dbp = new Promise(function (resolve, reject) {
        if (!window.indexedDB) { reject(new Error('Browser ini tidak mendukung penyimpanan IndexedDB.')); return; }
        var req = indexedDB.open(DB_NAME, 1);
        req.onupgradeneeded = function () { req.result.createObjectStore(STORE); };
        req.onsuccess = function () { resolve(req.result); };
        req.onerror = function () { reject(req.error || new Error('IndexedDB gagal dibuka.')); };
      });
    }
    return dbp;
  }

  function run(mode, fn) {
    return open().then(function (db) {
      return new Promise(function (resolve, reject) {
        var t = db.transaction(STORE, mode);
        var rq = fn(t.objectStore(STORE));
        t.oncomplete = function () { resolve(rq ? rq.result : undefined); };
        t.onerror = function () { reject(t.error); };
        t.onabort = function () { reject(t.error || new Error('Penyimpanan dibatalkan (ruang browser penuh?).')); };
      });
    });
  }

  var channel = null;
  try { if ('BroadcastChannel' in window) channel = new BroadcastChannel(CHANNEL); } catch (e) { channel = null; }
  function announce() { try { if (channel) channel.postMessage({ type: 'changed', at: Date.now() }); } catch (e) { /* abaikan */ } }

  function get() { return run('readonly', function (s) { return s.get(KEY); }).then(function (r) { return r || null; }, function () { return null; }); }

  // Simpan file mentah + info ringkas. `extra` boleh berisi rows, cols, headers.
  function save(file, extra) {
    return file.arrayBuffer().then(function (buffer) {
      var rec = Object.assign({
        id: 'sq_' + Date.now(),
        name: file.name,
        size: file.size,
        type: file.type || 'application/octet-stream',
        uploadedAt: new Date().toISOString(),
        buffer: buffer,
      }, extra || {});
      return run('readwrite', function (s) { return s.put(rec, KEY); }).then(function () { announce(); return rec; });
    });
  }

  function update(patch) {
    return get().then(function (rec) {
      if (!rec) return null;
      Object.assign(rec, patch);
      return run('readwrite', function (s) { return s.put(rec, KEY); }).then(function () { announce(); return rec; });
    });
  }

  function clear() { return run('readwrite', function (s) { return s.delete(KEY); }).then(announce); }

  function toFile(rec) { return new File([rec.buffer], rec.name, { type: rec.type, lastModified: Date.parse(rec.uploadedAt) || Date.now() }); }

  function subscribe(cb) {
    if (!channel) return function () {};
    var h = function () { get().then(cb); };
    channel.addEventListener('message', h);
    return function () { channel.removeEventListener('message', h); };
  }

  var fmtNum = function (n) { return Number(n || 0).toLocaleString('id-ID'); };
  var fmtWhen = function (iso) {
    var d = new Date(iso);
    return isNaN(d) ? '' : d.toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric' }) + ' ' + d.toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
  };
  function fmtSize(b) { return b > 1048576 ? (b / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(b / 1024)) + ' KB'; }

  // ---------- pita info di dalam modul ----------
  var banner = null;
  function showBanner(rec, hint) {
    if (!document.body) return;
    if (!banner) {
      banner = document.createElement('div');
      banner.className = 'wmsdb-banner';
      document.body.insertBefore(banner, document.body.firstChild);
      banner.addEventListener('click', function (e) {
        if (!e.target.closest('[data-go-home]')) return;
        try { window.parent.location.hash = '#home'; } catch (err) { /* abaikan */ }
      });
    }
    if (rec) {
      banner.className = 'wmsdb-banner is-on';
      banner.innerHTML = '<span class="wmsdb-dot"></span><span class="wmsdb-txt">Memakai database bersama: <b></b> <small></small></span>' +
        '<button type="button" data-go-home>Ganti di Dashboard</button>';
      banner.querySelector('b').textContent = rec.name;
      banner.querySelector('small').textContent = (rec.rows ? fmtNum(rec.rows) + ' baris · ' : '') + 'diunggah ' + fmtWhen(rec.uploadedAt);
    } else if (hint) {
      banner.className = 'wmsdb-banner';
      banner.innerHTML = '<span class="wmsdb-dot"></span><span class="wmsdb-txt">Tips: unggah database stock quant <b>sekali</b> di Dashboard, lalu fitur ini otomatis terisi.</span>' +
        '<button type="button" data-go-home>Buka Dashboard</button>';
    } else {
      banner.remove(); banner = null;
    }
  }

  // Dipakai tiap modul:
  //   WMSDB.useInModule({ load(file, rec), clear(), hint: true })
  // load() dipanggil saat halaman dibuka (bila database sudah ada) dan setiap database diganti.
  function useInModule(o) {
    var applied = null;
    function apply(rec) {
      showBanner(rec, o.hint !== false);
      if (rec) {
        if (applied === rec.id) return;
        applied = rec.id;
        try { o.load(toFile(rec), rec); } catch (e) { console.error('WMSDB load', e); }
      } else if (applied) {
        applied = null;
        try { if (o.clear) o.clear(); } catch (e) { console.error('WMSDB clear', e); }
      }
    }
    get().then(apply);
    subscribe(apply);
  }

  window.WMSDB = {
    get: get, save: save, update: update, clear: clear, toFile: toFile, subscribe: subscribe,
    useInModule: useInModule, fmtNum: fmtNum, fmtWhen: fmtWhen, fmtSize: fmtSize,
  };
})();
