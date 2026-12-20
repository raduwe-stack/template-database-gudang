/** Kode – Template Database Gudang (Versi 1.0): backend penghubung aplikasi ke Google Sheets.
 *  Versi 1.0 – Fitur yang tersedia:
 *   • Pencatatan produksi & QC (Sheet1) dengan peringatan data ganda dan Qtt bukan kelipatan 25 Kg
 *   • Rebagging per batch (Rebagging_Log): bahan, hasil, losses; Sisa & Status dihitung otomatis
 *   • Barang curah (Shift/Line CRH) yang langsung datang ke gudang
 *   • Kedatangan bahan baku & tier (tab Kedatangan dan Tier), berat per tier, tanda dikerjakan, status Ready / Pending
 *   • Histori perubahan data, akses perangkat (nama unik, master, izin edit, blokir, persetujuan perangkat baru)
 *   • Cetak rekap bulanan & tahunan (PDF A4), reset data tahunan dengan arsip otomatis, backup harian (opsional)
 *  Aplikasi berdiri sendiri (standalone): ID spreadsheet disimpan di Properti Skrip oleh fungsi setup() (file Pengaturan.js). */
const SHEET = 'Sheet1';

// ---------- API (dipanggil halaman aplikasi lewat fungsi api di Pengaturan.js) ----------
function api_(b) {
  let ss;
  try { ss = ss_(); } catch (err) { return { ok: false, error: err.message }; }
  if (b.fn === 'daftar') { // daftar / ganti nama perangkat
    try { return { ok: true, data: daftar_(ss, b.did, Array.isArray(b.args) ? b.args[0] : '', b.jenis), me: meOut_() }; }
    catch (err) { return { ok: false, error: String(err && err.message ? err.message : err) }; }
  }
  const allowed = { getData: getData, saveTransaction: saveTransaction, updateRow: updateRow, deleteRow: deleteRow, getHistory: getHistory,
    saveRebagging: saveRebagging, deleteRebag: deleteRebag, getRebagLog: getRebagLog,
    getKedatangan: getKedatangan, saveKedatangan: saveKedatangan, saveBerat: saveBerat, deleteKedatangan: deleteKedatangan,
    cetakRekap: cetakRekap, previewReset: previewReset, resetTahunan: resetTahunan, saveDikerjakan: saveDikerjakan,
    setStatusKd: setStatusKd, getAkses: getAkses, getPerangkat: getPerangkat, setPerangkat: setPerangkat,
    getSetelan: getSetelan, setSetelan: setSetelan };
  if (!Object.prototype.hasOwnProperty.call(allowed, b.fn)) return { ok: false, error: 'Fungsi tidak dikenal' };
  try {
    const tolak = aksesCek_(ss, b);
    if (tolak) return tolak;
    const args = Array.isArray(b.args) ? b.args : [];
    // nama perangkat di histori selalu diambil dari sheet Perangkat, bukan dari aplikasi
    if (args[0] && typeof args[0] === 'object' && !Array.isArray(args[0])) args[0].dev = devLabel_(ME);
    return { ok: true, data: allowed[b.fn].apply(null, args), me: meOut_() };
  }
  catch (err) { return { ok: false, error: String(err && err.message ? err.message : err), me: meOut_() }; }
}
// ---------- Pembaca data ----------
function headerRow_(sh) {
  const v = sh.getRange(1, 1, 10, 1).getDisplayValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).trim().toLowerCase() === 'tanggal') return i + 1;
  throw new Error('Header "Tanggal" tidak ditemukan di Sheet1');
}
function num_(s) {
  if (typeof s === 'number') return s;
  s = String(s || '').trim();
  if (!s) return 0;
  const n = parseFloat(s.replace(/\./g, '').replace(',', '.'));
  return isNaN(n) ? 0 : n;
}
function iso_(s) {
  const m = String(s).match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  return m ? m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0') : String(s);
}
function sig_(r) { return [r.tanggal, r.sl, r.produk, r.qtt].join('|'); }

function read_() {
  const sh = ss_().getSheetByName(SHEET);
  if (!sh) throw new Error('Sheet "' + SHEET + '" tidak ditemukan');
  const hr = headerRow_(sh);
  const n = sh.getMaxRows() - hr;
  const vals = n > 0 ? sh.getRange(hr + 1, 1, n, 8).getDisplayValues() : [];
  const rows = [];
  vals.forEach(function (v, i) {
    if (!v[0] && !v[2]) return;
    const r = {
      row: hr + 1 + i, tanggal: iso_(v[0]), sl: v[1].trim(), produk: v[2].trim(),
      qtt: num_(v[3]), reb: num_(v[4]), sisa: num_(v[5]),
      qc: v[6].trim().toLowerCase(), status: v[7].trim()
    };
    r.sig = sig_(r);
    rows.push(r);
  });
  return { sh: sh, hr: hr, rows: rows };
}

// ---------- Cache sementara (otomatis dihapus setiap ada perubahan) ----------
const RANGES = [30, 60, 90, 180, 0]; // rentang data dalam hari; 0 = semua
function cget_(k) {
  try {
    const cc = CacheService.getScriptCache(), n = Number(cc.get(k + '_n') || 0);
    if (!n) return null;
    let s = '';
    for (let i = 0; i < n; i++) { const x = cc.get(k + '_' + i); if (x === null) return null; s += x; }
    return JSON.parse(s);
  } catch (err) { return null; }
}
function cput_(k, o) {
  try {
    const s = JSON.stringify(o), n = Math.ceil(s.length / 90000), m = {};
    for (let i = 0; i < n; i++) m[k + '_' + i] = s.substr(i * 90000, 90000);
    m[k + '_n'] = String(n);
    CacheService.getScriptCache().putAll(m, 120);
  } catch (err) {}
}
function cclear_() {
  try {
    const cc = CacheService.getScriptCache(), ks = [];
    RANGES.forEach(function (g) {
      const k = 'data' + g, n = Number(cc.get(k + '_n') || 0);
      ks.push(k + '_n');
      for (let i = 0; i < n; i++) ks.push(k + '_' + i);
    });
    cc.removeAll(ks);
  } catch (err) {}
}

// Memuat data per rentang tanggal produksi (default 30 hari).
// Batch yang belum selesai (on process, atau pass dengan sisa > 0) SELALU ikut dimuat,
// berapa pun umurnya, supaya daftar QC dan Rebagging tetap lengkap.
function getData(fresh, days) {
  days = RANGES.indexOf(Number(days)) >= 0 ? Number(days) : 30;
  const key = 'data' + days;
  if (!fresh) { const c = cget_(key); if (c) return c; }
  const d = read_();
  const cut = days ? Utilities.formatDate(new Date(Date.now() - days * 86400000), 'Asia/Jakarta', 'yyyy-MM-dd') : '';
  const out = {
    rows: d.rows.filter(function (r) {
      return !days || r.tanggal >= cut || r.qc === 'on process' || (r.qc === 'pass' && r.sisa > 0);
    }),
    produk: Array.from(new Set(d.rows.map(function (r) { return r.produk; }))).sort(),
    url: d.sh.getParent().getUrl() + '#gid=' + d.sh.getSheetId(),
    days: days, from: cut
  };
  cput_(key, out);
  return out;
}

// ---------- Barang curah (langsung datang ke gudang, tanpa shift/line produksi) ----------
// Shift/Line ditulis "CRH". Kedatangan bahan yang sama di tanggal yang sama diberi nomor otomatis: CRH, CRH2, CRH3, ...
// sehingga kombinasi tanggal + shift/line + produk tetap unik.
function isCrh_(sl) { return /^CRH\d*$/.test(String(sl || '').trim().toUpperCase()); }
function crhNo_(sl) { const n = parseInt(String(sl).replace(/\D/g, ''), 10); return n > 1 ? n : 1; }
function crhNext_(rows, tanggal, produk, kecuali) {
  let max = 0;
  rows.forEach(function (r) {
    if (r.row !== kecuali && r.tanggal === tanggal && isCrh_(r.sl) && key_(r.produk) === key_(produk)) max = Math.max(max, crhNo_(r.sl));
  });
  return max ? 'CRH' + (max + 1) : 'CRH';
}

// ---------- Aturan data ----------
function clean_(p) {
  const e = [];
  let sl = String(p.sl || '').trim();
  const produk = String(p.produk || '').trim(), qtt = Number(p.qtt);
  if (isCrh_(sl)) sl = sl.toUpperCase();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(p.tanggal || '')) e.push('Tanggal wajib diisi');
  if (!/^[12]\/[1-5]$/.test(sl) && !isCrh_(sl)) e.push('Shift/Line tidak valid');
  if (!produk) e.push('Produk wajib diisi');
  if (!(qtt > 0)) e.push('Qtt wajib diisi dan lebih dari 0');
  if (e.length) throw new Error(e.join(', '));
  return { tanggal: p.tanggal, sl: sl, produk: produk, qtt: qtt };
}
function derive_(r) {
  if (r.qc === 'reject') { r.reb = 0; r.sisa = 0; r.status = 'Tidak'; }
  else if (r.qc === 'pass') { r.sisa = r.qtt - r.reb; r.status = r.sisa === 0 ? 'selesai' : 'belum'; }
  else { r.qc = 'on process'; r.reb = 0; r.sisa = r.qtt; r.status = ''; }
  return r;
}
function same_(r, c) {
  return r.tanggal === c.tanggal && r.sl === c.sl && r.produk.toLowerCase() === c.produk.toLowerCase();
}
// ---------- Peringatan: data ganda & Qtt bukan kelipatan 25 ----------
// Tidak berlaku untuk barang curah (CRH): nomornya otomatis dan tidak dikemas per sak.
// Pesan diawali "PERINGATAN:" agar aplikasi menampilkan pilihan "Tetap simpan" (dikirim ulang dengan paksa = true).
const SAK = 25;
function cek_(c, rows, lama) {
  if (isCrh_(c.sl)) return [];
  const w = [];
  const ubahKunci = !lama || lama.tanggal !== c.tanggal || lama.sl !== c.sl || key_(lama.produk) !== key_(c.produk);
  if (ubahKunci) {
    const dup = rows.filter(function (r) {
      return (!lama || r.row !== lama.row) && r.tanggal === c.tanggal && r.sl === c.sl && key_(r.produk) === key_(c.produk);
    });
    if (dup.length) w.push('Data ganda: ' + c.produk + ' tanggal ' + dm_(c.tanggal) + ' Shift ' + c.sl[0] + ' Line ' + c.sl[2] +
      ' sudah ada (' + dup.map(function (r) { return fm_(r.qtt) + ' Kg'; }).join(', ') + ')');
  }
  if ((!lama || lama.qtt !== c.qtt) && c.qtt % SAK !== 0) {
    const b = Math.floor(c.qtt / SAK) * SAK;
    w.push('Qtt ' + fm_(c.qtt) + ' Kg bukan kelipatan 25 (1 sak FG = 25 Kg). Mungkin maksudnya ' + (b ? fm_(b) + ' atau ' : '') + fm_(b + SAK) + ' Kg');
  }
  return w;
}
function peringatan_(w, p) {
  if (w.length && p.paksa !== true) throw new Error('PERINGATAN:' + w.join('\n'));
  return w.length ? 'Tetap disimpan meski ada peringatan: ' + w.join('; ') : '';
}
function lock_(f) {
  const l = LockService.getScriptLock();
  l.waitLock(15000);
  try { return f(); } finally { cclear_(); l.releaseLock(); }
}

// ---------- Nama produk dirapikan otomatis ----------
function normName_(s) { return String(s).trim().replace(/\s+/g, ' ').replace(/\s*([\/,])\s*/g, '$1'); }
function key_(s) { return normName_(s).toLowerCase().replace(/\s/g, ''); }
function canon_(name, rows) { // pakai ejaan yang sudah ada; produk baru ditulis HURUF BESAR
  const n = normName_(name), k = key_(n);
  for (let i = 0; i < rows.length; i++) if (key_(rows[i].produk) === k) return rows[i].produk;
  return n.toUpperCase();
}

// ---------- Penulisan (tidak pernah menimpa baris lain) ----------
function writeFull_(sh, row, r, isNew) {
  const [y, m, d] = r.tanggal.split('-').map(Number);
  const serial = Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
  if (isNew) { // format hanya untuk baris baru; dilewati jika kolom bertipe (Table) tidak mengizinkan
    try { sh.getRange(row, 1).setNumberFormat('dd/MM/yyyy'); } catch (e) {}
    try { sh.getRange(row, 2, 1, 2).setNumberFormat('@'); } catch (e) {} // Shift/Line & Produk sebagai teks
  }
  sh.getRange(row, 1, 1, 8).setValues([[serial, r.sl, r.produk, r.qtt, r.reb || '', r.sisa, r.qc, r.status]]);
}
function writeStatus_(sh, r) { // hanya kolom Rebagging, Sisa, QC, Status
  sh.getRange(r.row, 5, 1, 4).setValues([[r.reb || '', r.sisa, r.qc, r.status]]);
}

// ---------- Histori (sheet "Histori", dibuat otomatis) ----------
const LOG = 'Histori';
function fm_(n) { return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function desc_(r) { return r.tanggal.split('-').reverse().join('/') + ' · ' + r.sl + ' · ' + r.produk + ' · ' + fm_(r.qtt) + ' Kg'; }
function diff_(a, b) {
  const o = [];
  if (a.tanggal !== b.tanggal) o.push('Tanggal ' + a.tanggal.split('-').reverse().join('/') + ' → ' + b.tanggal.split('-').reverse().join('/'));
  if (a.sl !== b.sl) o.push('Shift/Line ' + a.sl + ' → ' + b.sl);
  if (a.produk !== b.produk) o.push('Produk ' + a.produk + ' → ' + b.produk);
  if (a.qtt !== b.qtt) o.push('Qtt ' + fm_(a.qtt) + ' → ' + fm_(b.qtt));
  if (a.reb !== b.reb) o.push('Rebagging ' + fm_(a.reb) + ' → ' + fm_(b.reb));
  if (a.qc !== b.qc) o.push('QC ' + a.qc + ' → ' + b.qc);
  return o.length ? o.join('; ') : 'Tidak ada perubahan';
}
function histSheet_(ss) {
  let sh = ss.getSheetByName(LOG);
  if (!sh) {
    sh = ss.insertSheet(LOG);
    sh.getRange('A:E').setNumberFormat('@');
    sh.getRange(1, 1, 1, 5).setValues([['Waktu', 'Aksi', 'Data', 'Detail', 'Perangkat']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function logTo_(ss, aksi, data, detail, dev) {
  try {
    const sh = histSheet_(ss);
    const t = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    // teks yang diawali = + - @ dianggap rumus oleh Sheets (#ERROR!), jadi diberi awalan dan ditulis sebagai teks
    const safe = function (x) { x = String(x === undefined || x === null ? '' : x); return /^[=+\-@]/.test(x) ? '\u2192 ' + x : x; };
    const rg = sh.getRange(sh.getLastRow() + 1, 1, 1, 5);
    rg.setNumberFormat('@');
    rg.setValues([[t, safe(aksi), safe(data), safe(detail), safe(String(dev || 'Tidak diketahui').slice(0, 80))]]);
  } catch (err) {}
}
function log_(aksi, data, detail, dev) { logTo_(ss_(), aksi, data, detail, dev); aksesDariLog_(aksi, data); }

function getHistory() {
  const sh = ss_().getSheetByName(LOG);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(1000, sh.getLastRow() - 1), start = sh.getLastRow() - n + 1;
  return sh.getRange(start, 1, n, 5).getDisplayValues().reverse().map(function (v) {
    return { t: v[0], aksi: v[1], data: v[2], detail: v[3], dev: v[4] };
  });
}

// ---------- Aksi dari aplikasi ----------
function saveTransaction(p) {
  return lock_(function () {
    const d = read_();
    if (p.jenis === 'Produksi') {
      const c = clean_(p);
      c.produk = canon_(c.produk, d.rows);
      const crh = isCrh_(c.sl);
      if (crh) c.sl = crhNext_(d.rows, c.tanggal, c.produk, 0);
      const qc = crh && p.qcLangsung === true ? 'pass' : 'on process'; // curah boleh langsung QC pass jika tidak diperiksa lab
      const pk = peringatan_(cek_(c, d.rows, null), p);
      let row = d.hr;
      d.rows.forEach(function (r) { if (r.row > row) row = r.row; });
      row += 1;
      writeFull_(d.sh, row, derive_({ tanggal: c.tanggal, sl: c.sl, produk: c.produk, qtt: c.qtt, reb: 0, qc: qc }), true);
      log_(crh ? 'Tambah Curah' : 'Tambah Produksi', desc_(c), [qc === 'pass' ? 'Langsung QC pass' : '', pk].filter(String).join('; '), p.dev);
      return crh ? 'Barang curah tersimpan (' + c.sl + (qc === 'pass' ? ', QC pass' : ', menunggu QC') + ')' : 'Produksi tersimpan';
    }
    if (p.jenis !== 'QC' && p.jenis !== 'Rebagging') throw new Error('Jenis transaksi tidak dikenal');
    // QC & Rebagging: batch dipilih dari daftar (row + sig), jadi tidak ada salah ketik
    const t = d.rows.find(function (r) { return r.row === Number(p.row); });
    if (!t || t.sig !== p.sig) throw new Error('Batch sudah berubah. Muat ulang lalu pilih batch lagi');
    if (p.jenis === 'QC') {
      if (p.qc !== 'pass' && p.qc !== 'reject') throw new Error('Pilih status QC');
      if (t.qc !== 'on process') throw new Error('Data telah dimasukkan. Status QC tercatat: ' + t.qc);
      t.qc = p.qc; derive_(t); writeStatus_(d.sh, t);
      log_('QC ' + p.qc, desc_(t), 'Dari on process', p.dev);
      return 'QC ' + p.qc + ' tersimpan';
    }
    throw new Error('Rebagging kini lewat form baru. Perbarui aplikasi (tutup lalu buka lagi)');
  });
}

function updateRow(p) {
  return lock_(function () {
    const c = clean_(p), d = read_();
    const t = d.rows.find(function (r) { return r.row === Number(p.row); });
    if (!t || t.sig !== p.sig) throw new Error('Data sudah berubah. Muat ulang lalu coba lagi');
    c.produk = canon_(c.produk, d.rows);
    if (isCrh_(c.sl)) { // nomor CRH lama dipertahankan jika tanggal & produk tidak berubah; selain itu diberi nomor baru
      c.sl = isCrh_(t.sl) && t.tanggal === c.tanggal && key_(t.produk) === key_(c.produk) ? t.sl : crhNext_(d.rows, c.tanggal, c.produk, t.row);
    }
    const reb = Number(p.reb) || 0;
    if (reb < 0) throw new Error('Rebagging tidak boleh negatif');
    if (p.qc === 'reject' && reb > 0) throw new Error('Rebagging sudah terisi ' + reb + ' Kg. Kosongkan Rebagging dulu sebelum mengubah QC menjadi reject');
    if (p.qc === 'pass' && reb > c.qtt) throw new Error('Rebagging melebihi Qtt');
    const pk = peringatan_(cek_(c, d.rows, t), p);
    const nr = derive_({ tanggal: c.tanggal, sl: c.sl, produk: c.produk, qtt: c.qtt, reb: reb, qc: p.qc });
    writeFull_(d.sh, t.row, nr);
    log_('Edit', desc_(nr), diff_(t, nr) + (pk ? '; ' + pk : ''), p.dev);
    return 'Data diperbarui';
  });
}

function deleteRow(p) {
  return lock_(function () {
    const d = read_();
    const t = d.rows.find(function (r) { return r.row === Number(p.row); });
    if (!t || t.sig !== p.sig) throw new Error('Data sudah berubah. Muat ulang lalu coba lagi');
    log_('Hapus', desc_(t), 'QC ' + t.qc + ', sisa ' + fm_(t.sisa), p.dev);
    d.sh.deleteRow(t.row);
    return 'Data dihapus';
  });
}

// ---------- Rebagging: bahan per batch + hasil, tercatat per tanggal di sheet "Rebagging_Log" ----------
// Satu sesi = satu produk, satu tanggal, satu atau beberapa batch (boleh sebagian dari sisa batch).
// Hasil diisi satu angka per sesi, lalu dibagi ke tiap batch sebanding dengan Bahan-nya.
// Sisa stok tetap dihitung dari Sheet1 (kolom Rebagging dan Sisa), log hanya menambah tanggal, Hasil, dan Losses.
const RLOG = 'Rebagging_Log';
function rlog_(ss) {
  let sh = ss.getSheetByName(RLOG);
  if (!sh) {
    sh = ss.insertSheet(RLOG);
    sh.getRange('B:D').setNumberFormat('@');
    sh.getRange('A:A').setNumberFormat('dd/MM/yyyy');
    sh.getRange(1, 1, 1, 11).setValues([['Tanggal Rebagging', 'Produk', 'Tgl Produksi', 'Shift/Line', 'Qtt Batch', 'Bahan (Kg)', 'Hasil (Kg)', 'Losses (Kg)', 'ID Sesi', 'Waktu Input', 'Perangkat']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function serial_(iso) {
  const p = iso.split('-').map(Number);
  return Math.round((Date.UTC(p[0], p[1] - 1, p[2]) - Date.UTC(1899, 11, 30)) / 86400000);
}
function r2_(n) { return Math.round(n * 100) / 100; }

function saveRebagging(p) {
  return lock_(function () {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(p.tanggal || '')) throw new Error('Tanggal rebagging wajib diisi');
    const items = Array.isArray(p.items) ? p.items : [], hasil = Number(p.hasil);
    if (!items.length) throw new Error('Isi Bahan pada minimal satu batch');
    if (!(hasil > 0)) throw new Error('Hasil rebagging wajib diisi dan lebih dari 0');
    const d = read_(), seen = {}, sel = [];
    let tot = 0, produk = '';
    items.forEach(function (it) {
      const t = d.rows.find(function (r) { return r.row === Number(it.row); }), q = Number(it.qtt);
      if (!t || t.sig !== it.sig) throw new Error('Batch sudah berubah. Muat ulang lalu coba lagi');
      if (seen[t.row]) throw new Error('Batch yang sama terpilih dua kali');
      seen[t.row] = 1;
      if (t.qc !== 'pass') throw new Error('Batch belum QC pass: ' + desc_(t));
      if (!(q > 0)) throw new Error('Bahan wajib diisi dan lebih dari 0');
      if (q > t.sisa) throw new Error('Bahan melebihi sisa (' + fm_(t.sisa) + ' Kg) pada ' + desc_(t));
      if (produk && key_(t.produk) !== key_(produk)) throw new Error('Satu sesi rebagging hanya untuk satu produk');
      produk = t.produk; sel.push({ t: t, q: q }); tot += q;
    });
    if (hasil > tot) throw new Error('Hasil (' + fm_(hasil) + ' Kg) tidak boleh melebihi total Bahan (' + fm_(tot) + ' Kg)');
    const id = Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    const now = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    const dev = String(p.dev || 'Tidak diketahui').slice(0, 80).replace(/^[=+\-@]/, '\u2192 ');
    const rows = []; let left = hasil;
    sel.forEach(function (s, i) {
      const h = i === sel.length - 1 ? r2_(left) : r2_(hasil * s.q / tot);
      left = r2_(left - h);
      s.t.reb += s.q; derive_(s.t); writeStatus_(d.sh, s.t);
      rows.push([serial_(p.tanggal), produk, s.t.tanggal, s.t.sl, s.t.qtt, s.q, h, r2_(s.q - h), id, now, dev]);
    });
    const lg = rlog_(d.sh.getParent()), at = lg.getLastRow() + 1;
    lg.getRange(at, 2, rows.length, 3).setNumberFormat('@');
    lg.getRange(at, 1, rows.length, 11).setValues(rows);
    log_('Rebagging', produk + ' · ' + p.tanggal.split('-').reverse().join('/'),
      'Bahan ' + fm_(tot) + ' Kg, Hasil ' + fm_(hasil) + ' Kg, Losses ' + fm_(r2_(tot - hasil)) + ' Kg, ' + sel.length + ' batch', p.dev);
    return 'Rebagging tersimpan';
  });
}

function deleteRebag(p) {
  return lock_(function () {
    const id = String(p.sesi || '');
    if (!id || id.charAt(0) === 'H') throw new Error('Data riwayat dihapus atau diubah langsung di spreadsheet Rebagging_Log');
    const d = read_(), lg = d.sh.getParent().getSheetByName(RLOG);
    if (!lg || lg.getLastRow() < 2) throw new Error('Catatan tidak ditemukan. Muat ulang');
    const vals = lg.getRange(2, 1, lg.getLastRow() - 1, 11).getValues(), idx = [];
    vals.forEach(function (v, i) { if (String(v[8]) === id) idx.push(i); });
    if (!idx.length) throw new Error('Catatan tidak ditemukan. Muat ulang');
    const plan = []; let tot = 0, produk = '';
    idx.forEach(function (i) {
      const v = vals[i], q = num_(v[5]);
      const t = d.rows.find(function (r) {
        return r.tanggal === String(v[2]) && r.sl === String(v[3]) && key_(r.produk) === key_(v[1]) && r.qtt === num_(v[4]) && r.reb >= q &&
          !plan.some(function (x) { return x.t.row === r.row; });
      });
      if (!t) throw new Error('Batch asal sudah berubah, jadi rebagging ini tidak bisa dibatalkan otomatis. Perbaiki lewat Edit data');
      plan.push({ t: t, q: q }); tot += q; produk = String(v[1]);
    });
    plan.forEach(function (x) { x.t.reb -= x.q; derive_(x.t); writeStatus_(d.sh, x.t); });
    idx.reverse().forEach(function (i) { lg.deleteRow(i + 2); });
    log_('Hapus Rebagging', produk, 'Bahan ' + fm_(tot) + ' Kg dikembalikan ke sisa batch', p.dev);
    return 'Rebagging dihapus, sisa batch dikembalikan';
  });
}

function getRebagLog() {
  const d = read_(), ss = d.sh.getParent(), tz = ss.getSpreadsheetTimeZone(), sh = ss.getSheetByName(RLOG);
  const log = [], bahan = {}, reb = {}, nm = {};
  const minT = d.rows.reduce(function (m, r) { return r.tanggal && r.tanggal < m ? r.tanggal : m; }, '9999-12-31');
  if (sh && sh.getLastRow() > 1) {
    const all = sh.getLastRow() - 1, n = Math.min(5000, all), s0 = sh.getLastRow() - n + 1;
    sh.getRange(s0, 1, n, 11).getValues().forEach(function (v, i) {
      if (!v[1]) return;
      const dt = v[0] instanceof Date ? Utilities.formatDate(v[0], tz, 'yyyy-MM-dd') : iso_(String(v[0]));
      log.push({ sesi: String(v[8] || 'H' + (s0 + i)), tanggal: dt, produk: String(v[1]), tp: String(v[2]), sl: String(v[3]),
        qtt: num_(v[4]), bahan: num_(v[5]), hasil: num_(v[6]), losses: num_(v[7]), hist: !v[8] || String(v[2]) === 'HIST' });
      if (dt >= minT) bahan[key_(v[1])] = (bahan[key_(v[1])] || 0) + num_(v[5]); // pembanding hanya sejak data Sheet1 dimulai
    });
  }
  d.rows.forEach(function (r) {
    const k = key_(r.produk); nm[k] = nm[k] || r.produk;
    if (r.reb) reb[k] = (reb[k] || 0) + r.reb;
  });
  // Pemeriksaan: total Rebagging di Sheet1 harus sama dengan total Bahan di log, per produk
  // hanya produk yang punya batch di Sheet1 (produk yang hanya ada di riwayat tidak dibandingkan)
  const inS = {}; d.rows.forEach(function (r) { inS[key_(r.produk)] = 1; });
  const cek = Object.keys(reb).concat(Object.keys(bahan).filter(function (k) { return !(k in reb); }))
    .filter(function (k) { return inS[k] && Math.abs((reb[k] || 0) - (bahan[k] || 0)) > 0.001; })
    .map(function (k) { return { produk: nm[k] || k, reb: reb[k] || 0, bahan: bahan[k] || 0 }; });
  return { log: log, cek: cek };
}

// ---------- Bahan baku: kedatangan & berat per tier ----------
// Tab "Kedatangan": 1 baris = 1 kedatangan. Tab "Tier": 1 baris = 1 jumbo bag (tier).
// Kode tier otomatis dari urutan: 1A, 1B, 1C, 2A, ... (22 JB = 1A s/d 8A).
// Aplikasi lain (mis. aplikasi laporan harian) boleh membaca kedua tab ini (ID Kedatangan + Kode tier sebagai rujukan).
const KD = 'Kedatangan', TR = 'Tier';
// Status rebagging: Ready = boleh dikerjakan; selain itu (termasuk kosong) = Pending
function stKd_(v) { return /^\s*ready\s*$/i.test(String(v || '')) ? 'Ready' : 'Pending'; }
function tierCode_(n) { return Math.ceil(n / 3) + 'ABC'.charAt((n - 1) % 3); }
function platKey_(s) { return String(s).toUpperCase().replace(/\s/g, ''); }
function dm_(iso) { return String(iso).split('-').reverse().join('/'); }
function kdSheets_(ss) {
  let k = ss.getSheetByName(KD), t = ss.getSheetByName(TR);
  if (!k) {
    k = ss.insertSheet(KD);
    k.getRange('A:A').setNumberFormat('@'); k.getRange('B:B').setNumberFormat('dd/MM/yyyy');
    k.getRange('C:D').setNumberFormat('@'); k.getRange('F:H').setNumberFormat('@');
    k.getRange(1, 1, 1, 9).setValues([['ID', 'Tanggal datang', 'Bahan', 'Plat', 'Jumlah JB', 'Keterangan', 'Dicatat', 'Diubah terakhir', 'Status']]).setFontWeight('bold');
    k.getRange('I:I').setNumberFormat('@');
    k.setFrozenRows(1);
  }
  if (!t) {
    t = ss.insertSheet(TR);
    t.getRange('A:A').setNumberFormat('@'); t.getRange('C:C').setNumberFormat('@'); t.getRange('E:E').setNumberFormat('@');
    t.getRange(1, 1, 1, 6).setValues([['ID Kedatangan', 'Urutan', 'Kode tier', 'Berat (kg)', 'Diinput', 'Dikerjakan']]).setFontWeight('bold');
    t.setFrozenRows(1);
  }
  return { k: k, t: t, tz: ss.getSpreadsheetTimeZone() };
}
function kdRead_(ss) {
  const s = kdSheets_(ss), K = [], T = [];
  if (s.k.getLastRow() > 1) s.k.getRange(2, 1, s.k.getLastRow() - 1, 9).getValues().forEach(function (v, i) {
    if (!v[0]) return;
    K.push({ row: i + 2, id: String(v[0]), tanggal: v[1] instanceof Date ? Utilities.formatDate(v[1], s.tz, 'yyyy-MM-dd') : iso_(String(v[1])),
      bahan: String(v[2]), plat: String(v[3]), jb: Number(v[4]) || 0, ket: String(v[5] || ''), dicatat: String(v[6] || ''), diubah: String(v[7] || ''),
      st: stKd_(v[8]) });
  });
  if (s.t.getLastRow() > 1) s.t.getRange(2, 1, s.t.getLastRow() - 1, 6).getValues().forEach(function (v) {
    if (!v[0]) return;
    const dk = v[5] instanceof Date ? Utilities.formatDate(v[5], s.tz, 'yyyy-MM-dd') : iso_(String(v[5] || '').trim());
    T.push([String(v[0]), Number(v[1]) || 0, String(v[2]), v[3] === '' || v[3] === null ? '' : num_(v[3]), String(v[4] || ''), dk]);
  });
  return { s: s, K: K, T: T, n: Math.max(0, s.t.getLastRow() - 1) };
}
function kdOut_(d) {
  const g = {};
  d.T.forEach(function (r) { (g[r[0]] = g[r[0]] || []).push({ u: r[1], k: r[2], b: r[3], d: r[5] || '' }); });
  const kd = d.K.map(function (k) {
    return { id: k.id, tanggal: k.tanggal, bahan: k.bahan, plat: k.plat, jb: k.jb, ket: k.ket, dicatat: k.dicatat, diubah: k.diubah, st: k.st,
      t: (g[k.id] || []).sort(function (a, b) { return a.u - b.u; }) };
  }).sort(function (a, b) { return b.tanggal.localeCompare(a.tanggal) || b.id.localeCompare(a.id); });
  const seen = {}, bahan = [];
  d.K.forEach(function (k) { const x = key_(k.bahan); if (!seen[x]) { seen[x] = 1; bahan.push(k.bahan); } });
  return { kd: kd, bahan: bahan.sort() };
}
function getKedatangan() { return kdOut_(kdRead_(ss_())); }

// Tulis ulang isi tab Tier (urutan kelompok per kedatangan dipertahankan)
function kdWriteT_(t, oldN, rows) {
  if (oldN > 0) t.getRange(2, 1, oldN, 6).clearContent();
  if (!rows.length) return;
  t.getRange(2, 1, rows.length, 1).setNumberFormat('@');
  t.getRange(2, 3, rows.length, 1).setNumberFormat('@');
  t.getRange(2, 6, rows.length, 1).setNumberFormat('@');
  t.getRange(2, 1, rows.length, 6).setValues(rows.map(function (r) { return r.slice(0, 5).concat([r[5] || '']); }));
}
function tSet_(T, id, rows) { // ganti tier milik satu kedatangan di posisi kelompoknya
  const i = T.findIndex(function (r) { return r[0] === id; });
  const rest = T.filter(function (r) { return r[0] !== id; });
  Array.prototype.splice.apply(rest, [i < 0 ? rest.length : i, 0].concat(rows));
  return rest;
}
function devTxt_(dev) { return String(dev || 'Tidak diketahui').slice(0, 80).replace(/^[=+\-@]/, '→ '); }
function now_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss'); }
function kdDesc_(c) { return dm_(c.tanggal) + ' · ' + c.bahan + ' · ' + c.plat; }
function kdClean_(p) {
  const e = [], tanggal = String(p.tanggal || ''), today = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  const bahan = normName_(p.bahan || ''), plat = String(p.plat || '').trim().toUpperCase().replace(/\s+/g, ' ');
  const jb = Number(p.jb), ket = String(p.ket || '').trim().slice(0, 200).replace(/^[=+\-@]/, '→ ');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggal)) e.push('Tanggal datang wajib diisi');
  else if (tanggal > today) e.push('Tanggal datang tidak boleh melewati hari ini');
  if (!bahan) e.push('Bahan wajib diisi'); else if (/^[=+\-@]/.test(bahan)) e.push('Bahan tidak boleh diawali tanda = + - @');
  if (!plat) e.push('Plat wajib diisi'); else if (/^[=+\-@]/.test(plat)) e.push('Plat tidak boleh diawali tanda = + - @');
  if (!(jb >= 1 && jb <= 500 && Math.floor(jb) === jb)) e.push('Jumlah jumbo bag harus angka bulat 1 sampai 500');
  if (e.length) throw new Error(e.join(', '));
  return { tanggal: tanggal, bahan: bahan, plat: plat, jb: jb, ket: ket };
}

function saveKedatangan(p) {
  return lock_(function () {
    const ss = ss_(), d = kdRead_(ss), c = kdClean_(p);
    const cur = p.id ? d.K.find(function (x) { return x.id === p.id; }) : null;
    if (p.id && !cur) throw new Error('Data kedatangan tidak ditemukan. Muat ulang');
    for (let i = 0; i < d.K.length; i++) if (key_(d.K[i].bahan) === key_(c.bahan)) { c.bahan = d.K[i].bahan; break; } // ejaan bahan mengikuti yang sudah ada
    if (d.K.some(function (x) { return (!cur || x.id !== cur.id) && x.tanggal === c.tanggal && platKey_(x.plat) === platKey_(c.plat) && key_(x.bahan) === key_(c.bahan); }))
      throw new Error('Kedatangan ini sudah tercatat (tanggal, plat, dan bahan sama)');
    const now = now_(), dev = devTxt_(p.dev);
    if (!cur) {
      const pre = 'KD-' + c.tanggal.slice(2).replace(/-/g, '') + '-';
      let mx = 0;
      d.K.forEach(function (x) { if (x.id.indexOf(pre) === 0) mx = Math.max(mx, parseInt(x.id.slice(pre.length), 10) || 0); });
      const id = pre + String(mx + 1).padStart(2, '0'), at = Math.max(d.s.k.getLastRow(), 1) + 1;
      d.s.k.getRange(at, 1).setNumberFormat('@'); d.s.k.getRange(at, 2).setNumberFormat('dd/MM/yyyy');
      d.s.k.getRange(at, 3, 1, 2).setNumberFormat('@'); d.s.k.getRange(at, 6, 1, 4).setNumberFormat('@');
      d.s.k.getRange(at, 1, 1, 9).setValues([[id, serial_(c.tanggal), c.bahan, c.plat, c.jb, c.ket, now + ' · ' + dev, '', 'Ready']]); // kedatangan baru otomatis Ready
      const rows = [];
      for (let u = 1; u <= c.jb; u++) rows.push([id, u, tierCode_(u), '', '']);
      const T = tSet_(d.T, id, rows);
      kdWriteT_(d.s.t, d.n, T);
      log_('Tambah Kedatangan', kdDesc_(c), c.jb + ' JB · tier 1A' + (c.jb > 1 ? ' s/d ' + tierCode_(c.jb) : ''), p.dev);
      return { id: id, msg: 'Kedatangan tersimpan. Lanjut isi berat tier', kd: kdOut_(kdRead_(ss)) };
    }
    const o = [];
    if (cur.tanggal !== c.tanggal) o.push('Tanggal ' + dm_(cur.tanggal) + ' → ' + dm_(c.tanggal));
    if (cur.bahan !== c.bahan) o.push('Bahan ' + cur.bahan + ' → ' + c.bahan);
    if (cur.plat !== c.plat) o.push('Plat ' + cur.plat + ' → ' + c.plat);
    if (cur.jb !== c.jb) o.push('JB ' + cur.jb + ' → ' + c.jb);
    if (cur.ket !== c.ket) o.push('Keterangan diubah');
    if (!o.length) return { id: cur.id, msg: 'Tidak ada perubahan', kd: kdOut_(d) };
    d.s.k.getRange(cur.row, 2, 1, 5).setValues([[serial_(c.tanggal), c.bahan, c.plat, c.jb, c.ket]]);
    d.s.k.getRange(cur.row, 8).setValue(now + ' · ' + dev);
    if (cur.jb !== c.jb) { // JB naik: tier ditambah di belakang; JB turun: tier paling akhir dihapus. Kode tidak diurutkan ulang.
      const old = d.T.filter(function (r) { return r[0] === cur.id; }).sort(function (a, b) { return a[1] - b[1]; });
      const keep = old.filter(function (r) { return r[1] <= c.jb; });
      for (let u = old.length ? old[old.length - 1][1] + 1 : 1; u <= c.jb; u++) keep.push([cur.id, u, tierCode_(u), '', '']);
      kdWriteT_(d.s.t, d.n, tSet_(d.T, cur.id, keep));
    }
    log_('Edit Kedatangan', kdDesc_(c), o.join('; '), p.dev);
    return { id: cur.id, msg: 'Kedatangan diperbarui', kd: kdOut_(kdRead_(ss)) };
  });
}

// Ubah status rebagging. p.ids = [ID kedatangan], p.status = 'Ready' | 'Pending'
function setStatusKd(p) {
  return lock_(function () {
    const st = p && p.status === 'Ready' ? 'Ready' : p && p.status === 'Pending' ? 'Pending' : '';
    if (!st) throw new Error('Status harus Ready atau Pending');
    const ids = Array.isArray(p.ids) ? p.ids.map(String) : [];
    if (!ids.length) throw new Error('Pilih minimal satu kedatangan');
    const ss = ss_(), d = kdRead_(ss), now = now_() + ' · ' + devTxt_(p.dev), ubah = [];
    ids.forEach(function (id) {
      const cur = d.K.find(function (x) { return x.id === id; });
      if (!cur) throw new Error('Data kedatangan ' + id + ' tidak ditemukan. Muat ulang');
      if (cur.st === st) return;
      d.s.k.getRange(cur.row, 8, 1, 2).setNumberFormat('@').setValues([[now, st]]);
      ubah.push(cur);
    });
    if (!ubah.length) return { msg: 'Tidak ada perubahan', kd: kdOut_(d) };
    ubah.forEach(function (c) { log_('Status Kedatangan', kdDesc_(c), c.st + ' → ' + st, p.dev); });
    return { msg: ubah.length + ' kedatangan dijadikan ' + st, kd: kdOut_(kdRead_(ss)) };
  });
}

// p.berat = { urutan: berat (Kg) atau '' untuk mengosongkan }
function saveBerat(p) {
  return lock_(function () {
    const ss = ss_(), d = kdRead_(ss);
    const cur = d.K.find(function (x) { return x.id === p.id; });
    if (!cur) throw new Error('Data kedatangan tidak ditemukan. Muat ulang');
    const B = p.berat || {}, now = now_();
    let n = 0, f = 0, tot = 0;
    d.T.forEach(function (r) {
      if (r[0] !== cur.id) return;
      const k = String(r[1]);
      if (Object.prototype.hasOwnProperty.call(B, k)) {
        const v = B[k] === '' || B[k] === null || B[k] === 0 ? '' : Math.round(Number(B[k]));
        if (v !== '' && !(v > 0)) throw new Error('Berat tier ' + r[2] + ' tidak valid');
        if (v !== r[3]) { r[3] = v; r[4] = now; n++; }
      }
      if (r[3] !== '') { f++; tot += r[3]; }
    });
    if (!n) return { msg: 'Tidak ada perubahan berat', kd: kdOut_(d) };
    kdWriteT_(d.s.t, d.n, d.T);
    d.s.k.getRange(cur.row, 8).setValue(now + ' · ' + devTxt_(p.dev));
    log_('Berat Tier', kdDesc_(cur), n + ' tier diubah · terisi ' + f + '/' + cur.jb + ' · total ' + fm_(tot) + ' Kg', p.dev);
    return { msg: 'Berat tersimpan (' + f + '/' + cur.jb + ' tier terisi)', kd: kdOut_(kdRead_(ss)) };
  });
}

// Tandai tier sudah dikerjakan (rebagging). p.done = { urutan: true/false }, p.tanggal = tanggal dikerjakan untuk tier yang baru ditandai.
// Hanya tier yang sudah ditimbang yang bisa ditandai. Tanda ini dipakai reset tahunan untuk menghapus kedatangan yang tuntas.
function saveDikerjakan(p) {
  return lock_(function () {
    const ss = ss_(), d = kdRead_(ss);
    const cur = d.K.find(function (x) { return x.id === p.id; });
    if (!cur) throw new Error('Data kedatangan tidak ditemukan. Muat ulang');
    const D = p.done || {}, tgl = String(p.tanggal || ''), today = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
    let n = 0, tot = 0, dk = 0;
    d.T.forEach(function (r) {
      if (r[0] !== cur.id) return;
      const k = String(r[1]);
      if (Object.prototype.hasOwnProperty.call(D, k)) {
        const mau = D[k] === true;
        if (mau && !r[5]) {
          if (r[3] === '') throw new Error('Tier ' + r[2] + ' belum ditimbang, jadi belum bisa ditandai dikerjakan');
          if (!/^\d{4}-\d{2}-\d{2}$/.test(tgl)) throw new Error('Isi tanggal dikerjakan');
          if (tgl > today) throw new Error('Tanggal dikerjakan tidak boleh melewati hari ini');
          if (tgl < cur.tanggal) throw new Error('Tanggal dikerjakan tidak boleh sebelum tanggal datang');
          r[5] = tgl; n++;
        } else if (!mau && r[5]) { r[5] = ''; n++; }
      }
      tot++; if (r[5]) dk++;
    });
    if (!n) return { msg: 'Tidak ada perubahan', kd: kdOut_(d) };
    kdWriteT_(d.s.t, d.n, d.T);
    d.s.k.getRange(cur.row, 8).setValue(now_() + ' · ' + devTxt_(p.dev));
    log_('Tier Dikerjakan', kdDesc_(cur), n + ' tier diubah · dikerjakan ' + dk + '/' + tot + (tgl ? ' · tanggal ' + dm_(tgl) : ''), p.dev);
    return { msg: 'Tersimpan (' + dk + '/' + tot + ' tier dikerjakan)', kd: kdOut_(kdRead_(ss)) };
  });
}

function deleteKedatangan(p) {
  return lock_(function () {
    const ss = ss_(), d = kdRead_(ss);
    const cur = d.K.find(function (x) { return x.id === p.id; });
    if (!cur) throw new Error('Data kedatangan tidak ditemukan. Muat ulang');
    kdWriteT_(d.s.t, d.n, d.T.filter(function (r) { return r[0] !== cur.id; }));
    d.s.k.deleteRow(cur.row);
    log_('Hapus Kedatangan', kdDesc_(cur), cur.jb + ' JB beserta berat tiernya', p.dev);
    return { msg: 'Kedatangan dihapus', kd: kdOut_(kdRead_(ss)) };
  });
}

// ---------- Otomatis saat kamu mengedit langsung di spreadsheet ----------
// Jika kolom Qtt (D), Rebagging (E), atau QC (G) diubah di sheet,
// kolom Sisa (F) dan Status (H) dihitung ulang dengan aturan yang sama seperti aplikasi.
// Dipasang sebagai pemicu edit oleh setup() (proyek mandiri tidak bisa memakai onEdit biasa).
function saatEdit(e) {
  try {
    const rg = e.range, sh = rg.getSheet();
    if (sh.getName() === DEV_SH) { devClear_(); return; } // perubahan Peran/Izin/Blokir langsung berlaku
    if (sh.getName() !== SHEET) return;
    cclear_();
    const hr = headerRow_(sh);
    const c1 = rg.getColumn(), c2 = rg.getLastColumn();
    const first = Math.max(rg.getRow(), hr + 1), last = rg.getLastRow();
    if (first > last || c1 > 8) return;
    // catat ke Histori
    const H = ['Tanggal', 'Shift/Line', 'Produk', 'Qtt', 'Rebagging', 'Sisa', 'QC', 'Status'];
    const one = rg.getNumRows() === 1 && rg.getNumColumns() === 1;
    const prod = sh.getRange(first, 3).getDisplayValue();
    const nv = function (x) { return x === undefined || x === '' ? '(kosong)' : x; };
    logTo_(e.source, 'Edit di Spreadsheet', 'Baris ' + first + (last > first ? '-' + last : '') + (prod ? ' · ' + prod : ''),
      one ? H[c1 - 1] + ': ' + nv(e.oldValue) + ' → ' + nv(e.value) : 'Mengubah ' + rg.getNumRows() + ' baris x ' + rg.getNumColumns() + ' kolom', 'Spreadsheet');
    // hanya Qtt (D), Rebagging (E), QC (G) yang memicu hitung ulang; Sisa/Status bisa kamu timpa manual
    if (![4, 5, 7].some(function (x) { return x >= c1 && x <= c2; })) return;
    for (let row = first; row <= last; row++) {
      const v = sh.getRange(row, 1, 1, 8).getDisplayValues()[0];
      if (!v[0] && !v[2]) continue;
      const qc = String(v[6]).trim().toLowerCase();
      if (['pass', 'reject', 'on process'].indexOf(qc) < 0) continue;
      const qtt = num_(v[3]), reb = num_(v[4]);
      let sisa, status;
      if (qc === 'reject') { sisa = 0; status = 'Tidak'; }
      else if (qc === 'pass') {
        if (reb > qtt) { e.source.toast('Baris ' + row + ': Rebagging melebihi Qtt', 'Periksa data', 6); continue; }
        sisa = qtt - reb; status = sisa === 0 ? 'selesai' : 'belum';
      } else { sisa = qtt; status = ''; }
      sh.getRange(row, 6).setValue(sisa);
      sh.getRange(row, 8).setValue(status);
    }
  } catch (err) {}
}

// ---------- Backup otomatis harian (opsional, diatur BACKUP_HARIAN di Pengaturan.js) ----------
// Salinan disimpan di folder "Backup <nama aplikasi>" di Drive; 14 salinan terbaru disimpan.
function backupFolder_() { return rkFolder_('Backup ' + (PENGATURAN.NAMA_APLIKASI || 'Database Gudang')); }
function backupHarian() {
  const folder = backupFolder_();
  const name = 'Backup ' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  DriveApp.getFileById(ssId_()).makeCopy(name, folder);
  const files = [], fi = folder.getFiles();
  while (fi.hasNext()) { const f = fi.next(); if (f.getName().indexOf('Backup ') === 0) files.push(f); }
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  files.slice(14).forEach(function (f) { f.setTrashed(true); }); // simpan 14 salinan terbaru
}
// Bisa juga dijalankan langsung dari editor untuk menyalakan / mematikan backup harian.
function aktifkanBackupHarian() {
  matikanBackupHarian();
  ScriptApp.newTrigger('backupHarian').timeBased().everyDays(1).atHour(2).create();
  backupHarian(); // salinan pertama langsung dibuat
}
function matikanBackupHarian() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'backupHarian') ScriptApp.deleteTrigger(t);
  });
}
