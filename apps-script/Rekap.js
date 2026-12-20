/** Rekap & Reset – Template Database Gudang (Versi 1.0)
 *  Rekap: cetak rekap bulanan & tahunan (PDF A4) dari Sheet1 (produksi & QC) dan Rebagging_Log (bahan, hasil, losses),
 *  disimpan di folder Drive "Rekap <nama aplikasi>". Kop PDF memakai NAMA_USAHA dan LOGO_FILE_ID (opsional) di Pengaturan.js.
 *  Reset tahunan: hanya untuk tahun yang sudah lewat, sekali per tahun. Sebelum menghapus, spreadsheet disalin utuh
 *  dan rekap tahunan dibuat otomatis ke folder "Arsip <nama aplikasi>". Yang dihapus: batch QC reject dan batch selesai
 *  yang rebagging terakhirnya masih di tahun itu, beserta catatan Rebagging_Log-nya. Batch yang belum tuntas tetap ada.
 *  Reset juga menghapus kedatangan bahan baku yang datang di tahun itu dan semua tiernya sudah ditandai dikerjakan. */

const RK_BLN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const RK_B3 = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
const RK_HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
// nama dibaca saat dipakai (bukan saat file dimuat) agar urutan file di editor tidak berpengaruh
function rkApp_() { return PENGATURAN.NAMA_APLIKASI || 'Database Gudang'; }

// ---------- Pembantu ----------
function rkNum_(n, dec) {
  dec = dec || 0;
  const neg = n < 0, s = Math.abs(n).toFixed(dec).split('.');
  return (neg ? '-' : '') + s[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.') + (dec ? ',' + s[1] : '');
}
function rkPct_(a, b) { return b ? rkNum_(a / b * 100, 2) + '%' : '–'; }
function rkTon_(n) { return rkNum_(n / 1000, 1) + ' t'; }
function rkEsc_(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function rkTgl_(iso) { const p = iso.split('-'); return Number(p[2]) + ' ' + RK_BLN[Number(p[1]) - 1] + ' ' + p[0]; }
function rkNow_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm'); }
function rkToday_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd'); }
function rkFolder_(name) {
  const it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}
function rkIsDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }
function rkSum_(a, f) { return a.reduce(function (s, x) { return s + f(x); }, 0); }

// Membaca Sheet1 + Rebagging_Log
function rkData_() {
  const d = read_(), ss = d.sh.getParent(), tz = ss.getSpreadsheetTimeZone(), lg = ss.getSheetByName(RLOG), log = [];
  if (lg && lg.getLastRow() > 1) {
    lg.getRange(2, 1, lg.getLastRow() - 1, 11).getValues().forEach(function (v, i) {
      if (!v[1]) return;
      const t = rkIsDate_(v[0]) ? Utilities.formatDate(v[0], tz, 'yyyy-MM-dd') : iso_(String(v[0]).trim());
      const tp = rkIsDate_(v[2]) ? Utilities.formatDate(v[2], tz, 'yyyy-MM-dd') : String(v[2]).trim();
      log.push({ i: i, t: t, produk: String(v[1]).trim(), k: key_(v[1]), tp: tp, sl: String(v[3]).trim(),
        b: num_(v[5]), h: num_(v[6]), sesi: String(v[8] || '') });
    });
  }
  const nm = {};
  d.rows.forEach(function (r) { const k = key_(r.produk); if (!nm[k]) nm[k] = r.produk; });
  log.forEach(function (x) { if (!nm[x.k]) nm[x.k] = x.produk; });
  return { d: d, ss: ss, log: log, nm: nm };
}
function rkByProd_(list, fB, fH) {
  const m = {};
  list.forEach(function (x) {
    const o = m[x.k] || (m[x.k] = { k: x.k, b: 0, h: 0, n: 0, days: {} });
    o.b += fB(x); o.h += fH(x); o.n++; if (x.t) o.days[x.t] = 1;
  });
  return Object.keys(m).map(function (k) { return m[k]; }).sort(function (a, b) { return b.h - a.h; });
}

// ---------- Tata letak PDF (HTML → PDF A4) ----------
const RK_CSS = '@page{size:A4;margin:11mm 12mm 12mm 12mm}' +
  'body{font-family:Arial,Helvetica,sans-serif;font-size:8.6pt;color:#1E2430;margin:0}' +
  '.hd{background:#1B2A4A;color:#fff;padding:10px 14px 9px 14px;border-bottom:4px solid #1F7A4D}' +
  '.hd td{color:#fff;vertical-align:middle}.co{font-size:7pt;color:#C9D3E6;letter-spacing:.4px}' +
  '.tt{font-size:16pt;font-weight:bold;margin-top:3px}.st{font-size:9.5pt;font-weight:bold;color:#E8833A;margin-top:2px}' +
  'h2{font-size:10.5pt;color:#1B2A4A;margin:14px 0 6px 0;padding-bottom:3px;border-bottom:1.5px solid #E8833A}' +
  'table{border-collapse:collapse;width:100%}' +
  '.tl td{border:1px solid #D9DEE5;border-top:3px solid #1F7A4D;padding:6px 8px;vertical-align:top;width:25%}' +
  '.tl .l{font-size:7pt;color:#6B7280}.tl .v{font-size:13.5pt;font-weight:bold;color:#1B2A4A;margin:2px 0}.tl .s{font-size:6.8pt;color:#6B7280}' +
  '.dt th{background:#1B2A4A;color:#fff;font-size:7.6pt;padding:4px 5px;text-align:left;border:1px solid #1B2A4A}' +
  '.dt td{font-size:7.8pt;padding:3px 5px;border:1px solid #D9DEE5}.dt .r{text-align:right}' +
  '.dt tr.z td{background:#F3F5F8}.dt tr.tot td{background:#E7F2EC;font-weight:bold}' +
  '.nt{font-size:7pt;color:#6B7280;font-style:italic;margin-top:4px}' +
  '.ch{border:1px solid #E3E7ED;padding:8px 6px 4px 6px}.ch td{text-align:center;padding:0 1px}' +
  '.ft{margin-top:14px;padding-top:5px;border-top:1px solid #D9DEE5;font-size:7pt;color:#6B7280}' +
  '.pb{page-break-before:always}';

// Logo kop (opsional): gambar dari Google Drive, diubah menjadi data base64 agar ikut tercetak di PDF
let RK_LOGO_C = null;
function rkLogo_() {
  if (RK_LOGO_C !== null) return RK_LOGO_C;
  RK_LOGO_C = '';
  const id = String(PENGATURAN.LOGO_FILE_ID || '').trim();
  if (!id) return '';
  try {
    const b = DriveApp.getFileById(id).getBlob();
    RK_LOGO_C = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
  } catch (err) {}
  return RK_LOGO_C;
}
function rkHead_(judul, sub) {
  const usaha = String(PENGATURAN.NAMA_USAHA || '').trim(), logo = rkLogo_();
  return '<div class="hd"><table><tr><td>' +
    (usaha ? '<div class="co">' + rkEsc_(usaha) + '</div>' : '') +
    '<div class="tt">' + rkEsc_(judul) + '</div><div class="st">' + rkEsc_(sub) + '</div></td>' +
    (logo ? '<td style="text-align:right;width:110px"><img src="' + logo + '" style="height:46px;max-width:110px"></td>' : '') +
    '</tr></table></div>';
}
function rkTiles_(items) {
  return '<table class="tl"><tr>' + items.map(function (x) {
    return '<td><div class="l">' + x[0] + '</div><div class="v">' + x[1] + '</div><div class="s">' + (x[2] || '&nbsp;') + '</div></td>';
  }).join('') + '</tr></table>';
}
// header: [[judul, kanan?]], rows: array of array; opsi.tot = baris terakhir total
function rkTable_(header, rows, widths, opsi) {
  opsi = opsi || {};
  let h = '<table class="dt"><tr>' + header.map(function (x, i) {
    return '<th' + (widths ? ' style="width:' + widths[i] + '%;' + (x[1] ? 'text-align:right' : '') + '"' : (x[1] ? ' style="text-align:right"' : '')) + '>' + x[0] + '</th>';
  }).join('') + '</tr>';
  rows.forEach(function (r, ri) {
    const cls = opsi.tot && ri === rows.length - 1 ? 'tot' : (ri % 2 ? 'z' : '');
    h += '<tr' + (cls ? ' class="' + cls + '"' : '') + '>' + r.map(function (c, i) {
      const bg = opsi.bg && opsi.bg[ri] && opsi.bg[ri][i] ? ' style="background:' + opsi.bg[ri][i] + '"' : '';
      return '<td' + (header[i][1] ? ' class="r"' : '') + bg + '>' + c + '</td>';
    }).join('') + '</tr>';
  });
  return h + '</table>';
}
// Grafik batang sederhana (aman untuk konversi PDF Apps Script)
function rkBars_(labels, values, opsi) {
  opsi = opsi || {};
  const H = opsi.h || 120, max = Math.max.apply(null, values.concat([1])), showAll = labels.length <= 16;
  const top = values.indexOf(max);
  let a = '<div class="ch"><table><tr>';
  values.forEach(function (v, i) {
    const px = v ? Math.max(2, Math.round(v / max * H)) : 0, col = opsi.hl === i ? '#E8833A' : (opsi.col || '#1B2A4A');
    const lab = v && (showAll || i === top) ? (opsi.fmt ? opsi.fmt(v) : rkNum_(v)) : (v ? '' : (opsi.empty || ''));
    a += '<td style="vertical-align:bottom;height:' + (H + 14) + 'px">' +
      '<div style="font-size:6.4pt;color:' + (v ? '#4B5563' : '#9CA3AF') + ';margin-bottom:1px">' + lab + '</div>' +
      (px ? '<div style="height:' + px + 'px;background:' + col + ';width:62%;margin:0 auto"></div>' : '') + '</td>';
  });
  a += '</tr><tr>';
  labels.forEach(function (l) { a += '<td style="border-top:1px solid #B8C1CC;font-size:6.8pt;color:#6B7280;padding-top:2px">' + l + '</td>'; });
  return a + '</tr></table>' + (opsi.cap ? '<div class="nt" style="text-align:center;font-style:normal">' + opsi.cap + '</div>' : '') + '</div>';
}
function rkHeat_(v, max) { // putih → hijau perusahaan
  const a = 0.12 + 0.6 * v / max, c = [31, 122, 77];
  return '#' + c.map(function (x) { return Math.round(255 - (255 - x) * a).toString(16).padStart(2, '0'); }).join('');
}
function rkFoot_(info) {
  return '<div class="ft">Dicetak ' + rkNow_() + ' dari Aplikasi A (Sheet1 dan Rebagging_Log). ' + info + ' Rahasia internal.</div>';
}
function rkPdf_(html, nama, folder) {
  const blob = HtmlService.createHtmlOutput('<html><head><meta charset="utf-8"><style>' + RK_CSS + '</style></head><body>' + html + '</body></html>')
    .getBlob().getAs('application/pdf').setName(nama + '.pdf');
  const old = folder.getFilesByName(nama + '.pdf');
  while (old.hasNext()) old.next().setTrashed(true); // cetak ulang = file lama diganti
  return folder.createFile(blob);
}

// Ringkasan produksi & QC per produk (berdasarkan tanggal produksi)
function rkProdQc_(rows) {
  const m = {};
  rows.forEach(function (r) {
    const k = key_(r.produk), o = m[k] || (m[k] = { p: r.produk, n: 0, q: 0, pass: 0, rej: 0, wait: 0 });
    o.n++; o.q += r.qtt;
    if (r.qc === 'pass') o.pass += r.qtt; else if (r.qc === 'reject') o.rej += r.qtt; else o.wait += r.qtt;
  });
  return Object.keys(m).map(function (k) { return m[k]; }).sort(function (a, b) { return b.q - a.q; });
}
function rkStok_(D) { // stok siap rebagging saat dicetak
  const m = {};
  D.d.rows.filter(function (r) { return r.qc === 'pass' && r.sisa > 0; }).forEach(function (r) {
    const k = key_(r.produk), o = m[k] || (m[k] = { p: r.produk, n: 0, s: 0, old: r.tanggal });
    o.n++; o.s += r.sisa; if (r.tanggal < o.old) o.old = r.tanggal;
  });
  return Object.keys(m).map(function (k) { return m[k]; }).sort(function (a, b) { return b.s - a.s; });
}
function rkStokHtml_(D) {
  const st = rkStok_(D), wait = D.d.rows.filter(function (r) { return r.qc === 'on process'; });
  if (!st.length && !wait.length) return '<p class="nt">Tidak ada stok QC pass yang belum di-rebagging.</p>';
  const rows = st.map(function (o) { return [rkEsc_(o.p), String(o.n), rkNum_(o.s), rkTgl_(o.old)]; });
  rows.push(['<b>Total</b>', String(rkSum_(st, function (o) { return o.n; })), rkNum_(rkSum_(st, function (o) { return o.s; })), '']);
  return rkTable_([['Produk'], ['Batch', 1], ['Sisa (Kg)', 1], ['Batch tertua (tgl produksi)', 1]], rows, [40, 14, 20, 26], { tot: 1 }) +
    '<div class="nt">Posisi saat dicetak. Batch menunggu QC: ' + wait.length + ' batch, ' + rkNum_(rkSum_(wait, function (r) { return r.qtt; })) + ' Kg.</div>';
}

// ---------- Rekap bulanan ----------
function rkBulanan_(D, ym) {
  const yr = Number(ym.slice(0, 4)), mo = Number(ym.slice(5, 7)), nmB = RK_BLN[mo - 1];
  const last = new Date(yr, mo, 0).getDate();
  const rs = D.log.filter(function (x) { return x.t.slice(0, 7) === ym; });
  const prevYm = mo === 1 ? (yr - 1) + '-12' : yr + '-' + String(mo - 1).padStart(2, '0');
  const pv = D.log.filter(function (x) { return x.t.slice(0, 7) === prevYm; });
  const prod = D.d.rows.filter(function (r) { return r.tanggal.slice(0, 7) === ym; });
  const B = rkSum_(rs, function (x) { return x.b; }), Hh = rkSum_(rs, function (x) { return x.h; }), L = B - Hh;
  const pB = rkSum_(pv, function (x) { return x.b; }), pH = rkSum_(pv, function (x) { return x.h; });
  const days = Object.keys(rs.reduce(function (m, x) { m[x.t] = 1; return m; }, {})).sort();
  const P = rkProdQc_(prod), Q = rkSum_(P, function (o) { return o.q; });
  const pass = rkSum_(P, function (o) { return o.pass; }), rej = rkSum_(P, function (o) { return o.rej; }), wait = rkSum_(P, function (o) { return o.wait; });
  const crh = rkSum_(prod.filter(function (r) { return isCrh_(r.sl); }), function (r) { return r.qtt; });
  const pp = rkByProd_(rs, function (x) { return x.b; }, function (x) { return x.h; });
  const chg = pH ? (Hh - pH) / pH * 100 : null;

  let h = rkHead_('Rekap Bulanan Gudang', nmB + ' ' + yr + '  ·  1–' + last + ' ' + nmB + ' ' + yr);
  h += '<h2>Ringkasan</h2>' + rkTiles_([
    ['Masuk gudang (produksi)', rkNum_(Q) + ' Kg', prod.length + ' batch' + (crh ? ' · curah ' + rkNum_(crh) + ' Kg' : '')],
    ['QC pass', rkNum_(pass) + ' Kg', rkPct_(pass, Q) + ' · reject ' + rkNum_(rej) + ' Kg'],
    ['Hasil rebagging (siap kirim)', rkNum_(Hh) + ' Kg', chg === null ? 'bahan ' + rkNum_(B) + ' Kg' : (chg >= 0 ? 'naik ' : 'turun ') + rkNum_(Math.abs(chg), 1) + '% dari ' + RK_BLN[(mo + 10) % 12]],
    ['Losses rebagging', rkNum_(L) + ' Kg', rkPct_(L, B) + ' dari bahan' + (pB ? ' (' + RK_BLN[(mo + 10) % 12] + ' ' + rkPct_(pB - pH, pB) + ')' : '')]]) +
    '<div style="height:5px"></div>' + rkTiles_([
    ['Hari kerja rebagging', days.length + ' hari', days.length ? 'rata-rata ' + rkNum_(Hh / days.length) + ' Kg/hari' : ''],
    ['Produk di-rebagging', pp.length + ' produk', pp.length ? 'terbesar: ' + rkEsc_(D.nm[pp[0].k]) : ''],
    ['Menunggu QC', rkNum_(wait) + ' Kg', 'dari produksi bulan ini'],
    ['Entri rebagging', rs.length + ' entri', 'di Rebagging_Log']]);

  h += '<h2>Hasil rebagging per hari kerja (Kg)</h2>';
  h += days.length ? rkBars_(days.map(function (t) { return String(Number(t.slice(8))); }), days.map(function (t) { return rkSum_(rs.filter(function (x) { return x.t === t; }), function (x) { return x.h; }); }),
    { fmt: function (v) { return rkNum_(v / 1000, 1); }, cap: 'Angka di atas batang dalam ton. Sumbu bawah: tanggal ' + nmB + '.' }) : '<p class="nt">Tidak ada rebagging di bulan ini.</p>';

  h += '<h2>Rebagging per produk</h2>';
  if (pp.length) {
    const rows = pp.map(function (o) { return [rkEsc_(D.nm[o.k]), String(Object.keys(o.days).length), rkNum_(o.b), rkNum_(o.h), rkNum_(o.b - o.h), rkPct_(o.b - o.h, o.b), rkPct_(o.h, Hh)]; });
    rows.push(['<b>Total</b>', String(days.length), rkNum_(B), rkNum_(Hh), rkNum_(L), rkPct_(L, B), '100%']);
    h += rkTable_([['Produk'], ['Hari', 1], ['Bahan (Kg)', 1], ['Hasil (Kg)', 1], ['Losses (Kg)', 1], ['Losses %', 1], ['Porsi hasil', 1]], rows, [26, 8, 14, 14, 13, 12, 13], { tot: 1 });
  }
  h += '<h2>Produksi &amp; hasil QC (berdasarkan tanggal produksi)</h2>';
  if (P.length) {
    const rows = P.map(function (o) { return [rkEsc_(o.p), String(o.n), rkNum_(o.q), rkNum_(o.pass), rkNum_(o.rej), rkNum_(o.wait)]; });
    rows.push(['<b>Total</b>', String(prod.length), rkNum_(Q), rkNum_(pass), rkNum_(rej), rkNum_(wait)]);
    h += rkTable_([['Produk'], ['Batch', 1], ['Qtt (Kg)', 1], ['QC pass', 1], ['Reject', 1], ['Menunggu QC', 1]], rows, [30, 10, 15, 15, 15, 15], { tot: 1 }) +
      '<div class="nt">Status QC sesuai posisi saat rekap dicetak.</div>';
  } else h += '<p class="nt">Tidak ada produksi tercatat di bulan ini.</p>';

  h += '<div class="pb"></div>' + rkHead_('Rekap Bulanan Gudang', nmB + ' ' + yr + '  ·  rincian');
  h += '<h2>Rincian rebagging harian</h2>';
  if (rs.length) {
    const rows = [];
    days.forEach(function (t) {
      const dd = new Date(Number(t.slice(0, 4)), Number(t.slice(5, 7)) - 1, Number(t.slice(8)));
      const agg = rkByProd_(rs.filter(function (x) { return x.t === t; }), function (x) { return x.b; }, function (x) { return x.h; });
      agg.sort(function (a, b) { return D.nm[a.k].localeCompare(D.nm[b.k]); }).forEach(function (o, i) {
        rows.push([i ? '' : RK_HARI[dd.getDay()] + ', ' + Number(t.slice(8)) + ' ' + RK_B3[mo - 1], rkEsc_(D.nm[o.k]), rkNum_(o.b), rkNum_(o.h), rkNum_(o.b - o.h), rkPct_(o.b - o.h, o.b)]);
      });
    });
    rows.push(['<b>Total</b>', '', rkNum_(B), rkNum_(Hh), rkNum_(L), rkPct_(L, B)]);
    h += rkTable_([['Tanggal'], ['Produk'], ['Bahan (Kg)', 1], ['Hasil (Kg)', 1], ['Losses (Kg)', 1], ['Losses %', 1]], rows, [20, 26, 15, 15, 13, 11], { tot: 1 });
  } else h += '<p class="nt">Tidak ada rebagging di bulan ini.</p>';
  h += '<h2>Stok QC pass yang belum di-rebagging</h2>' + rkStokHtml_(D);
  h += rkFoot_('Losses = Bahan − Hasil.');
  return { html: h, nama: 'Rekap Bulanan ' + nmB + ' ' + yr };
}

// ---------- Rekap tahunan ----------
function rkTahunan_(D, yr) {
  const today = rkToday_(), cy = Number(today.slice(0, 4));
  const lastMo = yr < cy ? 12 : Number(today.slice(5, 7)), Y = String(yr);
  const rs = D.log.filter(function (x) { return x.t.slice(0, 4) === Y && Number(x.t.slice(5, 7)) <= lastMo; });
  const prod = D.d.rows.filter(function (r) { return r.tanggal.slice(0, 4) === Y; });
  const B = rkSum_(rs, function (x) { return x.b; }), Hh = rkSum_(rs, function (x) { return x.h; }), L = B - Hh;
  const days = {}; rs.forEach(function (x) { days[x.t] = 1; });
  const mons = []; for (let m = 1; m <= lastMo; m++) mons.push(m);
  const M = mons.map(function (m) {
    const ym = Y + '-' + String(m).padStart(2, '0'), l = rs.filter(function (x) { return x.t.slice(0, 7) === ym; });
    const p = prod.filter(function (r) { return r.tanggal.slice(0, 7) === ym; }), dd = {};
    l.forEach(function (x) { dd[x.t] = 1; });
    return { m: m, b: rkSum_(l, function (x) { return x.b; }), h: rkSum_(l, function (x) { return x.h; }), d: Object.keys(dd).length,
      q: rkSum_(p, function (r) { return r.qtt; }), pass: rkSum_(p, function (r) { return r.qc === 'pass' ? r.qtt : 0; }),
      rej: rkSum_(p, function (r) { return r.qc === 'reject' ? r.qtt : 0; }), np: p.length };
  });
  const act = M.filter(function (o) { return o.b > 0; }), full = act.filter(function (o) { return o.d > 3; });
  const best = act.length ? act.reduce(function (a, b) { return b.h > a.h ? b : a; }) : null;
  const lo = full.length ? full.reduce(function (a, b) { return (b.b - b.h) / b.b < (a.b - a.h) / a.b ? b : a; }) : null;
  const hi = full.length ? full.reduce(function (a, b) { return (b.b - b.h) / b.b > (a.b - a.h) / a.b ? b : a; }) : null;
  const pp = rkByProd_(rs, function (x) { return x.b; }, function (x) { return x.h; });
  const Q = rkSum_(prod, function (r) { return r.qtt; }), pass = rkSum_(M, function (o) { return o.pass; }), rej = rkSum_(M, function (o) { return o.rej; });
  const sub = 'Tahun ' + Y + '  ·  ' + (yr === cy ? 'Januari – ' + rkTgl_(today) + ' (sementara)' : 'Januari – Desember ' + Y);

  let h = rkHead_('Rekap Tahunan Gudang', sub);
  h += '<h2>Ringkasan</h2>' + rkTiles_([
    ['Bahan di-rebagging', rkTon_(B), rkNum_(B) + ' Kg'],
    ['Hasil siap kirim', rkTon_(Hh), rkNum_(Hh) + ' Kg'],
    ['Losses', rkNum_(L) + ' Kg', rkPct_(L, B) + ' dari bahan'],
    ['Hari kerja rebagging', Object.keys(days).length + ' hari', rs.length + ' entri']]) +
    '<div style="height:5px"></div>' + rkTiles_([
    ['Bulan tertinggi', best ? RK_BLN[best.m - 1] : '–', best ? rkTon_(best.h) + ' hasil' : ''],
    ['Rata-rata per bulan', full.length ? rkTon_(rkSum_(full, function (o) { return o.h; }) / full.length) : '–', 'dari ' + full.length + ' bulan dengan data penuh'],
    ['Losses terendah / tertinggi', lo ? RK_B3[lo.m - 1] + ' / ' + RK_B3[hi.m - 1] : '–', lo ? rkPct_(lo.b - lo.h, lo.b) + ' / ' + rkPct_(hi.b - hi.h, hi.b) : ''],
    ['Produksi masuk gudang', rkTon_(Q), prod.length + ' batch · QC pass ' + rkPct_(pass, Q)]]);
  h += '<h2>Hasil rebagging per bulan (ton)</h2>' + rkBars_(mons.map(function (m) { return RK_B3[m - 1]; }), M.map(function (o) { return o.h; }),
    { h: 125, fmt: function (v) { return rkNum_(v / 1000, 0); }, empty: '–', hl: best ? best.m - 1 : -1, cap: 'Batang oranye = bulan tertinggi. Tanda – = tidak ada data.' });
  h += '<h2>Losses per bulan (% dari bahan)</h2>' + rkBars_(act.map(function (o) { return RK_B3[o.m - 1]; }), act.map(function (o) { return (o.b - o.h) / o.b * 100; }),
    { h: 70, col: '#9AA7BA', hl: hi ? act.indexOf(hi) : -1, fmt: function (v) { return rkNum_(v, 2) + '%'; }, cap: 'Rata-rata setahun ' + rkPct_(L, B) + '. Batang oranye = losses tertinggi (bulan dengan data penuh).' });

  h += '<div class="pb"></div>' + rkHead_('Rekap Tahunan Gudang', sub);
  h += '<h2>Rekap per bulan</h2>';
  const rows = M.map(function (o) {
    return o.b || o.q ? [RK_BLN[o.m - 1], o.np ? rkNum_(o.q) : '–', o.np ? rkNum_(o.pass) : '–', o.np ? rkNum_(o.rej) : '–', String(o.d || '–'), o.b ? rkNum_(o.b) : '–', o.b ? rkNum_(o.h) : '–', o.b ? rkPct_(o.b - o.h, o.b) : '–']
      : [RK_BLN[o.m - 1], '–', '–', '–', '–', '–', '–', '–'];
  });
  rows.push(['<b>Total</b>', rkNum_(Q), rkNum_(pass), rkNum_(rej), String(Object.keys(days).length), rkNum_(B), rkNum_(Hh), rkPct_(L, B)]);
  h += rkTable_([['Bulan'], ['Produksi (Kg)', 1], ['QC pass', 1], ['Reject', 1], ['Hari rebag', 1], ['Bahan (Kg)', 1], ['Hasil (Kg)', 1], ['Losses %', 1]], rows, [14, 14, 13, 11, 9, 14, 14, 11], { tot: 1 });
  h += '<div class="nt">Produksi, QC pass, dan reject dikelompokkan menurut tanggal produksi; rebagging menurut tanggal rebagging.</div>';
  h += '<h2>10 produk dengan hasil rebagging terbesar</h2>';
  const top = pp.slice(0, 10);
  if (top.length) {
    const r2 = top.map(function (o, i) { return [String(i + 1), rkEsc_(D.nm[o.k]), String(Object.keys(o.days).length), rkNum_(o.b), rkNum_(o.h), rkPct_(o.b - o.h, o.b), rkPct_(o.h, Hh)]; });
    const rest = pp.slice(10);
    if (rest.length) {
      const rb = rkSum_(rest, function (o) { return o.b; }), rh = rkSum_(rest, function (o) { return o.h; });
      r2.push(['', 'Produk lain (' + rest.length + ')', '', rkNum_(rb), rkNum_(rh), rkPct_(rb - rh, rb), rkPct_(rh, Hh)]);
    }
    h += rkTable_([['No'], ['Produk'], ['Hari', 1], ['Bahan (Kg)', 1], ['Hasil (Kg)', 1], ['Losses %', 1], ['Porsi hasil', 1]], r2, [6, 28, 9, 16, 16, 12, 13]);
  }

  h += '<div class="pb"></div>' + rkHead_('Rekap Tahunan Gudang', sub);
  h += '<h2>Pola produk per bulan – hasil rebagging (ton)</h2>';
  const show = mons.filter(function (m) { return M[m - 1].b > 0; });
  if (show.length) {
    const t15 = pp.slice(0, 15), grid = {}; let mx = 1;
    rs.forEach(function (x) { const g = grid[x.k] || (grid[x.k] = {}); const m = Number(x.t.slice(5, 7)); g[m] = (g[m] || 0) + x.h; });
    t15.forEach(function (o) { show.forEach(function (m) { mx = Math.max(mx, (grid[o.k] || {})[m] || 0); }); });
    const bg = [], r3 = t15.map(function (o) {
      const b = [null];
      const r = [rkEsc_(D.nm[o.k])].concat(show.map(function (m) { const v = (grid[o.k] || {})[m] || 0; b.push(v ? rkHeat_(v, mx) : null); return v ? rkNum_(v / 1000, 1) : '·'; }));
      r.push('<b>' + rkNum_(o.h / 1000, 1) + '</b>'); b.push(null); bg.push(b); return r;
    });
    const w = Math.floor(68 / show.length);
    h += rkTable_([['Produk']].concat(show.map(function (m) { return [RK_B3[m - 1], 1]; })).concat([['Total', 1]]), r3,
      [20].concat(show.map(function () { return w; })).concat([12]), { bg: bg });
    h += '<div class="nt">Hijau makin pekat = hasil makin besar. Ditampilkan 15 produk terbesar.</div>';
  }
  h += '<h2>Stok QC pass yang belum di-rebagging</h2>' + rkStokHtml_(D);
  const first = rs.length ? rs.reduce(function (a, x) { return x.t < a ? x.t : a; }, '9999') : '';
  h += rkFoot_((first && first.slice(5) > '01-01' ? 'Data rebagging tahun ini tercatat mulai ' + rkTgl_(first) + '. ' : '') + 'Termasuk riwayat hasil impor.');
  return { html: h, nama: 'Rekap Tahunan ' + Y + (yr === cy ? ' (s.d. ' + RK_BLN[lastMo - 1] + ')' : '') };
}

// Dipanggil aplikasi: jenis 'bulan' (periode 'yyyy-mm') atau 'tahun' (periode 'yyyy')
function cetakRekap(p) {
  p = p || {};
  const D = rkData_(), folder = rkFolder_('Rekap ' + rkApp_());
  let r;
  if (p.jenis === 'bulan') {
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(p.periode || '')) throw new Error('Pilih bulan rekap');
    if (p.periode > rkToday_().slice(0, 7)) throw new Error('Bulan belum berjalan');
    r = rkBulanan_(D, p.periode);
  } else if (p.jenis === 'tahun') {
    const y = Number(p.periode);
    if (!(y >= 2000 && y <= Number(rkToday_().slice(0, 4)))) throw new Error('Pilih tahun rekap');
    r = rkTahunan_(D, y);
  } else throw new Error('Jenis rekap tidak dikenal');
  const f = rkPdf_(r.html, r.nama, folder);
  log_('Cetak Rekap', r.nama, 'PDF disimpan di folder Rekap ' + rkApp_(), p.dev);
  return { nama: f.getName(), url: f.getUrl() };
}

// ---------- Reset tahunan ----------
// ---------- Kedatangan bahan baku: dihapus bila semua tiernya sudah ditandai dikerjakan ----------
function kdPlan_(yr) {
  const Y = String(yr), d = kdRead_(ss_()), out = { hapus: [], tier: 0, total: d.K.length, belum: 0 };
  const per = {};
  d.T.forEach(function (t) { (per[t[0]] = per[t[0]] || []).push(t); });
  d.K.forEach(function (k) {
    if (k.tanggal.slice(0, 4) > Y) return;
    const ts = per[k.id] || [];
    if (ts.length && ts.every(function (t) { return t[5]; })) { out.hapus.push(k.id); out.tier += ts.length; }
    else out.belum++;
  });
  return out;
}
function rsPlan_(D, yr) {
  const Y = String(yr), end = Y + '-12-31', bk = function (t, sl, k) { return t + '|' + sl + '|' + k; };
  const last = {};
  D.log.forEach(function (x) { const k = bk(x.tp, x.sl, x.k); if (!last[k] || x.t > last[k]) last[k] = x.t; });
  const del = {}, s = { sel: 0, selKg: 0, rej: 0, rejKg: 0, nanti: 0, wait: 0, open: 0, openKg: 0 };
  D.d.rows.forEach(function (r) {
    if (r.tanggal.slice(0, 4) > Y) return;
    const k = bk(r.tanggal, r.sl, key_(r.produk));
    if (r.qc === 'reject') { del[k] = r.row; s.rej++; s.rejKg += r.qtt; }
    else if (r.qc === 'pass' && r.sisa === 0) {
      if ((last[k] || '') > end) s.nanti++; // selesai di tahun berikutnya: tetap disimpan
      else { del[k] = r.row; s.sel++; s.selKg += r.qtt; }
    } else if (r.qc === 'pass') { s.open++; s.openKg += r.sisa; }
    else s.wait++;
  });
  const live = {}; D.d.rows.forEach(function (r) { live[bk(r.tanggal, r.sl, key_(r.produk))] = 1; });
  const delLog = [];
  D.log.forEach(function (x) {
    const k = bk(x.tp, x.sl, x.k);
    if (del[k]) delLog.push(x.i); // catatan milik batch yang dihapus
    else if (!live[k] && x.t.slice(0, 4) <= Y) delLog.push(x.i); // riwayat impor (HIST) / batch yang sudah tidak ada
  });
  const rows = Object.keys(del).map(function (k) { return del[k]; });
  s.log = delLog.length;
  s.logB = rkSum_(D.log.filter(function (x) { return delLog.indexOf(x.i) >= 0; }), function (x) { return x.b; });
  s.sisaBaris = D.d.rows.length - rows.length;
  return { rows: rows, logIdx: delLog, s: s };
}
function rsCheck_(yr) {
  const cy = Number(rkToday_().slice(0, 4)), done = PropertiesService.getScriptProperties().getProperty('RESET_' + yr);
  if (done) return 'Data ' + yr + ' sudah pernah direset (' + done + '). Reset hanya sekali per tahun.';
  if (yr >= cy) return 'Reset ' + yr + ' baru bisa dilakukan mulai 1 Januari ' + (yr + 1) + '.';
  return '';
}
function previewReset(p) {
  const yr = Number(p && p.tahun);
  if (!(yr >= 2000)) throw new Error('Pilih tahun');
  const D = rkData_(), plan = rsPlan_(D, yr), kd = kdPlan_(yr);
  return { tahun: yr, s: plan.s, hapus: plan.rows.length, blok: rsCheck_(yr), kd: { hapus: kd.hapus.length, tier: kd.tier, belum: kd.belum } };
}
function resetTahunan(p) {
  const yr = Number(p && p.tahun);
  if (!(yr >= 2000)) throw new Error('Pilih tahun');
  if (String(p.konfirmasi || '').trim().toUpperCase() !== 'RESET ' + yr) throw new Error('Ketik RESET ' + yr + ' untuk konfirmasi');
  const blok = rsCheck_(yr);
  if (blok) throw new Error(blok);
  return lock_(function () {
    const D = rkData_(), plan = rsPlan_(D, yr), kd = kdPlan_(yr), ss = D.ss, arsip = rkFolder_('Arsip ' + rkApp_()), tgl = rkNow_();
    // 1. salinan utuh spreadsheet + rekap tahunan sebelum ada yang dihapus
    const copy = DriveApp.getFileById(ssId_()).makeCopy('Arsip ' + rkApp_() + ' ' + yr + ' (sebelum reset ' + tgl.replace(/\//g, '-') + ')', arsip);
    const rk = rkTahunan_(D, yr), pdf = rkPdf_(rk.html, rk.nama + ' (arsip)', arsip);
    // 2. Sheet1: tulis ulang hanya baris yang disimpan
    const sh = D.d.sh, hr = D.d.hr, lr = sh.getLastRow(), del = {};
    plan.rows.forEach(function (r) { del[r] = 1; });
    if (lr > hr) {
      const rg = sh.getRange(hr + 1, 1, lr - hr, 8), vals = rg.getValues(), disp = rg.getDisplayValues();
      // Shift/Line & Produk diambil sebagai teks tampilan agar "1/3" tidak berubah menjadi tanggal
      const keep = [];
      vals.forEach(function (v, i) {
        if (del[hr + 1 + i] || (v[0] === '' && v[2] === '')) return;
        keep.push([v[0], disp[i][1], disp[i][2]].concat(v.slice(3)));
      });
      rg.clearContent();
      if (keep.length) {
        try { sh.getRange(hr + 1, 1, keep.length, 1).setNumberFormat('dd/MM/yyyy'); } catch (e) {}
        try { sh.getRange(hr + 1, 2, keep.length, 2).setNumberFormat('@'); } catch (e) {}
        sh.getRange(hr + 1, 1, keep.length, 8).setValues(keep);
      }
    }
    // 3. Rebagging_Log: buang catatan batch yang dihapus dan riwayat impor tahun itu
    const lg = ss.getSheetByName(RLOG);
    if (lg && lg.getLastRow() > 1 && plan.logIdx.length) {
      const n = lg.getLastRow() - 1, rg = lg.getRange(2, 1, n, 11), vals = rg.getValues(), disp = rg.getDisplayValues(), dl = {};
      plan.logIdx.forEach(function (i) { dl[i] = 1; });
      const keep = [];
      vals.forEach(function (v, i) { if (!dl[i]) keep.push([v[0], disp[i][1], disp[i][2], disp[i][3]].concat(v.slice(4))); });
      rg.clearContent();
      if (keep.length) {
        lg.getRange(2, 2, keep.length, 3).setNumberFormat('@');
        lg.getRange(2, 1, keep.length, 11).setValues(keep);
      }
    }
    // 4. Kedatangan bahan baku yang semua tiernya sudah ditandai dikerjakan: baris Kedatangan dan Tier-nya dihapus
    if (kd.hapus.length) {
      const k = kdRead_(ss), del = {};
      kd.hapus.forEach(function (id) { del[id] = 1; });
      k.K.filter(function (x) { return del[x.id]; }).map(function (x) { return x.row; }).sort(function (a, b) { return b - a; })
        .forEach(function (r) { k.s.k.deleteRow(r); });
      kdWriteT_(k.s.t, k.n, k.T.filter(function (t) { return !del[t[0]]; }));
    }
    PropertiesService.getScriptProperties().setProperty('RESET_' + yr, tgl + ' oleh ' + String(p.dev || 'Tidak diketahui').slice(0, 60));
    log_('Reset Tahunan', 'Data ' + yr, plan.rows.length + ' batch (' + plan.s.sel + ' selesai, ' + plan.s.rej + ' reject) dan ' + plan.logIdx.length +
      ' catatan rebagging dihapus, ' + kd.hapus.length + ' kedatangan bahan baku (' + kd.tier + ' tier) dihapus. Arsip: ' + copy.getName(), p.dev);
    return { batch: plan.rows.length, log: plan.logIdx.length, kd: kd.hapus.length, tier: kd.tier, sisa: plan.s.sisaBaris, arsip: copy.getUrl(), arsipNama: copy.getName(), pdf: pdf.getUrl(), folder: arsip.getUrl() };
  });
}

// Uji dari editor Apps Script: membuat rekap bulan lalu dan tahun berjalan ke folder Rekap <nama aplikasi>.
function ujiRekap() {
  const t = rkToday_(), y = Number(t.slice(0, 4)), m = Number(t.slice(5, 7));
  const pm = m === 1 ? (y - 1) + '-12' : y + '-' + String(m - 1).padStart(2, '0');
  Logger.log(cetakRekap({ jenis: 'bulan', periode: pm, dev: 'Editor' }));
  Logger.log(cetakRekap({ jenis: 'tahun', periode: String(y), dev: 'Editor' }));
}
