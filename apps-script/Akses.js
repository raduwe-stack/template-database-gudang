/** Akses perangkat – Template Database Gudang (Versi 1.0)
 *  - Tanpa token: siapa pun yang membuka link aplikasi wajib mendaftarkan perangkat (browser) dengan nama yang unik.
 *    Nama dianggap sama jika hanya beda spasi atau huruf besar/kecil ("Budi HP" = "budi   hp" = "BudiHP").
 *  - Perangkat PERTAMA yang mendaftar (saat belum ada master) otomatis menjadi MASTER.
 *  - Perangkat baru berikutnya mengikuti pengaturan master (menu Histori → Perangkat):
 *      MENUNGGU = harus disetujui master dulu (bawaan), LIHAT = langsung bisa melihat data.
 *  - Sheet "Perangkat": daftar perangkat. Kolom Peran (MASTER/USER), Izin Edit (YA/TIDAK), Blokir (YA/TIDAK/MENUNGGU)
 *    bisa diubah langsung di sheet atau dari aplikasi di perangkat master.
 *  - Sheet "Akses": catatan perangkat NON-master (buka aplikasi, tambah/edit/hapus data, percobaan yang ditolak). */
const DEV_SH = 'Perangkat';
const AKS_SH = 'Akses';
const DEV_HDR = ['ID Perangkat', 'Nama', 'Jenis', 'Peran', 'Izin Edit', 'Blokir', 'Pertama', 'Terakhir', 'Jumlah Buka'];
const AKS_HDR = ['Waktu', 'Nama', 'Jenis', 'ID Perangkat', 'Aksi', 'Data'];
// fungsi yang menambah/mengubah/menghapus data: butuh master atau izin edit
const FN_TULIS = { saveTransaction: 1, updateRow: 1, deleteRow: 1, saveRebagging: 1, deleteRebag: 1,
  saveKedatangan: 1, saveBerat: 1, saveDikerjakan: 1, deleteKedatangan: 1, setStatusKd: 1 };
// fungsi khusus perangkat master
const FN_MASTER = { previewReset: 1, resetTahunan: 1, getAkses: 1, getPerangkat: 1, setPerangkat: 1, getSetelan: 1, setSetelan: 1 };
const FN_NAMA = { saveTransaction: 'Simpan data produksi/QC', updateRow: 'Edit data', deleteRow: 'Hapus data',
  saveRebagging: 'Simpan rebagging', deleteRebag: 'Hapus rebagging', saveKedatangan: 'Simpan kedatangan',
  saveBerat: 'Simpan berat tier', saveDikerjakan: 'Tandai tier dikerjakan', deleteKedatangan: 'Hapus kedatangan', setStatusKd: 'Ubah status kedatangan' };

let ME = null; // perangkat yang sedang memanggil API

function namaRapi_(s) { return String(s || '').trim().replace(/\s+/g, ' ').replace(/^[=+\-@]+\s*/, ''); }
function namaKey_(s) { return String(s || '').toLowerCase().replace(/\s+/g, ''); }
function tunggu_(v) { return /^menunggu$/i.test(String(v).trim()); }
function ya_(v) { return /^(ya|y|yes|true|1)$/i.test(String(v).trim()); }
function aman_(x) { x = String(x === undefined || x === null ? '' : x); return /^[=+\-@]/.test(x) ? '→ ' + x : x; }
function waktu_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss'); }
function didRapi_(s) { s = String(s || '').replace(/[^A-Za-z0-9]/g, ''); return s.length >= 8 ? s.slice(0, 40) : ''; }
function jenisRapi_(s) { return String(s || '').replace(/[\r\n\t]/g, ' ').slice(0, 60).trim(); }
function urut_(t) { const m = String(t || '').match(/^(\d{2})\/(\d{2})\/(\d{4})\s*(.*)$/); return m ? m[3] + m[2] + m[1] + m[4] : ''; }
function devLabel_(d) { return String(d.nama + (d.jenis ? ' (' + d.jenis + ')' : '')).slice(0, 80); }

function devSheet_(ss) {
  let sh = ss.getSheetByName(DEV_SH);
  if (!sh) {
    sh = ss.insertSheet(DEV_SH);
    sh.getRange('A:H').setNumberFormat('@');
    sh.getRange(1, 1, 1, DEV_HDR.length).setValues([DEV_HDR]).setFontWeight('bold');
    sh.setFrozenRows(1);
    const n = sh.getMaxRows() - 1;
    sh.getRange(2, 4, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['MASTER', 'USER'], true).build());
    sh.getRange(2, 5, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['YA', 'TIDAK'], true).build());
    sh.getRange(2, 6, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['YA', 'TIDAK', 'MENUNGGU'], true).build());
  }
  return sh;
}
function aksSheet_(ss) {
  let sh = ss.getSheetByName(AKS_SH);
  if (!sh) {
    sh = ss.insertSheet(AKS_SH);
    sh.getRange('A:F').setNumberFormat('@');
    sh.getRange(1, 1, 1, AKS_HDR.length).setValues([AKS_HDR]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// Daftar perangkat (disimpan sementara 60 detik; dihapus otomatis saat sheet Perangkat diedit)
function devList_(ss) {
  const cc = CacheService.getScriptCache();
  try { const c = cc.get('devlist'); if (c) return JSON.parse(c); } catch (err) {}
  const sh = devSheet_(ss), n = sh.getLastRow() - 1, out = [];
  if (n > 0) sh.getRange(2, 1, n, DEV_HDR.length).getDisplayValues().forEach(function (v, i) {
    const id = String(v[0]).trim();
    if (!id) return;
    out.push({ row: i + 2, id: id, nama: String(v[1]).trim(), jenis: String(v[2]).trim(),
      master: String(v[3]).trim().toUpperCase() === 'MASTER', edit: ya_(v[4]), blokir: ya_(v[5]) || tunggu_(v[5]), tunggu: tunggu_(v[5]),
      pertama: v[6], terakhir: v[7], buka: Number(v[8]) || 0 });
  });
  try { cc.put('devlist', JSON.stringify(out), 60); } catch (err) {}
  return out;
}
function devClear_() { try { CacheService.getScriptCache().remove('devlist'); } catch (err) {} }
function devGet_(ss, did) { return devList_(ss).filter(function (d) { return d.id === did; })[0] || null; }
function meOut_() { return ME ? { nama: ME.nama, master: ME.master, edit: ME.master || ME.edit, blokir: ME.blokir, tunggu: !!ME.tunggu } : null; }

// Catatan akses (hanya perangkat non-master)
function aksesLog_(ss, d, aksi, data) {
  if (!d || d.master) return;
  try {
    const sh = aksSheet_(ss), rg = sh.getRange(sh.getLastRow() + 1, 1, 1, AKS_HDR.length);
    rg.setNumberFormat('@');
    rg.setValues([[waktu_(), aman_(d.nama), aman_(d.jenis), d.id, aman_(aksi), aman_(String(data || '').slice(0, 300))]]);
  } catch (err) {}
}
// dipanggil dari log_() setiap ada perubahan data
function aksesDariLog_(aksi, data) {
  if (ME && !ME.master) aksesLog_(ss_(), ME, aksi, data);
}

// Perbarui "Terakhir" (paling sering 10 menit sekali) dan catat "Buka aplikasi" (paling sering 30 menit sekali)
function devTouch_(ss, d, buka) {
  try {
    const cc = CacheService.getScriptCache(), kb = 'buka_' + d.id, kt = 'tc_' + d.id;
    const isBuka = buka && !cc.get(kb), isTouch = isBuka || !cc.get(kt);
    if (!isTouch) return;
    const sh = devSheet_(ss);
    if (String(sh.getRange(d.row, 1).getDisplayValue()).trim() !== d.id) { devClear_(); return; } // baris bergeser
    sh.getRange(d.row, 3).setValue(aman_(d.jenis));
    sh.getRange(d.row, 8).setValue(waktu_());
    if (isBuka) {
      d.buka = (Number(sh.getRange(d.row, 9).getValue()) || 0) + 1;
      sh.getRange(d.row, 9).setValue(d.buka);
      aksesLog_(ss, d, 'Buka aplikasi', '');
      cc.put(kb, '1', 1800);
    }
    cc.put(kt, '1', 600);
    devClear_();
  } catch (err) {}
}

// Pemeriksaan setiap panggilan API. Mengembalikan null jika boleh lanjut, atau objek error.
function aksesCek_(ss, b) {
  const did = didRapi_(b.did), jenis = jenisRapi_(b.jenis);
  ME = null;
  if (!did) return { ok: false, code: 'DAFTAR', error: 'Muat ulang aplikasi lalu isi nama perangkat.' };
  const d = devGet_(ss, did);
  if (!d) return { ok: false, code: 'DAFTAR', error: 'Perangkat ini belum terdaftar. Isi nama perangkat terlebih dahulu.' };
  if (jenis) d.jenis = jenis;
  ME = d;
  if (d.tunggu) return { ok: false, code: 'BLOKIR', error: 'Perangkat ini menunggu persetujuan perangkat master. Minta pemilik aplikasi menyetujuinya, lalu ketuk muat ulang.', me: meOut_() };
  if (d.blokir) {
    if (!CacheService.getScriptCache().get('blk_' + d.id)) { aksesLog_(ss, d, 'Ditolak: perangkat diblokir', ''); CacheService.getScriptCache().put('blk_' + d.id, '1', 1800); }
    return { ok: false, code: 'BLOKIR', error: 'Perangkat ini diblokir. Hubungi pemilik aplikasi.', me: meOut_() };
  }
  if (FN_MASTER[b.fn] && !d.master) return { ok: false, error: 'Fitur ini hanya bisa dibuka di perangkat master.', me: meOut_() };
  if (FN_TULIS[b.fn] && !d.master && !d.edit) {
    aksesLog_(ss, d, 'Ditolak: belum ada izin edit', FN_NAMA[b.fn] || b.fn);
    return { ok: false, error: 'Perangkat ini belum diizinkan menambah atau mengedit data. Minta izin ke perangkat master.', me: meOut_() };
  }
  devTouch_(ss, d, b.fn === 'getData');
  return null;
}

// Daftar perangkat baru atau ganti nama perangkat ini
function daftar_(ss, did, nama, jenis) {
  did = didRapi_(did);
  if (!did) throw new Error('Browser ini tidak bisa menyimpan data aplikasi. Matikan mode penyamaran/incognito lalu coba lagi.');
  const n = namaRapi_(nama), k = namaKey_(n);
  if (!n) throw new Error('Nama perangkat wajib diisi');
  if (n.length > 30) throw new Error('Nama perangkat maksimal 30 karakter');
  return lock_(function () {
    devClear_();
    const list = devList_(ss), sh = devSheet_(ss), now = waktu_();
    const lain = list.filter(function (x) { return x.id !== did && namaKey_(x.nama) === k; })[0];
    if (lain) throw new Error('Nama "' + lain.nama + '" sudah dipakai perangkat lain. Gunakan nama berbeda, misalnya "' + n + ' Laptop".');
    let d = list.filter(function (x) { return x.id === did; })[0];
    if (d) {
      if (d.tunggu) throw new Error('Perangkat ini menunggu persetujuan perangkat master.');
      if (d.blokir) throw new Error('Perangkat ini diblokir. Hubungi pemilik aplikasi.');
      if (d.nama !== n) {
        sh.getRange(d.row, 2).setValue(aman_(n));
        const lama = d.nama; d.nama = n; d.jenis = jenisRapi_(jenis) || d.jenis;
        aksesLog_(ss, d, 'Ganti nama perangkat', lama + ' → ' + n);
      }
    } else {
      // perangkat pertama (belum ada master) = MASTER; berikutnya mengikuti pengaturan perangkat baru
      const pertama = !list.some(function (x) { return x.master; }), tunggu = !pertama && baruMode_() === 'MENUNGGU';
      d = { id: did, nama: n, jenis: jenisRapi_(jenis), master: pertama, edit: pertama, blokir: tunggu, tunggu: tunggu };
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, 8).setNumberFormat('@');
      sh.getRange(row, 1, 1, DEV_HDR.length).setValues([[did, aman_(n), aman_(d.jenis), pertama ? 'MASTER' : 'USER', pertama ? 'YA' : 'TIDAK', tunggu ? 'MENUNGGU' : 'TIDAK', now, now, 0]]);
      if (pertama) logTo_(ss, 'Atur Perangkat', n, 'perangkat pertama, otomatis menjadi master', n);
      else aksesLog_(ss, d, tunggu ? 'Daftar perangkat baru (menunggu persetujuan)' : 'Daftar perangkat baru', '');
    }
    devClear_();
    ME = d;
    return meOut_();
  });
}

// ---------- Khusus perangkat master ----------
function getAkses() {
  const ss = ss_(), sh = ss.getSheetByName(AKS_SH);
  if (!sh || sh.getLastRow() < 2) return [];
  const master = {};
  devList_(ss).forEach(function (d) { if (d.master) master[d.id] = 1; });
  const n = Math.min(2000, sh.getLastRow() - 1), start = sh.getLastRow() - n + 1;
  return sh.getRange(start, 1, n, AKS_HDR.length).getDisplayValues().reverse()
    .filter(function (v) { return !master[String(v[3]).trim()]; })
    .map(function (v) { return { t: v[0], nama: v[1], jenis: v[2], id: v[3], aksi: v[4], data: v[5] }; });
}
function getPerangkat() {
  const list = devList_(ss_());
  return list.map(function (d) {
    return { id: d.id, nama: d.nama, jenis: d.jenis, master: d.master, edit: d.edit, blokir: d.blokir, tunggu: d.tunggu,
      pertama: d.pertama, terakhir: d.terakhir, buka: d.buka, saya: !!(ME && ME.id === d.id) };
  }).sort(function (a, b) { return (b.master - a.master) || urut_(b.terakhir).localeCompare(urut_(a.terakhir)) || a.nama.localeCompare(b.nama); });
}
function setPerangkat(p) {
  p = p || {};
  const ss = ss_();
  return lock_(function () {
    devClear_();
    const d = devGet_(ss, String(p.id || ''));
    if (!d) throw new Error('Perangkat tidak ditemukan');
    const sh = devSheet_(ss), o = [];
    if (ME && ME.id === d.id && (p.master === false || p.blokir === true)) throw new Error('Tidak bisa mencabut master atau memblokir perangkat yang sedang kamu pakai');
    if (typeof p.master === 'boolean' && p.master !== d.master) { sh.getRange(d.row, 4).setValue(p.master ? 'MASTER' : 'USER'); o.push(p.master ? 'dijadikan master' : 'status master dicabut'); }
    if (typeof p.edit === 'boolean' && p.edit !== d.edit) { sh.getRange(d.row, 5).setValue(p.edit ? 'YA' : 'TIDAK'); o.push(p.edit ? 'diizinkan edit' : 'izin edit dicabut'); }
    if (typeof p.blokir === 'boolean' && (p.blokir !== d.blokir || (p.blokir && d.tunggu))) {
      sh.getRange(d.row, 6).setValue(p.blokir ? 'YA' : 'TIDAK');
      o.push(p.blokir ? 'diblokir' : d.tunggu ? 'disetujui' : 'blokir dibuka');
    }
    devClear_();
    if (o.length) logTo_(ss, 'Atur Perangkat', d.nama, o.join(', '), ME ? devLabel_(ME) : '');
    return { msg: o.length ? d.nama + ' ' + o.join(', ') : 'Tidak ada perubahan', list: getPerangkat() };
  });
}
