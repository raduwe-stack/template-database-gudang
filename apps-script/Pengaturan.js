/** Pengaturan & Setup – Template Database Gudang (Versi 1.0)
 *
 *  LANGKAH PERTAMA: ubah isian di bawah ini bila perlu, simpan (Ctrl+S), lalu jalankan fungsi setup()
 *  dari editor Apps Script (pilih "setup" di daftar fungsi, klik Jalankan). Lihat PANDUAN.md.
 *
 *  setup() membuat spreadsheet BARU di folder utama Google Drive-mu, lengkap dengan semua tab dan judul kolom,
 *  lalu menyimpan ID spreadsheet itu di Properti Skrip (Script Properties). Kode ini tidak menyimpan ID apa pun,
 *  sehingga satu kode bisa dipakai siapa saja dengan akun Google masing-masing.
 */
const PENGATURAN = {
  // Nama yang tampil di aplikasi, judul tab browser, dan nama folder rekap/arsip/backup di Drive
  NAMA_APLIKASI: 'Database Gudang',
  // Nama usaha untuk kop PDF rekap. Boleh dikosongkan: ''
  NAMA_USAHA: '',
  // Logo untuk kop PDF rekap (opsional). Unggah gambar PNG/JPG ke Google Drive, buka, lalu salin ID-nya
  // (bagian alamat di antara /d/ dan /view). Kosongkan '' jika tanpa logo.
  LOGO_FILE_ID: '',
  // Backup otomatis harian (salinan spreadsheet setiap jam 2 pagi, disimpan 14 salinan terakhir). true = aktif, false = mati
  BACKUP_HARIAN: false
};

// ---------- Properti Skrip ----------
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function ssId_() {
  const id = prop_('SS_ID');
  if (!id) throw new Error('Aplikasi belum disiapkan. Pemilik aplikasi perlu menjalankan fungsi setup() dari editor Apps Script.');
  return id;
}
function ss_() { return SpreadsheetApp.openById(ssId_()); }

// ---------- Halaman aplikasi ----------
function doGet() {
  const t = HtmlService.createTemplateFromFile('Index');
  // nama aplikasi dikirim ke halaman sebagai JSON (tanda < diubah agar aman di dalam <script>)
  t.APP = JSON.stringify({ nama: PENGATURAN.NAMA_APLIKASI || 'Database Gudang', usaha: PENGATURAN.NAMA_USAHA || '' }).replace(/</g, '\\u003c');
  return t.evaluate()
    .setTitle(PENGATURAN.NAMA_APLIKASI || 'Database Gudang')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}
// Dipanggil halaman lewat google.script.run. Data dikirim sebagai teks JSON.
function api(s) {
  let b = {};
  try { b = JSON.parse(s); } catch (err) {}
  return JSON.stringify(api_(b || {}));
}

// ---------- SETUP: jalankan sekali dari editor ----------
function setup() {
  let ss = null;
  const lama = prop_('SS_ID');
  if (lama) {
    try { ss = SpreadsheetApp.openById(lama); } catch (err) { ss = null; }
  }
  if (ss) {
    Logger.log('Spreadsheet sudah ada: ' + ss.getUrl() + '\nTab dan pemicu diperiksa ulang tanpa menghapus data.');
  } else {
    ss = SpreadsheetApp.create(PENGATURAN.NAMA_APLIKASI || 'Database Gudang');
    PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());
    Logger.log('Spreadsheet baru dibuat: ' + ss.getUrl());
  }
  // format angka & tanggal Indonesia (1.000 dan 31/12/2027) agar sama dengan cara aplikasi membaca data
  ss.setSpreadsheetLocale('in_ID');
  ss.setSpreadsheetTimeZone('Asia/Jakarta');
  siapkanSheet1_(ss);
  rlog_(ss);
  kdSheets_(ss);
  histSheet_(ss);
  devSheet_(ss);
  aksSheet_(ss);
  // tab bawaan lain yang kosong dihapus
  ss.getSheets().forEach(function (sh) {
    if ([SHEET, RLOG, KD, TR, LOG, DEV_SH, AKS_SH].indexOf(sh.getName()) < 0 && sh.getLastRow() === 0) ss.deleteSheet(sh);
  });
  ss.setActiveSheet(ss.getSheetByName(SHEET));
  ss.moveActiveSheet(1);
  if (!prop_('PERANGKAT_BARU')) PropertiesService.getScriptProperties().setProperty('PERANGKAT_BARU', 'MENUNGGU');
  pasangPemicuEdit_(ss);
  if (PENGATURAN.BACKUP_HARIAN) aktifkanBackupHarian(); else matikanBackupHarian();
  if (PENGATURAN.LOGO_FILE_ID) {
    try { DriveApp.getFileById(PENGATURAN.LOGO_FILE_ID).getBlob(); }
    catch (err) { Logger.log('PERHATIAN: logo dengan ID ' + PENGATURAN.LOGO_FILE_ID + ' tidak bisa dibuka. PDF rekap dibuat tanpa logo.'); }
  }
  Logger.log('SETUP SELESAI. Langkah berikutnya: Terapkan → Deployment baru → Aplikasi web (lihat PANDUAN.md).');
  return ss.getUrl();
}

// Sheet1: judul di baris 1, judul kolom di baris 3, data mulai baris 4
function siapkanSheet1_(ss) {
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    const kosong = ss.getSheets().filter(function (x) { return x.getLastRow() === 0; })[0];
    sh = kosong ? kosong.setName(SHEET) : ss.insertSheet(SHEET, 0);
  }
  if (String(sh.getRange(3, 1).getValue()).trim().toLowerCase() === 'tanggal') return sh; // sudah disiapkan
  const H = ['Tanggal', 'Shift/Line', 'Produk', 'Qtt', 'Rebagging', 'Sisa', 'QC', 'Status'];
  if (sh.getMaxColumns() > 8) sh.deleteColumns(9, sh.getMaxColumns() - 8);
  sh.getRange('A1').setValue('DATA PRODUKSI & QC').setFontWeight('bold').setFontSize(14);
  sh.getRange(3, 1, 1, 8).setValues([H]).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#356854');
  sh.setFrozenRows(3);
  const n = sh.getMaxRows() - 3;
  sh.getRange(4, 1, n, 1).setNumberFormat('dd/MM/yyyy');
  sh.getRange(4, 2, n, 2).setNumberFormat('@');
  sh.getRange(4, 4, n, 3).setNumberFormat('#,##0');
  sh.getRange(4, 7, n, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['pass', 'reject', 'on process'], true).setAllowInvalid(false).build());
  const st = sh.getRange(4, 8, n, 1), bg = '#B7E1CD';
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextContains('belum').setBackground(bg).setFontColor('#9900FF').setBold(true).setItalic(true).setRanges([st]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextContains('selesai').setBackground(bg).setFontColor('#4285F4').setBold(true).setRanges([st]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextContains('tidak').setBackground(bg).setFontColor('#CC0000').setStrikethrough(true).setRanges([st]).build()
  ]);
  sh.setColumnWidth(1, 100); sh.setColumnWidths(2, 2, 110); sh.setColumnWidths(4, 5, 90);
  return sh;
}

// Pemicu edit: menghitung ulang Sisa & Status saat Sheet1 diedit langsung di spreadsheet
function pasangPemicuEdit_(ss) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'saatEdit') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('saatEdit').forSpreadsheet(ss).onEdit().create();
}

// Pengaturan perangkat baru (diatur perangkat master dari aplikasi)
// MENUNGGU = perangkat baru harus disetujui master dulu; LIHAT = perangkat baru langsung bisa melihat data
function baruMode_() { return prop_('PERANGKAT_BARU') === 'LIHAT' ? 'LIHAT' : 'MENUNGGU'; }
function getSetelan() { return { baru: baruMode_() }; }
function setSetelan(p) {
  const v = p && p.baru === 'LIHAT' ? 'LIHAT' : 'MENUNGGU';
  PropertiesService.getScriptProperties().setProperty('PERANGKAT_BARU', v);
  logTo_(ss_(), 'Atur Perangkat', 'Perangkat baru', v === 'LIHAT' ? 'langsung hanya lihat' : 'menunggu persetujuan master', ME ? devLabel_(ME) : '');
  return getSetelan();
}
