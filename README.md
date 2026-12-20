# Template Database Gudang (Versi 1.0)

Aplikasi pencatatan gudang berbasis **Google Apps Script + Google Sheets** yang bisa dipakai siapa saja dengan akun Google masing-masing. Tidak perlu server, tidak perlu GitHub Pages, dan tidak terikat ke akun pembuatnya.

Cara memasang untuk pemula ada di **[PANDUAN.md](PANDUAN.md)**.

## Fitur (Versi 1.0)

- Pencatatan **produksi & QC** per batch (tanggal, shift/line, produk, Qtt) dengan peringatan data ganda dan Qtt bukan kelipatan 25 Kg
- **Rebagging** per batch: bahan, hasil, dan losses; Sisa & Status dihitung otomatis
- **Barang curah** yang langsung datang ke gudang (tanpa shift/line produksi)
- **Kedatangan bahan baku & tier** jumbo bag: berat per tier, tanda sudah dikerjakan, status Ready / Pending
- **Histori** semua perubahan data
- **Akses perangkat tanpa token**: perangkat pertama otomatis menjadi master; master mengatur apakah perangkat baru harus disetujui dulu atau langsung bisa melihat, memberi izin edit, dan memblokir
- **Cetak rekap** bulanan & tahunan (PDF A4) ke Google Drive, dengan nama usaha dan logo opsional
- **Reset data tahunan** dengan arsip otomatis
- **Backup harian** opsional

## Isi folder `apps-script/`

| File | Isi |
|---|---|
| `Pengaturan.js` | Isian yang bisa diubah (nama aplikasi, nama usaha, logo, backup), fungsi `setup()`, dan halaman aplikasi |
| `Kode.js` | Logika utama: produksi, QC, rebagging, bahan baku, histori |
| `Akses.js` | Pendaftaran perangkat, master, izin edit, blokir |
| `Rekap.js` | Cetak rekap PDF dan reset tahunan |
| `Index.html` | Tampilan aplikasi (dibuka dari HP atau komputer) |
| `appsscript.json` | Pengaturan proyek (zona waktu Asia/Jakarta, akses aplikasi web) |

## Cara kerja singkat

1. Kode ditempel ke proyek Apps Script baru di akun Google pemakai.
2. Fungsi `setup()` membuat spreadsheet baru di Google Drive pemakai, lengkap dengan semua tab dan judul kolom, lalu menyimpan ID-nya di Properti Skrip. Kode ini tidak berisi ID atau rahasia apa pun.
3. Proyek di-deploy sebagai aplikasi web dan menghasilkan satu link untuk dibuka di HP atau komputer.

Semua data tersimpan di Google Drive milik pemakai sendiri.
