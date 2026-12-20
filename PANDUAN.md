# Panduan Memasang Template Database Gudang (Versi 1.0)

Panduan ini untuk orang awam. Ikuti langkahnya berurutan. Sebaiknya kerjakan di **komputer** (laptop/PC) dengan browser Chrome. Setelah selesai, aplikasinya bisa dibuka dari HP.

**Yang dibutuhkan:** satu akun Google (Gmail). Semua data akan tersimpan di Google Drive akun ini.

---

## Langkah 1 — Unduh kode

1. Buka halaman repo ini di GitHub.
2. Klik tombol hijau **Code** → **Download ZIP**.
3. Buka (ekstrak) file ZIP itu. Semua file yang dibutuhkan ada di folder **`apps-script`**.

> Tidak perlu akun GitHub. Kamu juga bisa membuka setiap file langsung di GitHub, klik ikon **Copy raw file**, lalu tempel.

## Langkah 2 — Buat proyek Apps Script baru

1. Buka **https://script.google.com** dan masuk dengan akun Google-mu.
2. Klik **Proyek baru** (New project).
3. Klik tulisan **Proyek tanpa judul** di kiri atas, ganti namanya, misalnya `Database Gudang`, lalu klik **Ganti nama**.

## Langkah 3 — Isi kode

Di proyek baru sudah ada satu file bernama **Kode.gs** (atau **Code.gs**).

**a. File Kode**
1. Klik file **Kode.gs**, hapus semua isinya.
2. Buka file `Kode.js` dari folder `apps-script`, salin semua isinya, lalu tempel.

**b. File skrip lainnya**
Untuk setiap file di bawah ini, klik tanda **+** di samping tulisan **File** → **Skrip**, ketik namanya **persis** (tanpa `.gs`), lalu tempel isinya:

| Nama file di Apps Script | Isi dari file |
|---|---|
| `Akses` | `Akses.js` |
| `Pengaturan` | `Pengaturan.js` |
| `Rekap` | `Rekap.js` |

**c. File tampilan**
Klik **+** → **HTML**, beri nama **`Index`** (huruf I besar, tanpa `.html`), hapus isinya, lalu tempel isi `Index.html`.

**d. Pengaturan proyek (zona waktu)**
1. Klik ikon roda gigi **Setelan Proyek** (Project Settings) di kiri.
2. Centang **Tampilkan file manifes "appsscript.json" di editor**.
3. Kembali ke **Editor** (ikon `< >`), klik file **appsscript.json**, hapus isinya, lalu tempel isi `appsscript.json`.

Klik ikon **Simpan** (atau tekan Ctrl+S).

## Langkah 4 — Ubah pengaturan (boleh dilewati)

Buka file **Pengaturan**. Di bagian atas ada isian ini:

```js
NAMA_APLIKASI: 'Database Gudang',   // nama aplikasi dan nama spreadsheet
NAMA_USAHA: '',                     // nama usaha di kop PDF rekap, boleh kosong
LOGO_FILE_ID: '',                   // ID logo di Google Drive, boleh kosong
BACKUP_HARIAN: false                // true = backup otomatis setiap hari
```

- Ubah hanya teks **di antara tanda kutip** `'...'`. Jangan hapus tanda kutip dan koma.
- **Logo (opsional):** unggah gambar PNG/JPG ke Google Drive, buka gambarnya, lalu salin bagian alamat di antara `/d/` dan `/view`. Itulah ID-nya.
- **Backup harian:** ganti `false` menjadi `true` jika ingin spreadsheet disalin otomatis setiap jam 2 pagi. 14 salinan terakhir disimpan di folder "Backup …" di Drive.

Simpan lagi (Ctrl+S).

## Langkah 5 — Jalankan `setup()` dan beri izin

1. Pastikan file **Pengaturan** yang terbuka.
2. Di bilah atas, pilih fungsi **`setup`** dari daftar fungsi, lalu klik **Jalankan** (Run).
3. Muncul jendela **Otorisasi diperlukan** → klik **Tinjau izin** → pilih akun Google-mu.
4. Muncul peringatan **"Google belum memverifikasi aplikasi ini"**. Ini wajar, karena skrip ini buatanmu sendiri dan bukan aplikasi yang diterbitkan.
   Klik **Lanjutan** (Advanced) → **Buka Database Gudang (tidak aman)** → **Izinkan** (Allow).
5. Tunggu sampai di bawah muncul **Log eksekusi** berisi tulisan **SETUP SELESAI** dan link spreadsheet baru.

Spreadsheet baru sekarang ada di folder utama Google Drive-mu. Isinya tab **Sheet1, Rebagging_Log, Kedatangan, Tier, Histori, Perangkat, Akses**.

> **Jangan ganti nama tab atau judul kolom** di spreadsheet. Aplikasi membaca data berdasarkan nama-nama itu.

## Langkah 6 — Terbitkan sebagai aplikasi web (deploy)

1. Klik tombol biru **Terapkan** (Deploy) di kanan atas → **Deployment baru**.
2. Klik ikon roda gigi di samping **Pilih jenis** → pilih **Aplikasi web**.
3. Isi:
   - **Deskripsi:** `Versi 1.0`
   - **Jalankan sebagai:** **Saya** (akunmu)
   - **Yang memiliki akses:** **Siapa saja** (Anyone)
4. Klik **Terapkan**. Jika diminta izin lagi, ulangi langkah izin seperti di Langkah 5.
5. Salin **URL aplikasi web** (berakhiran `/exec`). **Inilah link aplikasimu.**

> "Siapa saja" artinya halaman bisa dibuka tanpa login Google. Data tetap aman karena setiap perangkat harus terdaftar, dan perangkat baru harus disetujui master (lihat Langkah 7).

## Langkah 7 — Akun pertama (perangkat master)

1. **Segera** buka link aplikasi di perangkatmu sendiri, sebelum link dibagikan ke orang lain.
2. Isi **nama perangkat**, misalnya `Pemilik Laptop`, lalu klik **Simpan**.
3. Perangkat pertama yang mendaftar **otomatis menjadi MASTER**. Master bisa mengatur perangkat lain, melihat histori akses, dan melakukan reset tahunan.

**Menambah pengguna lain:**
1. Bagikan link aplikasi ke pengguna lain. Mereka membukanya dan mengisi nama perangkat.
2. Di perangkat master, buka **Menu → Histori → tab Perangkat**.
3. Pada perangkat yang berstatus **Menunggu persetujuan**, klik **Setujui**. Perangkat itu lalu bisa melihat data.
4. Jika perangkat itu juga boleh menambah/mengubah data, klik **Beri izin edit**.

**Pengaturan perangkat baru** (di bagian atas tab Perangkat, khusus master):
- **Tunggu persetujuan** (bawaan, disarankan): perangkat baru tidak bisa melihat apa pun sampai disetujui master.
- **Langsung hanya lihat**: perangkat baru langsung bisa melihat data, tapi tetap tidak bisa mengedit.

**Pasang di layar HP:** buka link di Chrome HP → menu titik tiga → **Tambahkan ke layar utama**.

---

## Memperbarui kode (jika ada versi baru)

1. Ganti isi file yang berubah di editor Apps Script, lalu simpan.
2. Klik **Terapkan** → **Kelola deployment** → klik ikon pensil (**Edit**).
3. Di **Versi**, pilih **Versi baru**, lalu klik **Terapkan**.

Link aplikasi **tidak berubah**. Jangan membuat "Deployment baru", karena itu menghasilkan link baru.

## Mengubah pengaturan setelah dipakai

- **Nama aplikasi, nama usaha, logo:** ubah di file **Pengaturan**, simpan, lalu perbarui deployment (lihat bagian di atas).
- **Menyalakan / mematikan backup harian:** ubah `BACKUP_HARIAN`, simpan, lalu jalankan `setup` lagi. Data yang ada **tidak** dihapus, karena `setup` hanya memeriksa ulang tab dan pemicu.

## Masalah yang sering terjadi

| Pesan / masalah | Penyebab dan solusi |
|---|---|
| "Aplikasi belum disiapkan…" | `setup` belum dijalankan. Jalankan Langkah 5. |
| "Perangkat ini menunggu persetujuan…" | Minta perangkat master menyetujui (Langkah 7), lalu ketuk muat ulang. |
| Diminta isi nama perangkat lagi | Data browser terhapus, atau browser dalam mode penyamaran/incognito. Daftar ulang. Perangkat lama bisa diblokir oleh master. Di iPhone (Safari) hal ini bisa terjadi lebih sering. |
| Semua perangkat master hilang | Buka spreadsheet → tab **Perangkat** → tulis `MASTER` di kolom **Peran** perangkatmu. |
| Ingin mulai dengan spreadsheet baru | Di **Setelan Proyek → Properti Skrip**, hapus properti `SS_ID`, lalu jalankan `setup` lagi. Spreadsheet lama tetap ada di Drive. |
| Sisa/Status tidak terhitung saat mengedit langsung di spreadsheet | Jalankan `setup` lagi untuk memasang ulang pemicu edit. |

## Untuk pengguna lanjutan (opsional)

Kode bisa dikirim dengan [clasp](https://github.com/google/clasp) dari folder `apps-script`: buat file `.clasp.json` berisi `{"scriptId":"ID_PROYEKMU","rootDir":"."}`, lalu jalankan `clasp push`. ID proyek ada di **Setelan Proyek → ID**. Jangan unggah `.clasp.json` atau `.clasprc.json` ke repo publik.
