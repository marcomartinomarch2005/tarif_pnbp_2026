# Pemasangan: Simulasi Biaya Pengujian

Halaman (`index.html`) di GitHub Pages, data di Google Sheets, server di Google Apps Script.

Sebelum langkah di bawah selesai, `index.html` berjalan dalam **mode contoh**: bisa dicoba
dengan membuka filenya langsung, dan perubahan hanya tersimpan di browser itu.

Urutannya penting: Client ID butuh alamat halaman, dan halaman butuh URL server.

## 1. Buat Google Sheet

1. Buka [sheets.google.com](https://sheets.google.com), buat spreadsheet kosong, beri nama mis. `tarif_pnbp`.
2. Catat **Sheet ID** dari alamatnya: `docs.google.com/spreadsheets/d/`**`SHEET_ID`**`/edit`.

Tab `sampel`, `metode`, `pengguna`, `riwayat`, dan `tarif` dibuat otomatis. Jangan dibuat manual.

Set zona waktu Sheet ke **(GMT+09:00) Jayapura** (**File → Settings → Time zone**) supaya jam di tab
`riwayat` terbaca WIT.

Tab `akses` dibuat otomatis untuk catatan pemakaian halaman (dibuka, sampel ditambahkan, cetak, klik kirim WA, galat). Isinya tanpa
nama, email, atau alamat IP, dan ditampilkan di menu **Laporan**. Pencatatan dibatasi 60 per menit dan berhenti
setelah 50.000 baris; hapus baris lama (jangan baris judul) kalau sudah mendekati batas itu.

Akun yang memasang script menjadi **pemilik**: selalu Super Admin dan tidak bisa dihapus.

## 2. Buat OAuth Client ID

1. Buka [console.cloud.google.com](https://console.cloud.google.com), pakai project yang ada atau buat baru.
2. **APIs & Services → OAuth consent screen**: User type **External**, isi nama aplikasi dan email kontak.
3. **Credentials → Create credentials → OAuth client ID → Web application**.
4. **Authorized JavaScript origins**: `https://marcomartinomarch2005.github.io` (tanpa path).
5. Salin **Client ID**.

Client ID dashboard konten juga bisa dipakai ulang, karena asal (origin) halamannya sama.

## 3. Pasang Apps Script

1. Di Google Sheet tadi: **Extensions → Apps Script**.
2. Ganti seluruh isi `Code.gs` dengan file `google_apps_script/Code.gs`, lalu simpan.
3. **Project Settings (ikon gerigi) → Script Properties**, tambahkan:

   | Property | Value |
   |---|---|
   | `SHEET_ID` | Sheet ID dari langkah 1 |
   | `GOOGLE_CLIENT_ID` | Client ID dari langkah 2 |

4. Kembali ke editor, pilih fungsi **`siapkan`**, klik **Run**, dan izinkan akses yang diminta.
5. **Deploy → New deployment → Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
6. Salin **URL Web App** (berakhiran `/exec`).

"Anyone" diperlukan supaya Viewer bisa membaca tarif tanpa login. Yang terbuka hanya daftar
tarif; setiap perubahan tetap memerlukan login Google dari email yang terdaftar.

## 4. Sambungkan halaman

Di `index.html`, isi dua baris ini (cari `ISI DUA BARIS INI`):

```js
const API_URL = "https://script.google.com/macros/s/.../exec";
const CLIENT_ID = "....apps.googleusercontent.com";
```

Keduanya bukan rahasia; pengamanannya ada di server.

## 5. Terbitkan ke GitHub Pages

1. Buat repo, mis. `tarif_pnbp_2026`, berisi `index.html`, `google_apps_script/`, dan `.gitignore`.
2. **Settings → Pages → Deploy from a branch → `main` / root**.

**Jangan unggah file Excel.** Sheet tersembunyinya memuat data yang tidak boleh dipublikasikan.
`.gitignore` sudah menahan folder `docs/` dan semua `*.xlsx`; jangan memakai `git add -f`,
dan jangan mengunggah Excel lewat tombol upload di situs GitHub (tidak terkena `.gitignore`).

## 6. Isi data awal

1. Buka halaman, klik **Masuk pengelola**, masuk dengan akun pemilik.
2. **Kelola data → Isi dengan data awal (49 paket)**.
3. **Pengguna**: tambahkan email Admin atau Super Admin lain.

## Perawatan

- **Ubah tarif** lewat menu **Kelola data**. Perubahan tercatat di **Riwayat**.
- **Mengedit Sheet langsung** bisa, tetapi tidak tercatat di riwayat, tampil di halaman paling
  lambat 5 menit kemudian, dan kolom `harga` harus berisi angka (bukan rumus).
  Jangan mengubah kolom `id`, `sampel_id`, `param_id`, dan `versi`.
- **Daftar tarif (tab `tarif`)** dipakai untuk saran isian pengelola: 105 tarif Keputusan Kepala
  BPOM Nomor 489 Tahun 2024, terisi otomatis. Boleh diubah, ditambah, atau dihapus barisnya;
  kolom `kata_kunci` berisi singkatan untuk pencarian. Mengubah tarif di sini **tidak** mengubah
  harga sampel yang sudah tersimpan, hanya memunculkan peringatan di formulir bila berbeda.
  Menghapus semua baris data mengisinya kembali seperti semula.
- **Mengubah `Code.gs`**: setelah menempel versi baru, **Deploy → Manage deployments → ikon
  pensil → New version → Deploy**. Tanpa ini yang berjalan masih versi lama.

## Kalau bermasalah

| Gejala | Penyebab yang lazim |
|---|---|
| "Server membalas tidak semestinya" | Akses deployment belum **Anyone**, atau URL bukan yang `/exec` |
| Tombol login tidak muncul / `origin_mismatch` | Origin di langkah 2.4 tidak cocok, atau halaman dibuka dari file, bukan dari GitHub Pages |
| "Sesi login habis" tepat setelah masuk | `GOOGLE_CLIENT_ID` di Script Properties berbeda dengan `CLIENT_ID` di `index.html` |
| "... belum terdaftar sebagai pengelola" | Email belum ditambahkan di menu Pengguna, atau statusnya Nonaktif |
