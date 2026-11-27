# KasHarian — Website Input Pengeluaran Harian × Google Spreadsheets

🌐 **Tautan Live (GitHub Pages)**: https://piscokz.github.io/catat-pengeluaran/

Aplikasi web statis ringan (**Rp 0 selamanya**, tanpa *build step*, tanpa server berbayar) untuk mencatat pengeluaran harian dari HP maupun desktop dan menyimpannya langsung ke **Google Spreadsheets** milik Anda sendiri.

## Arsitektur Sistem

```
[ Browser Statis (GitHub Pages / Cloudflare Pages / Netlify Drop) ]
        │  HTTPS GET (ping / list) & POST (create / bulk_create / update / delete)
        ▼
[ Google Apps Script Web App (apps-script/Code.gs) ]  ── Gratis di akun Google Anda
        │
        ▼
[ Google Spreadsheet Anda ]
   ├── Sheet "Pengeluaran" (Data transaksi harian)
   └── Sheet "Ringkasan"   (Rumus SUM, COUNTIF, SUMIF otomatis)
```

- **Mode Lokal (Langsung Pakai)**: Sebelum disambungkan ke Google Sheets, aplikasi sudah berfungsi penuh menyimpan data di `localStorage` browser Anda (tersedia fitur isi data contoh & ekspor CSV).
- **Mode Google Sheets**: Setelah URL Web App Apps Script dimasukkan di menu **Pengaturan Sheets**, seluruh tambah/edit/hapus transaksi langsung tersimpan ke Google Spreadsheet Anda, termasuk tombol migrasi data lokal ke Sheets.

---

## Struktur File

- `index.html` — Antarmuka utama, formulir input pengeluaran, ringkasan KPI, tabel riwayat, dan dialog pengaturan/panduan.
- `styles.css` — Gaya adaptif tema Terang/Gelap (`light-dark()`), tabel responsif berbasis `@container` query, dan modal top-layer native.
- `app.js` — Logika kalender lokal (`Temporal` API + fallback), validasi interaktif, sinkronisasi `aria-invalid`, manajemen tema 3-status, ekspor CSV UTF-8 BOM, dan klien HTTP Google Apps Script.
- `apps-script/Code.gs` — Backend Google Apps Script lengkap dengan kunci konkurensi (`LockService`), validasi tipe data, perlindungan *Formula Injection*, dan pembentuk otomatis sheet `Pengeluaran` & `Ringkasan`.
- `manifest.webmanifest` & `.nojekyll` — Konfigurasi PWA ringan dan dukungan deploy langsung di GitHub Pages.

---

## Skema Kolom Google Spreadsheet

Sheet **`Pengeluaran`** otomatis dibuat dengan kolom:

| Kolom | Header | Format | Keterangan |
| :--- | :--- | :--- | :--- |
| `A` | `ID` | Teks | ID unik transaksi (`kh-...`) untuk edit/hapus/idempoten |
| `B` | `Tanggal` | Teks (`@`) | Tanggal kalender `YYYY-MM-DD` (bebas pergeseran zona waktu) |
| `C` | `Kategori` | Teks | Makan & Minum, Transportasi, Belanja Harian, dll. |
| `D` | `Deskripsi` | Teks | Keterangan pengeluaran (diamankan dari formula injection) |
| `E` | `Nominal` | `"Rp"#,##0` | Bilangan bulat Rupiah positif |
| `F` | `Metode` | Teks | QRIS, Tunai, Transfer Bank, E-Wallet, Kartu |
| `G` | `Catatan` | Teks | Detail opsional |
| `H` | `Dibuat_Pada` | Teks (`@`) | Timestamp ISO saat dibuat |
| `I` | `Diubah_Pada` | Teks (`@`) | Timestamp ISO saat terakhir diubah |

Sheet **`Ringkasan`** otomatis dibuat dengan rumus `SUM`, `COUNTA`, `AVERAGE`, `COUNTIF`, dan `SUMIF` per kategori dan per metode pembayaran.

---

## Langkah 1: Menghubungkan Google Spreadsheets (Gratis)

1. Buka [Google Sheets](https://sheets.new) untuk membuat Spreadsheet baru (beri nama misalnya `Pengeluaran Harian`).
2. Di menu atas, buka **Extensions → Apps Script**.
3. Hapus seluruh isi default di `Code.gs`, lalu salin-tempel seluruh isi file [`apps-script/Code.gs`](apps-script/Code.gs).
4. Ubah baris `DEFAULT_TOKEN` menjadi PIN/token rahasia pilihan Anda sendiri (atau simpan di *Project Settings → Script Properties* dengan key `API_TOKEN`), lalu tekan **Save** (`Ctrl+S`).
5. Di toolbar editor Apps Script, pilih fungsi **`setupSpreadsheet`** lalu klik **Run**.
   - Saat muncul permintaan izin (*Authorization required*), klik **Review permissions** → pilih akun Google Anda → klik **Advanced → Go to ... (unsafe) → Allow**.
   - Setelah selesai, cek tab Spreadsheet Anda: sheet `Pengeluaran` dan `Ringkasan` sudah otomatis terbentuk rapi!
6. Klik **Deploy → New deployment**:
   - Klik ikon roda gigi → pilih **Web app**.
   - *Execute as*: **Me**.
   - *Who has access*: **Anyone**.
   - Klik **Deploy**, lalu salin **Web app URL** (berakhiran `/exec`).
7. Buka website KasHarian → klik **Pengaturan Sheets** → tempel URL Web App dan Token Rahasia Anda → klik **Uji Koneksi** → **Simpan Pengaturan**.

> **Penting saat mengedit `Code.gs` di masa depan:** Setiap kali Anda mengubah kode di Apps Script, Anda harus memilih **Deploy → Manage deployments → Edit (ikon pensil) → Version: New version → Deploy** agar perubahan aktif pada URL `/exec` yang sama.

---

## Langkah 2: Hosting Website Gratis Permanen

Karena website ini murni HTML, CSS, dan JavaScript statis tanpa proses *build*, Anda bisa memilih salah satu platform gratis berikut:

### Opsi A — GitHub Pages (Cocok untuk repo `*.github.io`)
1. Buat repositori baru di GitHub (atau tambahkan sebagai subfolder di repositori GitHub Pages Anda).
2. Unggah seluruh isi folder `catat-pengeluaran` (termasuk file `.nojekyll`).
3. Buka **Settings → Pages** → pilih sumber *Deploy from a branch* (`main`, folder `/ (root)`).
4. Dalam 1–2 menit, website aktif gratis dengan HTTPS (contoh: `https://username.github.io/catat-pengeluaran/`).

### Opsi B — Cloudflare Pages (Bandwidth Unlimited)
1. Masuk ke [Cloudflare Dashboard](https://dash.cloudflare.com) → **Workers & Pages → Create → Pages**.
2. Pilih **Upload assets** (seret langsung folder `catat-pengeluaran`) atau hubungkan repo GitHub Anda (*Build command* kosongkan, *Build output directory* `.`).

### Opsi C — Netlify Drop (Tercepat Tanpa Git)
1. Buka [app.netlify.com/drop](https://app.netlify.com/drop).
2. Seret folder `catat-pengeluaran` ke area unggah; website langsung online dalam beberapa detik.

---

## Menjalankan Secara Lokal untuk Pengujian

```bash
python3 -m http.server 4173 --directory /home/piscokz/Desktop/AntigravityProject/catat-pengeluaran
```

Lalu buka `http://127.0.0.1:4173/` di browser.
