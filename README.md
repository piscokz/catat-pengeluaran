# KasHarian — Dashboard Pengeluaran Interaktif × Google Spreadsheets

🌐 **Tautan Live (GitHub Pages)**: https://piscokz.github.io/catat-pengeluaran/

Dashboard web statis ringan (**Rp 0 selamanya**, tanpa *build step*, tanpa server berbayar) bertema **warna pastel** dan **responsif mobile** untuk memantau pengeluaran **Bulan Ini** maupun **Keseluruhan** secara interaktif dari data **Google Spreadsheets** & **Auto-QRIS Android** Anda.

## Arsitektur Sistem

```
[ Dashboard Web Statis (GitHub Pages / Cloudflare Pages / Netlify Drop) ]
        │  HTTPS GET (ping / list) & POST (update / delete / bulk_create)
        ▼
[ Google Apps Script Web App (apps-script/Code.gs v1.2.0) ] ◄── HTTPS POST (ingest_notification)
        │                                                         [ HP Android: MacroDroid / Tasker ]
        ▼
[ Google Spreadsheet Anda ]
   ├── Sheet "Pengeluaran"    (Data transaksi harian)
   ├── Sheet "Ringkasan"      (Rumus SUM, COUNTIF, SUMIF otomatis)
   └── Sheet "Log_Notifikasi" (Otomatis terbentuk untuk debug notifikasi masuk)
```

- **Dashboard Interaktif (`Bulan Ini` & `Keseluruhan`)**: Ringkasan hero + perbandingan bulan sebelumnya, 4 kartu KPI pastel interaktif, grafik donat kategori SVG yang bisa diklik untuk *cross-filter*, grafik tren harian/7-hari/bulanan yang dapat diketuk, proporsi metode pembayaran, merchant teratas, serta riwayat transaksi responsif (tabel di desktop & kartu rapi di mobile).
- **Mode Lokal & Google Sheets**: Sebelum disambungkan ke Google Sheets, tersedia data contoh 3 bulan di `localStorage` untuk mencoba seluruh fitur dashboard. Setelah URL Web App & Token dimasukkan di **Pengaturan**, dashboard langsung menyinkronkan data real-time dari Google Spreadsheet Anda.
- **Auto-Catat QRIS Android (Opsi 2)**: Setiap notifikasi pembayaran QRIS & merchant/app keluar yang masuk di HP Android (GoPay, OVO, DANA, ShopeePay, myBCA, Livin' by Mandiri, BRImo, SeaBank, Bank Jago, blu, wondr, dll.) otomatis dikirim ke [`apps-script/Code.gs`](apps-script/Code.gs), diparsing nominal & merchant-nya, ditebak kategorinya, dicek anti-duplikat (termasuk lintas aplikasi), lalu dicatat ke sheet `Pengeluaran`.

---

## Struktur File

- `index.html` — Antarmuka dashboard interaktif (`Bulan Ini` & `Keseluruhan`), grafik donat & tren, riwayat transaksi responsif, serta modal pengaturan, edit/hapus, dan panduan Auto-QRIS.
- `styles.css` — Sistem desain warna pastel responsif mobile-first dengan kartu KPI pastel, mode gelap lembut opsional, dan tampilan kartu transaksi mobile berbasis `@container` query.
- `app.js` — Logika kalender lokal (`Temporal` API + fallback), visualisasi interaktif SVG/HTML dengan *cross-filtering*, manajemen tema pastel, ekspor CSV UTF-8 BOM, simulator notifikasi QRIS, auto-sync saat kembali ke tab, dan klien HTTP Google Apps Script.
- `apps-script/Code.gs` — Backend Google Apps Script lengkap dengan kunci konkurensi (`LockService`), validasi tipe data, perlindungan *Formula Injection*, parser notifikasi QRIS (`ingest_notification`), filter pindah saldo/self-transfer, deduplikasi lintas aplikasi, pencatat `Log_Notifikasi`, dan pembentuk otomatis sheet `Pengeluaran` & `Ringkasan`.
- `manifest.webmanifest` & `.nojekyll` — Konfigurasi PWA ringan dan dukungan deploy langsung di GitHub Pages.

---

## Skema Kolom Google Spreadsheet

Sheet **`Pengeluaran`** otomatis dibuat dengan kolom:

| Kolom | Header | Format | Keterangan |
| :--- | :--- | :--- | :--- |
| `A` | `ID` | Teks | ID unik transaksi (`kh-...` atau `qris-ref-...`) untuk edit/hapus/idempoten |
| `B` | `Tanggal` | Teks (`@`) | Tanggal kalender `YYYY-MM-DD` (bebas pergeseran zona waktu) |
| `C` | `Kategori` | Teks | Makan & Minum, Transportasi, Belanja Harian, dll. |
| `D` | `Deskripsi` | Teks | Keterangan pengeluaran / nama merchant (diamankan dari formula injection) |
| `E` | `Nominal` | `"Rp"#,##0` | Bilangan bulat Rupiah positif |
| `F` | `Metode` | Teks | QRIS, Tunai, Transfer Bank, E-Wallet, Kartu |
| `G` | `Catatan` | Teks | Detail opsional (atau sumber app + Ref ID untuk Auto-QRIS) |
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
7. Buka website KasHarian → klik **Pengaturan** → tempel URL Web App dan Token Rahasia Anda → klik **Uji Koneksi** → **Simpan Pengaturan**.

> **Penting saat mengedit `Code.gs` di masa depan:** Setiap kali Anda mengubah kode di Apps Script, Anda harus memilih **Deploy → Manage deployments → Edit (ikon pensil) → Version: New version → Deploy** agar perubahan aktif pada URL `/exec` yang sama.

---

## Langkah 2: Auto-Catat Pembayaran QRIS dari Notifikasi Android (Opsi 2)

Jika sebelumnya Anda sudah memakai `Code.gs` versi lama, perbarui isinya dengan [`apps-script/Code.gs`](apps-script/Code.gs) terbaru (`v1.2.0`) lalu deploy **New version**. Pastikan status **Uji Koneksi** di KasHarian menampilkan `v1.2.0 • Auto-QRIS + Anti-Duplikat Lintas App aktif`.

### Setup Menggunakan MacroDroid (Gratis & Disarankan)

1. Pasang **MacroDroid** dari Google Play Store di HP Android Anda.
2. Buka **Pengaturan HP → Akses Notifikasi (Notification Access)** dan izinkan MacroDroid membaca notifikasi.
3. Matikan pembatasan baterai (*Battery Optimization → Unrestricted*) untuk MacroDroid agar tetap berjalan di latar belakang.
4. Di MacroDroid, buat Macro baru dengan nama misalnya `KasHarian Auto QRIS`:
   - **Trigger**: *Device Events → Notification → Notification Received → Select Application(s)* → centang aplikasi bank & e-wallet yang Anda pakai bayar QRIS (GoPay, OVO, DANA, ShopeePay, myBCA, Livin' by Mandiri, BRImo, SeaBank, Bank Jago, blu, wondr by BNI, dll.).
   - **Action**: *Web Interactions → HTTP Request* → ubah konfigurasi berikut:
     - **Request Method**: `POST`
     - **URL to open**: URL Web App Apps Script Anda (berakhiran `/exec`)
     - **Query Params** (gunakan tab *Query Params* agar otomatis *URL-encode* dan aman bila notifikasi berisi tanda kutip atau baris baru):

| Param (Key) | Value |
| :--- | :--- |
| `action` | `ingest_notification` |
| `token` | *Token Rahasia Anda* |
| `app` | `[not_app_name]` |
| `title` | `[not_title]` |
| `text` | `[notification]` |
| `bigText` | `[not_text_big]` |

### Opsi Payload JSON (Untuk Tasker / Automate / HTTP Shortcuts)

Jika memakai aplikasi lain yang mendukung JSON escaping dengan baik, kirim `HTTP POST` ke URL `/exec` dengan `Content-Type: application/json` (atau `text/plain`):

```json
{
  "action": "ingest_notification",
  "token": "TOKEN_RAHASIA_ANDA",
  "app": "%evtprm1",
  "title": "%evtprm2",
  "text": "%evtprm3",
  "filterMode": "qris_smart"
}
```

### Pilihan `filterMode`

- `qris_smart` *(default)* — Mencatat semua pembayaran `QRIS` (termasuk ShopeePay/bank), serta pembayaran merchant/in-app seperti **GoFood via Bank Jago** (`E-Wallet`, kategori `Makan & Minum`), sambil **mengabaikan transfer/pindah saldo antar-rekening** (misalnya isi saldo Bank Jago dari ShopeePay).
- `qris_only` — Ketat: hanya mencatat notifikasi yang eksplisit mengandung kata `QRIS` / `QR Payment`.
- `all_expenses` — Mencatat seluruh pengeluaran keluar termasuk Transfer Bank / Virtual Account / Kartu (tetap mengabaikan transfer ke rekening sendiri jika `SELF_TRANSFER_KEYWORDS` diatur di `Code.gs` atau Script Properties).

### Anti-Duplikat & Sheet `Log_Notifikasi`

- **Deduplikasi otomatis**:
  - Jika notifikasi berisi nomor referensi (`Ref` / `RRN` / `ID Transaksi`), transaksi memakai ID deterministik `qris-ref-...`.
  - Notifikasi identik (tanggal, nominal, metode, dan deskripsi sama) yang dikirim ulang dalam **120 detik** dilewati sebagai `DUPLICATE`.
  - **Anti-duplikat lintas aplikasi (60 detik)**: jika 2 aplikasi berbeda (misal **Bank Jago** dan **Gojek**) mengirim notifikasi untuk 1 transaksi GoFood dengan nominal sama dalam 60 detik, transaksi tidak dicatat 2× — melainkan digabung (`MERGED`) dan diperkaya nama restoran/kategorinya secara otomatis.
- **Filter keamanan**: Notifikasi OTP, promo/voucher, gagal/pending, top-up/isi saldo/pindah saldo, transfer antar-rekening (di `qris_smart`), refund, dan uang masuk otomatis diabaikan (`IGNORED`).
- **Debug via `Log_Notifikasi`**: Setiap notifikasi yang masuk ke endpoint akan tercatat di sheet `Log_Notifikasi` (otomatis dibuat maksimal 200 baris terakhir) beserta status `SAVED`, `MERGED`, `DUPLICATE`, atau `IGNORED` dan alasannya.
- **Uji tanpa HP**: Buka modal **Panduan → Uji Parser Notifikasi QRIS (Simulator)** di website KasHarian untuk mengetes format notifikasi langsung.

---

## Langkah 3: Hosting Website Gratis Permanen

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
python3 -m http.server 4173 --directory /home/antigravity/piscokz/catat-pengeluaran
```

Lalu buka `http://127.0.0.1:4173/` di browser.
