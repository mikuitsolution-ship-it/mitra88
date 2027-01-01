# Panduan Sinkronisasi Online — Kalkulator HPP Es Kristal

## Ringkasan Perubahan
Struktur web **tidak diubah** (tab, section, tombol, dan tampilan lama tetap sama). Yang ditambahkan:

1. **Sinkronisasi otomatis ke Google Spreadsheet via Apps Script Web App**
   - Setiap perubahan data otomatis dikirim ke Spreadsheet.
   - Saat web dibuka di desktop/mobile, data terbaru otomatis diambil dari Spreadsheet.
   - Tersedia indikator status kecil di pojok kanan bawah dan panel **Auto Backup → Sinkronisasi Spreadsheet Online**.
2. **Export Excel (.xlsx)** — tombol `Export Excel` di setiap toolbar (8 sheet: Ringkasan HPP, Bahan, Operasional, Investasi, Data Pesanan, Data Penjualan, Customer, Master Data). Tanpa library/CDN eksternal, tetap bisa dipakai offline.
3. **Upload / Download JSON** tetap memakai format file yang Anda berikan (`data-hpp-eskristal-....json`), dan file yang di-upload otomatis ikut tersinkron ke Spreadsheet.
4. **Responsif desktop & mobile** — toolbar, navigasi utama, tabel, dan panel sinkronisasi menyesuaikan layar.

---

## Cara Pasang (Sekali Saja)

### 1. Buat Spreadsheet & Apps Script
1. Buat Google Spreadsheet baru (boleh kosong).
2. Menu **Extensions → Apps Script**.
3. Hapus isi `Code.gs`, lalu tempel seluruh isi file **`AppsScript-Code.gs`** yang ada di folder ini. Simpan (Ctrl+S).
4. Klik **Deploy → New deployment → pilih Web app**:
   - **Execute as**: `Me`
   - **Who has access**: `Anyone` (wajib agar HTML statis bisa mengaksesnya dari HP/laptop mana pun)
5. Klik **Deploy**, beri nama misalnya `HPP Sync`, lalu **salin URL Web App** yang berakhiran `/exec`.

### 2. Tempel URL ke File HTML
Buka file HTML, cari baris paling atas di dalam `<script>`:

```js
const APPS_SCRIPT_URL = '';
```

Isi dengan URL yang disalin:

```js
const APPS_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbx..../exec';
```

Simpan file HTML, lalu upload/hosting ke layanan static hosting mana pun (GitHub Pages, Netlify, Vercel, server sendiri, dll.) agar bisa diakses di desktop & mobile.

> Alternatif tanpa mengubah kode: URL juga bisa ditempel langsung di aplikasi pada tab **Auto Backup → Sinkronisasi Spreadsheet Online → Simpan & Uji Koneksi** (tersimpan di browser perangkat tersebut). Jika `APPS_SCRIPT_URL` di HTML diisi, URL HTML yang diprioritaskan untuk semua perangkat.

### 3. Uji Sinkronisasi
1. Buka web di HP/laptop, lihat indikator pojok kanan bawah: **Tersinkron** (hijau).
2. Ubah satu data (misalnya tambah customer), tunggu ±2 detik → buka Spreadsheet, sheet **Customers / Ringkasan / Orders / Sales / Log** akan ikut berubah.
3. Buka web di perangkat lain dengan URL HTML yang sama → data otomatis sama.

---

## Sheet yang Dibuat Otomatis di Spreadsheet
| Sheet | Isi |
|---|---|
| `DATA` | Penyimpanan utuh data aplikasi (format JSON sama seperti file backup `.json`, dipotong per 15.000 karakter agar aman dari batas sel Sheets) |
| `Ringkasan` | HPP per product, modal, harga jual, profit, investasi, depresiasi |
| `Customers` | Daftar customer + harga 5kg/10kg tiap product |
| `Orders` | Data pesanan customer |
| `Sales` | Data penjualan |
| `Log` | Riwayat waktu sinkronisasi & jumlah data |

Menu tambahan **HPP Online** akan muncul di Spreadsheet untuk menyalin URL Web App atau menulis ulang laporan.

---

## Catatan & Troubleshooting
- **Status "Gagal terhubung"**: pastikan deployment Web App sudah di-*deploy ulang* setelah mengubah kode Apps Script, akses `Anyone`, dan URL di HTML berakhiran `/exec`.
- **Data di satu HP tidak berubah**: klik indikator status → tab Auto Backup → **Unduh dari Spreadsheet**.
- **Edit bersamaan dari 2 perangkat**: server menyimpan nomor revisi (`rev`); perangkat yang lebih lama otomatis menerima data terbaru dari Spreadsheet.
- **Reset data**: tombol *Reset ke data awal* akan mengosongkan data lokal **dan** Spreadsheet saat web dibuka kembali.
- **Export Excel**: menghasilkan file `.xlsx` asli (bukan `.csv`), bisa langsung dibuka di Excel / Google Sheets / WPS.
- **Backup JSON**: `Download Data` / `Upload Data` tidak berubah formatnya, sehingga file `data-hpp-eskristal-2026-12-27.json` tetap bisa di-upload dan di-download seperti sebelumnya.
