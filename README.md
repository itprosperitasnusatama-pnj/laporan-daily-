# Laporan Daily

Live: https://itprosperitasnusatama-pnj.github.io/laporan-daily-/

Web ringkasan Laporan Daily. Accounting meng-import file Excel **LAPORAN DAILY** atau mengisi angka per tanggal lewat **Isi data manual**, lalu web langsung membuat ringkasan harian atau bulanan dalam satu halaman landscape: penjualan, penerimaan piutang, sisa piutang, AR Days, stock, hutang, klaim, dan nota, lengkap dengan pencapaian target dan perubahan dibanding hari sebelumnya.

- Semua proses di browser. File Excel **tidak diunggah** ke server mana pun.
- Hasil disimpan lewat **Lihat gambar** atau **Unduh gambar (PNG)**, selalu satu gambar utuh, atau **Unduh Excel**: sheet "Ringkasan" (angka laporan yang tampil) dan sheet bulan yang diisi ke template LAPORAN DAILY (format, warna, dan merge sama dengan file accounting, rumus sudah diperbaiki, bisa di-import lagi).
- Import terakhir, data input manual, dan isian target tersimpan di browser perangkat itu (localStorage). Data manual tidak pindah ke perangkat lain.
- Tambahkan `?debug=1` di URL untuk log di console.

## Format Excel

Satu sheet untuk satu bulan. Judul kolom dibaca dari teksnya (urutan kolom boleh berubah):

| Kolom | Isi |
|---|---|
| B `Tanggal` | tanggal (satu baris per hari) |
| C `PENJUALAN` | penjualan hari itu |
| F `PENERIMAAN PIUTANG` | penerimaan piutang hari itu |
| I `SISA PIUTANG` | sisa piutang hari itu |
| K–P | sisa stock dry, frozen, retur dry, retur frozen, BS, klaim |
| Q–T | sisa hutang, sisa retur pembelian, sisa klaiman, pencairan klaiman |
| U–V | nota belum terkirim, nota belum balik |

Baris parameter (template baru): **B4 `Target Bulan Ini`** dengan target penjualan sebulan di D4 dan target penerimaan piutang sebulan di G4; **B5 `Data Bulan Lalu`** dengan penjualan bulan lalu di C5 dan sisa piutang bulan lalu di I5. File lama (baris `Penjualan Bln Lalu` / `Sisa Piutang bln lalu`) juga terbaca. Kalau kosong, isi lewat tombol **Target & data bulan lalu** di web.

## Rumus

- Target s.d. hari ini = target sebulan ÷ jumlah hari dalam bulan × tanggal
- Realisasi vs target = total realisasi tanggal 1 s.d. hari ini ÷ target s.d. hari ini
- Pencapaian harian = realisasi hari ini ÷ (target sebulan ÷ jumlah hari)
- Perlu per hari = (target sebulan − total s.d. hari ini) ÷ sisa hari
- AR Days = sisa piutang hari ini ÷ penjualan bulan lalu × 30

## Template Excel

`template/LAPORAN-DAILY-template.xlsx` adalah file asli dengan rumus yang sudah diperbaiki. Dibuat ulang dengan:

```
python tools/buat_template.py "LAPORAN DAILY 2026.xlsx" template/LAPORAN-DAILY-template.xlsx --kosong
```

Tanpa `--kosong`, isian yang sudah ada dipertahankan (untuk memperbaiki file yang sedang dipakai).

## Pustaka

`vendor/xlsx.full.min.js` (SheetJS 0.18.5, Apache-2.0), `vendor/html2canvas.min.js` (1.4.1, MIT), dan `vendor/exceljs.min.js` (ExcelJS 4.4.0, MIT, dimuat saat Unduh Excel) disimpan lokal, tanpa CDN.
