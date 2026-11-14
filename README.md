# Keuangan Akrilik

Agen keuangan untuk usaha akrilik (Shopee, Tokopedia, TikTok Shop). Berjalan lokal, tanpa API berbayar.
Terpisah dari aplikasi **Auto design Akrilik** (agen design ganci/tuding).

## Isi

| Perintah | Fungsi |
|---|---|
| `scripts\bulanan.bat` | Rekap bulanan semua toko dari `DATA\<YYYY-MM>\` (berisi `bulan.json` + export pesanan) |
| `scripts\shopee.bat` | Laba Shopee dari export "Pesanan Saya" + master HPP |
| `scripts\potongan.bat` | Laba dari potongan marketplace asli (export EasyBoss template "Keuangan") |
| `scripts\rekap.bat` | Rekap dari spreadsheet keuangan |

Kode: `keuangan/` (`recap`, `settlement`, `shopee`, `tiktok`, `monthly`). Skema HPP: `docs/20_SKEMA_KEUANGAN_HPP.md`.

## Folder data

```
DATA\    file export marketplace & bulan.json (tidak masuk git)
HASIL\   laporan keluaran (tidak masuk git)
```

Data keuangan asli tidak pernah di-commit: `DATA/`, `HASIL/`, dan semua `.xlsx/.xls/.zip` diabaikan git.

## Instal

Klik dua kali `install.bat` (butuh Python 3.11+). Installer membuat `.venv`, memasang pustaka, lalu menjalankan tes.

## Status

- F1/F2 berjalan (rekap, potongan, Shopee, TikTok, bulanan).
- F3/F4 (HPP dari CDR, versi HPP) belum.
- Perlu dicek: kemungkinan biaya iklan/afiliasi Shopee terhitung dua kali di `monthly.py` vs `bulan.json`.

Uang dalam rupiah bilangan bulat; waktu disimpan UTC, ditampilkan WIB.
