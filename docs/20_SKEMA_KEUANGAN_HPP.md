# Skema Agen Keuangan & HPP Pasti (A13 Finance & Margin)

Versi rancangan: 13 Nov 2026 · Dasar: `Agustus 2026.xlsx` (spreadsheet keuangan pemilik) + export EasyBoss + file CorelDRAW di Google Drive.
Status: **rancangan, belum ada kode.**

---

## 1. Cara kerja spreadsheet sekarang (Agustus 2026)

**Sheet `REKAP PENJUALAN`**
- Kolom A–B: master HPP, 2.946 SKU → HPP (angka diketik manual).
- Kolom E–K: 20.420 baris penjualan berisi jumlah, SKU, harga jual, HPP (VLOOKUP ke A–B), total jual, total HPP, untung.
- Baris ringkasan di bawah:

| Pos | Agustus | Cara hitung sekarang |
|---|---|---|
| Total harga jual | Rp 431.688.179 | Jumlah baris |
| Total HPP | Rp 125.406.915 | VLOOKUP |
| "Pajak" | Rp 103.605.163 | **Flat 24% × total jual** |
| Iklan + voucher | Rp 69.757.222 | Diketik |
| Affiliate | Rp 21.433.278 | Diketik |
| Biaya transaksi | Rp 21.290.000 | Diketik |
| Fee assembling / IT / design / target | Rp 1,70 jt / 2,16 jt / 1,32 jt / 1 jt | Rumus % |
| **Bruto (laba)** | **Rp 84.027.091** | Sisa |

**Sheet `BRUTO > NETTO`**
- Bruto dibagi: gaji 40%, operasional 10%, kas 50%.
- Gaji: 19 karyawan (gaji pokok, hari masuk, bonus, kasbon → total transfer).
- Operasional: listrik, internet, kontrakan, air, lainnya, lembur = Rp 16,44 jt, padahal jatahnya Rp 8,40 jt → **defisit Rp 8,04 jt**, ditutup dari kas.
- Kas dibagi: Dadi 10%, Fajri 10%, Ebi 30%, perusahaan 50%.

## 2. Masalah yang ditemukan di spreadsheet

| # | Masalah | Dampak |
|---|---|---|
| K1 | Baris penjualan tidak punya tanggal, nomor order, toko, atau platform | Tidak bisa dicek ganda, direkonsiliasi, atau dipisah per toko/kanal |
| K2 | "Pajak" dihitung flat 24% dari total jual, padahal potongan marketplace (komisi, biaya layanan, ongkir program, voucher) berbeda per order/toko | Laba bisa meleset jutaan rupiah per bulan. Export EasyBoss sudah punya angka asli: *Release Amount, Commission, Service Charges, Discount, Seller Paid Shipping Fee, Refund* |
| K3 | *(Dikoreksi 13 Nov setelah F1)* Di Agustus semua SKU penjualan ditemukan di master HPP, karena VLOOKUP tidak membedakan huruf besar/kecil (`…-3SLOT` vs `…-3slot`). Risikonya tetap ada: rumus `IFERROR → ""` membuat SKU yang benar-benar hilang terhitung HPP 0 tanpa peringatan | F1 memberi peringatan untuk SKU tanpa HPP |
| K4 | HPP adalah angka ketikan per SKU, satu varian satu angka; tidak jelas asal hitungannya | Tidak bisa diperbarui otomatis saat harga akrilik naik |
| K5 | Retur/refund/pembatalan tidak terlihat di baris penjualan | Omzet terlalu tinggi |
| K6 | Angka uang berupa desimal (mis. 84.027.090,9292) | Selisih pembulatan |
| K7 | Data gaji (nama, bank, kasbon) satu file dengan data penjualan | Data pribadi karyawan ikut terbuka bagi siapa pun yang membuka rekap |
| K8 | Iklan, affiliate, dan biaya transaksi diketik sebagai satu angka per bulan | Tidak tahu SKU/toko mana yang untung setelah iklan |

## 3. Alur data baru

```
EasyBoss export "Keuangan" (harian/mingguan)   →  impor & cek ganda (Order No.+SKUID+Variation)
  per baris produk: tanggal, toko, platform,       ↓
  Release Amount, Commission, Service Charges,  sales_lines (per item terjual)
  Discount, Shipping, Refund, status               ↓  + HPP per SKU (dari hpp_versions)
                                                 laba per item / SKU / toko / hari
Laporan iklan & affiliate per toko (impor)    →  cost_entries (dialokasikan ke SKU/toko)
Biaya operasional & gaji (input manual)       →  cost_entries / payroll (akses terbatas)
                                                   ↓
                                    Laporan bulanan = format sheet Anda (bruto → netto → pembagian)
```

**Sumber kebenaran:**
- **Omzet & potongan:** angka asli per order dari EasyBoss/settlement, bukan 24% flat. Selama angka asli belum ada, potongan dihitung dengan tarif estimasi dan **diberi label "estimasi"**.
- **HPP:** dari kalkulasi file desain (§5), dengan versi bertanggal.
- **Biaya bulanan:** input manual di aplikasi atau tetap di spreadsheet, lalu diimpor.

## 4. Tabel data

| Tabel | Isi utama |
|---|---|
| `sales_lines` | order_no, platform, store, order_time, paid_time, status, platform_sku, model_key, variation, qty, unit_price_idr, gross_idr, discount_idr, commission_idr, service_fee_idr, shipping_seller_idr, refund_idr, release_idr, source_file, is_estimate |
| `sku_map` | platform_sku (asli) → model_key + variant_key; menormalkan `Vck-RMUV10…`/`AR23-VCK…`; SKU kosong → kode dari judul |
| `products` / `variants` | model_key (mis. RMUV19), varian (Model A–E, 2 mm/3 mm, warna), link file CDR di Drive |
| `design_measurements` | variant, cdr_file_id, versi file, luas bahan per lapisan (mm²), panjang jalur potong (mm), jumlah lubang/engrave, luas cetak UV (mm²), jumlah warna/putih, dimensi kotak, tanggal ukur |
| `cost_rates` | harga akrilik per lembar per tebal/warna, ukuran lembar, yield nesting, tarif laser per menit, kecepatan potong per tebal, biaya tinta UV per cm², tarif tenaga per menit, consumable (ring ganci, baut, magnet, plastik, dus, lakban, stiker), packing — semua bertanggal berlaku |
| `hpp_versions` | variant, hpp_idr, rincian komponen, cost_rate_version, measured_from, valid_from, approved_by |
| `cost_entries` | tanggal, kategori (iklan, voucher, affiliate, biaya transaksi, listrik, internet, sewa, air, lembur, lainnya, fee assembling/IT/design/target), store/sku bila ada, amount_idr, bukti, is_estimate |
| `allocation_rules` | pembagian bruto (gaji 40%, operasional 10%, kas 50%) dan pembagian kas (Dadi 10%, Fajri 10%, Ebi 30%, perusahaan 50%), bertanggal |
| `payroll` (**akses khusus pemilik**) | karyawan, gaji pokok, hari kerja, bonus, kasbon, total transfer — tidak pernah dikirim ke AI |
| `monthly_close` | bulan, angka final per pos, status draft/final, siapa yang menutup |

Semua uang dalam **rupiah bilangan bulat**, dan semua waktu dalam UTC (tampil WIB).

## 5. HPP pasti dari file CorelDRAW

Tujuan: HPP dihitung dari **ukuran nyata desain**, bukan tebakan. Repo ini sudah punya otomasi CorelDRAW (`app/design/corel.py`), jadi pembacaan file CDR memakai jalur yang sama, 100% lokal.

**Langkah per varian:**
1. **Hubungkan file.** Buat daftar `model_key/varian → file CDR` di Google Drive. Disarankan memakai nama file yang memuat kode model, misalnya `RMUV19_ModelA_2mm.cdr`.
2. **Ukur otomatis** lewat CorelDRAW di laptop:
   - luas bahan = kotak pembatas setiap bagian (atau luas bentuk + jarak antarbagian), per tebal/warna;
   - panjang garis potong (outline merah/hairline sesuai standar warna Turbo Laser Anda) → waktu laser = panjang ÷ kecepatan potong tebal itu;
   - luas area cetak UV (objek di layer cetak) + adanya tinta putih/varnish;
   - jumlah komponen tambahan dari BOM (ring, rantai, baut).
3. **Hitung:**

```
HPP varian = bahan akrilik      (luas ÷ yield nesting × harga per mm² sesuai tebal & warna)
           + laser              (panjang potong ÷ kecepatan × tarif per menit)
           + UV                 (luas cetak × biaya tinta per cm² + waktu mesin, hanya produk "UV")
           + tenaga             (menit assembling/finishing standar × tarif)
           + consumable/BOM     (ring, baut, magnet, plastik, dll.)
           + packing            (dus/plastik/lakban/stiker per paket, dibagi per item)
           + cadangan reject    (% scrap/rework dari data QC)
```

4. **Cek & setujui.** HPP baru dibandingkan dengan HPP lama di spreadsheet. Selisih >15% ditandai untuk dicek manusia sebelum dipakai.
5. **Perbarui.** Bila harga akrilik/tarif berubah, semua HPP dihitung ulang otomatis menjadi versi baru, tanpa membuka CorelDRAW lagi.

**Yang perlu dipastikan dulu:**
- standar warna/garis potong di file CDR;
- apakah satu file berisi satu varian atau banyak;
- harga beli akrilik per lembar & tebal;
- kecepatan potong per tebal di Turbo Laser;
- biaya tinta UV;
- daftar consumable per model.

## 6. Laporan yang dihasilkan

1. **Laporan bulanan dengan format sheet Anda:** total jual → potongan marketplace asli → iklan/affiliate → HPP → fee → **bruto** → pembagian gaji/operasional/kas → pembagian kas per orang.
2. **Laba per SKU/model** setelah potongan & alokasi iklan, termasuk daftar SKU yang **rugi**.
3. **Laba per toko dan per platform** (Shopee / TikTok-Tokopedia).
4. **Peringatan otomatis:**
   - SKU terjual tanpa HPP (kasus K3);
   - operasional melebihi jatah 10%;
   - order terhitung ganda;
   - retur/refund besar.
5. **Tanya-jawab:** misalnya "Model RMUV19 untung berapa bulan ini setelah iklan?" Jawabannya berisi angka, periode, dan sumber. AI hanya membaca angka hasil hitungan; data gaji tidak ikut.

## 7. Batasan

- Keuangan dihitung oleh **kode biasa**, bukan oleh AI. AI hanya merangkum, menjelaskan, dan menandai keanehan.
- Tidak ada transfer, pembayaran, atau perubahan harga otomatis.
- Data gaji dan bank karyawan tidak dikirim ke layanan AI mana pun.
- Pajak resmi (PPh) tidak dihitung sistem. Sistem hanya mencatat potongan yang muncul di settlement; konfirmasikan ke konsultan pajak.

## 8. Urutan pembangunan yang diusulkan

| Langkah | Hasil | Butuh dari pemilik |
|---|---|---|
| F1 | Impor spreadsheet Agustus → laporan bulanan identik dengan sheet Anda + daftar 92 SKU tanpa HPP | Tidak ada (file sudah ada) |
| F2 | Impor export EasyBoss "Keuangan" → potongan marketplace asli per order, laba per SKU/toko | Template export dengan kolom nilai (Release Amount, Commission, Service Charges, Discount, Seller Paid Shipping Fee, Refund, Order/Payment Time) |
| F3 | Pembaca CDR + kalkulator HPP untuk 20 model terlaris; dibandingkan dengan HPP lama | Akses folder Drive desain, harga akrilik, kecepatan laser, consumable |
| F4 | HPP untuk semua model, iklan per toko, laporan otomatis + peringatan | Laporan iklan/affiliate per toko |
