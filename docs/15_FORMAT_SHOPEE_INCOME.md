# Format laporan Shopee "Penghasilan Saya → Sudah Dilepas → Export" (dicek 13 Nov 2026)

Contoh: toko **ukamimall**, 1–31 Agustus 2026: 49 pesanan, file `Income.sudah dilepas.id.20260801_20260831.xlsx`.
Diambil read-only lewat Seller Center (sub akun). File asli tidak disimpan karena berisi username pembeli.

## Sheet
- **Penghasilan**: 3 baris judul (grup, subgrup, nama kolom), lalu data. Kolom B "Lihat berdasarkan" bernilai **Order** (satu baris angka final per pesanan) atau **Sku** (baris produk; angka uangnya mengulang angka order).
- **Seller Fee**: per pesanan, berisi Biaya Platform, Biaya Gratis Ongkir XTRA, Biaya Layanan, Biaya Promosi, Biaya Lainnya.
- **Summary**: ringkasan per periode.

## Kolom penting (sheet Penghasilan, baris ke-3)
| Kolom | Nama | Pakai untuk |
|---|---|---|
| C | No. Pesanan | Kunci order |
| E / F | ID Produk / Nama Produk | Baris Sku; kode model ada di akhir nama (mis. `… AR32`) |
| G / H | Waktu Pesanan Dibuat / Tanggal Dana Dilepaskan | Periode |
| J | Tipe Pesanan | Normal / retur |
| **K** | **Total Penghasilan** | Dana cair (pengganti 24% flat) |
| L | Harga Produk | Omzet |
| M | Jumlah Pengembalian Dana ke Pembeli | Refund |
| N–T | Ongkir (dibayar pembeli, ke jasa kirim, gratis ongkir Shopee, retur) | |
| U–Y | Voucher & cashback penjual / co-fund | |
| Z | Biaya Administrasi (termasuk PPN 11%) | |
| AA | Biaya Proses Pesanan | |
| AB | Biaya Pembayaran | |
| AC–AE | Biaya Gratis Ongkir XTRA (per kategori) | |
| AF | Biaya Transaksi | |
| AG | Biaya Layanan Promo XTRA | |
| AH | Biaya Kampanye | |
| AI | Biaya Komisi AMS (affiliate) | Affiliate per order |
| AJ | Biaya Isi Saldo Otomatis (dari Penghasilan) | Iklan auto top-up (dipotong dari penghasilan) |
| AN | PPh 22 | Pajak dipungut marketplace |
| AO | Username (Pembeli) | **Tidak dibaca sistem** (data pribadi) |

## Catatan
- Laporan ini **tidak memuat Platform SKU**, hanya ID Produk & nama. Untuk HPP per varian perlu digabung dengan export **Pesanan Saya** (memuat SKU & variasi) memakai No. Pesanan.
- Contoh order `2608234QJUW7JQ`: harga 105.000 → dana cair 56.105 (53%). Potongan: admin 10.710, proses 1.250, pembayaran 1.890, ongkir XTRA 6.300, promo XTRA 4.725, **komisi AMS 12.365**, **isi saldo iklan 11.655**.
- Biaya iklan auto top-up dan komisi affiliate sudah ikut terpotong di "Total Penghasilan". Jangan dikurangkan dua kali dengan baris "IKLAN+Voucher"/"Affiliate" di spreadsheet.
- Unduhan dari panel browser tidak tersimpan otomatis ke disk. File diambil lewat halaman lalu dibaca langsung.

---

# Format Shopee "Pesanan Saya → Export" (toko y.e.y / Unique Official Akrilik, Agustus 2026)

File zip dipecah per 5.000 baris (`…_part_N_of_M.xlsx`). Satu baris = satu produk dalam pesanan. 50 kolom, di antaranya:
No. Pesanan · Status Pesanan · Alasan Pembatalan · Status Pembatalan/Pengembalian · No. Resi · Opsi Pengiriman · Waktu Pesanan Dibuat / Pembayaran / Pesanan Selesai · **Nomor Referensi SKU** · Nama Variasi · Harga Awal · **Harga Setelah Diskon** · **Jumlah** · Returned quantity · Subtotal Pesanan · Diskon Dari Penjual/Shopee · Voucher Ditanggung Penjual/Shopee · Ongkos Kirim · Total Pembayaran · Catatan dari Pembeli. Kolom pembeli (nama, telepon, alamat, username) **tidak dibaca**.
Export ini **tidak memuat biaya admin/layanan/komisi**; angka itu ada di laporan Penghasilan (dihubungkan lewat No. Pesanan).

## Angka Agustus (y.e.y)
| File | Baris | Pesanan | Harga setelah diskon × qty |
|---|---:|---:|---:|
| Order.all (export 8 Sep) | 26.045 | 21.366 | Selesai Rp 304,2 jt · Batal 4.755 baris Rp 93,6 jt · masih dikirim/masa retur ±Rp 85 jt |
| Order.completed (export 13 Nov) | 21.222 | 17.254 | Selesai Rp 387,2 jt (353 unit diretur) |

Cocok dengan spreadsheet: Shopee selesai Rp 387,2 jt + TikTok/Tokopedia Rp 37,9 jt ≈ Rp 425 jt vs total spreadsheet Rp 431,7 jt (selisih ±1,5%, kemungkinan toko Shopee lain & waktu tarik data).
Pelajaran: export "all" yang ditarik terlalu cepat (8 Sep) masih berisi ±4.000 pesanan yang belum selesai. Rekap bulanan sebaiknya ditarik setelah masa retur lewat (±H+14 setelah akhir bulan).
