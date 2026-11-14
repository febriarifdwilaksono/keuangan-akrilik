import zipfile

from openpyxl import Workbook

from keuangan.shopee import Month, num, read_income, read_orders, render, summarize

OH = ["No. Pesanan", "Status Pesanan", "Nama Produk", "Nomor Referensi SKU", "Nama Variasi",
      "Harga Setelah Diskon", "Jumlah", "Returned quantity", "Nama Penerima"]
HPP = {"AR32-VCK-GLASSES": 5000, "VCK-RMUV10-MODEL-B-2MM": 1500}


def _orders(path, rows):
    wb = Workbook(); ws = wb.active; ws.append(OH)
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


def test_completed_lines_returns_and_text_numbers(tmp_path):
    p = _orders(tmp_path / "o.xlsx", [
        ["A1", "Selesai", "Rak", "AR32-VcK-Glasses", "Default", "35.000", 2, 1, "Rahasia"],
        ["A2", "Batal", "Rak", "AR32-VcK-Glasses", "Default", "35.000", 1, 0, "Rahasia"],
        ["A3", "Selesai", "Tuding RMUV10", "Vck-RMUV10-MODEL-B-2mm", "B", 5000, 3, 0, "Rahasia"],
        ["A4", "Selesai", "Stand Akrilik AS7", "", "", 10000, 1, 0, "Rahasia"],
    ])
    m = Month(); read_orders(p, HPP, m)
    t = summarize(m)
    assert num("35.000") == 35000
    assert t["orders"] == 3 and t["units"] == 1 + 3 + 1 and t["returned"] == 1
    assert t["gross"] == 35000 + 15000 + 10000
    assert t["hpp"] == 5000 + 4500  # AS7 has no HPP
    assert m.status_count["Batal"] == 1
    md = render(m, "uji")
    assert "Rahasia" not in md and "tanpa HPP" in md and "AS7" in md


def test_zip_of_parts_and_income_join(tmp_path):
    part = _orders(tmp_path / "p1.xlsx", [["A1", "Selesai", "Rak", "AR32-VcK-Glasses", "D", "35.000", 1, 0, "x"]])
    z = tmp_path / "Order.completed.zip"
    with zipfile.ZipFile(z, "w") as f:
        f.write(part, "Order.completed_part_1_of_1.xlsx")
    wb = Workbook(); ws = wb.active; ws.title = "Penghasilan"
    ws.append(["Informasi Pesanan"]); ws.append([""])
    ws.append(["No.", "Lihat berdasarkan", "No. Pesanan", "Total Penghasilan", "Biaya Administrasi (termasuk PPN 11%)",
               "Biaya Gratis Ongkir XTRA - Ukuran Biasa (Kategori D)", "Biaya Komisi AMS", "Username (Pembeli)"])
    ws.append([1, "Order", "A1", 21990, -3570, -2100, -1000, "pembeli"])
    ws.append([2, "Sku", "A1", 21990, -3570, -2100, -1000, ""])
    wb.save(tmp_path / "inc.xlsx")
    m = Month(); read_orders(z, HPP, m)
    assert read_income(tmp_path / "inc.xlsx", m) == 1  # Sku row ignored
    t = summarize(m)
    assert t["release"] == 21990 and t["fee_free_ship"] == -2100 and t["fee_affiliate"] == -1000
    assert t["profit_inc"] == 21990 - 5000
    assert "pembeli" not in render(m, "uji")


def test_ads_with_vat_and_affiliate(tmp_path):
    p = _orders(tmp_path / "o.xlsx", [["A1", "Selesai", "Rak", "AR32-VcK-Glasses", "D", 100000, 1, 0, "x"]])
    m = Month(ads_spend=10000, affiliate=5000, fee_pct=0.24); read_orders(p, HPP, m)
    md = render(m, "uji")
    # 100000 - 24000 - 11100 - 5000 - 5000
    assert "Rp 54.900" in md and "Rp 11.100" in md


def test_optional_shop_voucher(tmp_path):
    p = _orders(tmp_path / "o.xlsx", [["A1", "Selesai", "Rak", "AR32-VcK-Glasses", "D", 100000, 1, 0, "x"]])
    m = Month(); read_orders(p, HPP, m)
    assert "Voucher toko" not in render(m, "uji")
    m.voucher = 2000
    md = render(m, "uji")
    assert "Voucher toko" in md and "Rp 69.000" in md  # 100000 - 24000 - 5000 - 2000


def test_per_order_fee(tmp_path):
    p = _orders(tmp_path / "o.xlsx", [["A1", "Selesai", "Rak", "AR32-VcK-Glasses", "D", 100000, 1, 0, "x"],
                                      ["A2", "Selesai", "Rak", "AR32-VcK-Glasses", "D", 100000, 1, 0, "x"]])
    m = Month(order_fee=1250); read_orders(p, HPP, m)
    md = render(m, "uji")
    assert "Rp 2.500" in md and "Rp 139.500" in md  # 200000-48000-2500-10000
