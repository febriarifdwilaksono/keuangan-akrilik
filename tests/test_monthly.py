import json

from openpyxl import Workbook, load_workbook

from keuangan.monthly import compute, write

OH = ["No. Pesanan", "Status Pesanan", "Nama Produk", "Nomor Referensi SKU", "Nama Variasi",
      "Harga Setelah Diskon", "Jumlah", "Returned quantity", "Nama Penerima"]
TH = ["Order ID", "Order Status", "SKU ID", "Seller SKU", "Variation", "Quantity", "Sku Quantity of return",
      "SKU Subtotal Before Discount", "SKU Seller Discount", "Created Time", "Recipient"]


def _setup(tmp_path):
    hpp = Workbook(); ws = hpp.active; ws.title = "REKAP PENJUALAN"
    ws.append(["SKU", "HPP"]); ws.append(["AR32-VcK-Glasses", 5000])
    hpp.save(tmp_path / "hpp.xlsx")
    o = Workbook(); ws = o.active; ws.append(OH)
    ws.append(["A1", "Selesai", "Rak", "AR32-VcK-Glasses", "D", 100000, 1, 0, "Rahasia"])
    ws.append(["A2", "Selesai", "Rak", "XX9-Unknown", "D", 50000, 1, 0, "Rahasia"])
    o.save(tmp_path / "shopee.xlsx")
    (tmp_path / "tiktok.csv").write_text(",".join(TH) + "\n" +
                                         "T1,Selesai,s,AR32-VcK-Glasses,D,1,0,40000,0,05/08/2026 10:00:00,Rahasia\n",
                                         encoding="utf-8")
    (tmp_path / "bulan.json").write_text(json.dumps({
        "bulan": "2026-08", "hpp": str(tmp_path / "hpp.xlsx"), "potongan_persen": 24,
        "fee_internal": {"Fee IT": 1000},
        "toko": [{"nama": "S", "platform": "shopee", "pesanan": "shopee.xlsx", "iklan": 10000, "affiliate": 2000},
                 {"nama": "T", "platform": "tiktok", "pesanan": "tiktok.csv", "iklan": 0, "affiliate": 0}]}),
        encoding="utf-8")


def test_monthly_workbook(tmp_path):
    _setup(tmp_path)
    res = compute(tmp_path)
    s, t = (x["costs"] for x in res["shops"])
    # Shopee: 150000 - 36000 - 11100 - 2000 - 2*1250 - 5000
    assert s["laba"] == 150000 - 36000 - 11100 - 2000 - 2500 - 5000
    assert t["biaya_pesanan"] == 0 and t["laba"] == 40000 - 9600 - 5000
    out = write(res, tmp_path / "rekap.xlsx")
    wb = load_workbook(out)
    assert wb.sheetnames == ["REKAP", "PER MODEL", "TANPA HPP", "PER TOKO", "SUMBER"] or \
        set(wb.sheetnames) == {"REKAP", "PER MODEL", "PER TOKO", "TANPA HPP", "SUMBER"}
    rekap = [r for r in wb["REKAP"].iter_rows(values_only=True)]
    total = next(r for r in rekap if r[0] == "TOTAL")
    assert total[-1] == s["laba"] + t["laba"]
    after = next(r for r in rekap if r[0] == "LABA SETELAH FEE INTERNAL")
    assert after[1] == s["laba"] + t["laba"] - 1000
    assert any(r[1] == "XX9-Unknown" for r in wb["TANPA HPP"].iter_rows(values_only=True))
    assert not any("Rahasia" in str(c) for ws in wb for r in ws.iter_rows(values_only=True) for c in r)
