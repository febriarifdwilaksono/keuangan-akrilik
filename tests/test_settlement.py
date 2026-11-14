from openpyxl import Workbook

from keuangan.settlement import parse, render, write

HDR = ["Platform", "Store", "Order No.", "Order Status", "SKUID", "Platform SKU", "Variation",
       "Product Quantity", "Product Total Price (IDR)", "Release Amount", "Commission IDR"]


def _export(path, rows):
    wb = Workbook(); ws = wb.active
    ws.append(HDR)
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


HPP = {"AR32-VCK-GLASSES": 5000, "RMUV19-A": 1500}


def test_order_money_counted_once_and_split_by_line_value(tmp_path):
    p = _export(tmp_path / "e.xlsx", [
        # one order, two products; order-level release/commission repeat on both lines
        ["Shopee", "Unique", "100", "Pending", "1", "AR32-VcK-Glasses", "Default", 2, 30000, 32000, 4000],
        ["Shopee", "Unique", "100", "Pending", "2", "RMUV19-A", "A", 1, 10000, 32000, 4000],
    ])
    st = parse(p, HPP)
    t = st.totals()
    assert t["release"] == 32000 and t["commission"] == 4000  # not doubled
    a, b = st.lines
    assert (a.release, b.release) == (24000, 8000)            # 3:1 by product total
    assert t["hpp"] == 2 * 5000 + 1500
    assert t["deductions"] == 40000 - 32000
    assert t["profit"] == 32000 - 11500


def test_duplicate_feed_and_cancelled_and_missing_hpp(tmp_path):
    p = _export(tmp_path / "e.xlsx", [
        ["TikTok", "Unique", "200", "Pending", "9", "AR32-VcK-Glasses", "Default", 1, 20000, 15000, 2000],
        ["Tokopedia&Shop", "Unique", "200", "Pending", "9", "AR32-VcK-Glasses", "Default", 1, 20000, 15000, 2000],
        ["Shopee", "Unique", "300", "Cancelled", "1", "AR32-VcK-Glasses", "Default", 1, 20000, 0, 0],
        ["Shopee", "Unique", "400", "Pending", "5", "S18-Unknown", "X", 1, 10000, 8000, 1000],
        ["TikTok", "Unique", "500", "Closed", "1", "AR32-VcK-Glasses", "Default", 1, 20000, 0, 0],
        ["TikTok", "Unique", "600", "Completed-Returned and Refunded", "1", "AR32-VcK-Glasses", "Default", 1, 20000, -3000, 0],
    ])
    st = parse(p, HPP)
    assert st.duplicates == 1 and st.cancelled == 2 and st.returned == 1
    assert len({l.order_no for l in st.lines}) == 3
    ret = [l for l in st.lines if l.order_no == "600"][0]
    assert ret.hpp == 0 and ret.release == -3000
    md = render(st, "uji")
    assert "tanpa HPP" in md and "Per toko" in md
    write(st, tmp_path / "out", "uji")
    assert "S18-Unknown" in (tmp_path / "out" / "sku_tanpa_hpp.csv").read_text(encoding="utf-8-sig")


def test_missing_value_columns_reported(tmp_path):
    wb = Workbook(); ws = wb.active
    ws.append(["Order No.", "Platform SKU", "Product Quantity"])
    ws.append(["1", "RMUV19-A", 2])
    wb.save(tmp_path / "e.xlsx")
    st = parse(tmp_path / "e.xlsx", HPP)
    assert "release" in st.missing_cols
    assert "belum diekspor" in render(st, "uji")
