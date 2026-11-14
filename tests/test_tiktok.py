from keuangan.shopee import Month, render, summarize
from keuangan.tiktok import read_orders

H = ["Order ID", "Order Status", "SKU ID", "Seller SKU", "Variation", "Quantity", "Sku Quantity of return",
     "SKU Subtotal Before Discount", "SKU Seller Discount", "SKU Platform Discount", "Created Time", "Recipient"]


def test_month_filter_seller_discount_and_returns(tmp_path):
    rows = [H, ["Platform unique order ID"] + [""] * 11,
            ["1", "Selesai", "s1", "AR32-VcK-Glasses", "D", "2", "1", "60000", "10000", "5000", "10/08/2026 10:00:00", "Rahasia"],
            ["1", "Selesai", "s1", "AR32-VcK-Glasses", "D", "2", "1", "60000", "10000", "5000", "10/08/2026 10:00:00", "Rahasia"],
            ["2", "Selesai", "s2", "AR32-VcK-Glasses", "D", "1", "0", "30000", "0", "0", "02/09/2026 10:00:00", "Rahasia"]]
    p = tmp_path / "t.csv"
    p.write_text("﻿" + "\n".join(",".join(r) for r in rows), encoding="utf-8")
    m = Month()
    assert read_orders(p, {"AR32-VCK-GLASSES": 5000}, m, "2026-08") == 1  # dup + September dropped
    t = summarize(m)
    assert t["units"] == 1 and t["gross"] == 25000 and t["hpp"] == 5000  # (60000-10000)/2 per unit
    assert "Rahasia" not in render(m, "uji")
