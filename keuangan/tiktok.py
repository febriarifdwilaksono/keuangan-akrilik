"""TikTok Shop / Tokopedia monthly profit from the Seller Center order export (CSV).

Export: Pesanan -> Kelola pesanan -> tab "Selesai" -> Ekspor -> CSV. The file covers up to
12 months; this module keeps only orders created in the requested month (WIB).
Revenue per line = SKU Subtotal Before Discount - SKU Seller Discount (platform discounts are
paid by TikTok, not the seller), reduced pro rata for returned units. Buyer columns are not read.

Usage:
  python -m keuangan.tiktok ORDERS.csv HPP.xlsx --bulan 2026-08 [--iklan RP] [--affiliate RP] [--out DIR]
"""
from __future__ import annotations

import argparse
import csv
import re
import sys
from datetime import datetime
from pathlib import Path

from .recap import model_key, rp
from .settlement import load_hpp
from .shopee import DONE, Line, Month, num, summarize, write

DATE_FORMATS = ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S")


def _month(s: str) -> str | None:
    s = (s or "").strip()
    for f in DATE_FORMATS:
        try:
            return datetime.strptime(s, f).strftime("%Y-%m")
        except ValueError:
            pass
    return None


def read_orders(path: Path, hpp: dict[str, int], m: Month, month: str) -> int:
    raw = Path(path).read_text(encoding="utf-8-sig")
    dialect = csv.Sniffer().sniff(raw[:5000], delimiters=",;\t")
    rows = list(csv.reader(raw.splitlines(), dialect))
    h = [x.strip() for x in rows[0]]
    ix = {k: i for i, k in enumerate(h)}
    need = ["Order ID", "Order Status", "Seller SKU", "Quantity", "SKU Subtotal Before Discount", "Created Time"]
    missing = [c for c in need if c not in ix]
    if missing:
        raise ValueError(f"Bukan export pesanan TikTok Shop; kolom hilang: {missing}")
    if "E+" in raw[:20000] and re.search(r"\d,\d+E\+\d+", raw[:20000]):
        raise ValueError("Nomor pesanan berbentuk 5,8E+17 (file pernah disimpan ulang di Excel). Pakai CSV asli dari TikTok.")
    seen, n = set(), 0
    for r in rows[1:]:
        if len(r) < len(h) - 5:
            continue  # description/garbled row
        g = lambda c: r[ix[c]].strip() if c in ix else ""
        if _month(g("Created Time")) != month:
            continue
        key = (g("Order ID"), g("SKU ID"), g("Variation"))
        if key in seen:
            continue
        seen.add(key)
        status = g("Order Status")
        qty = num(g("Quantity"))
        gross = num(g("SKU Subtotal Before Discount")) - num(g("SKU Seller Discount"))
        price = gross // qty if qty else 0
        sku = g("Seller SKU")
        m.status_count[status] += 1
        m.status_value[status] += gross
        m.lines.append(Line(g("Order ID"), DONE if status == "Selesai" else status, sku, model_key(sku), qty,
                            num(g("Sku Quantity of return")), price, hpp.get(sku.upper())))
        n += 1
    return n


def main(argv=None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("orders", type=Path)
    ap.add_argument("hpp", type=Path)
    ap.add_argument("--bulan", required=True, help="YYYY-MM, mis. 2026-08")
    ap.add_argument("--iklan", type=int, default=0)
    ap.add_argument("--affiliate", type=int, default=0)
    ap.add_argument("--voucher", type=int, default=0)
    ap.add_argument("--biaya-pesanan", type=int, default=0, help="biaya per pesanan selesai (TikTok: 0, sudah termasuk potongan)")
    ap.add_argument("--potongan", type=float, default=24.0)
    ap.add_argument("--out", type=Path)
    a = ap.parse_args(argv)
    m = Month(ads_spend=a.iklan, affiliate=a.affiliate, voucher=a.voucher, order_fee=a.biaya_pesanan, fee_pct=a.potongan / 100)
    n = read_orders(a.orders, load_hpp(a.hpp), m, a.bulan)
    name = f"TikTok Shop {a.bulan}"
    p = write(m, a.out or Path("HASIL") / name, name)
    t = summarize(m)
    print(f"Laporan: {p}\n  {n} baris di {a.bulan} · selesai {t.get('orders', 0)} pesanan · omzet {rp(t.get('gross', 0))} · HPP {rp(t.get('hpp', 0))}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
