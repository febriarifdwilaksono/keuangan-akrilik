"""Shopee monthly profit from Seller Centre exports.

Inputs (per shop, per month):
  * "Pesanan Saya" export: Order.completed.*.zip / Order.all.*.zip (or the .xlsx parts).
    One row per product line: status, SKU, qty, price after discount, returned qty.
  * optional "Penghasilan Saya -> Sudah Dilepas" export (Income.sudah dilepas.*.xlsx):
    real money released per order and every Shopee fee. Joined on No. Pesanan.
  * the owner's monthly spreadsheet for HPP (sheet "REKAP PENJUALAN", A:B).

Revenue and HPP come from the order export; fees come from the income report. Orders
without an income row are reported separately as "dana belum dilepas" so nothing is
silently estimated. Buyer columns (name, phone, address, username) are never read.

Usage:
  python -m keuangan.shopee ORDERS(.zip|.xlsx|dir) HPP.xlsx [--income INCOME.xlsx ...] [--out DIR]
"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import zipfile
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

from .recap import idr, model_key, rp
from .settlement import load_hpp

DONE = "Selesai"
CANCEL = re.compile(r"^batal|pembatalan", re.I)

# Income report: canonical fee field -> header in row 3 of sheet "Penghasilan".
INCOME_FIELDS = {
    "release": "Total Penghasilan",
    "refund": "Jumlah Pengembalian Dana ke Pembeli",
    "voucher_seller": "Voucher disponsor oleh Penjual",
    "admin": "Biaya Administrasi (termasuk PPN 11%)",
    "process": "Biaya Proses Pesanan",
    "payment": "Biaya Pembayaran",
    "transaction": "Biaya Transaksi",
    "promo_xtra": "Biaya Layanan Promo XTRA",
    "campaign": "Biaya Kampanye",
    "affiliate": "Biaya Komisi AMS",
    "ads_topup": "Biaya Isi Saldo Otomatis (dari Penghasilan)",
    "pph22": "PPh 22",
}
FREE_SHIP_PREFIX = "Biaya Gratis Ongkir XTRA"
FEE_LABEL = {
    "admin": "Biaya administrasi (incl. PPN)", "process": "Biaya proses pesanan",
    "payment": "Biaya pembayaran", "free_ship": "Biaya Gratis Ongkir XTRA",
    "transaction": "Biaya transaksi", "promo_xtra": "Biaya layanan Promo XTRA",
    "campaign": "Biaya kampanye", "affiliate": "Komisi affiliate (AMS)",
    "ads_topup": "Isi saldo iklan otomatis", "pph22": "PPh 22",
    "voucher_seller": "Voucher penjual", "refund": "Refund ke pembeli",
}


def num(v) -> int:
    """Shopee writes '10.000' (dot thousands) in text cells; numbers elsewhere."""
    if v in (None, "", "-"):
        return 0
    if isinstance(v, (int, float)):
        return int(round(v))
    s = str(v).strip().replace(".", "").replace(",", ".")
    try:
        return int(round(float(s)))
    except ValueError:
        return 0


def _books(src: Path):
    """Yield openpyxl worksheets from a .zip of parts, a folder of parts, or one .xlsx."""
    if src.is_dir():
        for p in sorted(src.glob("*.xlsx")):
            yield load_workbook(p, read_only=True, data_only=True).active
    elif src.suffix.lower() == ".zip":
        with zipfile.ZipFile(src) as z:
            for n in sorted(x for x in z.namelist() if x.lower().endswith(".xlsx")):
                yield load_workbook(io.BytesIO(z.read(n)), read_only=True, data_only=True).active
    else:
        yield load_workbook(src, read_only=True, data_only=True).active


@dataclass
class Line:
    order_no: str
    status: str
    sku: str
    model: str
    qty: int
    returned: int
    price: int
    hpp_unit: int | None

    @property
    def sold(self) -> int:
        return max(self.qty - self.returned, 0)

    @property
    def gross(self) -> int:
        return self.sold * self.price

    @property
    def hpp(self) -> int:
        return self.sold * (self.hpp_unit or 0)


@dataclass
class Month:
    lines: list[Line] = field(default_factory=list)
    status_count: dict = field(default_factory=lambda: defaultdict(int))
    status_value: dict = field(default_factory=lambda: defaultdict(int))
    income: dict = field(default_factory=dict)  # order_no -> fees dict
    ads_spend: int = 0        # Shopee Ads spend for the month, before VAT
    affiliate: int = 0        # affiliate (AMS) commission for the month
    voucher: int = 0          # optional: shop-funded vouchers (Voucher Toko), 0 when not used
    order_fee: int = 0        # per completed order fee (Shopee 'Biaya Proses Pesanan', Rp 1.250)
    fee_pct: float = 0.24     # marketplace deduction estimate used when no income report
    VAT = 0.11                # PPN charged on top of ad spend

    def done(self) -> list[Line]:
        return [l for l in self.lines if l.status == DONE]


def read_orders(src: Path, hpp: dict[str, int], m: Month) -> None:
    seen = set()
    for ws in _books(src):
        ws.reset_dimensions()
        rows = ws.iter_rows(values_only=True)
        h = [str(x or "").strip() for x in next(rows)]
        ix = {k: i for i, k in enumerate(h)}
        need = ["No. Pesanan", "Status Pesanan", "Nomor Referensi SKU", "Harga Setelah Diskon", "Jumlah"]
        missing = [c for c in need if c not in ix]
        if missing:
            raise ValueError(f"Bukan export Pesanan Saya Shopee; kolom hilang: {missing}")
        for r in rows:
            if not r or not r[ix["No. Pesanan"]]:
                continue
            g = lambda c: r[ix[c]] if c in ix and ix[c] < len(r) else None
            on = str(g("No. Pesanan")).strip()
            sku = str(g("Nomor Referensi SKU") or "").strip()
            key = (on, sku, str(g("Nama Variasi") or ""), str(g("Nama Produk") or ""))
            if key in seen:  # same line in two exports/parts
                continue
            seen.add(key)
            status = str(g("Status Pesanan") or "").strip()
            if status.startswith("Pesanan diterima"):
                status = "Diterima (masa retur)"
            qty = num(g("Jumlah"))
            price = num(g("Harga Setelah Diskon"))
            m.status_count[status] += 1
            m.status_value[status] += qty * price
            if not sku:  # fall back to the model code at the end of the product name
                mm = re.search(r"\b([A-Z]{1,8}\d{1,3})\s*$", str(g("Nama Produk") or "").strip())
                sku = mm.group(1) if mm else ""
            m.lines.append(Line(on, status, sku, model_key(sku), qty, num(g("Returned quantity")), price,
                                hpp.get(sku.upper())))


def read_income(path: Path, m: Month) -> int:
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb["Penghasilan"] if "Penghasilan" in wb.sheetnames else wb.active
    ws.reset_dimensions()
    rows = list(ws.iter_rows(values_only=True))
    hdr_i = next(i for i, r in enumerate(rows[:10]) if r and "No. Pesanan" in [str(x or "").strip() for x in r])
    h = [str(x or "").strip() for x in rows[hdr_i]]
    ix = {k: i for i, k in enumerate(h)}
    ship_cols = [i for i, k in enumerate(h) if k.startswith(FREE_SHIP_PREFIX)]
    n = 0
    for r in rows[hdr_i + 1:]:
        if not r or str(r[ix.get("Lihat berdasarkan", 1)] or "").strip() != "Order":
            continue  # "Sku" rows repeat the order totals
        on = str(r[ix["No. Pesanan"]] or "").strip()
        fees = {k: num(r[ix[c]]) for k, c in INCOME_FIELDS.items() if c in ix}
        fees["free_ship"] = sum(num(r[i]) for i in ship_cols)
        m.income[on] = fees
        n += 1
    return n


def summarize(m: Month) -> dict:
    done = m.done()
    orders = {l.order_no for l in done}
    with_inc = orders & set(m.income)
    t = defaultdict(int)
    for l in done:
        t["gross"] += l.gross; t["hpp"] += l.hpp; t["units"] += l.sold; t["returned"] += l.returned
        if l.order_no in with_inc:
            t["gross_inc"] += l.gross; t["hpp_inc"] += l.hpp
    for on in with_inc:
        for k, v in m.income[on].items():
            t["fee_" + k] += v
    t["orders"] = len(orders); t["orders_inc"] = len(with_inc)
    t["release"] = t.get("fee_release", 0)
    t["profit_inc"] = t["release"] - t["hpp_inc"]
    return dict(t)


def costs(m: Month) -> dict:
    """Monthly P&L for one shop using the owner's method (flat marketplace %, ads + VAT, ...)."""
    t = summarize(m)
    c = {"pesanan": t.get("orders", 0), "unit": t.get("units", 0), "omzet": t.get("gross", 0)}
    c["potongan"] = int(c["omzet"] * m.fee_pct)
    c["iklan"] = int(round(m.ads_spend * (1 + m.VAT)))
    c["affiliate"] = m.affiliate
    c["voucher"] = m.voucher
    c["biaya_pesanan"] = m.order_fee * c["pesanan"]
    c["hpp"] = t.get("hpp", 0)
    c["laba"] = c["omzet"] - sum(c[k] for k in ("potongan", "iklan", "affiliate", "voucher", "biaya_pesanan", "hpp"))
    return c


def by_model(m: Month) -> list:
    g = defaultdict(lambda: [0, 0, 0])
    for l in m.done():
        x = g[l.model]; x[0] += l.sold; x[1] += l.gross; x[2] += l.hpp
    return sorted(g.items(), key=lambda kv: -kv[1][1])


def render(m: Month, name: str) -> str:
    t = summarize(m)
    nohpp = [l for l in m.done() if l.hpp_unit is None]
    L = [f"# Laba — {name}", "",
         "_Omzet & HPP dari export pesanan marketplace (status Selesai, dikurangi unit retur). "
         "Biaya Shopee dari laporan Penghasilan, digabung per No. Pesanan._", "",
         "## Status pesanan (semua baris produk)", "", "| Status | Baris | Nilai |", "|---|---:|---:|"]
    for s, n in sorted(m.status_count.items(), key=lambda kv: -kv[1]):
        L.append(f"| {s} | {n:,} | {rp(m.status_value[s])} |".replace(",", "."))
    L += ["", "## Pesanan selesai", "", "| Pos | Nilai |", "|---|---:|",
          f"| Pesanan | {t.get('orders', 0):,} |".replace(",", "."),
          f"| Unit terjual (setelah retur) | {t.get('units', 0):,} · retur {t.get('returned', 0):,} |".replace(",", "."),
          f"| Omzet (harga setelah diskon) | {rp(t.get('gross', 0))} |",
          f"| HPP | {rp(t.get('hpp', 0))} |",
          f"| Margin kotor (sebelum biaya marketplace) | {rp(t.get('gross', 0) - t.get('hpp', 0))} |"]
    if nohpp:
        L += ["", f"⚠ {len(nohpp)} baris tanpa HPP (omzet {rp(sum(l.gross for l in nohpp))}); lihat `sku_tanpa_hpp.csv`."]
    if m.income:
        L += ["", f"## Biaya Shopee asli ({t['orders_inc']:,} dari {t['orders']:,} pesanan selesai punya data penghasilan)".replace(",", "."),
              "", "| Pos | Nilai |", "|---|---:|", f"| Omzet pesanan tsb | {rp(t['gross_inc'])} |"]
        for k in ["voucher_seller", "admin", "process", "payment", "free_ship", "transaction", "promo_xtra",
                  "campaign", "affiliate", "ads_topup", "pph22", "refund"]:
            v = t.get("fee_" + k, 0)
            if v:
                L.append(f"| {FEE_LABEL[k]} | {rp(v)} |")
        pct = (t["gross_inc"] - t["release"]) / t["gross_inc"] if t["gross_inc"] else 0
        L += [f"| = Dana dilepas | {rp(t['release'])} (potongan {pct:.1%} dari omzet) |",
              f"| − HPP | {rp(t['hpp_inc'])} |",
              f"| **Laba sebelum biaya tetap** | **{rp(t['profit_inc'])}** |"]
        miss = t["orders"] - t["orders_inc"]
        if miss:
            L.append(f"\n⚠ {miss:,} pesanan selesai belum ada di laporan Penghasilan yang dimasukkan "
                     "(beda toko, atau dana dilepas di bulan lain) → biayanya belum dihitung.".replace(",", "."))
    else:
        c = costs(m)
        g, h, fee, ads, order_fee = c["omzet"], c["hpp"], c["potongan"], c["iklan"], c["biaya_pesanan"]
        L += ["", "## Laba setelah potongan, iklan & affiliate", "", "| Pos | Nilai |", "|---|---:|",
              f"| Omzet | {rp(g)} |",
              f"| − Potongan marketplace (estimasi {m.fee_pct:.0%} flat, sama dengan spreadsheet) | {rp(fee)} |",
              f"| − Iklan {rp(m.ads_spend)} + PPN 11% | {rp(ads)} |",
              f"| − Affiliate | {rp(m.affiliate)} |"]
        if m.voucher:
            L.append(f"| − Voucher toko (dibiayai penjual) | {rp(m.voucher)} |")
        if m.order_fee:
            L.append(f"| − Biaya proses pesanan ({rp(m.order_fee)} × {t.get('orders', 0):,} pesanan) | {rp(order_fee)} |"
                     .replace(",", "."))
        L += [f"| − HPP | {rp(h)} |",
              f"| **Laba sebelum biaya tetap** | **{rp(c['laba'])}** |"]
        if not m.ads_spend or not m.affiliate:
            L.append("\n⚠ Biaya iklan dan/atau affiliate belum diisi (pakai `--iklan` dan `--affiliate`).")
    L += ["", "## 20 model omzet terbesar", "", "| Model | Unit | Omzet | HPP | Margin kotor |", "|---|---:|---:|---:|---:|"]
    for k, (u, g, h) in by_model(m)[:20]:
        L.append(f"| {k} | {u:,} | {rp(g)} | {rp(h)} | {(g - h) / g:.0%} |".replace(",", ".") if g else f"| {k} | {u} | - | - | - |")
    return "\n".join(L) + "\n"


def write(m: Month, out: Path, name: str) -> Path:
    out.mkdir(parents=True, exist_ok=True)
    (out / "laporan_shopee.md").write_text(render(m, name), encoding="utf-8")
    with open(out / "laba_per_model.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f); w.writerow(["model", "unit", "omzet_idr", "hpp_idr", "margin_kotor_idr"])
        for k, (u, g, h) in by_model(m):
            w.writerow([k, u, g, h, g - h])
    with open(out / "sku_tanpa_hpp.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f); w.writerow(["sku", "unit", "omzet_idr"])
        agg = defaultdict(lambda: [0, 0])
        for l in m.done():
            if l.hpp_unit is None:
                agg[l.sku][0] += l.sold; agg[l.sku][1] += l.gross
        for s, (u, g) in sorted(agg.items(), key=lambda kv: -kv[1][1]):
            w.writerow([s, u, g])
    return out / "laporan_shopee.md"


def main(argv=None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("orders", type=Path)
    ap.add_argument("hpp", type=Path)
    ap.add_argument("--income", type=Path, nargs="*", default=[])
    ap.add_argument("--out", type=Path)
    ap.add_argument("--iklan", type=int, default=0, help="biaya iklan Shopee sebulan (sebelum PPN), rupiah")
    ap.add_argument("--affiliate", type=int, default=0, help="komisi affiliate sebulan, rupiah")
    ap.add_argument("--voucher", type=int, default=0,
                    help="opsional: voucher toko yang dibiayai penjual sebulan, rupiah (kosongkan bila tidak membuat voucher)")
    ap.add_argument("--biaya-pesanan", type=int, default=1250, help="biaya proses per pesanan selesai, rupiah")
    ap.add_argument("--potongan", type=float, default=24.0, help="estimasi potongan marketplace, persen")
    a = ap.parse_args(argv)
    m = Month(ads_spend=a.iklan, affiliate=a.affiliate, voucher=a.voucher, order_fee=a.biaya_pesanan, fee_pct=a.potongan / 100)
    read_orders(a.orders, load_hpp(a.hpp), m)
    for p in a.income:
        print(f"  penghasilan {p.name}: {read_income(p, m)} pesanan")
    name = a.orders.stem
    out = a.out or Path("HASIL") / f"Shopee {name}"
    p = write(m, out, name)
    t = summarize(m)
    print(f"Laporan: {p}")
    print(f"  selesai {t.get('orders', 0)} pesanan · omzet {rp(t.get('gross', 0))} · HPP {rp(t.get('hpp', 0))}")
    if m.income:
        print(f"  dengan data penghasilan: {t['orders_inc']} pesanan · dana dilepas {rp(t['release'])} · laba {rp(t['profit_inc'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
