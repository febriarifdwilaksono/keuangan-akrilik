"""F2: real marketplace deductions per order from an EasyBoss order export.

Replaces the flat 24% "pajak" with what each order actually releases to the seller.

Input:  EasyBoss "Export Order" (.xlsx), template "Keuangan", *Display by product*.
        Required columns: Order No., Platform SKU, Product Quantity, and at least one of
        Release Amount / Product Total Price. Optional: Store, Platform, SKUID, Variation,
        Order Status, Order Time, Commission, Service Charges, Discount Value,
        Seller Paid Shipping Fee, Refund Amount, Platform Offers.
HPP:    taken from the owner's monthly spreadsheet (sheet "REKAP PENJUALAN", columns A:B).

Order-level money fields (Release Amount, Commission, ...) repeat on every product line of
the same order in "display by product" mode; they are counted once per order and split
over its lines in proportion to each line's product total. Orders appearing twice
(TikTok + Tokopedia&Shop feed) are collapsed on Order No. + SKUID + Variation.

Usage:  python -m keuangan.settlement EXPORT.xlsx HPP_SPREADSHEET.xlsx [out_dir]
"""
from __future__ import annotations

import csv
import re
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

from .recap import SALES_SHEET, idr, model_key, rp

# Canonical field -> accepted header spellings (case/space-insensitive, "IDR" suffix optional).
COLUMNS = {
    "order_no": ["Order No."], "platform": ["Platform"], "store": ["Store"],
    "status": ["Order Status"], "order_time": ["Order Time"],
    "sku": ["Platform SKU"], "skuid": ["SKUID"], "variation": ["Variation"],
    "qty": ["Product Quantity"],
    "line_total": ["Product Total Price (IDR)", "Product Total Price"],
    "release": ["Release Amount"],
    "commission": ["Commission IDR", "Commission"],
    "service": ["Service ChargesIDR", "Service Charges IDR", "Service Charges"],
    "discount": ["Discount Value (IDR)", "Discount Value"],
    "ship_seller": ["Seller Paid Shipping Fee IDR", "Seller Paid Shipping Fee"],
    "refund": ["Refund Amount (IDR)", "Refund Amount"],
    "platform_offer": ["Platform Offers (IDR)", "Platform Offers"],
}
ORDER_MONEY = ["release", "commission", "service", "discount", "ship_seller", "refund", "platform_offer"]
FEE_LABEL = {"commission": "Komisi", "service": "Biaya layanan", "discount": "Diskon/voucher penjual",
             "ship_seller": "Ongkir ditanggung penjual", "refund": "Refund", "platform_offer": "Promo platform"}
# Orders that never became a sale: excluded (no revenue, no HPP). TikTok "Closed" = cancelled.
CANCELLED = re.compile(r"cancel|batal|void|^closed$|^refunded$", re.I)
# Sale reversed after delivery with goods back: release kept (often negative), HPP assumed 0
# because the item returns to stock. Reviewed manually; listed in the report.
RETURNED = re.compile(r"return", re.I)


def _key(h) -> str:
    return re.sub(r"[^a-z0-9]", "", str(h or "").lower())


def map_headers(header: list) -> dict[str, int]:
    idx = {_key(h): i for i, h in enumerate(header) if h not in (None, "")}
    out = {}
    for field_, names in COLUMNS.items():
        for n in names:
            if _key(n) in idx:
                out[field_] = idx[_key(n)]; break
    return out


def load_hpp(path: Path) -> dict[str, int]:
    ws = load_workbook(path, data_only=True, read_only=True)[SALES_SHEET]
    master: dict[str, int] = {}
    for r in ws.iter_rows(min_row=2, max_col=2, values_only=True):
        if r[0] not in (None, "") and r[1] not in (None, ""):
            master.setdefault(str(r[0]).strip().upper(), idr(r[1]))
    return master


@dataclass
class Line:
    order_no: str
    platform: str
    store: str
    status: str
    sku: str
    model: str
    qty: int
    line_total: int
    hpp_unit: int | None
    money: dict = field(default_factory=dict)  # allocated order-level money

    @property
    def hpp(self) -> int:
        return self.qty * (self.hpp_unit or 0)

    @property
    def release(self) -> int:
        return self.money.get("release", 0)

    @property
    def profit(self) -> int:
        return self.release - self.hpp


@dataclass
class Settlement:
    lines: list[Line] = field(default_factory=list)
    duplicates: int = 0
    cancelled: int = 0
    returned: int = 0
    has_release: bool = False
    has_total: bool = False
    missing_cols: list[str] = field(default_factory=list)

    def totals(self, lines=None) -> dict:
        ls = self.lines if lines is None else lines
        t = defaultdict(int)
        for l in ls:
            t["qty"] += l.qty; t["gross"] += l.line_total; t["hpp"] += l.hpp
            for k, v in l.money.items():
                t[k] += v
        t["deductions"] = t["gross"] - t["release"] if self.has_release and self.has_total else 0
        t["profit"] = t["release"] - t["hpp"]
        return dict(t)


def parse(export: Path, hpp: dict[str, int]) -> Settlement:
    ws = load_workbook(export, data_only=True, read_only=True).active
    rows = ws.iter_rows(values_only=True)
    cols = map_headers(list(next(rows)))
    st = Settlement(has_release="release" in cols, has_total="line_total" in cols)
    st.missing_cols = [c for c in ("order_no", "sku", "qty") if c not in cols]
    if st.missing_cols:
        raise ValueError("Kolom wajib tidak ada di export: " + ", ".join(st.missing_cols))
    st.missing_cols = [c for c in ["release", "line_total"] + ORDER_MONEY[1:] if c not in cols]

    def g(r, f):
        i = cols.get(f)
        return None if i is None or i >= len(r) else r[i]

    seen = set()
    orders: dict[str, dict] = {}
    by_order: dict[str, list[Line]] = defaultdict(list)
    for r in rows:
        on = g(r, "order_no")
        if on in (None, ""):
            continue
        on = str(on).strip()
        key = (on, str(g(r, "skuid") or g(r, "sku") or ""), str(g(r, "variation") or ""))
        if key in seen:
            st.duplicates += 1
            continue
        seen.add(key)
        status = str(g(r, "status") or "").strip()
        if CANCELLED.search(status):
            st.cancelled += 1
            continue
        sku = str(g(r, "sku") or "").strip()
        qty = idr(g(r, "qty"))
        total = idr(g(r, "line_total"))
        line = Line(on, str(g(r, "platform") or ""), str(g(r, "store") or ""), status, sku,
                    model_key(sku), qty, total, hpp.get(sku.upper()))
        if RETURNED.search(status):
            line.hpp_unit = 0
            st.returned += 1
        by_order[on].append(line)
        if on not in orders:  # order-level money: first line of the order only
            orders[on] = {f: idr(g(r, f)) for f in ORDER_MONEY if f in cols}
    for on, ls in by_order.items():
        money = orders[on]
        base = sum(l.line_total for l in ls) or sum(l.qty for l in ls) or 1
        for f, amount in money.items():
            left = amount
            for i, l in enumerate(ls):
                w = l.line_total if any(x.line_total for x in ls) else l.qty
                part = left if i == len(ls) - 1 else amount * w // base
                l.money[f] = part
                left -= part
        st.lines.extend(ls)
    return st


def group(st: Settlement, attr: str) -> list[tuple[str, dict]]:
    g = defaultdict(list)
    for l in st.lines:
        g[getattr(l, attr) or "(kosong)"].append(l)
    return sorted(((k, st.totals(v)) for k, v in g.items()), key=lambda kv: -kv[1].get("gross", 0))


def render(st: Settlement, name: str) -> str:
    t = st.totals()
    orders = len({l.order_no for l in st.lines})
    nohpp = [l for l in st.lines if l.hpp_unit is None]
    L = [f"# Laba dari potongan marketplace asli — {name}", "",
         f"Order: {orders:,} · baris produk: {len(st.lines):,} · unit: {t.get('qty', 0):,}".replace(",", "."),
         f"Baris ganda dibuang: {st.duplicates} · baris batal/closed/refund penuh dilewati: {st.cancelled} · "
         f"baris retur (HPP dianggap 0, barang kembali): {st.returned}", ""]
    if st.missing_cols:
        L += [f"⚠ Kolom belum ada di export: {', '.join(st.missing_cols)}. "
              "Tambahkan di template EasyBoss agar potongan lengkap.", ""]
    if nohpp:
        L += [f"⚠ {len(nohpp)} baris tanpa HPP (omzet {rp(sum(l.line_total for l in nohpp))}) → laba terlalu tinggi; "
              "lihat `sku_tanpa_hpp.csv`.", ""]
    L += ["## Ringkasan", "", "| Pos | Nilai |", "|---|---:|",
          f"| Total harga produk | {rp(t.get('gross', 0))} |"]
    for f in ORDER_MONEY[1:]:
        if f in t:
            L.append(f"| {FEE_LABEL[f]} (info) | {rp(t[f])} |")
    if st.has_release:
        if st.has_total and t.get("gross"):
            L.append(f"| − Total potongan marketplace | {rp(t['deductions'])} ({t['deductions'] / t['gross']:.1%}) |")
        L += [f"| = Dana diterima (Release Amount) | {rp(t['release'])} |",
              f"| − HPP | {rp(t['hpp'])} |",
              f"| **Laba sebelum iklan, affiliate & biaya tetap** | **{rp(t['profit'])}** |"]
    else:
        L.append("| Dana diterima | _kolom Release Amount belum diekspor_ |")
    for title, attr in (("Per platform", "platform"), ("Per toko", "store"), ("Per model (20 teratas)", "model")):
        rows = group(st, attr)[:20] if attr == "model" else group(st, attr)
        L += ["", f"## {title}", "", "| | Unit | Harga produk | Potongan | Dana diterima | HPP | Laba |",
              "|---|---:|---:|---:|---:|---:|---:|"]
        for k, v in rows:
            L.append(f"| {k} | {v.get('qty', 0):,} | {rp(v.get('gross', 0))} | {rp(v.get('deductions', 0))} | "
                     f"{rp(v.get('release', 0))} | {rp(v.get('hpp', 0))} | {rp(v.get('profit', 0))} |".replace(",", "."))
    if st.has_release:
        rugi = [(k, v) for k, v in group(st, "model") if v.get("profit", 0) < 0]
        if rugi:
            L += ["", "## Model rugi (laba < 0 sebelum iklan)", ""] + [f"- {k}: {rp(v['profit'])}" for k, v in rugi]
    return "\n".join(L) + "\n"


def write(st: Settlement, out: Path, name: str) -> Path:
    out.mkdir(parents=True, exist_ok=True)
    (out / "laporan_potongan.md").write_text(render(st, name), encoding="utf-8")
    with open(out / "laba_per_baris.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["order_no", "platform", "store", "model", "sku", "qty", "harga_produk", "dana_diterima",
                    *[f"{k}" for k in ORDER_MONEY[1:]], "hpp", "laba"])
        for l in st.lines:
            w.writerow([l.order_no, l.platform, l.store, l.model, l.sku, l.qty, l.line_total, l.release,
                        *[l.money.get(k, "") for k in ORDER_MONEY[1:]], l.hpp, l.profit])
    with open(out / "sku_tanpa_hpp.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f); w.writerow(["sku", "unit", "harga_produk"])
        agg = defaultdict(lambda: [0, 0])
        for l in st.lines:
            if l.hpp_unit is None:
                agg[l.sku][0] += l.qty; agg[l.sku][1] += l.line_total
        for s, (q, v) in sorted(agg.items(), key=lambda kv: -kv[1][1]):
            w.writerow([s, q, v])
    return out / "laporan_potongan.md"


def main(argv: list[str]) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if len(argv) < 2:
        print(__doc__); return 2
    export, hpp_book = Path(argv[0]), Path(argv[1])
    out = Path(argv[2]) if len(argv) > 2 else Path("HASIL") / ("Potongan " + export.stem)
    st = parse(export, load_hpp(hpp_book))
    p = write(st, out, export.stem)
    t = st.totals()
    print(f"Laporan: {p}")
    print(f"  order {len({l.order_no for l in st.lines})}, ganda dibuang {st.duplicates}, batal {st.cancelled}")
    if st.missing_cols:
        print("  kolom belum ada:", ", ".join(st.missing_cols))
    if st.has_release:
        print(f"  dana diterima {rp(t['release'])} · HPP {rp(t['hpp'])} · laba {rp(t['profit'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
