"""Monthly recap agent: all shops -> one spreadsheet workbook.

Reads a month folder (e.g. DATA/2026-08/) containing bulan.json plus the raw
marketplace exports, computes every shop with the same rules as keuangan.shopee /
keuangan.tiktok, and writes one .xlsx workbook (default: next to the owner's finance
spreadsheet on Google Drive, so Drive syncs it into Google Sheets).

Sheets written:
  REKAP        one row per shop + total, internal fees, profit after fees
  PER MODEL    all shops combined per model code: units, revenue, HPP, gross margin
  PER TOKO     per shop per model
  TANPA HPP    SKUs sold that have no HPP in the master (must be fixed in the spreadsheet)
  SUMBER       where every number came from (files, ads, affiliate, rules)

bulan.json:
  {"bulan": "2026-08", "hpp": "<owner spreadsheet with HPP master>", "potongan_persen": 24,
   "fee_internal": {"Fee IT": 2156025, ...},
   "toko": [{"nama": "...", "platform": "shopee"|"tiktok", "pesanan": "<file in folder>",
             "iklan": 0, "affiliate": 0, "voucher": 0, "biaya_pesanan": 1250}]}

Usage:  python -m keuangan.monthly DATA/2026-08 [--out FILE.xlsx]
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import shopee, tiktok
from .recap import rp
from .settlement import load_hpp

MONTHS_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
             "September", "Oktober", "November", "Desember"]
DEFAULT_ORDER_FEE = {"shopee": 1250, "tiktok": 0}
COST_COLS = [("pesanan", "Pesanan"), ("unit", "Unit"), ("omzet", "Omzet"), ("potongan", "Potongan marketplace"),
             ("iklan", "Iklan + PPN 11%"), ("affiliate", "Affiliate"), ("voucher", "Voucher toko"),
             ("biaya_pesanan", "Biaya pesanan"), ("hpp", "HPP"), ("laba", "Laba")]
MONEY = "#,##0;[Red]-#,##0"
HEAD = PatternFill("solid", fgColor="1F4E78")


def month_label(ym: str) -> str:
    y, m = ym.split("-")
    return f"{MONTHS_ID[int(m) - 1]} {y}"


def compute(folder: Path) -> dict:
    cfg = json.loads((folder / "bulan.json").read_text(encoding="utf-8"))
    hpp = load_hpp(Path(cfg["hpp"]))
    pct = cfg.get("potongan_persen", 24) / 100
    shops = []
    for t in cfg["toko"]:
        plat = t["platform"].lower()
        m = shopee.Month(ads_spend=t.get("iklan", 0), affiliate=t.get("affiliate", 0), voucher=t.get("voucher", 0),
                         order_fee=t.get("biaya_pesanan", DEFAULT_ORDER_FEE.get(plat, 0)), fee_pct=pct)
        src = folder / t["pesanan"]
        if plat == "shopee":
            shopee.read_orders(src, hpp, m)
        elif plat == "tiktok":
            tiktok.read_orders(src, hpp, m, cfg["bulan"])
        else:
            raise ValueError(f"platform tidak dikenal: {plat}")
        shops.append({"cfg": t, "month": m, "costs": shopee.costs(m)})
    return {"cfg": cfg, "shops": shops}


def _sheet(ws, header, rows, money_cols=(), widths=None):
    ws.append(header)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = HEAD
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in rows:
        ws.append(r)
    for col in money_cols:
        for cell in ws.iter_cols(min_col=col, max_col=col, min_row=2):
            for c in cell:
                c.number_format = MONEY
    for i, w in enumerate(widths or [], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "B2"


def write(res: dict, out: Path) -> Path:
    cfg, shops = res["cfg"], res["shops"]
    wb = Workbook()
    ws = wb.active; ws.title = "REKAP"
    title = f"Rekap Laba {month_label(cfg['bulan'])} — otomatis"
    rows = []
    tot = defaultdict(int)
    for s in shops:
        c = s["costs"]
        rows.append([s["cfg"]["nama"]] + [c[k] for k, _ in COST_COLS])
        for k, _ in COST_COLS:
            tot[k] += c[k]
    rows.append(["TOTAL"] + [tot[k] for k, _ in COST_COLS])
    _sheet(ws, ["Toko"] + [h for _, h in COST_COLS], rows, money_cols=range(2, 2 + len(COST_COLS)),
           widths=[42] + [16] * len(COST_COLS))
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    fees = cfg.get("fee_internal", {})
    r0 = ws.max_row + 2
    ws.cell(r0, 1, "Fee internal").font = Font(bold=True)
    for i, (k, v) in enumerate(fees.items(), start=1):
        ws.cell(r0 + i, 1, k); ws.cell(r0 + i, 2, v).number_format = MONEY
    rl = r0 + len(fees) + 1
    ws.cell(rl, 1, "LABA SETELAH FEE INTERNAL").font = Font(bold=True)
    c = ws.cell(rl, 2, tot["laba"] - sum(fees.values())); c.number_format = MONEY; c.font = Font(bold=True)
    ws.cell(rl + 2, 1, title)
    ws.cell(rl + 3, 1, "Belum dikurangi gaji & operasional (lihat sheet BRUTO > NETTO di spreadsheet utama).")

    # PER MODEL (all shops)
    agg = defaultdict(lambda: [0, 0, 0])
    per_shop = []
    for s in shops:
        for model, (u, g, h) in shopee.by_model(s["month"]):
            a = agg[model]; a[0] += u; a[1] += g; a[2] += h
            per_shop.append([s["cfg"]["nama"], model, u, g, h, g - h, (g - h) / g if g else 0])
    rows = [[k, u, g, h, g - h, (g - h) / g if g else 0] for k, (u, g, h) in sorted(agg.items(), key=lambda kv: -kv[1][1])]
    ws2 = wb.create_sheet("PER MODEL")
    _sheet(ws2, ["Model", "Unit", "Omzet", "HPP", "Margin kotor", "Margin %"], rows, money_cols=(3, 4, 5),
           widths=[24, 10, 16, 16, 16, 10])
    for c in ws2["F"][1:]:
        c.number_format = "0%"
    ws3 = wb.create_sheet("PER TOKO")
    _sheet(ws3, ["Toko", "Model", "Unit", "Omzet", "HPP", "Margin kotor", "Margin %"], per_shop,
           money_cols=(4, 5, 6), widths=[42, 24, 10, 16, 16, 16, 10])
    for c in ws3["G"][1:]:
        c.number_format = "0%"

    # TANPA HPP
    miss = defaultdict(lambda: [0, 0])
    for s in shops:
        for l in s["month"].done():
            if l.hpp_unit is None:
                x = miss[(s["cfg"]["nama"], l.sku or "(kosong)")]; x[0] += l.sold; x[1] += l.gross
    ws4 = wb.create_sheet("TANPA HPP")
    _sheet(ws4, ["Toko", "SKU", "Unit", "Omzet"], [[t, k, u, g] for (t, k), (u, g) in sorted(miss.items(), key=lambda kv: -kv[1][1])],
           money_cols=(4,), widths=[42, 46, 10, 16])

    # SUMBER
    ws5 = wb.create_sheet("SUMBER")
    src = [["Bulan", cfg["bulan"]], ["Dibuat", datetime.now().strftime("%Y-%m-%d %H:%M WIB")],
           ["Master HPP", cfg["hpp"]], ["Potongan marketplace", f"{cfg.get('potongan_persen', 24)}% flat dari omzet"],
           ["Iklan", "biaya iklan × 1,11 (PPN 11%)"], ["Omzet", "pesanan Selesai, harga setelah diskon penjual, dikurangi unit retur"],
           [], ["Toko", "File pesanan", "Iklan (sebelum PPN)", "Affiliate", "Biaya per pesanan"]]
    for s in shops:
        t = s["cfg"]
        src.append([t["nama"], t["pesanan"], t.get("iklan", 0), t.get("affiliate", 0), s["month"].order_fee])
    _sheet(ws5, ["Keterangan", "Nilai"], src, widths=[42, 60, 18, 14, 16])

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


def default_out(cfg: dict) -> Path:
    hpp = Path(cfg["hpp"])
    return hpp.parent / f"Rekap Otomatis {month_label(cfg['bulan'])}.xlsx"


def main(argv=None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("folder", type=Path)
    ap.add_argument("--out", type=Path)
    a = ap.parse_args(argv)
    res = compute(a.folder)
    out = write(res, a.out or default_out(res["cfg"]))
    tot = sum(s["costs"]["laba"] for s in res["shops"])
    fees = sum(res["cfg"].get("fee_internal", {}).values())
    print(f"Rekap: {out}")
    for s in res["shops"]:
        print(f"  {s['cfg']['nama']}: omzet {rp(s['costs']['omzet'])} · laba {rp(s['costs']['laba'])}")
    print(f"  TOTAL laba {rp(tot)} · setelah fee internal {rp(tot - fees)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
