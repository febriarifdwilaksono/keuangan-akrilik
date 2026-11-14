"""F1 monthly recap from the owner's finance spreadsheet (e.g. "Agustus 2026.xlsx").

Reads sheet "REKAP PENJUALAN" (HPP master in A:B, sales lines in E:K, summary labels in
column H) and sheet "BRUTO > NETTO" (allocation %, operational costs, cash split).
Everything is recomputed deterministically in integer rupiah and reconciled against the
values the spreadsheet itself shows. Payroll is reduced to a single total: employee
names and bank accounts are never read into the output.

Usage:  python -m keuangan.recap "path/to/Agustus 2026.xlsx" [out_dir]
"""
from __future__ import annotations

import csv
import re
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

SALES_SHEET = "REKAP PENJUALAN"
ALLOC_SHEET = "BRUTO > NETTO"

# Summary rows in column H of the sales sheet -> internal key.
SUMMARY_LABELS = {
    "TOTAL HARGA JUAL": "gross",
    "TOTAL HPP": "hpp",
    "PAJAK": "tax",
    "IKLAN+VOUCHER": "ads",
    "AFFILIATE": "affiliate",
    "BIAYA TRANSAKSI": "transaction",
    "FEE ASSEMBLING": "fee_assembling",
    "FEE IT": "fee_it",
    "FEE DESIGN": "fee_design",
    "FEE TARGET": "fee_target",
    "BRUTO": "bruto",
}
DEDUCTIONS = ["tax", "ads", "affiliate", "transaction",
              "fee_assembling", "fee_it", "fee_design", "fee_target"]
LABEL_ID = {
    "gross": "Total harga jual", "hpp": "Total HPP", "tax": "Pajak/potongan (sheet)",
    "ads": "Iklan + voucher", "affiliate": "Affiliate", "transaction": "Biaya transaksi",
    "fee_assembling": "Fee assembling", "fee_it": "Fee IT", "fee_design": "Fee design",
    "fee_target": "Fee target", "bruto": "Bruto",
}
IGNORE_TOKENS = {"VCK", "DT"}


def idr(v) -> int:
    """Round any spreadsheet number to integer rupiah (0 for blanks/text)."""
    if v is None or v == "":
        return 0
    try:
        return int(round(float(v)))
    except (TypeError, ValueError):
        return 0


def model_key(sku: str) -> str:
    """'Vck-RMUV10-MODEL-C-2mm' -> 'RMUV10'; 'AR23-VCK-WaterPlantsPot' -> 'AR23'."""
    for tok in re.split(r"[-\s]+", (sku or "").upper()):
        if tok and tok not in IGNORE_TOKENS:
            return tok
    return "(TANPA SKU)"


def rp(n: int) -> str:
    return ("-" if n < 0 else "") + "Rp " + f"{abs(n):,}".replace(",", ".")


@dataclass
class Recap:
    month: str
    lines: int = 0
    units: int = 0
    gross: int = 0
    hpp: int = 0
    sheet: dict = field(default_factory=dict)      # values as shown by the spreadsheet
    missing_hpp: dict = field(default_factory=dict)  # sku -> [rows, units, revenue]
    by_model: dict = field(default_factory=dict)   # model -> [units, revenue, hpp]
    alloc: dict = field(default_factory=dict)      # gaji/operasional/kas -> fraction
    opex: list = field(default_factory=list)       # [(label, amount)]
    payroll_total: int = 0
    cash_split: list = field(default_factory=list)  # [(name, fraction)]

    # Deductions: manual inputs taken from the sheet, gross/hpp recomputed.
    def deduction(self, key: str) -> int:
        return self.sheet.get(key, 0)

    @property
    def bruto(self) -> int:
        return self.gross - self.hpp - sum(self.deduction(k) for k in DEDUCTIONS)

    @property
    def opex_total(self) -> int:
        return sum(a for _, a in self.opex)


def _norm(s) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip().upper()


def read_sales(ws, rc: Recap) -> None:
    master: dict[str, int] = {}
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    for r in rows:
        a, b = (r + (None,) * 11)[:2]
        if a not in (None, "") and b not in (None, ""):
            # Excel VLOOKUP is case-insensitive and returns the first match.
            master.setdefault(str(a).strip().upper(), idr(b))
    by_model = defaultdict(lambda: [0, 0, 0])
    missing = defaultdict(lambda: [0, 0, 0])
    for r in rows:
        r = r + (None,) * 11
        qty, sku, price, label = r[4], r[5], r[6], r[7]
        lab = _norm(label)
        if lab in SUMMARY_LABELS:
            rc.sheet[SUMMARY_LABELS[lab]] = idr(r[8])
            continue
        if qty in (None, "") or sku in (None, ""):
            continue
        q, s, p = idr(qty), str(sku).strip(), idr(price)
        if q == 0:
            continue
        rev = q * p
        unit_hpp = master.get(s.upper())
        rc.lines += 1
        rc.units += q
        rc.gross += rev
        m = by_model[model_key(s)]
        m[0] += q
        m[1] += rev
        if unit_hpp is None:
            x = missing[s]
            x[0] += 1; x[1] += q; x[2] += rev
        else:
            rc.hpp += q * unit_hpp
            m[2] += q * unit_hpp
    rc.by_model = dict(by_model)
    rc.missing_hpp = dict(missing)


def read_alloc(ws, rc: Recap) -> None:
    cells = {(c.row, c.column): c.value for row in ws.iter_rows() for c in row if c.value is not None}
    col_a = {r: _norm(v) for (r, c), v in cells.items() if c == 1}
    def b(r): return cells.get((r, 2))
    for r, lab in col_a.items():
        if lab in ("GAJI", "OPERASIONAL", "KAS") and isinstance(b(r), (int, float)) and b(r) <= 1:
            rc.alloc.setdefault(lab.lower(), float(b(r)))
    # Operational block: rows after the "OPERASIONAL" header until the next "KAS" header.
    hdr = [r for r, lab in col_a.items() if lab == "OPERASIONAL" and not isinstance(b(r), (int, float))]
    if hdr:
        end = min([r for r, lab in col_a.items() if lab.startswith("KAS") and r > hdr[0]] or [10**9])
        for r in sorted(col_a):
            if hdr[0] < r < end and isinstance(b(r), (int, float)):
                rc.opex.append((str(cells[(r, 1)]).strip(), idr(b(r))))
    # Payroll: only the grand total (column H, the row summing the transfer column).
    totals = [idr(v) for (r, c), v in cells.items() if c == 8 and isinstance(v, (int, float))
              and _norm(cells.get((r, 1))) == "" and r > 9]
    rc.payroll_total = max(totals) if totals else 0
    split_hdr = [r for r, lab in col_a.items() if lab.startswith("KAS & TABUNGAN")]
    if split_hdr:
        for r in sorted(col_a):
            if r > split_hdr[0] and isinstance(b(r), (int, float)) and b(r) <= 1:
                rc.cash_split.append((str(cells[(r, 1)]).strip(), float(b(r))))


def build(path: Path) -> Recap:
    wb = load_workbook(path, data_only=True, read_only=False)
    rc = Recap(month=path.stem)
    read_sales(wb[SALES_SHEET], rc)
    if ALLOC_SHEET in wb.sheetnames:
        read_alloc(wb[ALLOC_SHEET], rc)
    return rc


def checks(rc: Recap) -> list[str]:
    out = []
    for key, mine in (("gross", rc.gross), ("hpp", rc.hpp), ("bruto", rc.bruto)):
        if key in rc.sheet:
            diff = mine - rc.sheet[key]
            ok = abs(diff) <= max(5, rc.lines)  # tolerate per-line rounding of decimals
            out.append(f"{'✔' if ok else '✖'} {LABEL_ID[key]}: hitung ulang {rp(mine)} · sheet {rp(rc.sheet[key])}"
                       + ("" if ok else f" · selisih {rp(diff)}"))
    if rc.missing_hpp:
        rev = sum(v[2] for v in rc.missing_hpp.values())
        out.append(f"⚠ {sum(v[0] for v in rc.missing_hpp.values())} baris ({len(rc.missing_hpp)} SKU, omzet {rp(rev)}) "
                   "tidak ada di master HPP → HPP terhitung 0, laba terlalu tinggi")
    if rc.gross and rc.deduction("tax"):
        out.append(f"ℹ Potongan 'pajak' = {rc.deduction('tax') / rc.gross:.1%} flat dari omzet (bukan angka asli marketplace)")
    if rc.alloc.get("operasional") and rc.opex:
        budget = int(rc.bruto * rc.alloc["operasional"])
        if rc.opex_total > budget:
            out.append(f"⚠ Operasional {rp(rc.opex_total)} melebihi jatah {rc.alloc['operasional']:.0%} ({rp(budget)}) "
                       f"→ defisit {rp(rc.opex_total - budget)}")
    return out


def render(rc: Recap) -> str:
    L = [f"# Laporan Keuangan — {rc.month}", "",
         "_Dihitung ulang dari spreadsheet pemilik (F1). Angka iklan/affiliate/biaya/fee diambil dari sheet; "
         "omzet & HPP dihitung ulang per baris. Uang dibulatkan ke rupiah._", "",
         f"Baris penjualan: {rc.lines:,} · unit: {rc.units:,} · model: {len(rc.by_model):,}".replace(",", "."), "",
         "## Pemeriksaan", ""] + [f"- {c}" for c in checks(rc)] + ["",
         "## Laba rugi bulan ini", "", "| Pos | Nilai |", "|---|---:|",
         f"| Total harga jual | {rp(rc.gross)} |"]
    for k in DEDUCTIONS[:4]:
        L.append(f"| − {LABEL_ID[k]} | {rp(rc.deduction(k))} |")
    L.append(f"| − Total HPP | {rp(rc.hpp)} |")
    for k in DEDUCTIONS[4:]:
        L.append(f"| − {LABEL_ID[k]} | {rp(rc.deduction(k))} |")
    L.append(f"| **Bruto** | **{rp(rc.bruto)}** |")
    if rc.alloc:
        L += ["", "## Pembagian bruto", "", "| Pos | % | Nilai |", "|---|---:|---:|"]
        for k, f in rc.alloc.items():
            L.append(f"| {k.capitalize()} | {f:.0%} | {rp(int(rc.bruto * f))} |")
    if rc.payroll_total:
        gaji = int(rc.bruto * rc.alloc.get("gaji", 0))
        L += ["", f"Total transfer gaji: {rp(rc.payroll_total)} · jatah gaji {rp(gaji)} · sisa {rp(gaji - rc.payroll_total)} "
              "_(rincian per karyawan sengaja tidak ditampilkan)_"]
    if rc.opex:
        budget = int(rc.bruto * rc.alloc.get("operasional", 0))
        L += ["", "## Operasional", "", "| Biaya | Nilai |", "|---|---:|"]
        L += [f"| {n} | {rp(a)} |" for n, a in rc.opex]
        L.append(f"| **Total** | **{rp(rc.opex_total)}** |")
        L.append(f"| Jatah | {rp(budget)} |")
        L.append(f"| Sisa | {rp(budget - rc.opex_total)} |")
    if rc.cash_split and rc.alloc:
        kas = (int(rc.bruto * rc.alloc.get("kas", 0))
               + (int(rc.bruto * rc.alloc.get("gaji", 0)) - rc.payroll_total if rc.payroll_total else 0)
               + (int(rc.bruto * rc.alloc.get("operasional", 0)) - rc.opex_total if rc.opex else 0))
        L += ["", f"## Pembagian kas (kas + sisa gaji + sisa operasional = {rp(kas)})", "",
              "| Penerima | % | Nilai |", "|---|---:|---:|"]
        L += [f"| {n} | {f:.0%} | {rp(int(kas * f))} |" for n, f in rc.cash_split]
    top = sorted(rc.by_model.items(), key=lambda kv: -kv[1][1])[:20]
    L += ["", "## 20 model omzet terbesar (sebelum potongan)", "",
          "| Model | Unit | Omzet | HPP | Margin kotor |", "|---|---:|---:|---:|---:|"]
    for m, (u, rev, h) in top:
        L.append(f"| {m} | {u:,} | {rp(rev)} | {rp(h)} | {(rev - h) / rev:.0%} |".replace(",", "."))
    L += ["", "File pendamping: `laba_per_model.csv`, `sku_tanpa_hpp.csv`."]
    return "\n".join(L) + "\n"


def write(rc: Recap, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / "laporan.md").write_text(render(rc), encoding="utf-8")
    with open(out_dir / "laba_per_model.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f); w.writerow(["model", "unit", "omzet_idr", "hpp_idr", "margin_kotor_idr"])
        for m, (u, rev, h) in sorted(rc.by_model.items(), key=lambda kv: -kv[1][1]):
            w.writerow([m, u, rev, h, rev - h])
    with open(out_dir / "sku_tanpa_hpp.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f); w.writerow(["sku", "baris", "unit", "omzet_idr"])
        for s, (n, u, rev) in sorted(rc.missing_hpp.items(), key=lambda kv: -kv[1][2]):
            w.writerow([s, n, u, rev])
    return out_dir / "laporan.md"


def main(argv: list[str]) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if not argv:
        print(__doc__); return 2
    src = Path(argv[0])
    out = Path(argv[1]) if len(argv) > 1 else Path("HASIL") / src.stem
    rc = build(src)
    p = write(rc, out)
    print(f"Laporan: {p}")
    for c in checks(rc):
        print(" ", c)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
