from openpyxl import Workbook

from keuangan.recap import build, checks, model_key, render, write


def _book(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "REKAP PENJUALAN"
    ws.append(["SKU", "HPP", "", "", "JUMLAH TERJUAL", "SKU BARANG", "HARGA JUAL", "HPP"])
    ws.append(["AR32-VcK-Glasses", 5000, None, None, 2, "ar32-vck-glasses", 20000.4])  # case differs
    ws.append(["RMUV19-Model-A", 1500, None, None, 3, "RMUV19-Model-A", 4000])
    ws.append(["AR32-VcK-Glasses", 9999])  # duplicate: first match wins, like VLOOKUP
    ws.append([None, None, None, None, 1, "S18-NotInMaster", 10000])
    for label, val in [("TOTAL HARGA JUAL", 62001), ("TOTAL HPP", 14500), ("PAJAK", 14880),
                       ("IKLAN+Voucher", 5000), ("Affiliate", 1000), ("Biaya Transaksi", 500),
                       ("FEE Assembling", 0), ("FEE iT", 0), ("Fee Design", 0), ("Fee Target", 0),
                       ("BRUTO", 26121)]:
        ws.append([None] * 7 + [label, val])
    a = wb.create_sheet("BRUTO > NETTO")
    a["A2"], a["B2"] = "gaji", 0.4
    a["A3"], a["B3"] = "Operasional", 0.1
    a["A4"], a["B4"] = "kas", 0.5
    a["A10"], a["B10"], a["H10"], a["K10"] = "Karyawan Rahasia", 1000, 1000, "BANK X"
    a["H30"] = 1000
    a["A34"] = "OPERASIONAL"
    a["A36"], a["B36"] = "LISTRIK", 4000
    a["A53"] = "KAS"
    a["A56"] = "KAS & TABUNGAN"
    a["A57"], a["B57"] = "PERUSAHAAN", 1.0
    wb.save(path)
    return path


def test_recompute_matches_sheet_and_flags_missing_hpp(tmp_path):
    rc = build(_book(tmp_path / "Agustus 2026.xlsx"))
    assert rc.gross == 40000 + 12000 + 10000  # 20000.4 rounds to integer rupiah
    assert rc.hpp == 2 * 5000 + 3 * 1500       # case-insensitive, first match
    assert rc.bruto == rc.gross - rc.hpp - 14880 - 5000 - 1000 - 500
    assert list(rc.missing_hpp) == ["S18-NotInMaster"]
    text = "\n".join(checks(rc))
    assert "tidak ada di master HPP" in text
    assert "Operasional" in text  # 4000 > 10% of bruto


def test_model_key_normalises_prefixes():
    assert model_key("Vck-RMUV10-MODEL-C-2mm") == "RMUV10"
    assert model_key("AR23-VCK-WaterPlantsPot") == "AR23"
    assert model_key("") == "(TANPA SKU)"


def test_report_hides_employee_details(tmp_path):
    rc = build(_book(tmp_path / "Agustus 2026.xlsx"))
    md = render(rc)
    assert "Karyawan Rahasia" not in md and "BANK X" not in md
    assert rc.payroll_total == 1000
    out = write(rc, tmp_path / "out")
    assert out.exists() and (tmp_path / "out" / "sku_tanpa_hpp.csv").exists()
