"""Buat template LAPORAN DAILY dengan rumus yang sudah diperbaiki.

Pakai: python buat_template.py SUMBER.xlsx HASIL.xlsx
Format, warna, dan data yang sudah diisi di file sumber dipertahankan.
"""
import argparse
import copy
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
FIRST_ROW = 6


def perbaiki_sheet(ws):
    last = ws.max_row
    while last >= FIRST_ROW and ws.cell(last, 2).value is None:
        last -= 1
    if last < FIRST_ROW:
        raise ValueError(f"Sheet {ws.title}: baris tanggal tidak ditemukan")

    # Baris parameter bulanan
    ws["B4"] = "Target Bulan Ini"
    ws["B5"] = "Data Bulan Lalu"
    # Catatan sel tidak dipakai (ExcelJS di web gagal membaca komentar); petunjuk ada di sheet "Cara Isi".
    for addr, note in {
        "D4": "Isi TARGET PENJUALAN untuk satu bulan penuh.",
        "G4": "Isi TARGET PENERIMAAN PIUTANG untuk satu bulan penuh.",
        "C5": "Isi total PENJUALAN bulan lalu. Dipakai untuk AR Days.",
        "I5": "Isi SISA PIUTANG akhir bulan lalu.",
    }.items():
        c = ws[addr]
        c.fill = INPUT_FILL
        c.number_format = ws["C6"].number_format

    ws["D2"] = "TARGET PENJUALAN\n(s.d. hari ini)"
    ws["E2"] = "REALISASI VS TARGET\n(kumulatif)"
    ws["G2"] = "TARGET PENERIMAAN PIUTANG\n(s.d. hari ini)"
    ws["H2"] = "REALISASI VS TARGET\n(kumulatif)"
    for a in ("D2", "E2", "G2", "H2"):
        al = copy.copy(ws[a].alignment)
        ws[a].alignment = Alignment(horizontal=al.horizontal or "center", vertical="center", wrap_text=True)

    for r in range(FIRST_ROW, last + 1):
        ws.cell(r, 1).value = f'=IF(B{r}="","",DAY(B{r}))'
        ws.cell(r, 4).value = f'=IF(OR(C{r}="",$D$4=""),"",$D$4/DAY(EOMONTH(B{r},0))*A{r})'
        ws.cell(r, 5).value = f'=IF(OR(D{r}="",D{r}=0),"",SUM(C${FIRST_ROW}:C{r})/D{r})'
        ws.cell(r, 7).value = f'=IF(OR(F{r}="",$G$4=""),"",$G$4/DAY(EOMONTH(B{r},0))*A{r})'
        ws.cell(r, 8).value = f'=IF(OR(G{r}="",G{r}=0),"",SUM(F${FIRST_ROW}:F{r})/G{r})'
        ws.cell(r, 10).value = f'=IF(OR(I{r}="",$C$5="",$C$5=0),"",I{r}/$C$5*30)'
        ws.cell(r, 10).number_format = "0.0"
    return last - FIRST_ROW + 1


def tambah_petunjuk(wb):
    if "Cara Isi" in wb.sheetnames:
        del wb["Cara Isi"]
    ws = wb.create_sheet("Cara Isi")
    baris = [
        ("CARA ISI LAPORAN DAILY", True),
        ("1. Satu sheet untuk satu bulan. Bulan baru: salin sheet bulan lalu, ganti nama (mis. 'Jan 27'), ubah tanggal di kolom B, kosongkan isian.", False),
        ("2. Awal bulan, isi sel kuning: D4 target penjualan sebulan, G4 target penerimaan piutang sebulan, C5 penjualan bulan lalu, I5 sisa piutang bulan lalu.", False),
        ("3. Setiap hari isi kolom C (penjualan), F (penerimaan piutang), I (sisa piutang), K sampai V (stock, hutang, nota).", False),
        ("4. Kolom A, D, E, G, H, J dihitung otomatis. Jangan diketik manual.", False),
        ("5. Simpan file, lalu buka web Laporan Daily dan import file ini. Ringkasan harian langsung jadi.", False),
        ("", False),
        ("RUMUS", True),
        ("Target s.d. hari ini = target bulan / jumlah hari dalam bulan x tanggal", False),
        ("Realisasi vs target = total realisasi dari tanggal 1 s.d. hari ini / target s.d. hari ini", False),
        ("AR Days = sisa piutang hari ini / penjualan bulan lalu x 30", False),
    ]
    for i, (teks, tebal) in enumerate(baris, start=1):
        c = ws.cell(i, 1, teks)
        c.font = Font(bold=tebal, size=12 if tebal else 11)
    ws.column_dimensions["A"].width = 140


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("sumber")
    ap.add_argument("hasil")
    ap.add_argument("--kosong", action="store_true", help="kosongkan semua isian harian dan parameter (template bersih)")
    a = ap.parse_args()
    try:
        wb = openpyxl.load_workbook(a.sumber)
    except Exception as e:  # noqa: BLE001
        sys.exit(f"Gagal membuka {a.sumber}: {e}")
    for ws in wb.worksheets:
        if ws.title == "Cara Isi":
            continue
        if ws["B1"].value != "Tanggal":
            print(f"Lewati sheet {ws.title}: bukan format laporan daily")
            continue
        n = perbaiki_sheet(ws)
        if a.kosong:
            for r in range(FIRST_ROW, FIRST_ROW + n):
                for col in (3, 6, 9) + tuple(range(11, 23)):
                    ws.cell(r, col).value = None
            for addr in ("D4", "G4", "C5", "I5"):
                ws[addr].value = None
        print(f"Sheet {ws.title}: {n} baris tanggal diperbaiki")
    tambah_petunjuk(wb)
    wb.active = 0
    wb.save(a.hasil)
    print(f"Tersimpan: {a.hasil}")


if __name__ == "__main__":
    main()
