"""Buat template LAPORAN DAILY dari file accounting (format 24 kolom, ada kolom AKUMULASI).

Pakai: python buat_template.py SUMBER.xlsx HASIL.xlsx [--kosong]

Tata letak, warna, lebar kolom dan format angka diambil dari file sumber.
Rumus kolom otomatis diganti dengan rumus yang sama dengan web:
  target s.d. hari ini = target sebulan / jumlah hari dalam bulan x tanggal
  AR Days = sisa piutang / penjualan bulan lalu x 30
--kosong menghapus semua angka isian (template untuk input manual di web).
"""
import argparse
import logging
import sys

import openpyxl

FIRST_ROW, LAST_ROW = 6, 36
INPUT_COLS = ["C", "G", "K"] + [chr(c) for c in range(ord("M"), ord("X") + 1)]
PARAM_CELLS = ["E3", "I3", "C4", "K5"]
log = logging.getLogger("buat_template")


def rumus(ws):
    for r in range(FIRST_ROW, LAST_ROW + 1):
        ws[f"A{r}"] = f'=IF(B{r}="","",DAY(B{r}))'
        ws[f"D{r}"] = f'=IF(C{r}="","",SUM(C${FIRST_ROW}:C{r}))'
        ws[f"E{r}"] = f'=IF(OR(C{r}="",$E$3=""),"",$E$3/DAY(EOMONTH(B{r},0))*A{r})'
        ws[f"F{r}"] = f'=IF(OR(E{r}="",E{r}=0),"",D{r}/E{r})'
        ws[f"H{r}"] = f'=IF(G{r}="","",SUM(G${FIRST_ROW}:G{r}))'
        ws[f"I{r}"] = f'=IF(OR(G{r}="",$I$3=""),"",$I$3/DAY(EOMONTH(B{r},0))*A{r})'
        ws[f"J{r}"] = f'=IF(OR(I{r}="",I{r}=0),"",H{r}/I{r})'
        ws[f"L{r}"] = f'=IF(OR(K{r}="",$C$4="",$C$4=0),"",K{r}/$C$4*30)'


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("sumber")
    ap.add_argument("hasil")
    ap.add_argument("--kosong", action="store_true", help="hapus angka isian")
    ap.add_argument("-v", "--verbose", action="store_true")
    a = ap.parse_args()
    logging.basicConfig(level=logging.DEBUG if a.verbose else logging.INFO, format="%(levelname)s %(message)s")
    try:
        wb = openpyxl.load_workbook(a.sumber)
    except Exception as e:  # noqa: BLE001
        log.error("Tidak bisa membuka %s: %s", a.sumber, e)
        return 1
    ws = wb.worksheets[0]
    if str(ws["L2"].value or "").strip().upper() != "AR DAYS" or str(ws["D2"].value or "").strip().upper() != "AKUMULASI":
        log.error("Sheet %s bukan format 24 kolom (L2 harus AR Days, D2 AKUMULASI)", ws.title)
        return 1
    for extra in wb.worksheets[1:]:
        wb.remove(extra)
    ws.title = "Des 26"
    rumus(ws)
    for r in range(FIRST_ROW, LAST_ROW + 1):
        for c in ("E", "I"):
            ws[f"{c}{r}"].number_format = ws["C6"].number_format
        for c in ("F", "J"):
            ws[f"{c}{r}"].number_format = "0%"
        ws[f"L{r}"].number_format = "0.0"
        if a.kosong:
            for c in INPUT_COLS:
                ws[f"{c}{r}"].value = None
    if a.kosong:
        for addr in PARAM_CELLS:
            ws[addr].value = None
    for row in ws.iter_rows():
        for c in row:
            if getattr(c, "comment", None) is not None and type(c).__name__ == "Cell":
                c.comment = None
    wb.save(a.hasil)
    log.info("Tersimpan %s", a.hasil)
    return 0


if __name__ == "__main__":
    sys.exit(main())
