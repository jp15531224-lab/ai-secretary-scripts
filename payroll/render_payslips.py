"""Render the target month's 支払内訳 of given sheets to one PDF using each sheet's own page style.
usage: python3 render_payslips.py BOOK.xlsx PAY_MONTH OUT.pdf [--fit] [--mdw 8] sheet ...
 * paper / orientation / margins / centering come from the workbook (not re-designed)
 * column widths are set (in memory) to what Excel prints: px = trunc(((256w+trunc(128/mdw))/256)*mdw)
 * --fit : scale the month block to 1 page (needed because the block is 744.75pt tall while B5 with
           the workbook's margins leaves 700pt) - requires JP's approval, see report
 * output converted to grayscale (the workbook's pageSetup has blackAndWhite="1")
"""
import sys, os, re, subprocess, pypdf, argparse
from xlsx_patch import XlsxPackage
from lo_bridge import LO, excel_col_widths_to_lo, export_range_pdf
from layout import block_base

ap = argparse.ArgumentParser()
ap.add_argument("book"); ap.add_argument("pm", type=int); ap.add_argument("out")
ap.add_argument("--fit", action="store_true"); ap.add_argument("--mdw", type=int, default=8)
ap.add_argument("--lr-margin-mm", type=float, default=None, help="PDFのみ左右余白(mm)・左右中央寄せ。元xlsxの右余白0で右端が切れる対策")
ap.add_argument("sheets", nargs="+")
a = ap.parse_args()
pkg = XlsxPackage(a.book)
b = block_base(a.pm)
addr = f"D{b}:J{b + 27}"
parts = []
with LO() as lo:
    doc = lo.open(a.book)
    for i, s in enumerate(a.sheets):
        xml = pkg.text(pkg.sheet_xml[s])
        cols = [(int(m.group(1)), int(m.group(2)), float(m.group(3))) for m in
                re.finditer(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', xml)]
        excel_col_widths_to_lo(doc, s, cols, a.mdw)
        tmp = f"{a.out}.{i}.pdf"
        info = export_range_pdf(doc, s, addr, tmp, fit_one_page=a.fit,
                                   lr_margin=None if a.lr_margin_mm is None else int(a.lr_margin_mm * 100))
        parts.append(tmp)
        print(s, addr, info)
    doc.close(True)
w = pypdf.PdfWriter()
for p in parts:
    r = pypdf.PdfReader(p); print(os.path.basename(p), "pages:", len(r.pages))
    for pg in r.pages: w.add_page(pg)
    os.remove(p)
color = a.out + ".color.pdf"; w.write(color)
subprocess.run(["gs", "-q", "-dNOPAUSE", "-dBATCH", "-sDEVICE=pdfwrite", "-sColorConversionStrategy=Gray",
                "-dProcessColorModel=/DeviceGray", f"-sOutputFile={a.out}", color], check=True)
os.remove(color)
print("wrote", a.out, len(pypdf.PdfReader(a.out).pages), "pages")
