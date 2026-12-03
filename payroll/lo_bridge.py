"""LibreOffice (headless) bridge.

Used ONLY to (1) recalculate a workbook in memory and read formula results,
(2) print ranges to PDF with the sheet's own page style.
The workbook is opened read-only and is never saved by LibreOffice, so no
LibreOffice re-serialisation can touch the delivered .xlsx.
"""
import os, re, subprocess, time, uno
from com.sun.star.beans import PropertyValue

PROFILE = os.environ.get("PAYROLL_LO_PROFILE", "/tmp/payroll_lo_profile")
PORT = 2002


def _P(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


def _ensure_ja_locale():
    """Japanese locale so that ggge"年度" (和暦) formats render as 令和."""
    d = os.path.join(PROFILE, "user"); os.makedirs(d, exist_ok=True)
    f = os.path.join(d, "registrymodifications.xcu")
    item = ('<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" '
            'oor:op="fuse"><value>ja-JP</value></prop></item>')
    if os.path.exists(f):
        t = open(f, encoding="utf-8").read()
        if "ooSetupSystemLocale" in t:
            return
        t = t.replace("</oor:items>", item + "</oor:items>")
    else:
        t = ('<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry" '
             'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
             + item + '</oor:items>')
    open(f, "w", encoding="utf-8").write(t)


class LO:
    def __enter__(self):
        _ensure_ja_locale()
        self.proc = subprocess.Popen(
            ["soffice", "--headless", "--invisible", "--norestore", "--nologo",
             f"-env:UserInstallation=file://{PROFILE}",
             f"--accept=socket,host=127.0.0.1,port={PORT};urp;"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        for _ in range(90):
            try:
                self.ctx = res.resolve(f"uno:socket,host=127.0.0.1,port={PORT};urp;StarOffice.ComponentContext"); break
            except Exception:
                time.sleep(1)
        self.desk = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", self.ctx)
        return self

    def open(self, path):
        doc = self.desk.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(path)), "_blank", 0,
                                             (_P("Hidden", True), _P("ReadOnly", True)))
        doc.calculateAll()
        return doc

    def __exit__(self, *a):
        try: self.desk.terminate()
        except Exception: pass
        try: self.proc.wait(timeout=60)
        except Exception: self.proc.kill()


def read_values(doc):
    """{sheet: {(row1, col1): value}} for every non-empty cell (formula results included)."""
    out = {}
    for i in range(doc.Sheets.Count):
        sh = doc.Sheets.getByIndex(i)
        cur = sh.createCursor(); cur.gotoEndOfUsedArea(False)
        ra = cur.getRangeAddress()
        rng = sh.getCellRangeByPosition(0, 0, ra.EndColumn, ra.EndRow)
        data = rng.getDataArray()
        d = {}
        for r, row in enumerate(data):
            for c, v in enumerate(row):
                if v != "" and v is not None:
                    d[(r + 1, c + 1)] = v
        out[sh.Name] = d
    return out


def excel_col_widths_to_lo(doc, sheet_name, xml_cols, mdw):
    """Set LibreOffice column widths to what Excel uses for printing.
    Excel width(px) = trunc(((256*w + trunc(128/mdw))/256)*mdw); 96 px = 1 inch.
    In-memory only (document is never saved)."""
    sh = doc.Sheets.getByName(sheet_name)
    for (cmin, cmax, w) in xml_cols:
        px = int(((256 * w + int(128 / mdw)) / 256) * mdw)
        hmm = round(px / 96 * 2540)
        for c in range(cmin, min(cmax, 60) + 1):
            sh.Columns.getByIndex(c - 1).Width = hmm


def export_range_pdf(doc, sheet_name, addr, out_pdf, fit_one_page=False, lr_margin=None):
    """lr_margin: left/right margin in 1/100 mm for the PDF only (in-memory; the xlsx is never saved)."""
    sh = doc.Sheets.getByName(sheet_name)
    ps = doc.StyleFamilies.getByName("PageStyles").getByName(sh.PageStyle)
    if fit_one_page:
        ps.ScaleToPagesX = 1; ps.ScaleToPagesY = 1
    if lr_margin is not None:
        ps.LeftMargin = lr_margin; ps.RightMargin = lr_margin; ps.CenterHorizontally = True
    cr = sh.getCellRangeByName(addr)
    fd = uno.Any("[]com.sun.star.beans.PropertyValue", (_P("Selection", cr), _P("ExportNotes", False)))
    doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(out_pdf)),
                   (_P("FilterName", "calc_pdf_Export"), _P("FilterData", fd)))
    return dict(paper_w=ps.Width, paper_h=ps.Height, top=ps.TopMargin, bottom=ps.BottomMargin,
                left=ps.LeftMargin, right=ps.RightMargin, scale=ps.PageScale,
                center_h=ps.CenterHorizontally, center_v=ps.CenterVertically)
