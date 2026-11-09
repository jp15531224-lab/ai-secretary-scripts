"""Refresh cached formula results in the patched copy.

Method (no formula is rewritten):
  A = LibreOffice recalculation of the ORIGINAL workbook
  B = LibreOffice recalculation of the PATCHED workbook
  For every formula cell where B != A (i.e. the value changed *because of our inputs*)
  write B into the cached <v> of the patched copy.  Cells unaffected by our inputs keep
  Excel's own cached value byte-for-byte.
usage: python3 refresh_cache.py ORIG.xlsx PATCHED.xlsx OUT.xlsx report.json
"""
import sys, json, re
from xlsx_patch import XlsxPackage, split_ref, col2num
from lo_bridge import LO, read_values


def norm(v):
    if isinstance(v, float):
        return round(v, 9)
    return v


def main():
    orig, patched, out, rep = sys.argv[1:5]
    with LO() as lo:
        da = lo.open(orig); A = read_values(da); da.close(True)
        db = lo.open(patched); B = read_values(db); db.close(True)
    po = XlsxPackage(orig)
    pkg = XlsxPackage(patched)
    changed, lo_excel_mismatch = [], []
    for sheet in pkg.sheet_xml:
        fcells = pkg.formula_cells(sheet)
        for ref, x in fcells.items():
            col, r = split_ref(ref); k = (r, col2num(col))
            a = norm(A[sheet].get(k, "")); b = norm(B[sheet].get(k, ""))
            if a != b:
                # sanity: LO must agree with Excel's cached value on the ORIGINAL for this cell
                ox = po.get_cell_xml(sheet, ref)
                m = re.search(r"<v>(.*?)</v>", ox)
                ov = (m.group(1) if m else "")
                try: ov = round(float(ov), 9)
                except ValueError: pass
                if ov != a and not (ov == "" and a == ""):
                    lo_excel_mismatch.append(dict(sheet=sheet, ref=ref, excel=ov, lo=a))
                pkg.set_cached(sheet, ref, B[sheet].get(k, ""))
                changed.append(dict(sheet=sheet, ref=ref, before=a, after=b))
    pkg.save(out)
    json.dump(dict(changed=changed, lo_excel_mismatch_on_changed=lo_excel_mismatch), open(rep, "w", encoding="utf-8"),
              ensure_ascii=False, indent=1, default=str)
    print("formula cells refreshed:", len(changed), "sheets:", sorted({c['sheet'] for c in changed}))
    print("LO vs Excel mismatches among them:", lo_excel_mismatch[:10])


if __name__ == "__main__":
    main()
