"""Prove that the output differs from the original ONLY in approved places.
usage: python3 verify_diff.py ORIG.xlsx OUT.xlsx PAY_MONTH report.json
Checks
 1. every package part is byte-identical except worksheets that got inputs, sharedStrings, workbook.xml
 2. in changed worksheets everything outside <c> elements (cols, rows heights, merges, pageSetup,
    margins, print options, data validations, conditional formats, sheetViews...) is identical
 3. per changed cell: style (s=) identical, formula text identical; constant inputs only in the
    target-month block; other changes are cached results of formulas only
 4. sharedStrings: existing strings unchanged (new strings appended only)
 5. workbook.xml: only calcPr changed (defined names / print areas identical)
"""
import sys, re, json, zipfile
from layout import block_base

CELL = re.compile(r'<c r="([A-Z]+)(\d+)"(?=[ >/])[^>]*?(?:/>|>.*?</c>)', re.S)


def cells(xml):
    d = {}; skeleton = CELL.sub(lambda m: f"<c r=\"{m.group(1)}{m.group(2)}\"/>", xml)
    for m in CELL.finditer(xml):
        d[m.group(1) + m.group(2)] = m.group(0)
    return d, skeleton


def attr(x, a):
    m = re.search(r'\s%s="([^"]*)"' % a, re.match(r"<c [^>]*", x).group(0))
    return m.group(1) if m else None


def formula(x):
    m = re.search(r"<f.*?(?:/>|</f>)", x, re.S); return m.group(0) if m else None


def main():
    o, n, pm, rep = sys.argv[1], sys.argv[2], int(sys.argv[3]), sys.argv[4]
    approved = set()            # optional plan.json: formula cells JP approved to change (target block only)
    if len(sys.argv) > 5:
        from xlsx_patch import XlsxPackage
        part = XlsxPackage(n).sheet_xml
        approved = {(part[p["sheet"]], p["ref"]) for p in json.load(open(sys.argv[5], encoding="utf-8"))["plan"]
                    if p.get("replace_formula")}
    lo, hi = block_base(pm), block_base(pm) + 27
    zo, zn = zipfile.ZipFile(o), zipfile.ZipFile(n)
    res = dict(identical_parts=0, changed_parts=[], errors=[], inputs=[], cached=0)
    if [i.filename for i in zo.infolist()] != [i.filename for i in zn.infolist()]:
        res["errors"].append("package part list/order differs")
    for name in zo.namelist():
        a, b = zo.read(name), zn.read(name)
        if a == b:
            res["identical_parts"] += 1; continue
        res["changed_parts"].append(name)
        ta, tb = a.decode(), b.decode()
        if name.startswith("xl/worksheets/sheet"):
            ca, ska = cells(ta); cb, skb = cells(tb)
            if ska != skb:
                res["errors"].append(f"{name}: structure outside cells changed")
            for ref in ca:
                if ca[ref] == cb.get(ref):
                    continue
                xa, xb = ca[ref], cb.get(ref)
                if xb is None:
                    res["errors"].append(f"{name}!{ref} removed"); continue
                if attr(xa, "s") != attr(xb, "s"):
                    res["errors"].append(f"{name}!{ref} style changed")
                fa, fb = formula(xa), formula(xb)
                r = int(re.match(r"[A-Z]+(\d+)", ref).group(1))
                if fa != fb:
                    if (name, ref) in approved and lo <= r <= hi:
                        res["inputs"].append(dict(part=name, ref=ref, old=xa, new=xb, approved=True))
                        res.setdefault("approved_formula_changes", []).append(f"{name}!{ref}")
                        continue
                    res["errors"].append(f"{name}!{ref} formula changed")
                if fa is None:
                    r = int(re.match(r"[A-Z]+(\d+)", ref).group(1))
                    res["inputs"].append(dict(part=name, ref=ref, old=xa, new=xb))
                    if not (lo <= r <= hi):
                        res["errors"].append(f"{name}!{ref} input outside target month block")
                else:
                    res["cached"] += 1
            if set(cb) - set(ca):
                res["errors"].append(f"{name}: cells added {sorted(set(cb)-set(ca))[:5]}")
        elif name == "xl/sharedStrings.xml":
            sa = re.findall(r"<si>.*?</si>", ta, re.S); sb = re.findall(r"<si>.*?</si>", tb, re.S)
            if sb[:len(sa)] != sa:
                res["errors"].append("existing shared strings modified")
            res["new_shared_strings"] = [re.sub(r"<[^>]+>", "", s) for s in sb[len(sa):]]
        elif name == "xl/workbook.xml":
            if re.sub(r"<calcPr[^>]*/>", "", ta) != re.sub(r"<calcPr[^>]*/>", "", tb):
                res["errors"].append("workbook.xml changed beyond calcPr")
            res["calcPr"] = [re.search(r"<calcPr[^>]*/>", ta).group(0), re.search(r"<calcPr[^>]*/>", tb).group(0)]
        else:
            res["errors"].append(f"unexpected change in {name}")
    json.dump(res, open(rep, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("identical parts:", res["identical_parts"], "/", len(zo.namelist()))
    print("changed parts:", res["changed_parts"])
    print("input cells:", len(res["inputs"]), " cached-result cells:", res["cached"])
    print("new shared strings:", res.get("new_shared_strings"))
    print("calcPr:", res.get("calcPr"))
    print("approved formula changes:", res.get("approved_formula_changes"))
    print("ERRORS:", res["errors"] or "none")
    return 1 if res["errors"] else 0


if __name__ == "__main__":
    sys.exit(main())
