"""Plan + apply one month's attendance into the payroll workbook (copy only).

usage: python3 apply_month.py SRC.xlsx attendance.json OUT.xlsx plan.json [sheet ...]
"""
import json, sys, re
from xlsx_patch import XlsxPackage
from layout import row, OFF, SLOT_UNIT, block_base

# photo column -> label used in Excel, photo unit price, unit of the その他手当 row.
# Defaults; a month's attendance.json may add/override them under "allowances".
SPECIAL = {
    "高所作業":        dict(label="高所作業",        price=5000, unit="/日"),
    "測量手当1":       dict(label="測量手当",        price=3000, unit="/日"),
    "測量手当2":       dict(label="測量手当②",      price=2000, unit="/日"),
    "危険木伐採作業1": dict(label="危険木伐採作業①", price=5000, unit="/日"),
    "危険木伐採作業2": dict(label="危険木伐採作業②", price=3000, unit="/日"),
}
BASIC_FIELDS = [("出勤数", "basic"), ("休日出勤", "holiday"), ("残業", "overtime"),
                ("有休", "paid_leave"), ("早朝5", "early5"), ("早朝", "early615")]
# fixed 早朝 rows: photo field -> (row key, Excel label, photo price)
EARLY_ROWS = {"早朝5": ("early5", "早朝(5時台)", 4000), "早朝": ("early615", "早朝(6時15分まで)", 2000)}


def allowances(data):
    sp = {k: dict(v) for k, v in SPECIAL.items()}
    for k, v in data.get("allowances", {}).items():
        sp[k] = dict(sp.get(k, {}), **v)
    return sp


def cell_value(pkg, sheet, ref):
    x = pkg.get_cell_xml(sheet, ref)
    if x is None:
        return None, None
    f = re.search(r"<f[^>]*>(.*?)</f>", x)
    if "<f" in x:
        return "formula", (f.group(1) if f else "(shared)")
    v = re.search(r"<v>(.*?)</v>", x)
    if not v:
        return None, None
    if 't="s"' in x:
        return "str", pkg.sst[int(v.group(1))]
    return "num", float(v.group(1))


def plan_employee(pkg, emp, pm, special=SPECIAL):
    sh = emp["sheet"]; plan = []; issues = []
    bo = emp.get("basic_override")          # JP承認済: 対象月ブロックの基本給単価・単位を変更
    if bo:
        rb = row(pm, "basic")
        plan.append(dict(sheet=sh, ref=f"E{rb}", value=bo["rate"], replace_formula=True, item="基本給単価",
                         note=f"対象月ブロックのみ基本給単価を{bo['rate']:,}円{bo['unit']}に変更（JP指示）"))
        plan.append(dict(sheet=sh, ref=f"F{rb}", value=bo["unit"], overwrite=True, item="基本給単位"))
    for field, key in BASIC_FIELDS:
        q = emp.get(field)
        if field == "出勤数" and "basic_qty" in emp:
            q = emp["basic_qty"]
        if not q:
            continue
        r = row(pm, key)
        kind, cur = cell_value(pkg, sh, f"G{r}")
        if kind is not None:
            issues.append(f"{sh}!G{r} は既に値/数式あり({cur}) → 入力保留"); continue
        plan.append(dict(sheet=sh, ref=f"G{r}", value=q, item=field))
    for field, (key, want, price) in EARLY_ROWS.items():
        if not emp.get(field):
            continue
        r = row(pm, key)
        lab = cell_value(pkg, sh, f"B{r}")[1]
        if lab != want:
            issues.append(f"{sh}!B{r} が『{want}』ではない({lab})")
        for p in plan:
            if p["ref"] == f"G{r}":
                p["note"] = f"単価はC{r}を参照（前月から引継ぎ）。写真単価{price}円"
    # special allowances -> その他手当 slots of the target block
    base = block_base(pm)
    slots = []
    for off in range(OFF["slot_first"], OFF["slot_last"] + 1):
        r = base + off
        slots.append(dict(r=r, off=off, B=cell_value(pkg, sh, f"B{r}"), C=cell_value(pkg, sh, f"C{r}"),
                          G=cell_value(pkg, sh, f"G{r}")))
    used = set()
    for field, spec in special.items():
        q = emp.get(field)
        if not q:
            continue
        lab, price = spec["label"], spec["price"]
        hit = [s for s in slots if s["B"][1] == lab]
        if hit:
            s = hit[0]; used.add(s["r"])
            if s["G"][0] is not None:
                issues.append(f"{sh}!G{s['r']} 既存値あり → 保留"); continue
            if s["C"][0] == "formula":
                issues.append(f"{sh}!C{s['r']} は数式 → 単価変更不可・要相談"); continue
            if s["C"][1] != price:
                plan.append(dict(sheet=sh, ref=f"C{s['r']}", value=price, overwrite=True, item=field,
                                 note=f"対象月ブロックのみ単価 {s['C'][1]:.0f}→{price}（写真単価を優先）"))
            plan.append(dict(sheet=sh, ref=f"G{s['r']}", value=q, item=field, note=f"既存行『{lab}』"))
        else:
            unit = spec.get("unit", "/日")
            free = [s for s in slots if s["B"][0] is None and s["C"][0] is None and s["G"][0] is None
                    and s["r"] not in used]
            same = [s for s in free if SLOT_UNIT[s["off"]] == unit]
            if same:
                s = same[0]; note = "その他手当欄に手当名を入力"
            else:
                other = [s for s in free if SLOT_UNIT[s["off"]] == "/日"] or free
                if not other:
                    issues.append(f"{sh}: {field} を入れる空き『その他手当』行がない"); continue
                s = other[0]
                if spec.get("fix_unit_display"):     # JP承認済: 単位表示の数式を対象行のみ書換え
                    note = f"『{unit}』の空き行がないため『{SLOT_UNIT[s['off']]}』行に入力し、単位表示を{unit}に変更"
                    plan.append(dict(sheet=sh, ref=f"F{s['r']}", formula=f'IF(G{s["r"]}>0,"{unit}","")',
                                     replace_formula=True, item=field, note=f"単位表示 {SLOT_UNIT[s['off']]}→{unit}（JP指示）"))
                else:
                    note = f"『{unit}』の空き行がないため『{SLOT_UNIT[s['off']]}』行に入力（単位表示のみ相違・金額は同じ）"
                    issues.append(f"{sh}!B{s['r']}: {field} 単位表示が{SLOT_UNIT[s['off']]}（本来{unit}）")
            used.add(s["r"])
            plan += [dict(sheet=sh, ref=f"B{s['r']}", value=lab, item=field, note=note),
                     dict(sheet=sh, ref=f"C{s['r']}", value=price, item=field),
                     dict(sheet=sh, ref=f"G{s['r']}", value=q, item=field)]
    return plan, issues


def main():
    src, att, out, plan_out = sys.argv[1:5]
    only = set(sys.argv[5:])
    data = json.load(open(att, encoding="utf-8"))
    pm = int(data["pay_month"].split("-")[1])
    pkg = XlsxPackage(src)
    allplan, allissues = [], []
    for emp in data["employees"]:
        if "sheet" not in emp or emp.get("hold") or (only and emp["sheet"] not in only):
            continue
        p, i = plan_employee(pkg, emp, pm, allowances(data))
        allplan += p; allissues += i
    for p in allplan:
        if p.get("replace_formula"):
            pkg.replace_formula(p["sheet"], p["ref"], value=p.get("value"), formula=p.get("formula"))
        else:
            pkg.set_value(p["sheet"], p["ref"], p["value"], allow_overwrite=p.get("overwrite", False))
    pkg.set_full_calc_on_load()
    pkg.save(out)
    json.dump(dict(plan=allplan, issues=allissues, log=pkg.log), open(plan_out, "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    for p in allplan:
        print(p["sheet"], p["ref"], p.get("value", p.get("formula")), p.get("note", ""))
    print("ISSUES:", allissues)


if __name__ == "__main__":
    main()
