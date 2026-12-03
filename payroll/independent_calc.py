"""Independent re-computation of one employee's month (正社員 template) WITHOUT using the
workbook's formulas for the target block - only master data (表2, rates, distance) are read."""
import math
from layout import row


def commute_limit(n):          # mirrors the workbook rule (令和7年改正後の非課税限度額)
    if n < 0: return 0
    for lim, amt in ((10, 4200), (15, 7300), (25, 13500), (35, 19700), (45, 25900), (55, 32300)):
        if n < lim: return amt
    return 38700 if n <= 100 else None


def calc(wv, t2, sheet, pm, emp, special_prices):
    """wv: openpyxl data_only workbook of the ORIGINAL; t2: {grade: (basic, ot, holiday)}"""
    ws = wv[sheet]; b = lambda k: row(pm, k)
    grade = ws[f"D{b('header_date')}"].value          # 区分 (target block)
    if ws[f"B{b('shokumu')}"].value == "職務手当" and grade in t2:   # 正社員様式: 表2を参照
        basic, ot_rate, hol_rate = t2[grade]
    else:                                              # アルバイト様式: 日給は前月から引継ぎ(表2を参照しない)
        basic = ws[f"E{b('basic')}"].value; ot_rate = hol_rate = None
    if emp.get("basic_override"):
        basic = emp["basic_override"]["rate"]
    shokumu = ws[f"C{b('shokumu')}"].value or 0
    days = emp.get("出勤数", 0)
    bq = emp.get("basic_qty", days)
    items = []
    if bq:
        items.append(("基本給", bq, basic, basic * bq, "課税"))
    if shokumu and days:
        items.append(("職務手当", days, shokumu, shokumu * days, "課税"))
    for key, lab in (("yakushoku", "役職手当"), ("kikai", "機械手当"), ("tokubetsu", "特別手当")):
        v = ws[f"I{b(key)}"].value
        if isinstance(v, (int, float)) and v:
            items.append((lab, 1, v, v, "課税"))
    if emp.get("休日出勤"): items.append(("休日出勤手当", emp["休日出勤"], hol_rate, hol_rate * emp["休日出勤"], "課税"))
    if emp.get("残業"): items.append(("残業手当", emp["残業"], ot_rate, ot_rate * emp["残業"], "課税"))
    if emp.get("有休"):
        r = (basic + shokumu) * 0.7
        items.append(("有給手当", emp["有休"], r, r * emp["有休"], "課税"))
    n = ws["N4"].value
    if n is None:
        n = 0
    p = 20 if n < 10 else 15
    daily = (n - 2) * p * 2
    if days and daily > 0:
        cd = math.ceil(days)
        lim = commute_limit(n)
        amt = cd * daily if math.ceil(cd * daily) < lim else lim
        items.append(("通勤手当(限度額あり)", cd, daily, amt, "非課税"))
    if emp.get("早朝5"): items.append(("早朝(5時台)", emp["早朝5"], 4000, 4000 * emp["早朝5"], "課税"))
    if emp.get("早朝"): items.append(("早朝(6時15分まで)", emp["早朝"], 2000, 2000 * emp["早朝"], "課税"))
    for f, (lab, price) in special_prices.items():
        if emp.get(f): items.append((lab, emp[f], price, price * emp[f], "課税"))
    taxable = sum(i[3] for i in items if i[4] == "課税")
    nontax = sum(i[3] for i in items if i[4] == "非課税")
    return items, taxable, nontax
