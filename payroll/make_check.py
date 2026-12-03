"""Build 給与計算チェック.xlsx
usage: python3 make_check.py ORIG.xlsx OUT.xlsx attendance.json plan.json diff_report.json notes.json CHECK.xlsx sheet...
"""
import sys, json, re, html, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from layout import row, block_base
from independent_calc import calc
from apply_month import allowances

orig, out, att, planf, difff, notesf, chk = sys.argv[1:8]
sheets = sys.argv[8:]
A = json.load(open(att, encoding="utf-8")); PL = json.load(open(planf, encoding="utf-8"))
DF = json.load(open(difff, encoding="utf-8")); NT = json.load(open(notesf, encoding="utf-8"))
pm = int(A["pay_month"].split("-")[1]); base = block_base(pm)
wo = openpyxl.load_workbook(orig, data_only=True)
wn = openpyxl.load_workbook(out, data_only=True)
t2 = {}
for r in range(3, 153):
    g = wo["表2"].cell(r, 1).value
    if g is not None:
        t2[g] = (wo["表2"].cell(r, 2).value, wo["表2"].cell(r, 4).value, wo["表2"].cell(r, 8).value)
special = {f: (s["label"], s["price"]) for f, s in allowances(A).items()}

wb = openpyxl.Workbook()
H = Font(bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="305496")
NG = PatternFill("solid", fgColor="F8CBAD"); OK = PatternFill("solid", fgColor="E2EFDA")
WARN = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="999999"); BD = Border(left=thin, right=thin, top=thin, bottom=thin)


def table(ws, header, rows, widths=None, start=1):
    for j, h in enumerate(header, 1):
        c = ws.cell(start, j, h); c.font = H; c.fill = HF; c.alignment = Alignment(wrap_text=True, vertical="center"); c.border = BD
    for i, r in enumerate(rows, start + 1):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v); c.border = BD; c.alignment = Alignment(wrap_text=True, vertical="top")
            if isinstance(v, (int, float)) and not isinstance(v, bool): c.number_format = "#,##0.##"
    for j, w in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(start + 1, 1)


# ---- 概要
ws = wb.active; ws.title = "概要"
for i, line in enumerate(NT["summary"], 1):
    ws.cell(i, 1, line).alignment = Alignment(wrap_text=True)
ws.column_dimensions["A"].width = 120

# ---- 勤務実績_読取
ws = wb.create_sheet("勤務実績_読取")
cols = A.get("columns") or ["出勤数", "休日出勤", "残業", "有休", "早朝", "危険木伐採作業1", "危険木伐採作業2",
                           "高所作業", "測量手当1", "測量手当2"]
_sp = allowances(A)
_fixed = {"出勤数": "出勤数(日)\n休出含・有休除", "休日出勤": "休日出勤(日)", "残業": "残業(h)", "有休": "有休(日)",
          "早朝5": "早朝5時台(回)\n@4,000", "早朝": "早朝(回)\n@2,000"}
heads = [_fixed.get(c) or f"{_sp[c]['label']}({_sp[c].get('unit', '/日')[1:]})\n@{_sp[c]['price']:,}" for c in cols]
excl = A.get("totals_exclude_dept", {})   # e.g. {"出勤数": ["アルバイト"]}: 写真の合計欄に含まれない課
rows = []
for e in A["employees"]:
    st = ("保留(要確認)" if e.get("hold") else "今回入力済" if e.get("sheet") in sheets else
          ("Excelシートあり・未入力(承認後に処理)" if e.get("sheet") else "Excelにシートなし(対象外か要確認)"))
    rows.append([e["dept"], e["photo_name"], e.get("sheet", "")] + [e.get(c) for c in cols] + [st, e.get("note", "")])
tot = ["", "合計(読取値)", ""] + [sum(e.get(c, 0) or 0 for e in A["employees"] if e["dept"] not in excl.get(c, []))
                                    for c in cols] + ["", ""]
ph = ["", "写真の合計欄", ""] + [A["photo_totals"][c] for c in cols] + ["", ""]
jd = ["", "照合", ""] + ["一致" if abs(tot[3 + i] - ph[3 + i]) < 1e-9 else "不一致" for i in range(len(cols))] + ["", ""]
table(ws, ["課", "写真の氏名", "Excelシート"] + heads + ["状態", "備考"], rows + [tot, ph, jd],
      [10, 11, 10] + [11] * len(cols) + [26, 40])
for c in range(1, len(cols) + 6):
    ws.cell(len(rows) + 4, c).fill = OK

# ---- 手当計算_検算 / 合計検算
ws = wb.create_sheet("手当計算_検算"); ws2 = wb.create_sheet("合計検算")
det, sums = [], []
for e in A["employees"]:
    s = e.get("sheet")
    if s not in sheets: continue
    items, tx, nt = calc(wo, t2, s, pm, e, special)
    sh = wn[s]
    xl_rows = {}
    for r in range(base + 4, base + 24):
        lab = sh.cell(r, 4).value
        if lab:
            xl_rows[str(lab).replace("\n", "")] = r
    for lab, q, price, amt, kz in items:
        key = lab if lab in xl_rows else next((k for k in xl_rows if k.startswith(lab)), None)
        r = xl_rows.get(key)
        xq = sh.cell(r, 7).value if r else None; xp = sh.cell(r, 5).value if r else None
        xa = (sh.cell(r, 8).value if kz == "非課税" else sh.cell(r, 9).value) if r else None
        ok = r is not None and abs((xa or 0) - amt) < 0.01 and abs((xq or 0) - q) < 1e-9 and abs((xp or 0) - price) < 0.01
        det.append([s, lab, f"{s}!G{r}" if r else "(行なし)", q, xq, price, xp, amt, xa,
                    (xa or 0) - amt, "OK" if ok else "NG", kz])
    xtx = sh.cell(base + 24, 9).value; xnt = sh.cell(base + 24, 8).value or 0; xtt = sh.cell(base + 25, 9).value
    ok = abs(xtx - tx) < .01 and abs(xnt - nt) < .01 and abs(xtt - (tx + nt)) < .01
    frac = "端数0.5円あり(表示は四捨五入)" if abs(xtt - round(xtt)) > 1e-9 else ""
    sums.append([s, tx, xtx, nt, xnt, tx + nt, xtt, "OK" if ok else "NG",
                 "本ブックに控除欄なし→算出不可", "算出不可(控除データなし)", frac])
table(ws, ["従業員", "項目", "入力セル", "数量(写真)", "数量(Excel)", "単価(根拠)", "単価(Excel)", "金額(独立検算)",
           "金額(Excel)", "差額", "判定", "課税区分"], det, [8, 22, 14, 10, 10, 11, 11, 13, 13, 9, 7, 9])
for i, r in enumerate(det, 2):
    ws.cell(i, 11).fill = OK if r[10] == "OK" else NG
table(ws2, ["従業員", "課税支給(検算)", "課税支給(Excel)", "非課税支給(検算)", "非課税支給(Excel)", "総支給(検算)",
            "総支給(Excel)", "判定", "控除", "差引支給額", "端数"], sums, [8, 14, 14, 14, 14, 14, 14, 7, 26, 22, 26])
for i, r in enumerate(sums, 2):
    ws2.cell(i, 8).fill = OK if r[7] == "OK" else NG

# ---- 確認事項
ws = wb.create_sheet("確認事項")
table(ws, ["No", "重要度", "対象", "項目", "問題", "選択肢", "今回の暫定処理", "状態"],
      [[q["no"], q["level"], q["target"], q["item"], q["problem"], q["options"], q["applied"], q["status"]] for q in NT["questions"]],
      [5, 7, 14, 16, 50, 45, 35, 10])

# ---- 元ファイル差分
ws = wb.create_sheet("元ファイル差分")
from xlsx_patch import XlsxPackage
pk = XlsxPackage(orig); inv = {v: k for k, v in pk.sheet_xml.items()}
drow = []
for d in DF["inputs"]:
    def val(x):
        f = re.search(r"<f>(.*?)</f>", x)
        if f: return "=" + html.unescape(f.group(1))
        m = re.search(r"<v>(.*?)</v>", x)
        if not m: return "(空)"
        if 't="s"' in x:
            i = int(m.group(1))
            return pk.sst[i] if i < len(pk.sst) else DF["new_shared_strings"][i - len(pk.sst)]
        return float(m.group(1))
    drow.append([inv.get(d["part"], d["part"]), d["ref"], "承認済み変更(JP指示)" if d.get("approved") else "入力値",
                 val(d["old"]), val(d["new"])])
drow.append(["(数式の計算結果キャッシュ)", f"{DF['cached']}セル", "再計算結果", "旧結果", "新結果 (数式自体は不変)"])
if DF.get("calcPr"):
    drow.append(["(ブック設定)", "calcPr", "設定", DF["calcPr"][0], DF["calcPr"][1] + "  ※Excelで開いた時に全再計算"])
drow.append(["(共有文字列)", "追加", "文字列", "", " / ".join(DF["new_shared_strings"])])
drow.append(["(検証結果)", "", "", f"同一パーツ {DF['identical_parts']}個", "変更パーツ: " + ", ".join(DF["changed_parts"])])
drow.append(["(検証結果)", "", "", "エラー", "なし" if not DF["errors"] else " / ".join(DF["errors"])])
table(ws, ["シート", "セル", "種別", "変更前", "変更後"], drow, [16, 10, 10, 30, 60])

# ---- 数式・ルール所見
ws = wb.create_sheet("数式・ルール所見")
table(ws, ["No", "区分", "所見", "影響", "対応(今回)"], [[f["no"], f["kind"], f["finding"], f["impact"], f["action"]] for f in NT["findings"]],
      [5, 12, 60, 40, 30])
wb.save(chk)
print("check:", chk, "detail rows", len(det), "NG:", sum(1 for r in det if r[10] != "OK"), "| sums NG:", sum(1 for r in sums if r[7] != "OK"))
