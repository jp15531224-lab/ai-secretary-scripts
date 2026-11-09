"""Row layout of one employee sheet (正社員 template) in 8年度 給料支払内訳.xlsx.

Each payment month is a 28-row block. Block for payment-month m (1..12)
starts at row 1 + 28*(m-1).  Offsets inside the block (from the Jan block):
"""
OFF = dict(name=0, header_date=1, basic=4, shokumu=5, yakushoku=6, kikai=7, tokubetsu=8,
           holiday=9, overtime=10, paid_leave=11, commute=12,
           early4=13, early5=14, early615=15,
           slot_first=16, slot_last=23,          # その他手当 (B=手当名 C=単価 G=数量)
           subtotal=24, total=25, memo=26)
SLOT_UNIT = {16: "/日", 17: "/日", 18: "/日", 19: "/日", 20: "/日", 21: "/日", 22: "/時間", 23: "/回"}


def block_base(pay_month):
    return 1 + 28 * (pay_month - 1)


def row(pay_month, key):
    return block_base(pay_month) + OFF[key]
