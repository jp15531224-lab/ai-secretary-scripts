# 給与計算 Excel 自動入力ツール（グリーン興産「給料支払内訳」用）

既存の給与Excelの書式・数式・印刷設定を一切変えずに、対象月の入力欄だけに勤務実績を書き込むツールです。

## 方針
- 元ファイルは上書きしない（`save()` は入力元と同じパスへの保存を拒否）
- Excel内部XMLのセル値だけを直接書き換える。openpyxlでは保存しない
  （openpyxlは手当名ドロップダウン（x14入力規則）、コメント、プリンタ設定を壊すため）
- 数式が入っているセルには書き込まない（書き込もうとするとエラー）
- LibreOfficeは「計算機」と「PDF描画」としてだけ使い、ブックの保存には使わない

## 手順（1か月分）
```
python3 apply_month.py 元.xlsx 勤務実績.json step1.xlsx plan.json [シート名...]   # 入力
python3 refresh_cache.py 元.xlsx step1.xlsx 出力.xlsx cache.json             # 計算結果キャッシュ更新
python3 verify_diff.py 元.xlsx 出力.xlsx 支払月 diff.json                     # 承認範囲外の変更がないか検証
python3 render_payslips.py --fit 出力.xlsx 支払月 明細.pdf シート名...         # PDF
python3 make_check.py 元.xlsx 出力.xlsx 勤務実績.json plan.json diff.json notes.json チェック.xlsx シート名...
```

## ファイル
| ファイル | 役割 |
|---|---|
| `layout.py` | 月ブロック（28行）の行配置 |
| `xlsx_patch.py` | XMLを直接書き換える最小差分パッチャー |
| `apply_month.py` | 勤務実績 → 入力セルの割当（特殊手当は「その他手当」欄へ） |
| `refresh_cache.py` | 入力の影響を受けた数式セルだけ、計算結果キャッシュを更新 |
| `verify_diff.py` | 元ファイルとの差分検証（書式・数式・印刷設定・入力規則が不変か） |
| `independent_calc.py` | Excel数式を使わずに金額を検算する |
| `render_payslips.py` / `lo_bridge.py` | シート自身の印刷設定でPDFを出力 |
| `make_check.py` | 計算チェック用ブックを作成 |

必要環境: Python 3、LibreOffice（UNO）、ghostscript、IPAフォント（MS P明朝/ゴシックの代替）。
