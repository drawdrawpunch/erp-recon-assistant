"""產生手動對帳計時用的練習包（Excel）。

    python -m timing.make_kit

從鑫和五金 11 月資料取前 50 張 ERP 單（原樣，含髒格式），加上同期間的銀行流水，
讓人用 Excel 手動對帳並計時。作答後用 `python -m timing.score` 評分。
"""
from __future__ import annotations

import csv
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from recon.clean import ROOT, parse_date

N_ERP = 50
BANK_EXTRA_DAYS = 10          # 銀行流水多給到最後一張單之後 10 天，讓延遲與分批付款找得到
KIT_PATH = ROOT / "timing" / "manual_recon_kit.xlsx"
STATUS = ["已配對", "未入帳", "作廢", "不確定"]

HEADER_FILL = PatternFill("solid", fgColor="3F4A5A")
HEADER_FONT = Font(bold=True, color="FFFFFF")
INPUT_FILL = PatternFill("solid", fgColor="FFF4CC")

INSTRUCTIONS = [
    "手動對帳計時練習",
    "",
    "目的：量出「人工對帳 50 張單」要花多少時間、會錯幾筆，用來和對帳工具比較。",
    "",
    "規則",
    "1. 準備好碼表（手機就可以），開始看資料的那一刻按下開始。",
    "2. 在「ERP」工作表看單據，在「銀行」工作表找對應的入帳。",
    "3. 在「作答」工作表，每張 ERP 單填一列：",
    "   ・找到入帳：「對應銀行序號」填序號，例如 B00012；分兩次付款就填兩個，用頓號分開：B00012、B00030",
    "   ・一筆入帳付了兩張單：兩張單都填同一個銀行序號",
    "   ・找不到入帳：狀態選「未入帳」",
    "   ・作廢的單：狀態選「作廢」",
    "   ・有可能但不確定：狀態選「不確定」，不算錯，等同工具交給人確認",
    "4. 可以用 Excel 的篩選、排序、搜尋，不能用本專案的程式。",
    "5. 50 張全部填完後停錶，把分鐘數填在「作答」工作表最上面的黃色格子。",
    "",
    "照平常工作的速度做就好，不用特別趕，也不用特別慢。目的是量出真實的工作量。",
    "做完存檔，執行：python -m timing.score",
]


def _erp_rows():
    ws = load_workbook(ROOT / "data/sample/erp_export.xlsx").active
    rows = list(ws.iter_rows(values_only=True))
    header_idx = next(i for i, r in enumerate(rows) if r[0] == "單據號碼")
    data = [r for r in rows[header_idx + 1:] if r[0] and str(r[0]).startswith("SR")]
    return rows[header_idx], data[:N_ERP]


def _bank_rows(first: date, last: date):
    with open(ROOT / "data/sample/bank_statement.csv", encoding="cp950", newline="") as f:
        rows = list(csv.reader(f))
    header_idx = next(i for i, r in enumerate(rows) if "交易日" in r)
    header = rows[header_idx]
    keep = []
    for r in rows[header_idx + 1:]:
        d = parse_date(r[1], ["roc"])
        if first <= d <= last:
            keep.append(r)
    return header, keep


def _style_header(ws, row=1):
    for cell in ws[row]:
        if cell.value is not None:
            cell.fill, cell.font = HEADER_FILL, HEADER_FONT


def build_kit(path: Path = KIT_PATH) -> Path:
    erp_header, erp = _erp_rows()
    dates = [parse_date(r[1], ["roc", "%Y/%m/%d"]) for r in erp]
    bank_header, bank = _bank_rows(min(dates), max(dates) + timedelta(days=BANK_EXTRA_DAYS))

    wb = Workbook()
    ws = wb.active
    ws.title = "說明"
    for line in INSTRUCTIONS:
        ws.append([line])
    ws["A1"].font = Font(bold=True, size=14)
    ws["A5"].font = Font(bold=True)
    ws.column_dimensions["A"].width = 100

    ws = wb.create_sheet("ERP")
    ws.append(list(erp_header))
    for r in erp:
        ws.append(list(r))
    _style_header(ws)
    for col, width in zip("ABCDEFGH", [14, 12, 10, 28, 12, 10, 12, 16]):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("銀行")
    ws.append(bank_header)
    for r in bank:
        ws.append(r)
    _style_header(ws)
    for col, width in zip("ABCDEFG", [10, 12, 12, 12, 12, 14, 34]):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    ws = wb.create_sheet("作答")
    ws.append(["花費分鐘數 →", None, "（做完後填這格）"])
    ws["A1"].font = Font(bold=True)
    ws["B1"].fill = INPUT_FILL
    ws.append([])
    ws.append(["ERP 單號", "對應銀行序號", "狀態", "備註"])
    _style_header(ws, 3)
    dv = DataValidation(type="list", formula1=f'"{",".join(STATUS)}"', allow_blank=True)
    ws.add_data_validation(dv)
    for r in erp:
        ws.append([r[0], None, None, None])
        dv.add(ws.cell(ws.max_row, 3))
        for c in (2, 3, 4):
            ws.cell(ws.max_row, c).fill = INPUT_FILL
    for col, width in zip("ABCD", [14, 26, 10, 30]):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A4"
    for row in ws.iter_rows(min_row=4):
        for cell in row:
            cell.alignment = Alignment(vertical="center")

    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    return path


def main():
    path = build_kit()
    wb = load_workbook(path)
    print(f"✓ {path.relative_to(ROOT)}")
    print(f"  ERP {wb['ERP'].max_row - 1} 張單、銀行 {wb['銀行'].max_row - 1} 筆流水")


if __name__ == "__main__":
    main()
