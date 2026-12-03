"""生成模擬的 ERP 匯出檔、銀行對帳單與標準答案。

用法：
    python -m data.generator.generate                 # 公司 A（鑫和五金），輸出到 data/sample/
    python -m data.generator.generate --variant B     # 公司 B（立泰塑膠），輸出到 data/sample/variant_b/

所有資料皆為虛構。公司名稱、英文戶名與個人姓名都是隨機組合的虛構名稱，
與任何真實公司或個人無關；如有雷同，純屬巧合。
同一個 variant 每次產出的內容完全相同（固定 seed）。
"""
from __future__ import annotations

import argparse
import csv
import random
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[2]

# ---------------------------------------------------------------------------
# 虛構客戶與付款人
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class Customer:
    code: str
    full: str   # ERP 裡的正式名稱
    short: str  # 銀行備註常見的簡稱
    en: str     # 英文戶名


_CUSTOMER_SPECS = [
    ("鑫源精密工業股份有限公司", "鑫源精密", "XIN YUAN PRECISION"),
    ("建昇機械有限公司", "建昇", "JIAN SHENG MACHINERY"),
    ("昌鴻五金行", "昌鴻", "CHANG HONG HARDWARE"),
    ("富鈺實業有限公司", "富鈺", "FU YU INDUSTRIAL"),
    ("聯毅金屬股份有限公司", "聯毅金屬", "LIAN YI METAL"),
    ("宏泰工程行", "宏泰工程", "HONG TAI ENGINEERING"),
    ("協益機電有限公司", "協益", "XIE YI ELECTRIC"),
    ("全興營造有限公司", "全興營造", "QUAN XING CONSTRUCTION"),
    ("冠億企業社", "冠億", "GUAN YI ENTERPRISE"),
    ("正岱貿易有限公司", "正岱", "ZHENG DAI TRADING"),
    ("台鋒工具股份有限公司", "台鋒", "TAI FENG TOOLS"),
    ("晟豐機械有限公司", "晟豐", "SHENG FENG MACHINERY"),
    ("弘揚鋼鐵股份有限公司", "弘揚鋼鐵", "HONG YANG STEEL"),
    ("佳碩五金有限公司", "佳碩", "JIA SHUO HARDWARE"),
    ("東陞實業有限公司", "東陞", "DONG SHENG INDUSTRIAL"),
    ("坤成水電行", "坤成水電", "KUN CHENG PLUMBING"),
    ("盛達模具有限公司", "盛達模具", "SHENG DA MOLD"),
    ("鉅鑫螺絲股份有限公司", "鉅鑫螺絲", "JU XIN SCREW"),
    ("瑞昌企業社", "瑞昌", "RUI CHANG ENTERPRISE"),
    ("志成鐵工廠", "志成鐵工", "ZHI CHENG IRON WORKS"),
    ("和興門窗有限公司", "和興門窗", "HE XING WINDOWS"),
    ("祥益汽車材料行", "祥益", "XIANG YI AUTO PARTS"),
    ("永裕機電工程有限公司", "永裕機電", "YONG YU M&E ENGINEERING"),
    ("長盈精密股份有限公司", "長盈", "CHANG YING PRECISION"),
    ("立德五金有限公司", "立德五金", "LI DE HARDWARE"),
    ("銓泰工業股份有限公司", "銓泰", "QUAN TAI INDUSTRIAL"),
    ("金鼎輪業有限公司", "金鼎", "JIN DING WHEEL"),
    ("福隆建材行", "福隆建材", "FU LONG BUILDING MATERIALS"),
    ("大展機械股份有限公司", "大展機械", "DA ZHAN MACHINERY"),
    ("信昌鋁業有限公司", "信昌鋁業", "XIN CHANG ALUMINUM"),
    ("新益工具行", "新益", "XIN YI TOOLS"),
    ("嘉豐自動化有限公司", "嘉豐", "JIA FENG AUTOMATION"),
    ("億昇鋼構股份有限公司", "億昇鋼構", "YI SHENG STEEL STRUCTURE"),
    ("順發水電材料行", "順發", "SHUN FA PLUMBING SUPPLY"),
    ("泓毅精機有限公司", "泓毅", "HONG YI PRECISION MACHINE"),
    ("統順五金企業社", "統順", "TONG SHUN HARDWARE"),
    ("千禾營造股份有限公司", "千禾營造", "QIAN HE CONSTRUCTION"),
    ("合昌鈑金工廠", "合昌鈑金", "HE CHANG SHEET METAL"),
    ("豐群機械有限公司", "豐群", "FENG QUN MACHINERY"),
    ("華聚實業有限公司", "華聚", "HUA JU INDUSTRIAL"),
]
CUSTOMERS = [Customer(f"C{i + 1:03d}", *spec) for i, spec in enumerate(_CUSTOMER_SPECS)]

UNKNOWN_PAYERS = [
    "陳志明", "林美華", "ABC TRADING CO", "張家豪", "大成國際",
    "WANG XIAO MEI", "黃建國", "利豐商行", "LEE CHUN HUNG", "吳淑芬",
]

OUTFLOWS = [
    ("薪資轉帳", "11月薪資", (380_000, 420_000)),
    ("轉帳支出", "廠房租金", (85_000, 85_000)),
    ("自動扣繳", "台電電費", (18_000, 32_000)),
    ("自動扣繳", "勞健保費", (46_000, 52_000)),
    ("跨行轉出", "供應商貨款", (30_000, 260_000)),
    ("自動扣繳", "電話費", (2_000, 3_500)),
    ("跨行轉出", "運費", (5_000, 15_000)),
]

UNIT_PRICES = [12, 18, 35, 48, 85, 120, 260, 350, 580, 880, 1_250, 3_600]
LEGAL_SUFFIXES = ["股份有限公司", "有限公司"]

# ---------------------------------------------------------------------------
# 資料結構
# ---------------------------------------------------------------------------


@dataclass
class ErpRow:
    date: date
    customer: Customer
    untaxed: int
    tax: int
    memo: str
    void: bool = False
    doc_id: str = ""

    @property
    def total(self) -> int:
        return self.untaxed + self.tax


@dataclass
class BankRow:
    date: date
    amount: int          # 存入為正、支出為負
    summary: str
    memo: str
    doc_id: str = ""


@dataclass
class Case:
    case_type: str
    erp: list[ErpRow] = field(default_factory=list)
    bank: list[BankRow] = field(default_factory=list)
    note: str = ""


@dataclass(frozen=True)
class Variant:
    key: str
    company: str
    doc_prefix: str
    seed: int
    n_erp: int
    counts: dict
    out_dir: Path
    start: date = date(2026, 11, 2)
    end: date = date(2026, 11, 27)


# 例外類型的「件數」。exact = 其餘全部。
VARIANTS = {
    "A": Variant(
        key="A", company="鑫和五金有限公司", doc_prefix="SR", seed=42, n_erp=500,
        counts={"date_shift": 40, "bank_fee": 25, "split": 15, "combined": 15,
                "duplicate": 5, "unpaid": 15, "unknown_deposit": 10, "outflow": 20, "void": 3},
        out_dir=ROOT / "data" / "sample",
    ),
    "B": Variant(
        key="B", company="立泰塑膠有限公司", doc_prefix="INV", seed=43, n_erp=200,
        counts={"date_shift": 12, "bank_fee": 8, "split": 5, "combined": 5,
                "duplicate": 2, "unpaid": 6, "unknown_deposit": 4, "outflow": 8, "void": 0},
        out_dir=ROOT / "data" / "sample" / "variant_b",
    ),
}

# ---------------------------------------------------------------------------
# 日期工具
# ---------------------------------------------------------------------------


def add_business_days(d: date, n: int) -> date:
    """往後 n 個營業日；n=0 時若遇週末則順延到下週一。"""
    while d.weekday() >= 5:
        d += timedelta(days=1)
    while n > 0:
        d += timedelta(days=1)
        if d.weekday() < 5:
            n -= 1
    return d


def business_days(start: date, end: date) -> list[date]:
    days, d = [], start
    while d <= end:
        if d.weekday() < 5:
            days.append(d)
        d += timedelta(days=1)
    return days


def roc(d: date) -> str:
    return f"{d.year - 1911}/{d.month:02d}/{d.day:02d}"


# ---------------------------------------------------------------------------
# 生成乾淨的資料（記憶體中，含標準答案）
# ---------------------------------------------------------------------------


def _tax(untaxed: int) -> int:
    return int(untaxed * 0.05 + 0.5)


def make_erp_rows(rng: random.Random, v: Variant) -> list[ErpRow]:
    days = business_days(v.start, v.end)
    rows: list[ErpRow] = []

    # 固定月費：同一客戶同金額出現兩次，用來考驗比對不會配錯
    for c in rng.sample(CUSTOMERS, 5):
        untaxed = rng.choice([10_000, 20_000, 30_000])
        for d in sorted(rng.sample(days, 2)):
            rows.append(ErpRow(d, c, untaxed, _tax(untaxed), "11月保養費"))

    weights = [rng.uniform(0.5, 3.0) for _ in CUSTOMERS]
    while len(rows) < v.n_erp:
        c = rng.choices(CUSTOMERS, weights)[0]
        untaxed = 0
        for _ in range(rng.randint(1, 4)):
            price = rng.choice(UNIT_PRICES)
            untaxed += rng.randint(1, min(200, max(2, 30_000 // price))) * price
        untaxed = max(untaxed, 500)
        memo = rng.choice(["貨款", "11月貨款", f"PO-{rng.randint(10000, 99999)}", "", "零件", "急件", ""])
        rows.append(ErpRow(rng.choice(days), c, untaxed, _tax(untaxed), memo))

    for _ in range(v.counts["void"]):
        rows.append(ErpRow(rng.choice(days), rng.choice(CUSTOMERS), 0, 0, "作廢", void=True))

    rows.sort(key=lambda r: r.date)
    yymm = f"{v.start.year % 100:02d}{v.start.month:02d}"
    for i, r in enumerate(rows, 1):
        r.doc_id = f"{v.doc_prefix}{yymm}{i:04d}"
    return rows


def _strip_suffix(name: str) -> str:
    for s in LEGAL_SUFFIXES:
        if name.endswith(s):
            return name[: -len(s)]
    return name


def payer_memo(rng: random.Random, c: Customer, erp_ids: list[str], variant_key: str) -> str:
    if variant_key == "B":
        return rng.choice([c.en, c.en, c.en[:16], c.short])
    style = rng.choices(["short", "full", "en", "stripped", "short_inv"], [30, 20, 20, 15, 15])[0]
    if style == "short":
        return c.short
    if style == "full":
        return c.full
    if style == "en":
        return c.en if rng.random() < 0.7 else c.en[:16]
    if style == "stripped":
        return _strip_suffix(c.full)
    return f"{c.short} {' '.join(erp_ids)}"


def credit_summary(rng: random.Random) -> str:
    return rng.choices(["跨行轉入", "匯款存入", "ATM轉入", "票據存入"], [50, 25, 15, 10])[0]


def build_cases(rng: random.Random, v: Variant, erp_rows: list[ErpRow]) -> list[Case]:
    counts = v.counts
    pool = [r for r in erp_rows if not r.void]
    rng.shuffle(pool)
    taken: set[int] = set()
    cases: list[Case] = []

    def take(pred, n):
        out = []
        for r in pool:
            if len(out) == n:
                break
            if id(r) not in taken and pred(r):
                taken.add(id(r))
                out.append(r)
        if len(out) < n:
            raise RuntimeError("可用的 ERP 資料不足以分配例外")
        return out

    # combined：同客戶、7 天內的兩張單合併成一筆匯款
    for r in pool:
        if sum(c.case_type == "combined" for c in cases) == counts["combined"]:
            break
        if id(r) in taken:
            continue
        partner = next((p for p in pool if p is not r and id(p) not in taken
                        and p.customer == r.customer and abs((p.date - r.date).days) <= 7
                        and p.memo != "11月保養費" and r.memo != "11月保養費"), None)
        if partner:
            taken.update({id(r), id(partner)})
            cases.append(Case("combined", sorted([r, partner], key=lambda x: x.date)))

    for r in take(lambda r: r.total >= 2_000, counts["split"]):
        cases.append(Case("split", [r]))
    for kind in ("date_shift", "bank_fee", "unpaid"):
        for r in take(lambda r: True, counts[kind]):
            cases.append(Case(kind, [r]))
    for r in pool:
        if id(r) not in taken:
            cases.append(Case("exact", [r]))
    for r in erp_rows:
        if r.void:
            cases.append(Case("void", [r]))

    # 依各案例產生銀行入帳
    for case in cases:
        if case.case_type in ("unpaid", "void"):
            continue
        r = case.erp[0]
        ids = [e.doc_id for e in case.erp]
        memo = payer_memo(rng, r.customer, ids, v.key)
        if case.case_type == "exact":
            case.bank.append(BankRow(add_business_days(r.date, 0), r.total, credit_summary(rng), memo))
        elif case.case_type == "date_shift":
            shift = rng.randint(1, 3)
            case.bank.append(BankRow(add_business_days(r.date, shift), r.total, credit_summary(rng), memo))
            case.note = f"入帳晚 {shift} 個營業日"
        elif case.case_type == "bank_fee":
            fee = rng.choice([10, 15, 30])
            d = add_business_days(r.date, rng.randint(0, 2))
            case.bank.append(BankRow(d, r.total - fee, "跨行轉入", memo))
            case.note = f"匯費 {fee} 元"
        elif case.case_type == "split":
            first = round(r.total * rng.uniform(0.3, 0.7), -2)
            first = int(min(max(first, 100), r.total - 100))
            d1 = add_business_days(r.date, rng.randint(0, 2))
            d2 = add_business_days(d1, rng.randint(1, 4))
            tag = rng.random() < 0.5
            case.bank.append(BankRow(d1, first, credit_summary(rng), memo + (" 部分款" if tag else "")))
            case.bank.append(BankRow(d2, r.total - first, credit_summary(rng),
                                     payer_memo(rng, r.customer, ids, v.key) + (" 尾款" if tag else "")))
            case.note = f"分兩次付款：{first} + {r.total - first}"
        elif case.case_type == "combined":
            d = add_business_days(max(e.date for e in case.erp), rng.randint(0, 2))
            total = sum(e.total for e in case.erp)
            case.bank.append(BankRow(d, total, credit_summary(rng), memo))
            case.note = "一筆匯款支付兩張單"

    # duplicate：從 exact 裡挑幾筆，銀行重複列出
    exact_cases = [c for c in cases if c.case_type == "exact"]
    for src in rng.sample(exact_cases, counts["duplicate"]):
        b = src.bank[0]
        dup = BankRow(b.date, b.amount, b.summary, b.memo)
        cases.append(Case("duplicate", [], [dup], note="與另一筆銀行紀錄完全相同"))
        dup._dup_of = b  # type: ignore[attr-defined]

    days = business_days(v.start, v.end + timedelta(days=3))
    for _ in range(counts["unknown_deposit"]):
        cases.append(Case("unknown_deposit", [], [BankRow(
            rng.choice(days), rng.randint(10, 800) * 100, credit_summary(rng), rng.choice(UNKNOWN_PAYERS))],
            note="付款人不在客戶清單"))
    for _ in range(counts["outflow"]):
        summary, memo, (lo, hi) = rng.choice(OUTFLOWS)
        cases.append(Case("outflow", [], [BankRow(rng.choice(days), -rng.randint(lo, hi), summary, memo)],
                          note="支出，不屬於應收對帳範圍"))

    # 銀行流水排序並編號
    bank_rows = sorted((b for c in cases for b in c.bank), key=lambda b: b.date)
    for i, b in enumerate(bank_rows, 1):
        b.doc_id = f"B{i:05d}"
    for c in cases:
        if c.case_type == "duplicate":
            c.note = f"與 {c.bank[0]._dup_of.doc_id} 完全相同"  # type: ignore[attr-defined]
    return cases


def generate(v: Variant) -> tuple[list[ErpRow], list[BankRow], list[Case]]:
    rng = random.Random(v.seed)
    erp_rows = make_erp_rows(rng, v)
    cases = build_cases(rng, v, erp_rows)
    bank_rows = sorted((b for c in cases for b in c.bank), key=lambda b: b.doc_id)
    return erp_rows, bank_rows, cases


# ---------------------------------------------------------------------------
# 輸出成「髒」檔案
# ---------------------------------------------------------------------------

FULLWIDTH = str.maketrans("0123456789,", "０１２３４５６７８９，")
FIXED_TIME = datetime(2026, 12, 1, 9, 0, 0)


def dirty_amount(rng: random.Random, n: int):
    roll = rng.random()
    if roll < 0.60:
        return n
    if roll < 0.85:
        return f"{n:,}"
    if roll < 0.95:
        return f"{n}".translate(FULLWIDTH)
    return f" {n} "


def dirty_date(rng: random.Random, d: date):
    roll = rng.random()
    if roll < 0.5:
        return roc(d)
    if roll < 0.8:
        return d.strftime("%Y/%m/%d")
    return datetime(d.year, d.month, d.day)


def dirty_name(rng: random.Random, name: str) -> str:
    roll = rng.random()
    if roll < 0.10 and "股份有限公司" in name:
        return name.replace("股份有限公司", "(股)")
    if roll < 0.15:
        return name + "  "
    return name


def _new_workbook() -> tuple[Workbook, object]:
    wb = Workbook()
    wb.properties.created = FIXED_TIME
    wb.properties.modified = FIXED_TIME
    wb.properties.creator = "erp-recon-assistant generator"
    ws = wb.active
    return wb, ws


def write_erp_a(rng: random.Random, v: Variant, rows: list[ErpRow], path: Path) -> None:
    wb, ws = _new_workbook()
    ws.title = "銷貨收款明細"
    ws.append([f"{v.company}　銷貨收款明細表"])
    ws.append([f"列印日期：{roc(date(2026, 12, 1))}　期間：{roc(date(2026, 11, 1))}～{roc(date(2026, 11, 30))}"])
    ws.append(["單據號碼", "單據日期", "客戶代號", "客戶名稱", "未稅金額", "稅額", "含稅小計", "備註"])
    blank_after = set(rng.sample(range(len(rows)), 6))
    for i, r in enumerate(rows):
        ws.append([r.doc_id, dirty_date(rng, r.date), r.customer.code, dirty_name(rng, r.customer.full),
                   dirty_amount(rng, r.untaxed), dirty_amount(rng, r.tax), dirty_amount(rng, r.total), r.memo])
        cell = ws.cell(row=ws.max_row, column=2)
        if isinstance(cell.value, datetime):
            cell.number_format = "yyyy/mm/dd"
        if i in blank_after:
            ws.append([])
    ws.append(["合計", None, None, None, sum(r.untaxed for r in rows), sum(r.tax for r in rows),
               sum(r.total for r in rows), None])
    for col, width in zip("ABCDEFGH", [14, 12, 10, 28, 12, 10, 12, 16]):
        ws.column_dimensions[col].width = width
    wb.save(path)


def write_bank_a(rows: list[BankRow], path: Path) -> None:
    balance = 1_250_000
    lines = [
        ["帳號：0123-456-789012-3　戶名：鑫和五金有限公司"],
        [f"查詢期間：{roc(date(2026, 11, 1))}～{roc(date(2026, 12, 4))}"],
        ["序號", "交易日", "摘要", "存入", "支出", "餘額", "備註"],
    ]
    for b in sorted(rows, key=lambda b: b.doc_id):
        balance += b.amount
        lines.append([b.doc_id, roc(b.date), b.summary,
                      f"{b.amount:,}" if b.amount > 0 else "",
                      f"{-b.amount:,}" if b.amount < 0 else "",
                      f"{balance:,}", b.memo])
    with path.open("w", encoding="cp950", newline="") as f:
        csv.writer(f).writerows(lines)


def write_erp_b(rows: list[ErpRow], path: Path) -> None:
    wb, ws = _new_workbook()
    ws.title = "Invoices"
    ws.append(["Invoice No", "Date", "Customer", "Amount", "Note"])
    for r in rows:
        ws.append([r.doc_id, r.date.strftime("%d-%m-%Y"), r.customer.full, r.total, r.memo])
    wb.save(path)


def write_bank_b(rows: list[BankRow], path: Path) -> None:
    with path.open("w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Txn ID", "Txn Date", "Description", "Credit", "Debit", "Reference"])
        for b in sorted(rows, key=lambda b: b.doc_id):
            w.writerow([b.doc_id, b.date.isoformat(), b.summary,
                        b.amount if b.amount > 0 else "", -b.amount if b.amount < 0 else "", b.memo])


def write_ground_truth(cases: list[Case], path: Path) -> None:
    order = ["exact", "date_shift", "bank_fee", "split", "combined", "duplicate",
             "unpaid", "unknown_deposit", "outflow", "void"]
    cases = sorted(cases, key=lambda c: (order.index(c.case_type),
                                         (c.erp or c.bank)[0].doc_id))
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["case_id", "case_type", "erp_ids", "bank_ids", "erp_total", "bank_total", "note"])
        for i, c in enumerate(cases, 1):
            w.writerow([f"K{i:04d}", c.case_type,
                        ";".join(e.doc_id for e in c.erp), ";".join(b.doc_id for b in c.bank),
                        sum(e.total for e in c.erp) if c.erp else "",
                        sum(b.amount for b in c.bank) if c.bank else "", c.note])


def write_all(v: Variant) -> dict[str, Path]:
    erp_rows, bank_rows, cases = generate(v)
    v.out_dir.mkdir(parents=True, exist_ok=True)
    fmt_rng = random.Random(v.seed + 1000)  # 只影響外觀，不影響內容
    paths = {
        "erp": v.out_dir / "erp_export.xlsx",
        "bank": v.out_dir / "bank_statement.csv",
        "truth": v.out_dir / "ground_truth.csv",
    }
    if v.key == "A":
        write_erp_a(fmt_rng, v, erp_rows, paths["erp"])
        write_bank_a(bank_rows, paths["bank"])
    else:
        write_erp_b(erp_rows, paths["erp"])
        write_bank_b(bank_rows, paths["bank"])
    write_ground_truth(cases, paths["truth"])
    return paths


def main() -> None:
    parser = argparse.ArgumentParser(description="生成模擬對帳資料")
    parser.add_argument("--variant", choices=sorted(VARIANTS), default="A")
    args = parser.parse_args()
    v = VARIANTS[args.variant]
    paths = write_all(v)
    _, _, cases = generate(v)
    print(f"{v.company}：")
    for kind in ["exact", *v.counts]:
        print(f"  {kind:16s} {sum(c.case_type == kind for c in cases):4d} 件")
    for p in paths.values():
        print(f"  → {p.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
