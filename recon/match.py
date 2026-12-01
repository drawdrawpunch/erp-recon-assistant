"""比對規則：把清理後的 ERP 收款單與銀行入帳配對起來。

設計原則：
- 規則依序套用；一筆資料一旦配對，就不會再被後面的規則使用。
- **唯一才配**：同一條規則下，一筆資料如果有兩個以上可能的配對，就全部不配，交給人確認。
  寧可多一筆待確認，也不要配錯一筆。
- 每個配對記錄規則代碼、信心等級與判斷依據，供稽核追查。

規則順序：
    R0_duplicate    銀行同日、同金額、同備註出現兩次 → 第二筆標為疑似重複（不參與比對）
    R1_invoice_ref  銀行備註寫了 ERP 單號，且金額相符（或差匯費）
    R2_exact        金額相同、同一天
    R3_date_window  金額相同、入帳晚 1–5 天、付款人相符
    R4_bank_fee     金額差 10／15／30 元（匯費）、付款人相符
    R5_split        同一付款人兩筆入帳加總 = 一張單
    R6_combined     一筆入帳 = 同一客戶兩張單加總
"""
from __future__ import annotations

import argparse
from collections import defaultdict
from dataclasses import dataclass, field
from itertools import combinations
from pathlib import Path

import pandas as pd
import yaml
from rapidfuzz import fuzz

from recon.clean import ROOT, clean_all, load_profile, normalize_name

BANK_FEES = (10, 15, 30)
DATE_WINDOW_DAYS = 5      # 3 個營業日遇到週末最多 5 個日曆天
SPLIT_WINDOW_DAYS = 12
COMBINED_ERP_SPAN_DAYS = 7
FUZZY_THRESHOLD = 90

# 付款人比對的三種狀態
MATCH, CONFLICT, UNKNOWN = "match", "conflict", "unknown"


# ---------------------------------------------------------------------------
# 付款人辨識：銀行備註 → ERP 客戶
# ---------------------------------------------------------------------------


class NameResolver:
    """把銀行備註裡的付款人對應到 ERP 客戶（正規化後的名稱）。

    依序嘗試：客戶主檔別名（完全相同）→ 別名前綴（銀行截斷的英文戶名）→ 中文模糊比對。
    找不到或有兩個以上候選時回傳 None（未知），不猜。
    """

    def __init__(self, erp_names: list[str], customers: list[dict] | None = None):
        self.erp_names = sorted(set(erp_names))
        self.alias: dict[str, str] = {}
        for c in customers or []:
            canonical = normalize_name(c["name"])
            self.alias[canonical] = canonical
            for a in c.get("aliases") or []:
                self.alias[normalize_name(a)] = canonical
        self._cache: dict[str, tuple[str | None, str]] = {}

    def resolve(self, bank_name: str) -> tuple[str | None, str]:
        """回傳 (客戶名稱或 None, 判斷方式)。"""
        if bank_name in self._cache:
            return self._cache[bank_name]
        result = self._resolve(bank_name)
        self._cache[bank_name] = result
        return result

    def _resolve(self, s: str) -> tuple[str | None, str]:
        if not s:
            return None, "備註沒有付款人"
        if s in self.alias:
            kind = "客戶正式名稱" if self.alias[s] == s else "客戶主檔別名"
            return self.alias[s], f"{kind}「{s}」"
        if len(s) >= 10:
            hits = {v for k, v in self.alias.items() if k.startswith(s)}
            if len(hits) == 1:
                return hits.pop(), f"別名前綴「{s}…」（銀行截斷）"
        scored = [(fuzz.partial_ratio(s, n), n) for n in self.erp_names] if len(s) >= 2 else []
        good = [n for score, n in scored if score >= FUZZY_THRESHOLD]
        if len(good) == 1:
            return good[0], f"名稱相似「{s}」≈「{good[0]}」"
        if len(good) > 1:
            return None, f"「{s}」同時像 {len(good)} 家客戶"
        return None, f"「{s}」不在客戶主檔"


# ---------------------------------------------------------------------------
# 結果結構
# ---------------------------------------------------------------------------


@dataclass
class Match:
    rule: str
    confidence: str            # high / medium
    erp_ids: tuple[str, ...]
    bank_ids: tuple[str, ...]
    erp_total: int
    bank_total: int
    evidence: str

    @property
    def difference(self) -> int:
        return self.erp_total - self.bank_total


@dataclass
class MatchResult:
    matches: list[Match]
    unmatched_erp: pd.DataFrame
    unmatched_bank: pd.DataFrame
    duplicates: list[dict] = field(default_factory=list)
    outflows: pd.DataFrame | None = None

    def summary(self) -> str:
        by_rule = defaultdict(int)
        for m in self.matches:
            by_rule[m.rule] += 1
        lines = [f"自動配對 {len(self.matches)} 組（"
                 + "、".join(f"{k} {v}" for k, v in sorted(by_rule.items())) + "）",
                 f"待人確認：ERP 未入帳 {len(self.unmatched_erp)} 筆、銀行不明款項 {len(self.unmatched_bank)} 筆、"
                 f"疑似重複入帳 {len(self.duplicates)} 筆"]
        return "\n".join(lines)


# ---------------------------------------------------------------------------
# 比對引擎
# ---------------------------------------------------------------------------


class Matcher:
    def __init__(self, erp: pd.DataFrame, bank: pd.DataFrame, customers: list[dict] | None = None):
        self.erp = {r.doc_id: r for r in erp.itertuples(index=False) if r.amount > 0}
        credits = bank[bank["amount"] > 0]
        self.bank = {r.doc_id: r for r in credits.itertuples(index=False)}
        self.outflows = bank[bank["amount"] <= 0]
        self.resolver = NameResolver([r.counterparty for r in self.erp.values()], customers)
        self.payer = {bid: self.resolver.resolve(b.counterparty) for bid, b in self.bank.items()}
        self.used_erp: set[str] = set()
        self.used_bank: set[str] = set()
        self.matches: list[Match] = []
        self.duplicates: list[dict] = []

    # --- 工具 ---

    def free_erp(self):
        return [e for i, e in self.erp.items() if i not in self.used_erp]

    def free_bank(self):
        return [b for i, b in self.bank.items() if i not in self.used_bank]

    def name_state(self, erp_row, bank_id) -> tuple[str, str]:
        customer, how = self.payer[bank_id]
        if customer is None:
            return UNKNOWN, how
        if customer == erp_row.counterparty:
            return MATCH, how
        return CONFLICT, f"{how}，但 ERP 客戶是「{erp_row.counterparty}」"

    @staticmethod
    def days(erp_row, bank_row) -> int:
        return (bank_row.date - erp_row.date).days

    def accept_unique(self, rule: str, candidates: list[Match]) -> int:
        """只接受「每筆資料在這條規則下只出現在一個候選」的配對。"""
        count = defaultdict(int)
        for c in candidates:
            for i in c.erp_ids:
                count[("e", i)] += 1
            for i in c.bank_ids:
                count[("b", i)] += 1
        accepted = 0
        for c in candidates:
            keys = [("e", i) for i in c.erp_ids] + [("b", i) for i in c.bank_ids]
            if all(count[k] == 1 for k in keys):
                self.matches.append(c)
                self.used_erp.update(c.erp_ids)
                self.used_bank.update(c.bank_ids)
                accepted += 1
        return accepted

    def _match(self, rule, confidence, erps, banks, evidence) -> Match:
        return Match(rule, confidence, tuple(e.doc_id for e in erps), tuple(b.doc_id for b in banks),
                     sum(e.amount for e in erps), sum(b.amount for b in banks), evidence)

    # --- 規則 ---

    def r0_duplicates(self):
        seen = {}
        for b in sorted(self.bank.values(), key=lambda b: b.doc_id):
            key = (b.date, b.amount, b.memo, b.summary)
            if key in seen:
                self.duplicates.append({"doc_id": b.doc_id, "duplicate_of": seen[key],
                                        "evidence": "與另一筆入帳的日期、金額、摘要、備註完全相同"})
                self.used_bank.add(b.doc_id)
            else:
                seen[key] = b.doc_id

    def r1_invoice_ref(self):
        cands = []
        for b in self.free_bank():
            refs = [e for e in self.free_erp() if e.doc_id in b.memo]
            if not refs:
                continue
            total = sum(e.amount for e in refs)
            diff = total - b.amount
            if diff == 0 or diff in BANK_FEES:
                note = "" if diff == 0 else f"，差額 {diff} 元視為匯費"
                cands.append(self._match("R1_invoice_ref", "high", refs, [b],
                                         f"銀行備註含單號 {'、'.join(e.doc_id for e in refs)}，金額相符{note}"))
        self.accept_unique("R1_invoice_ref", cands)

    def r2_exact(self):
        cands = []
        for b in self.free_bank():
            for e in self.free_erp():
                if e.amount == b.amount and e.date == b.date:
                    state, how = self.name_state(e, b.doc_id)
                    if state == CONFLICT:
                        continue
                    conf = "high" if state == MATCH else "medium"
                    cands.append(self._match("R2_exact", conf, [e], [b], f"金額、日期相同；付款人：{how}"))
        self.accept_unique("R2_exact", cands)

    def r3_date_window(self):
        cands = []
        for b in self.free_bank():
            for e in self.free_erp():
                if e.amount == b.amount and 1 <= self.days(e, b) <= DATE_WINDOW_DAYS:
                    state, how = self.name_state(e, b.doc_id)
                    if state != MATCH:
                        continue
                    cands.append(self._match("R3_date_window", "high", [e], [b],
                                             f"金額相同，入帳晚 {self.days(e, b)} 天；付款人：{how}"))
        self.accept_unique("R3_date_window", cands)

    def r4_bank_fee(self):
        cands = []
        for b in self.free_bank():
            for e in self.free_erp():
                fee = e.amount - b.amount
                if fee in BANK_FEES and 0 <= self.days(e, b) <= DATE_WINDOW_DAYS:
                    state, how = self.name_state(e, b.doc_id)
                    if state != MATCH:
                        continue
                    cands.append(self._match("R4_bank_fee", "medium", [e], [b],
                                             f"少收 {fee} 元（常見匯費）；付款人：{how}"))
        self.accept_unique("R4_bank_fee", cands)

    def r5_split(self):
        cands = []
        by_payer = defaultdict(list)
        for b in self.free_bank():
            customer, _ = self.payer[b.doc_id]
            if customer:
                by_payer[customer].append(b)
        for e in self.free_erp():
            for b1, b2 in combinations(sorted(by_payer.get(e.counterparty, []), key=lambda b: b.date), 2):
                if (b1.amount + b2.amount == e.amount
                        and 0 <= self.days(e, b1) <= SPLIT_WINDOW_DAYS
                        and 0 <= self.days(e, b2) <= SPLIT_WINDOW_DAYS):
                    cands.append(self._match("R5_split", "medium", [e], [b1, b2],
                                             f"同一付款人兩筆入帳 {b1.amount:,} + {b2.amount:,} = {e.amount:,}"))
        self.accept_unique("R5_split", cands)

    def r6_combined(self):
        cands = []
        by_customer = defaultdict(list)
        for e in self.free_erp():
            by_customer[e.counterparty].append(e)
        for b in self.free_bank():
            customer, how = self.payer[b.doc_id]
            if not customer:
                continue
            for e1, e2 in combinations(sorted(by_customer.get(customer, []), key=lambda e: e.date), 2):
                if (e1.amount + e2.amount == b.amount
                        and abs((e2.date - e1.date).days) <= COMBINED_ERP_SPAN_DAYS
                        and 0 <= (b.date - e2.date).days <= DATE_WINDOW_DAYS):
                    cands.append(self._match("R6_combined", "medium", [e1, e2], [b],
                                             f"一筆入帳 {b.amount:,} = 兩張單 {e1.amount:,} + {e2.amount:,}；付款人：{how}"))
        self.accept_unique("R6_combined", cands)

    def run(self) -> MatchResult:
        self.r0_duplicates()
        self.r1_invoice_ref()
        self.r2_exact()
        self.r3_date_window()
        self.r4_bank_fee()
        self.r5_split()
        self.r6_combined()
        un_erp = pd.DataFrame([e._asdict() for e in self.free_erp()])
        un_bank = pd.DataFrame([{**b._asdict(), "payer_note": self.payer[b.doc_id][1]} for b in self.free_bank()])
        return MatchResult(self.matches, un_erp, un_bank, self.duplicates, self.outflows)


def load_customers(profile: dict, base: Path = ROOT) -> list[dict]:
    path = profile.get("customers_file")
    if not path:
        return []
    with (base / path).open(encoding="utf-8") as f:
        return yaml.safe_load(f).get("customers") or []


def run_profile(profile: dict, base: Path = ROOT) -> MatchResult:
    erp, bank = clean_all(profile, base)
    return Matcher(erp.records, bank.records, load_customers(profile, base)).run()


def main() -> None:
    parser = argparse.ArgumentParser(description="比對 ERP 與銀行入帳")
    parser.add_argument("--profile", required=True)
    args = parser.parse_args()
    profile = load_profile(args.profile)
    result = run_profile(profile)
    print(profile["company"])
    print(result.summary())


if __name__ == "__main__":
    main()
