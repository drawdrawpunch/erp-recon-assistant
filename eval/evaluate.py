"""對照標準答案評估比對結果。

    python -m eval.evaluate --profile xinhe

指標：
- precision：自動配對中，完全正確（ERP 單號集合與銀行序號集合都對）的比例。目標 ≥ 99%。
- recall：可配對的案例中，被自動正確配對的比例。
- 各例外類型的處理率：自動配對正確，或正確地留給人確認／標為重複。
"""
from __future__ import annotations

import argparse
import csv
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path

from recon.clean import ROOT, load_profile
from recon.match import MatchResult, run_profile

MATCHABLE = ("exact", "date_shift", "bank_fee", "split", "combined")
TRUTH_FILES = {
    "xinhe": ROOT / "data/sample/ground_truth.csv",
    "litai": ROOT / "data/sample/variant_b/ground_truth.csv",
}
LABELS = {
    "exact": "金額日期都一致", "date_shift": "入帳延遲", "bank_fee": "被扣匯費", "split": "分兩次付款",
    "combined": "一筆付兩張單", "duplicate": "銀行重複入帳", "unpaid": "尚未付款",
    "unknown_deposit": "不明款項",
}


@dataclass
class Report:
    n_predicted: int
    n_correct: int
    n_matchable: int
    per_type: dict          # type -> (handled, total)
    wrong: list             # 配錯的配對
    missed: dict            # type -> 沒自動配到的案例數

    @property
    def precision(self) -> float:
        return self.n_correct / self.n_predicted if self.n_predicted else 1.0

    @property
    def recall(self) -> float:
        return self.n_correct / self.n_matchable if self.n_matchable else 1.0

    def table(self) -> str:
        lines = [
            f"自動配對 precision：{self.precision:.1%}（{self.n_correct}/{self.n_predicted}）",
            f"自動配對 recall：{self.recall:.1%}（{self.n_correct}/{self.n_matchable}）",
            "",
            "| 類型 | 說明 | 正確處理 | 件數 | 處理率 |",
            "|---|---|---|---|---|",
        ]
        for t, (ok, total) in self.per_type.items():
            lines.append(f"| `{t}` | {LABELS.get(t, t)} | {ok} | {total} | {ok / total:.0%} |")
        if self.wrong:
            lines += ["", "配錯的案例："] + [f"  - {w}" for w in self.wrong]
        return "\n".join(lines)


def _split(s: str) -> frozenset:
    return frozenset(x for x in s.split(";") if x)


def evaluate(result: MatchResult, truth_path: Path) -> Report:
    with truth_path.open(encoding="utf-8-sig") as f:
        truth = [r for r in csv.DictReader(f) if r["case_type"] not in ("outflow", "void")]

    truth_pairs = {(_split(r["erp_ids"]), _split(r["bank_ids"])): r["case_type"]
                   for r in truth if r["case_type"] in MATCHABLE}
    predicted = {(frozenset(m.erp_ids), frozenset(m.bank_ids)): m for m in result.matches}

    correct = {k for k in predicted if k in truth_pairs}
    wrong = [f"{m.rule}：ERP {sorted(m.erp_ids)} ↔ 銀行 {sorted(m.bank_ids)}（{m.evidence}）"
             for k, m in predicted.items() if k not in truth_pairs]

    un_erp = set(result.unmatched_erp["doc_id"]) if len(result.unmatched_erp) else set()
    un_bank = set(result.unmatched_bank["doc_id"]) if len(result.unmatched_bank) else set()
    dups = {d["doc_id"] for d in result.duplicates}

    per_type = defaultdict(lambda: [0, 0])
    missed = defaultdict(int)
    for r in truth:
        t, e, b = r["case_type"], _split(r["erp_ids"]), _split(r["bank_ids"])
        per_type[t][1] += 1
        if t in MATCHABLE:
            ok = (e, b) in correct
            if not ok:
                missed[t] += 1
        elif t == "duplicate":
            ok = b <= dups
        elif t == "unpaid":
            ok = e <= un_erp
        elif t == "unknown_deposit":
            ok = b <= un_bank
        else:
            ok = False
        per_type[t][0] += ok

    order = list(LABELS)
    per_type = {t: tuple(per_type[t]) for t in order if t in per_type}
    return Report(len(predicted), len(correct), len(truth_pairs), per_type, wrong, dict(missed))


def main() -> None:
    parser = argparse.ArgumentParser(description="對照標準答案評估比對準確率")
    parser.add_argument("--profile", default="xinhe")
    args = parser.parse_args()
    result = run_profile(load_profile(args.profile))
    print(result.summary(), "\n")
    print(evaluate(result, TRUTH_FILES[args.profile]).table())


if __name__ == "__main__":
    main()
