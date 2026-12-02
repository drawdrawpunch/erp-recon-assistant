"""評分手動對帳練習，並和對帳工具在同樣 50 張單上的表現比較。

    python -m timing.score                       # 讀 timing/manual_recon_kit.xlsx
    python -m timing.score --answers 我的作答.xlsx

結果同時寫到 timing/result.md，可直接貼進 README 或作品集。
"""
from __future__ import annotations

import argparse
import csv
import re
import subprocess
import sys
import time
from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook

from recon.clean import ROOT
from recon.report import run_reconciliation
from timing.make_kit import KIT_PATH

FULL_MONTH_ERP = 503


@dataclass
class Score:
    correct: int = 0
    wrong: int = 0
    uncertain: int = 0
    blank: int = 0

    @property
    def total(self) -> int:
        return self.correct + self.wrong + self.uncertain + self.blank


def load_truth() -> dict[str, tuple[str, frozenset]]:
    """ERP 單號 → (類型, 正確的銀行序號集合)"""
    truth = {}
    with open(ROOT / "data/sample/ground_truth.csv", encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            for e in r["erp_ids"].split(";"):
                if e:
                    truth[e] = (r["case_type"], frozenset(x for x in r["bank_ids"].split(";") if x))
    return truth


def judge(case_type: str, expected: frozenset, banks: frozenset, status: str) -> str:
    """回傳 correct / wrong / uncertain / blank。"""
    if status == "不確定":
        return "uncertain"
    if not banks and not status:
        return "blank"
    if case_type == "void":
        return "correct" if status == "作廢" and not banks else "wrong"
    if case_type == "unpaid":
        return "correct" if status == "未入帳" and not banks else "wrong"
    if status in ("未入帳", "作廢"):
        return "wrong"
    return "correct" if banks == expected else "wrong"


def parse_minutes(value) -> float | None:
    """接受 34、"34"、"34分鐘"、"34 min"、"1小時5分"。"""
    if isinstance(value, (int, float)):
        return float(value)
    if not value:
        return None
    s = str(value)
    hours = re.search(r"(\d+(?:\.\d+)?)\s*(?:小時|hr|h)", s, re.I)
    mins = re.search(r"(\d+(?:\.\d+)?)\s*(?:分|min|m(?!s))", s, re.I)
    if hours or mins:
        return (float(hours.group(1)) * 60 if hours else 0) + (float(mins.group(1)) if mins else 0)
    plain = re.search(r"\d+(?:\.\d+)?", s)
    return float(plain.group()) if plain else None


def score_manual(path: Path, truth) -> tuple[Score, float | None, list[str]]:
    ws = load_workbook(path, data_only=True)["作答"]
    minutes = parse_minutes(ws["B1"].value)
    s, mistakes = Score(), []
    for erp_id, banks, status, _ in ws.iter_rows(min_row=4, max_col=4, values_only=True):
        if not erp_id:
            continue
        tokens = frozenset(re.findall(r"B\d{5}", str(banks or "").upper()))
        case_type, expected = truth[erp_id]
        verdict = judge(case_type, expected, tokens, (status or "").strip())
        setattr(s, verdict, getattr(s, verdict) + 1)
        if verdict == "wrong":
            want = "、".join(sorted(expected)) or {"unpaid": "未入帳", "void": "作廢"}.get(case_type, "")
            got = "、".join(sorted(tokens)) or status
            mistakes.append(f"{erp_id}：填「{got}」，正確是「{want}」（{case_type}）")
    return s, minutes, mistakes


def score_tool(erp_ids: list[str], truth) -> tuple[Score, float]:
    start = time.perf_counter()
    subprocess.run([sys.executable, "-m", "recon", "run", "--profile", "xinhe", "--month", "2026-11"],
                   cwd=ROOT, check=True, capture_output=True)
    seconds = time.perf_counter() - start

    run = run_reconciliation("xinhe", "2026-11")
    matched = {e: frozenset(m.bank_ids) for m in run.result.matches for e in m.erp_ids}
    excluded = {x["doc_id"] for x in run.erp.excluded}
    s = Score()
    for e in erp_ids:
        case_type, expected = truth[e]
        if e in excluded:
            verdict = judge(case_type, expected, frozenset(), "作廢")
        elif e in matched:
            verdict = judge(case_type, expected, matched[e], "已配對")
        else:
            verdict = "uncertain"     # 工具交給人確認
        setattr(s, verdict, getattr(s, verdict) + 1)
    return s, seconds


def report(manual: Score, minutes: float | None, mistakes: list[str], tool: Score, tool_seconds: float) -> str:
    def pct(n, d):
        return f"{n / d:.0%}" if d else "—"

    lines = ["# 手動對帳 vs 對帳工具（同樣 50 張單）", ""]
    lines += ["| | 手動 | 工具 |", "|---|---|---|"]
    lines.append(f"| 花費時間 | {f'{minutes:g} 分鐘' if minutes else '（未填）'} | {tool_seconds:.1f} 秒（整個月 503 張一起跑） |")
    lines.append(f"| 正確 | {manual.correct}（{pct(manual.correct, manual.total)}） | {tool.correct}（{pct(tool.correct, tool.total)}） |")
    lines.append(f"| 錯誤 | {manual.wrong} | {tool.wrong} |")
    lines.append(f"| 標為不確定／交給人 | {manual.uncertain} | {tool.uncertain} |")
    if manual.blank:
        lines.append(f"| 沒填 | {manual.blank} | 0 |")
    if minutes:
        per = minutes * 60 / manual.total
        month = per * FULL_MONTH_ERP / 3600
        lines += ["", f"手動平均每張 {per:.0f} 秒；照這個速度，一個月 {FULL_MONTH_ERP} 張約需 **{month:.1f} 小時**。",
                  f"工具跑完整個月約 {tool_seconds:.0f} 秒，剩下 {tool.uncertain} 張（這 50 張中）留給人確認。"]
    if mistakes:
        lines += ["", "## 手動錯誤明細", ""] + [f"- {m}" for m in mistakes]
    return "\n".join(lines)


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--answers", type=Path, default=KIT_PATH)
    args = p.parse_args()
    truth = load_truth()
    ws = load_workbook(args.answers, data_only=True)["作答"]
    erp_ids = [r[0] for r in ws.iter_rows(min_row=4, max_col=1, values_only=True) if r[0]]
    manual, minutes, mistakes = score_manual(args.answers, truth)
    tool, seconds = score_tool(erp_ids, truth)
    text = report(manual, minutes, mistakes, tool, seconds)
    (ROOT / "timing" / "result.md").write_text(text + "\n", encoding="utf-8")
    print(text)


if __name__ == "__main__":
    main()
