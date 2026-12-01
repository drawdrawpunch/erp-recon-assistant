"""一個指令跑完：清理 → 比對 → 報表。

    python -m recon run --profile xinhe --month 2026-11
    python -m recon run --profile xinhe --month 2026-11 --template by_customer
"""
import argparse

from recon.clean import ROOT
from recon.report import run_reconciliation, write_report


def main():
    parser = argparse.ArgumentParser(prog="python -m recon", description="ERP 對帳助手")
    sub = parser.add_subparsers(dest="command", required=True)
    run_p = sub.add_parser("run", help="清理、比對並輸出報表")
    run_p.add_argument("--profile", required=True, help="profiles/ 底下的設定檔名稱，例如 xinhe")
    run_p.add_argument("--month", help="對帳月份，例如 2026-11；省略則使用全部 ERP 資料")
    run_p.add_argument("--template", action="append",
                       help="templates/ 底下的模板名稱，可重複指定；預設 standard")
    args = parser.parse_args()

    run = run_reconciliation(args.profile, args.month)
    print(run.profile["company"], f"（{args.month or '全部期間'}）")
    print(f"  清理：ERP {run.erp.summary()}；銀行 {run.bank.summary()}")
    print("  " + run.result.summary().replace("\n", "\n  "))
    if run.notes:
        print(f"  已載入 AI 說明 {len(run.notes)} 則（output/{args.profile}_notes.json）")
    for t in args.template or ["standard"]:
        path = write_report(run, t)
        print(f"  → {path.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
