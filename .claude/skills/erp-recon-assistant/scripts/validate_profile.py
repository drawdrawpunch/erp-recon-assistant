"""用程式驗證設定檔：照設定檔實際清理一次，回報筆數、金額合計與無法解析的列。

AI 提出的設定檔草稿，一定要先跑這支，結果給人看過才算數。

    python .claude/skills/erp-recon-assistant/scripts/validate_profile.py profiles/new_company.yaml
"""
import argparse

import _common  # noqa: F401
from recon.clean import ProfileError, clean_all, load_profile

MAX_SPAN_DAYS = 45   # 一個月的對帳資料，日期不該橫跨超過這麼多天


def main():
    p = argparse.ArgumentParser()
    p.add_argument("profile")
    args = p.parse_args()
    profile = load_profile(args.profile)
    try:
        erp, bank = clean_all(profile)
    except ProfileError as e:
        raise SystemExit(f"✗ 設定檔需要修改：{e}")
    credits = bank.records[bank.records["amount"] > 0]
    warnings = [f"{r['source']} 第 {r['row_no']} 列：{r['reason']}" for r in erp.rejected + bank.rejected]
    for label, df in (("ERP", erp.records), ("銀行", bank.records)):
        if len(df):
            span = (df["date"].max() - df["date"].min()).days
            if span > MAX_SPAN_DAYS:
                warnings.insert(0, f"{label} 日期橫跨 {span} 天，超過一個月的資料量。"
                                   "可能是日、月順序設反（例如 02-11 被讀成 2 月 11 日），請檢查 date_formats")
    ok = not warnings
    print(f"{'✓' if ok else '✗'} {profile.get('company', args.profile)}")
    print(f"  ERP：{erp.summary()}，金額合計 {erp.records['amount'].sum():,} 元")
    print(f"  銀行：{bank.summary()}，存入 {len(credits)} 筆、合計 {credits['amount'].sum():,} 元")
    print(f"  ERP 日期範圍：{erp.records['date'].min()} ～ {erp.records['date'].max()}")
    print(f"  銀行日期範圍：{bank.records['date'].min()} ～ {bank.records['date'].max()}")
    for w in warnings[:20]:
        print(f"  ✗ {w}")
    if not ok:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
