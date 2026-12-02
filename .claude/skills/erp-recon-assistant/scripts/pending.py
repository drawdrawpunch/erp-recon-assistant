"""列出待人確認的項目，並附上程式找到的「附近候選」，供 AI 推測原因。只讀不改。

    python .claude/skills/erp-recon-assistant/scripts/pending.py --profile xinhe            # 給人看的 Markdown
    python .claude/skills/erp-recon-assistant/scripts/pending.py --profile xinhe --json     # 給程式讀的 JSON

候選是用確定性規則找的（金額相同、差匯費、或兩筆加總），不代表一定是答案。
"""
import argparse
import json
from itertools import combinations

import _common  # noqa: F401
from recon.clean import load_profile
from recon.match import BANK_FEES, load_customers, run_profile

WINDOW = 12


def _days(a, b):
    return (b - a).days


def bank_candidates(b, erps, banks):
    out = []
    for e in erps:
        d = _days(e["date"], b["date"])
        if not -3 <= d <= WINDOW:
            continue
        diff = e["amount"] - b["amount"]
        if diff == 0:
            out.append(f"ERP {e['doc_id']}（{e['counterparty']}，{e['date']}）金額相同")
        elif diff in BANK_FEES:
            out.append(f"ERP {e['doc_id']}（{e['counterparty']}，{e['date']}）差 {diff} 元，像匯費")
        else:
            for b2 in banks:
                if b2["doc_id"] != b["doc_id"] and b["amount"] + b2["amount"] == e["amount"]:
                    out.append(f"與銀行 {b2['doc_id']}（{b2['memo']}）加總 = ERP {e['doc_id']}（{e['counterparty']}）")
    return out[:5]


def erp_candidates(e, banks):
    out = []
    for b in banks:
        d = _days(e["date"], b["date"])
        if not -3 <= d <= WINDOW:
            continue
        diff = e["amount"] - b["amount"]
        if diff == 0 or diff in BANK_FEES:
            out.append(f"銀行 {b['doc_id']}（{b['memo']}，{b['date']}）" + ("金額相同" if diff == 0 else f"差 {diff} 元"))
    for b1, b2 in combinations(banks, 2):
        if b1["amount"] + b2["amount"] == e["amount"] and -3 <= _days(e["date"], b1["date"]) <= WINDOW:
            out.append(f"銀行 {b1['doc_id']}（{b1['memo']}）+ {b2['doc_id']}（{b2['memo']}）加總相同")
    return out[:5]


def collect(profile_name):
    profile = load_profile(profile_name)
    result = run_profile(profile)
    erps = result.unmatched_erp.to_dict("records") if len(result.unmatched_erp) else []
    banks = result.unmatched_bank.to_dict("records") if len(result.unmatched_bank) else []
    no_alias = [c["name"] for c in load_customers(profile) if not c.get("aliases")]
    return {
        "company": profile["company"],
        "unmatched_bank": [{"doc_id": b["doc_id"], "date": str(b["date"]), "amount": int(b["amount"]),
                            "memo": b["memo"], "payer_note": b["payer_note"],
                            "candidates": bank_candidates(b, erps, banks)} for b in banks],
        "unmatched_erp": [{"doc_id": e["doc_id"], "date": str(e["date"]), "amount": int(e["amount"]),
                           "customer": e["raw_counterparty"], "memo": e["memo"],
                           "candidates": erp_candidates(e, banks)} for e in erps],
        "duplicates": result.duplicates,
        "customers_without_alias": no_alias,
    }


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--profile", required=True)
    p.add_argument("--json", action="store_true")
    args = p.parse_args()
    data = collect(args.profile)
    if args.json:
        print(json.dumps(data, ensure_ascii=False, indent=2, default=str))
        return
    print(f"# {data['company']} 待人確認清單\n")
    print(f"## 銀行不明款項（{len(data['unmatched_bank'])} 筆）\n")
    for b in data["unmatched_bank"]:
        print(f"- **{b['doc_id']}** {b['date']} {b['amount']:,} 元，備註「{b['memo']}」— {b['payer_note']}")
        for c in b["candidates"]:
            print(f"    - 候選：{c}")
    print(f"\n## ERP 未入帳（{len(data['unmatched_erp'])} 筆）\n")
    for e in data["unmatched_erp"]:
        print(f"- **{e['doc_id']}** {e['date']} {e['customer']} {e['amount']:,} 元")
        for c in e["candidates"]:
            print(f"    - 候選：{c}")
    print(f"\n## 疑似重複入帳（{len(data['duplicates'])} 筆）\n")
    for d in data["duplicates"]:
        print(f"- **{d['doc_id']}** 與 {d['duplicate_of']} 完全相同")
    print("\n## 客戶主檔中沒有別名的客戶\n")
    print("、".join(data["customers_without_alias"]) or "（無）")


if __name__ == "__main__":
    main()
