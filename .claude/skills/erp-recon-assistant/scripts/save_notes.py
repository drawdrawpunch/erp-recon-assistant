"""檢查並儲存 AI 寫的例外說明。說明只能是文字，不能改動任何配對或金額。

    python .claude/skills/erp-recon-assistant/scripts/save_notes.py --profile xinhe --notes draft.json

draft.json 格式（陣列）：
    [{"doc_id": "B00320", "reason": "……", "next_step": "……"}]

檢查：doc_id 必須是目前待確認清單裡的項目；欄位只允許 doc_id / reason / next_step；
每則說明自動標記為「AI 推測」。通過後存到 output/<profile>_notes.json，報表會讀取它。
"""
import argparse
import json

import _common  # noqa: F401
from pending import collect
from recon.clean import ROOT

ALLOWED = {"doc_id", "reason", "next_step"}


def validate(notes: list, pending: dict) -> list[str]:
    valid_ids = ({b["doc_id"] for b in pending["unmatched_bank"]}
                 | {e["doc_id"] for e in pending["unmatched_erp"]}
                 | {d["doc_id"] for d in pending["duplicates"]})
    errors, seen = [], set()
    for i, n in enumerate(notes):
        extra = set(n) - ALLOWED
        if extra:
            errors.append(f"第 {i + 1} 則有不允許的欄位 {sorted(extra)}（說明不能改動資料）")
        if n.get("doc_id") not in valid_ids:
            errors.append(f"第 {i + 1} 則的 doc_id「{n.get('doc_id')}」不在待確認清單裡")
        if n.get("doc_id") in seen:
            errors.append(f"「{n.get('doc_id')}」重複說明")
        seen.add(n.get("doc_id"))
        if not str(n.get("reason", "")).strip():
            errors.append(f"第 {i + 1} 則沒有寫 reason")
    return errors


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--profile", required=True)
    p.add_argument("--notes", required=True)
    args = p.parse_args()
    with open(args.notes, encoding="utf-8") as f:
        notes = json.load(f)
    errors = validate(notes, collect(args.profile))
    if errors:
        raise SystemExit("✗ 說明沒有通過檢查：\n" + "\n".join(f"  - {e}" for e in errors))
    out = ROOT / "output" / f"{args.profile}_notes.json"
    out.parent.mkdir(exist_ok=True)
    payload = [{**n, "label": "AI 推測，請人工確認"} for n in notes]
    out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"✓ {len(notes)} 則說明已儲存到 {out.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
