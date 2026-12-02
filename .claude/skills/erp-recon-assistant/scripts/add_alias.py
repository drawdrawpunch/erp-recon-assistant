"""把「人已經確認過」的別名寫進客戶主檔。AI 只能提議，執行這支之前必須取得使用者同意。

    python .claude/skills/erp-recon-assistant/scripts/add_alias.py --profile xinhe --customer 統順五金企業社 --alias "TONG SHUN HARDWARE"

只改對應客戶那一行的 aliases，檔案裡其他內容與註解保持原樣。
"""
import argparse
import json
import re

import _common  # noqa: F401
from recon.clean import ROOT, load_profile


def add_alias(profile_name: str, customer: str, alias: str) -> str:
    profile = load_profile(profile_name)
    path = ROOT / profile["customers_file"]
    lines = path.read_text(encoding="utf-8").splitlines()
    for i, line in enumerate(lines):
        if line.strip() == f"- name: {customer}":
            j = i + 1
            m = re.match(r"(\s*aliases:\s*)(\[.*?\])(.*)", lines[j])
            if not m:
                raise SystemExit(f"✗ {customer} 下一行不是 aliases 清單，請手動修改 {path.name}")
            aliases = json.loads(m.group(2))
            if alias in aliases:
                return f"「{alias}」已經在 {customer} 的別名裡，不用新增"
            aliases.append(alias)
            comment = "" if "沒有英文戶名" in m.group(3) else m.group(3)
            lines[j] = f"{m.group(1)}{json.dumps(aliases, ensure_ascii=False)}{comment}"
            path.write_text("\n".join(lines) + "\n", encoding="utf-8")
            shown = path.relative_to(ROOT) if path.is_relative_to(ROOT) else path
            return f"✓ 已將「{alias}」加入 {customer} 的別名（{shown}）"
    raise SystemExit(f"✗ 客戶主檔裡沒有「{customer}」，請確認名稱與主檔完全一致")


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--profile", required=True)
    p.add_argument("--customer", required=True, help="客戶主檔裡的正式名稱")
    p.add_argument("--alias", required=True)
    args = p.parse_args()
    print(add_alias(args.profile, args.customer, args.alias))


if __name__ == "__main__":
    main()
