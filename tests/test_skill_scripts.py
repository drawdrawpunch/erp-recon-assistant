"""步驟 4：Skill 的輔助腳本要守住「AI 不能改資料」的界線。"""
import subprocess
import sys
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / ".claude" / "skills" / "erp-recon-assistant" / "scripts"))

from add_alias import add_alias  # noqa: E402
from pending import collect  # noqa: E402
from save_notes import validate  # noqa: E402


def test_pending_lists_unmatched_with_candidates():
    data = collect("xinhe")
    assert data["unmatched_bank"] and data["unmatched_erp"] and data["duplicates"]
    assert any(b["candidates"] for b in data["unmatched_bank"])


def test_notes_cannot_touch_data_or_unknown_items():
    pending = collect("xinhe")
    some_id = pending["unmatched_bank"][0]["doc_id"]
    assert validate([{"doc_id": some_id, "reason": "推測……", "next_step": "……"}], pending) == []
    errors = validate([
        {"doc_id": some_id, "reason": "x", "amount": 1},          # 想偷改金額
        {"doc_id": "NOT-PENDING", "reason": "x"},                 # 不在待確認清單
        {"doc_id": some_id, "reason": "重複"},                     # 同一筆說明兩次
        {"doc_id": pending["unmatched_erp"][0]["doc_id"], "reason": ""},  # 沒寫原因
    ], pending)
    assert len(errors) == 4


def test_add_alias_only_changes_that_customer(tmp_path):
    customers = tmp_path / "c.yaml"
    customers.write_text("# 註解要保留\ncustomers:\n"
                         "  - name: 甲公司\n    aliases: []   # 主檔沒有英文戶名\n"
                         "  - name: 乙公司\n    aliases: [\"B CO\"]\n", encoding="utf-8")
    profile = tmp_path / "p.yaml"
    profile.write_text(yaml.safe_dump({"company": "測試", "customers_file": str(customers)}), encoding="utf-8")

    msg = add_alias(str(profile), "甲公司", "JIA CO")
    assert msg.startswith("✓")
    text = customers.read_text(encoding="utf-8")
    assert text.startswith("# 註解要保留")
    data = yaml.safe_load(text)["customers"]
    assert data[0]["aliases"] == ["JIA CO"] and data[1]["aliases"] == ["B CO"]
    assert "已經在" in add_alias(str(profile), "甲公司", "JIA CO")   # 不重複新增


def test_validate_profile_catches_swapped_day_and_month(tmp_path):
    profile = yaml.safe_load((ROOT / "profiles/litai.yaml").read_text(encoding="utf-8"))
    profile["erp"]["date_formats"] = ["%m-%d-%Y"]          # 故意設錯：日、月顛倒
    profile["customers_file"] = str(ROOT / profile["customers_file"])
    path = tmp_path / "wrong.yaml"
    path.write_text(yaml.safe_dump(profile, allow_unicode=True), encoding="utf-8")
    out = subprocess.run([sys.executable, ".claude/skills/erp-recon-assistant/scripts/validate_profile.py", str(path)],
                         cwd=ROOT, capture_output=True, text=True)
    assert out.returncode != 0
    assert "日、月順序設反" in out.stdout
