"""步驟 5：一個指令出報表、勾稽要相符、稽核紀錄能追回原始資料、換模板不改程式。"""
import subprocess
import sys
from pathlib import Path

import pytest
import yaml
from openpyxl import load_workbook

from recon.report import build_audit, build_summary, run_reconciliation, write_report

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture(scope="module")
def run():
    return run_reconciliation("xinhe", "2026-11")


def test_summary_tie_outs_pass(run):
    checks = [r for r in build_summary(run) if r and str(r[0]).strip().startswith("勾稽")]
    assert len(checks) == 2
    assert all(r[3].startswith("✓") for r in checks)


def test_every_source_record_appears_once_in_audit(run):
    audit = build_audit(run)
    erp = audit[audit["來源"] == "ERP"]
    bank = audit[audit["來源"] == "銀行"]
    assert len(erp) == len(run.erp.records) + len(run.erp.excluded) + len(run.erp.rejected)
    assert len(bank) == len(run.bank.records) + len(run.bank.rejected)
    assert erp["單號／序號"].is_unique and bank["單號／序號"].is_unique
    assert (audit["處理結果"] != "").all()


def test_audit_row_points_back_to_original_file(run):
    """稽核紀錄寫的原始列號，打開原始 Excel 那一列，單號必須相同。"""
    audit = build_audit(run)
    ws = load_workbook(ROOT / "data/sample/erp_export.xlsx").active
    sample = audit[(audit["來源"] == "ERP") & (audit["處理結果"] == "已配對")].iloc[::50]
    for row in sample.itertuples(index=False):
        assert ws.cell(row=row[3], column=1).value == row[1]


def test_matched_rows_have_match_id_and_rule(run):
    audit = build_audit(run)
    matched = audit[audit["處理結果"] == "已配對"]
    assert matched["配對編號"].str.match(r"M\d{4}").all()
    assert (matched["規則"] != "").all()


@pytest.mark.parametrize("template, sheets", [
    ("standard", ["對帳總覽", "待人確認", "配對明細", "稽核紀錄"]),
    ("by_customer", ["對帳總覽", "客戶別應收", "待追蹤"]),
])
def test_templates_change_layout_without_code(run, tmp_path, template, sheets):
    path = write_report(run, template, out_dir=tmp_path)
    wb = load_workbook(path)
    assert wb.sheetnames == sheets


def test_custom_template_with_bad_column_gives_clear_error(run, tmp_path):
    bad = tmp_path / "bad.yaml"
    bad.write_text(yaml.safe_dump({"name": "壞模板", "sheets": [
        {"source": "pending", "title": "x", "columns": ["類型", "不存在的欄位"]}]}, allow_unicode=True),
        encoding="utf-8")
    with pytest.raises(ValueError, match="不存在的欄位"):
        write_report(run, str(bad), out_dir=tmp_path)


def test_report_is_reproducible(run, tmp_path):
    a = write_report(run, "standard", out_dir=tmp_path / "a")
    b = write_report(run, "standard", out_dir=tmp_path / "b")
    rows = lambda p: [list(ws.iter_rows(values_only=True)) for ws in load_workbook(p)]  # noqa: E731
    assert rows(a) == rows(b)


def test_one_command_runs_everything():
    out = subprocess.run([sys.executable, "-m", "recon", "run", "--profile", "litai", "--month", "2026-11"],
                         cwd=ROOT, capture_output=True, text=True)
    assert out.returncode == 0, out.stderr
    assert "output/litai_2026-11_standard.xlsx" in out.stdout
