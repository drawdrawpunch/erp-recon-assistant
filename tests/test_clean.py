"""步驟 2 的驗收測試：每種髒資料都能正確解析，筆數與金額和標準答案一致。"""
import csv
from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import Workbook

from recon.clean import (ParseError, ProfileError, clean_all, clean_erp, extract_counterparty,
                         load_profile, normalize_name, parse_amount, parse_date)

ROOT = Path(__file__).resolve().parents[1]


# --- 金額 -------------------------------------------------------------------

@pytest.mark.parametrize("raw, expected", [
    (12600, 12600),
    (12600.0, 12600),
    ("12,600", 12600),
    ("１２６００", 12600),        # 全形數字
    ("１２，６００", 12600),       # 全形逗號
    (" 12600 ", 12600),           # 前後空白
    ("(1,200)", -1200),           # 會計負數寫法
    ("NT$3,500", 3500),
])
def test_parse_amount(raw, expected):
    assert parse_amount(raw) == expected


@pytest.mark.parametrize("raw", [None, "", "  ", "abc", "12.5", 12.5, "1,2a0", True])
def test_parse_amount_rejects_garbage(raw):
    with pytest.raises(ParseError):
        parse_amount(raw)


# --- 日期 -------------------------------------------------------------------

@pytest.mark.parametrize("raw, formats, expected", [
    ("115/11/03", ["roc"], date(2026, 11, 3)),
    ("115/1/3", ["roc"], date(2026, 1, 3)),
    ("１１５/１１/０３", ["roc"], date(2026, 11, 3)),      # 全形民國年
    ("2026/11/03", ["roc", "%Y/%m/%d"], date(2026, 11, 3)),
    ("03-11-2026", ["%d-%m-%Y"], date(2026, 11, 3)),
    (datetime(2026, 11, 3), [], date(2026, 11, 3)),       # Excel 日期儲存格
])
def test_parse_date(raw, formats, expected):
    assert parse_date(raw, formats) == expected


def test_roc_and_western_are_not_confused():
    # 西元 4 位數年份不能被當成民國年
    assert parse_date("2026/11/03", ["roc", "%Y/%m/%d"]).year == 2026


@pytest.mark.parametrize("raw, formats", [
    ("115/13/01", ["roc"]),          # 不存在的月份
    ("2026/11/03", ["roc"]),         # 格式不在清單內
    ("", ["roc"]),
])
def test_parse_date_rejects(raw, formats):
    with pytest.raises(ParseError):
        parse_date(raw, formats)


# --- 名稱 -------------------------------------------------------------------

@pytest.mark.parametrize("raw, expected", [
    ("鑫源精密工業股份有限公司", "鑫源精密工業"),
    ("鑫源精密工業(股)", "鑫源精密工業"),
    ("鑫源精密工業（股）", "鑫源精密工業"),      # 全形括號
    ("立德五金有限公司  ", "立德五金"),
    ("昌鴻五金行", "昌鴻五金行"),               # 沒有公司型態後綴就不動
    ("Xin Yuan  Precision Co., Ltd.", "XIN YUAN PRECISION"),
])
def test_normalize_name(raw, expected):
    assert normalize_name(raw) == expected


def test_extract_counterparty_removes_invoice_numbers():
    assert extract_counterparty("東陞 SR26110012", [r"SR\d{8}"]) == "東陞"
    assert extract_counterparty("建昇 部分款", ["部分款"]) == "建昇"


# --- 整份檔案：對照標準答案 -------------------------------------------------

def _truth(path):
    with open(path, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


@pytest.mark.parametrize("profile_name, truth_path", [
    ("xinhe", "data/sample/ground_truth.csv"),
    ("litai", "data/sample/variant_b/ground_truth.csv"),
])
def test_clean_matches_ground_truth(profile_name, truth_path):
    erp, bank = clean_all(load_profile(profile_name))
    truth = _truth(ROOT / truth_path)

    assert erp.rejected == [] and bank.rejected == []

    erp_truth = {i for r in truth if r["case_type"] != "void" for i in r["erp_ids"].split(";") if i}
    assert set(erp.records["doc_id"]) == erp_truth
    void_truth = {r["erp_ids"] for r in truth if r["case_type"] == "void"}
    assert {x["doc_id"] for x in erp.excluded} == void_truth

    bank_truth = {i for r in truth for i in r["bank_ids"].split(";") if i}
    assert set(bank.records["doc_id"]) == bank_truth

    # 金額合計：清理後每個案例的金額都要和標準答案一模一樣
    erp_amt = erp.records.set_index("doc_id")["amount"]
    bank_amt = bank.records.set_index("doc_id")["amount"]
    for r in truth:
        if r["erp_total"] and r["case_type"] != "void":
            assert sum(erp_amt[i] for i in r["erp_ids"].split(";")) == int(r["erp_total"]), r
        if r["bank_total"]:
            assert sum(bank_amt[i] for i in r["bank_ids"].split(";")) == int(r["bank_total"]), r


def test_amounts_are_integers():
    erp, bank = clean_all(load_profile("xinhe"))
    assert str(erp.records["amount"].dtype) == "int64"
    assert str(bank.records["amount"].dtype) == "int64"


def test_every_record_keeps_source_row_number():
    erp, bank = clean_all(load_profile("xinhe"))
    for df in (erp.records, bank.records):
        assert df["row_no"].notna().all()
        assert df["row_no"].is_unique


def test_original_name_is_kept_for_audit():
    erp, _ = clean_all(load_profile("xinhe"))
    shortened = erp.records[erp.records["raw_counterparty"].str.contains(r"\(股\)", regex=True)]
    assert len(shortened) > 0
    assert not shortened["counterparty"].str.contains("股").any()


# --- 壞資料：不能悄悄丟掉 ---------------------------------------------------

def _tiny_erp(tmp_path, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(["報表標題"])
    ws.append(["單號", "日期", "客戶", "金額", "備註"])
    for r in rows:
        ws.append(r)
    path = tmp_path / "tiny.xlsx"
    wb.save(path)
    return {"file": str(path), "header_marker": "單號",
            "columns": {"doc_id": "單號", "date": "日期", "counterparty": "客戶", "amount": "金額", "memo": "備註"},
            "date_formats": ["roc"], "skip_doc_ids": ["合計"], "exclude_memo": ["作廢"]}


def test_unparseable_rows_are_rejected_with_reason_not_dropped(tmp_path):
    cfg = _tiny_erp(tmp_path, [
        ["A001", "115/11/03", "甲公司", "1,000", ""],
        ["A002", "115/11/03", "乙公司", "一千元", ""],     # 金額看不懂
        ["A003", "2026-11-03", "丙公司", 500, ""],          # 日期格式不在設定檔
        ["A004", "115/11/04", "丁公司", 0, "作廢"],
        ["合計", None, None, 1500, None],
    ])
    result = clean_erp(cfg, base=Path("/"))
    assert list(result.records["doc_id"]) == ["A001"]
    assert {r["row_no"] for r in result.rejected} == {4, 5}
    assert any("金額" in r["reason"] for r in result.rejected)
    assert any("日期" in r["reason"] for r in result.rejected)
    assert [x["doc_id"] for x in result.excluded] == ["A004"]
    assert result.skipped == 1


def test_missing_column_gives_clear_error(tmp_path):
    cfg = _tiny_erp(tmp_path, [["A001", "115/11/03", "甲公司", 1000, ""]])
    cfg["columns"]["amount"] = "含稅小計"
    with pytest.raises(ProfileError, match="含稅小計"):
        clean_erp(cfg, base=Path("/"))


def test_wrong_encoding_gives_clear_error():
    profile = load_profile("xinhe")
    profile["bank"]["encoding"] = "utf-8"
    with pytest.raises(ProfileError, match="編碼"):
        clean_all(profile)
