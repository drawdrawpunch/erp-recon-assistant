"""步驟 3 的驗收測試：寧可交給人，也不要配錯。"""
from datetime import date

import pandas as pd
import pytest

from eval.evaluate import TRUTH_FILES, evaluate
from recon.clean import load_profile
from recon.match import Matcher, NameResolver, run_profile

COLS = ["doc_id", "date", "amount", "counterparty", "memo", "source", "row_no", "raw_counterparty", "summary"]


def erp(doc_id, d, amount, name, memo=""):
    return [doc_id, d, amount, name, memo, "erp", 1, name, ""]


def bank(doc_id, d, amount, payer, summary="跨行轉入"):
    return [doc_id, d, amount, payer, payer, "bank", 1, payer, summary]


def run(erp_rows, bank_rows, customers=None):
    return Matcher(pd.DataFrame(erp_rows, columns=COLS), pd.DataFrame(bank_rows, columns=COLS), customers).run()


D = date(2026, 11, 3)


# --- 對照標準答案 -----------------------------------------------------------

@pytest.mark.parametrize("profile", ["xinhe", "litai"])
def test_no_wrong_matches_on_sample_data(profile):
    report = evaluate(run_profile(load_profile(profile)), TRUTH_FILES[profile])
    assert report.wrong == []
    assert report.precision == 1.0
    assert report.recall >= 0.99


@pytest.mark.parametrize("profile", ["xinhe", "litai"])
def test_exceptions_left_for_humans_are_the_right_ones(profile):
    report = evaluate(run_profile(load_profile(profile)), TRUTH_FILES[profile])
    for t in ("duplicate", "unpaid", "unknown_deposit"):
        ok, total = report.per_type[t]
        assert ok == total, t


def test_every_match_explains_itself():
    result = run_profile(load_profile("xinhe"))
    for m in result.matches:
        assert m.rule and m.confidence in ("high", "medium") and m.evidence


# --- 單一規則 ---------------------------------------------------------------

def test_exact_match():
    r = run([erp("E1", D, 1000, "甲公司")], [bank("B1", D, 1000, "甲公司")])
    assert [(m.rule, m.confidence) for m in r.matches] == [("R2_exact", "high")]


def test_ambiguous_candidates_go_to_humans():
    # 同一天、同金額、兩家客戶都認不出來 → 不能隨便配
    r = run([erp("E1", D, 1000, "甲公司"), erp("E2", D, 1000, "乙公司")],
            [bank("B1", D, 1000, "某人"), bank("B2", D, 1000, "另一人")])
    assert r.matches == []
    assert len(r.unmatched_erp) == 2 and len(r.unmatched_bank) == 2


def test_name_breaks_the_tie_when_it_can():
    r = run([erp("E1", D, 1000, "甲公司"), erp("E2", D, 1000, "乙公司")],
            [bank("B1", D, 1000, "甲公司"), bank("B2", D, 1000, "乙公司")])
    assert {(m.erp_ids, m.bank_ids) for m in r.matches} == {(("E1",), ("B1",)), (("E2",), ("B2",))}


def test_payer_from_another_customer_blocks_match():
    r = run([erp("E1", D, 1000, "甲公司"), erp("E2", date(2026, 11, 20), 50, "乙公司")],
            [bank("B1", D, 1000, "乙公司")])
    assert r.matches == []


def test_late_payment_needs_payer_match():
    late = date(2026, 11, 5)
    assert run([erp("E1", D, 1000, "甲公司")], [bank("B1", late, 1000, "甲公司")]).matches[0].rule == "R3_date_window"
    assert run([erp("E1", D, 1000, "甲公司")], [bank("B1", late, 1000, "陌生人")]).matches == []


def test_bank_fee():
    r = run([erp("E1", D, 1000, "甲公司")], [bank("B1", D, 985, "甲公司")])
    assert r.matches[0].rule == "R4_bank_fee" and r.matches[0].difference == 15


def test_split_and_combined():
    r = run([erp("E1", D, 1000, "甲公司")],
            [bank("B1", D, 400, "甲公司"), bank("B2", date(2026, 11, 6), 600, "甲公司")])
    assert r.matches[0].rule == "R5_split" and r.matches[0].bank_ids == ("B1", "B2")
    r = run([erp("E1", D, 400, "甲公司"), erp("E2", date(2026, 11, 4), 600, "甲公司")],
            [bank("B1", date(2026, 11, 5), 1000, "甲公司")])
    assert r.matches[0].rule == "R6_combined" and r.matches[0].erp_ids == ("E1", "E2")


def test_invoice_number_in_memo_wins():
    r = run([erp("E1", D, 1000, "甲公司")], [bank("B1", date(2026, 11, 6), 990, "X E1")])
    assert r.matches[0].rule == "R1_invoice_ref"


def test_duplicate_bank_entry_is_flagged_not_matched():
    r = run([erp("E1", D, 1000, "甲公司")], [bank("B1", D, 1000, "甲公司"), bank("B2", D, 1000, "甲公司")])
    assert [m.bank_ids for m in r.matches] == [("B1",)]
    assert [d["doc_id"] for d in r.duplicates] == ["B2"]


def test_outflows_are_ignored():
    r = run([erp("E1", D, 1000, "甲公司")], [bank("B1", D, -1000, "甲公司")])
    assert r.matches == [] and len(r.outflows) == 1


# --- 付款人辨識 -------------------------------------------------------------

def test_resolver_uses_aliases_and_truncation():
    res = NameResolver(["全興營造"], [{"name": "全興營造有限公司", "aliases": ["QUAN XING CONSTRUCTION"]}])
    assert res.resolve("QUAN XING CONSTRUCTION")[0] == "全興營造"
    assert res.resolve("QUAN XING CONSTR")[0] == "全興營造"        # 銀行截斷成 16 字
    assert res.resolve("全興")[0] == "全興營造"                      # 中文簡稱
    assert res.resolve("XYZ")[0] is None


def test_resolver_refuses_when_name_fits_two_customers():
    res = NameResolver(["昌鴻五金行", "昌鴻機械"])
    customer, note = res.resolve("昌鴻")
    assert customer is None and "2 家" in note
