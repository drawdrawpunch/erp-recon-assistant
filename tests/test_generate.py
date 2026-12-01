"""步驟 1 的驗收測試：模擬資料要可重現、例外數量正確、帳要對得起來。"""
import csv
from collections import Counter
from dataclasses import replace

import pytest
from openpyxl import load_workbook

from data.generator.generate import VARIANTS, generate, write_all


@pytest.fixture(params=["A", "B"])
def variant(request):
    return VARIANTS[request.param]


def _snapshot(v):
    erp, bank, cases = generate(v)
    return (
        [(r.doc_id, r.date, r.customer.code, r.total, r.memo) for r in erp],
        [(b.doc_id, b.date, b.amount, b.memo) for b in bank],
        sorted((c.case_type, tuple(e.doc_id for e in c.erp), tuple(b.doc_id for b in c.bank)) for c in cases),
    )


def test_same_seed_same_output(variant):
    assert _snapshot(variant) == _snapshot(variant)


def test_different_seed_different_output(variant):
    assert _snapshot(variant) != _snapshot(replace(variant, seed=variant.seed + 1))


def test_case_counts_match_config(variant):
    _, _, cases = generate(variant)
    got = Counter(c.case_type for c in cases)
    for kind, n in variant.counts.items():
        assert got[kind] == n, kind
    n_erp_in_cases = sum(len(c.erp) for c in cases if c.case_type != "void")
    assert n_erp_in_cases == variant.n_erp


def test_every_record_belongs_to_exactly_one_case(variant):
    erp, bank, cases = generate(variant)
    erp_ids = [e.doc_id for c in cases for e in c.erp]
    bank_ids = [b.doc_id for c in cases for b in c.bank]
    assert sorted(erp_ids) == sorted(r.doc_id for r in erp)
    assert sorted(bank_ids) == sorted(b.doc_id for b in bank)
    assert len(set(erp_ids)) == len(erp_ids)
    assert len(set(bank_ids)) == len(bank_ids)


def test_amounts_reconcile_per_case(variant):
    _, _, cases = generate(variant)
    for c in cases:
        erp_total = sum(e.total for e in c.erp)
        bank_total = sum(b.amount for b in c.bank)
        if c.case_type in ("exact", "date_shift", "split", "combined"):
            assert bank_total == erp_total, c
        elif c.case_type == "bank_fee":
            assert erp_total - bank_total in (10, 15, 30), c
        elif c.case_type in ("unpaid", "void"):
            assert not c.bank
        elif c.case_type == "outflow":
            assert bank_total < 0


def test_amounts_are_ints_and_tax_is_five_percent(variant):
    erp, bank, _ = generate(variant)
    for r in erp:
        assert isinstance(r.untaxed, int) and isinstance(r.tax, int)
        assert abs(r.tax - r.untaxed * 0.05) <= 0.5
    assert all(isinstance(b.amount, int) for b in bank)


def test_bank_dates_never_before_erp_date(variant):
    _, _, cases = generate(variant)
    for c in cases:
        if c.erp and c.bank:
            assert min(b.date for b in c.bank) >= min(e.date for e in c.erp), c
        if c.case_type == "date_shift":
            assert c.bank[0].date > c.erp[0].date


def test_files_written_and_ground_truth_matches(tmp_path, variant):
    v = replace(variant, out_dir=tmp_path)
    paths = write_all(v)
    with paths["truth"].open(encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    got = Counter(r["case_type"] for r in rows)
    for kind, n in v.counts.items():
        assert got[kind] == n
    assert paths["erp"].stat().st_size > 0


def test_variant_a_files_look_like_real_exports(tmp_path):
    v = replace(VARIANTS["A"], out_dir=tmp_path)
    paths = write_all(v)
    ws = load_workbook(paths["erp"]).active
    rows = list(ws.iter_rows(values_only=True))
    assert "銷貨收款明細表" in rows[0][0]          # 報表標題列
    assert rows[2][0] == "單據號碼"                # 表頭在第 3 列
    assert rows[-1][0] == "合計"                   # 結尾合計列
    assert any(all(c is None for c in r) for r in rows)        # 有空白列
    amounts = [r[6] for r in rows[3:-1] if r[0]]
    assert any(isinstance(a, str) and "," in a for a in amounts)   # 千分位字串
    assert any(isinstance(a, str) and "０" <= a.strip()[0] <= "９" for a in amounts)  # 全形數字
    # 銀行對帳單是 Big5（cp950）編碼，用 UTF-8 讀會失敗
    raw = paths["bank"].read_bytes()
    with pytest.raises(UnicodeDecodeError):
        raw.decode("utf-8")
    assert "交易日" in raw.decode("cp950")
