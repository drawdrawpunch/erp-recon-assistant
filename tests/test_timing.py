"""步驟 6：手動計時練習包要公平（答案都在包裡），評分要正確。"""
from openpyxl import load_workbook

from timing.make_kit import build_kit
from timing.score import load_truth, score_manual, score_tool


def _fill(path, answers, minutes=None):
    wb = load_workbook(path)
    ws = wb["作答"]
    ws["B1"] = minutes
    for row in ws.iter_rows(min_row=4):
        if row[0].value in answers:
            row[1].value, row[2].value = answers[row[0].value]
    wb.save(path)


def _perfect(kit, truth):
    erp_ids = [r[0] for r in load_workbook(kit)["作答"].iter_rows(min_row=4, max_col=1, values_only=True) if r[0]]
    out = {}
    for e in erp_ids:
        kind, banks = truth[e]
        if kind == "unpaid":
            out[e] = (None, "未入帳")
        elif kind == "void":
            out[e] = (None, "作廢")
        else:
            out[e] = ("、".join(sorted(banks)), "已配對")
    return out


def test_kit_contains_every_needed_bank_row(tmp_path):
    kit = build_kit(tmp_path / "kit.xlsx")
    wb = load_workbook(kit)
    bank_ids = {r[0] for r in wb["銀行"].iter_rows(min_row=2, values_only=True)}
    erp_ids = [r[0] for r in wb["ERP"].iter_rows(min_row=2, values_only=True)]
    truth = load_truth()
    assert len(erp_ids) == 50
    for e in erp_ids:
        assert truth[e][1] <= bank_ids, e


def test_perfect_answers_score_fifty(tmp_path):
    kit = build_kit(tmp_path / "kit.xlsx")
    truth = load_truth()
    _fill(kit, _perfect(kit, truth), minutes=42)
    score, minutes, mistakes = score_manual(kit, truth)
    assert (score.correct, score.wrong, minutes, mistakes) == (50, 0, 42.0, [])


def test_mistakes_and_uncertain_are_counted(tmp_path):
    kit = build_kit(tmp_path / "kit.xlsx")
    truth = load_truth()
    answers = _perfect(kit, truth)
    ids = list(answers)
    split = next(e for e in ids if truth[e][0] == "split")
    unpaid = next(e for e in ids if truth[e][0] == "unpaid")
    answers[split] = (sorted(truth[split][1])[0], "已配對")    # 分批只找到一筆
    answers[unpaid] = ("B00001", "已配對")                      # 未付款卻配了一筆
    answers[ids[0]] = (None, "不確定")
    _fill(kit, answers, minutes="30")
    score, minutes, mistakes = score_manual(kit, truth)
    assert (score.correct, score.wrong, score.uncertain) == (47, 2, 1)
    assert len(mistakes) == 2 and minutes == 30.0


def test_tool_makes_no_mistakes_on_the_same_fifty(tmp_path):
    kit = build_kit(tmp_path / "kit.xlsx")
    erp_ids = [r[0] for r in load_workbook(kit)["作答"].iter_rows(min_row=4, max_col=1, values_only=True) if r[0]]
    score, seconds = score_tool(erp_ids, load_truth())
    assert score.wrong == 0 and score.total == 50
