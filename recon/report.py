"""依模板輸出 Excel 對帳報表與稽核紀錄。

報表內容（哪些工作表、哪些欄位、怎麼排序）由 templates/*.yaml 決定；
這裡只負責把資料整理成各種「來源表」，以及 Excel 的格式。
"""
from __future__ import annotations

import json
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from recon.clean import ROOT, CleanResult, clean_all, load_profile
from recon.match import Matcher, MatchResult, load_customers

TEMPLATE_DIR = ROOT / "templates"
OUTPUT_DIR = ROOT / "output"
FIXED_TIME = datetime(2026, 1, 1)

# 每種來源表可用的欄位（模板只能從這裡挑）
COLUMNS = {
    "pending": ["類型", "單號／序號", "日期", "客戶／付款人", "金額", "程式判斷", "AI 推測", "建議下一步"],
    "matches": ["配對編號", "規則", "信心", "ERP 單號", "單據日期", "客戶", "應收金額", "銀行序號", "入帳日",
                "銀行備註", "入帳金額", "差額", "判斷依據"],
    "audit": ["來源", "單號／序號", "原始檔案", "原始列號", "原始內容", "標準化名稱", "金額", "處理結果",
              "配對編號", "規則"],
    "customers": ["客戶", "本月應收", "已收（自動配對）", "未入帳", "未入帳筆數"],
}
WRAP_WIDTH = 34   # 超過這個寬度的文字欄自動換行，列印才看得清楚
MONEY_COLUMNS = {"金額", "應收金額", "入帳金額", "差額", "本月應收", "已收（自動配對）", "未入帳"}


# ---------------------------------------------------------------------------
# 執行一次完整對帳
# ---------------------------------------------------------------------------


@dataclass
class Run:
    profile_name: str
    profile: dict
    month: str | None
    erp: CleanResult
    bank: CleanResult
    result: MatchResult
    notes: dict

    @property
    def match_ids(self) -> dict[str, str]:
        return {m_id: m for m_id, m in self._numbered()}

    def _numbered(self):
        return [(f"M{i:04d}", m) for i, m in enumerate(self.result.matches, 1)]


def _in_month(d: date, month: str | None) -> bool:
    return month is None or f"{d.year:04d}-{d.month:02d}" == month


def run_reconciliation(profile_name: str, month: str | None = None, base: Path = ROOT) -> Run:
    profile = load_profile(profile_name)
    erp, bank = clean_all(profile, base)
    if month:
        erp.records = erp.records[erp.records["date"].map(lambda d: _in_month(d, month))].reset_index(drop=True)
        erp.excluded = [x for x in erp.excluded if _in_month(x["date"], month)]
    result = Matcher(erp.records, bank.records, load_customers(profile, base)).run()
    return Run(profile_name, profile, month, erp, bank, result, load_notes(profile_name))


def load_notes(profile_name: str) -> dict:
    path = OUTPUT_DIR / f"{profile_name}_notes.json"
    if not path.exists():
        return {}
    return {n["doc_id"]: n for n in json.loads(path.read_text(encoding="utf-8"))}


# ---------------------------------------------------------------------------
# 來源表
# ---------------------------------------------------------------------------


def _records(df: pd.DataFrame) -> list[dict]:
    return df.to_dict("records") if len(df) else []


def build_pending(run: Run) -> pd.DataFrame:
    rows = []
    bank_by_id = {b["doc_id"]: b for b in _records(run.bank.records)}

    def add(kind, doc_id, d, who, amount, judgement):
        note = run.notes.get(doc_id, {})
        rows.append({"類型": kind, "單號／序號": doc_id, "日期": d, "客戶／付款人": who, "金額": amount,
                     "程式判斷": judgement,
                     "AI 推測": note.get("reason", ""), "建議下一步": note.get("next_step", "")})

    for e in _records(run.result.unmatched_erp):
        add("ERP 未入帳", e["doc_id"], e["date"], e["raw_counterparty"], e["amount"], "沒有找到唯一相符的入帳")
    for b in _records(run.result.unmatched_bank):
        add("銀行不明款項", b["doc_id"], b["date"], b["memo"], b["amount"], b["payer_note"])
    for dup in run.result.duplicates:
        b = bank_by_id[dup["doc_id"]]
        add("疑似重複入帳", dup["doc_id"], b["date"], b["memo"], b["amount"],
            f"與 {dup['duplicate_of']} 的日期、金額、摘要、備註完全相同")
    for r in run.erp.rejected + run.bank.rejected:
        add("無法解析", f"{'ERP' if r['source'] == 'erp' else '銀行'} 第 {r['row_no']} 列", None, "", None, r["reason"])
    return pd.DataFrame(rows, columns=COLUMNS["pending"])


def build_matches(run: Run) -> pd.DataFrame:
    erp = {e["doc_id"]: e for e in _records(run.erp.records)}
    bank = {b["doc_id"]: b for b in _records(run.bank.records)}
    rows = []
    for m_id, m in run._numbered():
        es = [erp[i] for i in m.erp_ids]
        bs = [bank[i] for i in m.bank_ids]
        rows.append({
            "配對編號": m_id, "規則": m.rule, "信心": "高" if m.confidence == "high" else "中（建議抽查）",
            "ERP 單號": "、".join(m.erp_ids), "單據日期": es[0]["date"], "客戶": es[0]["raw_counterparty"],
            "應收金額": m.erp_total, "銀行序號": "、".join(m.bank_ids), "入帳日": bs[-1]["date"],
            "銀行備註": "／".join(b["memo"] for b in bs), "入帳金額": m.bank_total, "差額": m.difference,
            "判斷依據": m.evidence,
        })
    return pd.DataFrame(rows, columns=COLUMNS["matches"])


def build_audit(run: Run) -> pd.DataFrame:
    erp_file = Path(run.profile["erp"]["file"]).name
    bank_file = Path(run.profile["bank"]["file"]).name
    matched = {}
    for m_id, m in run._numbered():
        for i in m.erp_ids:
            matched[("erp", i)] = (m_id, m.rule)
        for i in m.bank_ids:
            matched[("bank", i)] = (m_id, m.rule)
    un_erp = {e["doc_id"] for e in _records(run.result.unmatched_erp)}
    un_bank = {b["doc_id"] for b in _records(run.result.unmatched_bank)}
    dups = {d["doc_id"] for d in run.result.duplicates}

    rows = []

    def add(source, file, doc_id, row_no, raw, norm, amount, outcome, key=None):
        m_id, rule = matched.get(key, ("", ""))
        rows.append({"來源": source, "單號／序號": doc_id, "原始檔案": file, "原始列號": row_no, "原始內容": raw,
                     "標準化名稱": norm, "金額": amount, "處理結果": outcome, "配對編號": m_id, "規則": rule})

    for e in _records(run.erp.records):
        key = ("erp", e["doc_id"])
        outcome = "已配對" if key in matched else ("待確認：未入帳" if e["doc_id"] in un_erp else "")
        add("ERP", erp_file, e["doc_id"], e["row_no"], e["raw_counterparty"], e["counterparty"], e["amount"], outcome, key)
    for x in run.erp.excluded:
        add("ERP", erp_file, x["doc_id"], x["row_no"], x["raw_counterparty"], x["counterparty"], x["amount"],
            f"排除：{x['reason']}")
    for b in _records(run.bank.records):
        key = ("bank", b["doc_id"])
        if key in matched:
            outcome = "已配對"
        elif b["doc_id"] in dups:
            outcome = "待確認：疑似重複"
        elif b["doc_id"] in un_bank:
            outcome = "待確認：不明款項"
        else:
            outcome = "支出（不在應收對帳範圍）"
        add("銀行", bank_file, b["doc_id"], b["row_no"], b["memo"], b["counterparty"], b["amount"], outcome, key)
    for r in run.erp.rejected + run.bank.rejected:
        file = erp_file if r["source"] == "erp" else bank_file
        add("ERP" if r["source"] == "erp" else "銀行", file, "", r["row_no"],
            " | ".join("" if c is None else str(c) for c in r["raw"]), "", None, f"無法解析：{r['reason']}")
    return pd.DataFrame(rows, columns=COLUMNS["audit"])


def build_customers(run: Run) -> pd.DataFrame:
    erp = run.erp.records
    if not len(erp):
        return pd.DataFrame(columns=COLUMNS["customers"])
    matched_ids = {i for m in run.result.matches for i in m.erp_ids}
    df = erp.assign(matched=erp["doc_id"].isin(matched_ids))
    rows = []
    for name, g in df.groupby("counterparty", sort=True):
        open_ = g[~g["matched"]]
        rows.append({"客戶": g["raw_counterparty"].mode().iloc[0], "本月應收": int(g["amount"].sum()),
                     "已收（自動配對）": int(g.loc[g["matched"], "amount"].sum()),
                     "未入帳": int(open_["amount"].sum()), "未入帳筆數": len(open_)})
    return pd.DataFrame(rows, columns=COLUMNS["customers"])


def build_summary(run: Run) -> list[list]:
    """總覽：每列 [項目, 筆數, 金額, 說明]。包含兩道勾稽（控制總數）檢查。"""
    r = run.result
    erp = run.erp.records
    bank_credit = run.bank.records[run.bank.records["amount"] > 0]
    outflows = run.bank.records[run.bank.records["amount"] <= 0]
    matched_erp = {i for m in r.matches for i in m.erp_ids}
    matched_bank = {i for m in r.matches for i in m.bank_ids}

    def amt(df, ids=None):
        if ids is not None:
            df = df[df["doc_id"].isin(ids)]
        return len(df), int(df["amount"].sum())

    erp_n, erp_sum = amt(erp)
    me_n, me_sum = amt(erp, matched_erp)
    ue_n, ue_sum = amt(erp, set(r.unmatched_erp["doc_id"]) if len(r.unmatched_erp) else set())
    bk_n, bk_sum = amt(bank_credit)
    mb_n, mb_sum = amt(bank_credit, matched_bank)
    ub_n, ub_sum = amt(bank_credit, set(r.unmatched_bank["doc_id"]) if len(r.unmatched_bank) else set())
    dp_n, dp_sum = amt(bank_credit, {d["doc_id"] for d in r.duplicates})
    high = sum(m.confidence == "high" for m in r.matches)

    erp_ok = erp_n == me_n + ue_n and erp_sum == me_sum + ue_sum
    bank_ok = bk_n == mb_n + ub_n + dp_n and bk_sum == mb_sum + ub_sum + dp_sum
    check = lambda ok: "✓ 相符" if ok else "✗ 不符，請檢查"  # noqa: E731

    return [
        ["ERP 應收單據", erp_n, erp_sum, ""],
        ["　已自動配對", me_n, me_sum, ""],
        ["　待確認：未入帳", ue_n, ue_sum, "見「待人確認」"],
        ["　勾稽：應收 = 已配對 + 未入帳", None, None, check(erp_ok)],
        [],
        ["銀行存入", bk_n, bk_sum, ""],
        ["　已自動配對", mb_n, mb_sum, "差額為匯費"] if mb_sum != me_sum else ["　已自動配對", mb_n, mb_sum, ""],
        ["　待確認：不明款項", ub_n, ub_sum, "見「待人確認」"],
        ["　待確認：疑似重複入帳", dp_n, dp_sum, "見「待人確認」"],
        ["　勾稽：存入 = 已配對 + 不明 + 重複", None, None, check(bank_ok)],
        [],
        ["自動配對組數", len(r.matches), None, ""],
        ["　高信心", high, None, ""],
        ["　中信心", len(r.matches) - high, None, "匯費、分批、合併付款等，建議抽查"],
        [],
        ["排除（作廢等）", len(run.erp.excluded), None, ""],
        ["無法解析", len(run.erp.rejected) + len(run.bank.rejected), None, "見「待人確認」"],
        ["銀行支出（不在應收範圍）", len(outflows), int(-outflows["amount"].sum()), ""],
        [],
        ["說明", None, None, "配對由程式依固定規則產生；「AI 推測」欄僅供參考，需人工確認。"],
    ]


BUILDERS = {"pending": build_pending, "matches": build_matches, "audit": build_audit, "customers": build_customers}


# ---------------------------------------------------------------------------
# 寫 Excel
# ---------------------------------------------------------------------------

HEADER_FILL = PatternFill("solid", fgColor="3F4A5A")
HEADER_FONT = Font(bold=True, color="FFFFFF")
HIGHLIGHT = PatternFill("solid", fgColor="FFF4CC")
OK_FONT = Font(bold=True, color="1E7B34")
BAD_FONT = Font(bold=True, color="B3261E")


def _display_width(value) -> int:
    s = "" if value is None else str(value)
    return sum(2 if ord(ch) > 0x2E7F else 1 for ch in s)


def _apply_sort(df: pd.DataFrame, sort_by: list[str] | None) -> pd.DataFrame:
    if not sort_by or not len(df):
        return df
    cols = [c.lstrip("-") for c in sort_by]
    asc = [not c.startswith("-") for c in sort_by]
    return df.sort_values(cols, ascending=asc, kind="stable", na_position="last")


def _write_table(ws, df: pd.DataFrame):
    ws.append(list(df.columns))
    for cell in ws[1]:
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(vertical="center")
    for row in df.itertuples(index=False):
        ws.append([None if (isinstance(v, float) and pd.isna(v)) else v for v in row])
    ws.freeze_panes = "A2"
    if len(df):
        ws.auto_filter.ref = ws.dimensions
    for j, col in enumerate(df.columns, 1):
        letter = get_column_letter(j)
        width = max([_display_width(col)] + [_display_width(v) for v in df[col].head(500)])
        wrap = width > WRAP_WIDTH
        ws.column_dimensions[letter].width = WRAP_WIDTH if wrap else max(width + 2, 8)
        for cell in ws[letter][1:]:
            cell.alignment = Alignment(wrap_text=wrap, vertical="top")
            if col in MONEY_COLUMNS:
                cell.number_format = "#,##0"
            elif isinstance(cell.value, (date, datetime)):
                cell.number_format = "yyyy/mm/dd"
    if "信心" in df.columns:
        idx = list(df.columns).index("信心") + 1
        for r in range(2, ws.max_row + 1):
            if str(ws.cell(r, idx).value).startswith("中"):
                for c in ws[r]:
                    c.fill = HIGHLIGHT


def _print_setup(ws):
    """列印時橫向、寬度縮成一頁，表頭每頁重複。"""
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _write_summary(ws, rows, title: str):
    ws.append([title])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append([])
    ws.append(["項目", "筆數", "金額", "說明"])
    for cell in ws[3]:
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
    for r in rows:
        ws.append(r)
        if r and isinstance(r[-1], str) and r[-1].startswith(("✓", "✗")):
            ws.cell(ws.max_row, 4).font = OK_FONT if r[-1].startswith("✓") else BAD_FONT
    for row in ws.iter_rows(min_row=4, min_col=2, max_col=3):
        for cell in row:
            cell.number_format = "#,##0"
    for letter, width in zip("ABCD", [34, 8, 14, 44]):
        ws.column_dimensions[letter].width = width
    ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def load_template(name: str) -> dict:
    path = Path(name) if Path(name).suffix else TEMPLATE_DIR / f"{name}.yaml"
    with path.open(encoding="utf-8") as f:
        return yaml.safe_load(f)


def write_report(run: Run, template_name: str = "standard", out_dir: Path = OUTPUT_DIR) -> Path:
    template = load_template(template_name)
    wb = Workbook()
    wb.remove(wb.active)
    wb.properties.created = wb.properties.modified = FIXED_TIME
    wb.properties.creator = "erp-recon-assistant"
    for sheet in template["sheets"]:
        source, title = sheet["source"], sheet["title"]
        ws = wb.create_sheet(title)
        if source == "summary":
            period = run.month or "全部期間"
            _write_summary(ws, build_summary(run), f"{run.profile['company']}　{period} 對帳總覽（{template['name']}）")
            continue
        if source not in BUILDERS:
            raise ValueError(f"模板的 source「{source}」不存在，可用：summary、{'、'.join(BUILDERS)}")
        df = BUILDERS[source](run)
        cols = sheet.get("columns") or list(df.columns)
        unknown = [c for c in cols + [s.lstrip("-") for s in sheet.get("sort_by") or []] if c not in df.columns]
        if unknown:
            raise ValueError(f"模板「{template['name']}」的工作表「{title}」用了不存在的欄位 {unknown}；"
                             f"可用欄位：{list(df.columns)}")
        _write_table(ws, _apply_sort(df, sheet.get("sort_by"))[cols])
        _print_setup(ws)
        ws.print_title_rows = "1:1"
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"{run.profile_name}_{run.month or 'all'}_{template_name}.xlsx"
    wb.save(path)
    return path
