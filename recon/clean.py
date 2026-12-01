"""清理與標準化：把各家公司格式不一的 ERP 匯出檔與銀行對帳單，轉成標準欄位。

原則：
- 全部是確定性規則，不呼叫 AI、不猜。
- 無法解析的列不丟掉，放進 rejected 並寫明原因。
- 每筆資料保留原始檔案的列號（row_no）與原始客戶名稱，供稽核追查。

用法：
    python -m recon.clean --profile xinhe
"""
from __future__ import annotations

import argparse
import csv
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import yaml
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
PROFILE_DIR = ROOT / "profiles"

STANDARD_COLUMNS = ["doc_id", "date", "amount", "counterparty", "memo", "source"]
AUDIT_COLUMNS = ["row_no", "raw_counterparty", "summary"]

LEGAL_SUFFIXES = ["股份有限公司", "有限公司", "(股)", "CO., LTD.", "CO.,LTD.", "CO. LTD", "CO LTD", "LTD."]


class ProfileError(ValueError):
    """設定檔與實際檔案對不上（例如找不到欄位），需要人修改設定檔。"""


class ParseError(ValueError):
    """單一欄位值無法解析。訊息會寫進 rejected 清單。"""


@dataclass
class CleanResult:
    records: pd.DataFrame
    rejected: list[dict] = field(default_factory=list)   # 無法解析的列
    excluded: list[dict] = field(default_factory=list)   # 有效但不參與對帳（例如作廢）
    skipped: int = 0                                     # 空白列、合計列

    def summary(self) -> str:
        return (f"有效 {len(self.records)} 筆、排除 {len(self.excluded)} 筆、"
                f"無法解析 {len(self.rejected)} 筆、略過空白／合計列 {self.skipped} 列")


# ---------------------------------------------------------------------------
# 單一欄位的解析
# ---------------------------------------------------------------------------


def _nfkc(s: str) -> str:
    """全形轉半形（數字、逗號、括號、英文字母），並去頭尾空白。"""
    return unicodedata.normalize("NFKC", s).strip()


def parse_amount(value) -> int:
    """把各種寫法的金額轉成整數元。接受：12600、'12,600'、'１２６００'、' 12600 '、'(1,200)'。"""
    if value is None or (isinstance(value, str) and not value.strip()):
        raise ParseError("金額空白")
    if isinstance(value, bool):
        raise ParseError(f"金額格式無法辨識：{value!r}")
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if value != int(value):
            raise ParseError(f"金額有小數：{value}")
        return int(value)
    s = _nfkc(str(value)).replace(",", "").replace("$", "").replace("NT", "")
    negative = s.startswith("(") and s.endswith(")")
    if negative:
        s = s[1:-1]
    if not re.fullmatch(r"-?\d+", s):
        raise ParseError(f"金額格式無法辨識：{value!r}")
    n = int(s)
    return -n if negative else n


_ROC = re.compile(r"(\d{2,3})[/.\-](\d{1,2})[/.\-](\d{1,2})")


def parse_date(value, formats: list[str]) -> date:
    """依設定檔的格式清單依序嘗試。'roc' 代表民國年（115/11/03）。"""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if value is None or not str(value).strip():
        raise ParseError("日期空白")
    s = _nfkc(str(value))
    for fmt in formats:
        if fmt == "roc":
            m = _ROC.fullmatch(s)
            if m:
                y, mo, d = (int(x) for x in m.groups())
                try:
                    return date(y + 1911, mo, d)
                except ValueError:
                    raise ParseError(f"民國年日期不存在：{value!r}") from None
            continue
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    raise ParseError(f"日期格式不在設定檔清單內：{value!r}（允許：{formats}）")


def normalize_name(name: str) -> str:
    """客戶名稱正規化：全半形統一、去公司型態後綴、英文轉大寫、去多餘空白。"""
    s = _nfkc(name or "").upper()
    s = re.sub(r"\s+", " ", s)
    for suffix in LEGAL_SUFFIXES:
        if s.endswith(suffix):
            s = s[: -len(suffix)].strip()
            break
    return s.strip(" ,.")


def extract_counterparty(memo: str, noise: list[str]) -> str:
    s = memo or ""
    for pattern in noise:
        s = re.sub(pattern, " ", s)
    return normalize_name(s)


# ---------------------------------------------------------------------------
# 讀檔（只負責把表格讀成「列號 + 欄位名 → 值」）
# ---------------------------------------------------------------------------


def _read_table(path: Path, header_marker: str, encoding: str | None) -> tuple[int, list[str], list[tuple[int, list]]]:
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        ws = load_workbook(path, data_only=True).active
        rows = [(i, list(r)) for i, r in enumerate(ws.iter_rows(values_only=True), 1)]
    else:
        try:
            with path.open(encoding=encoding or "utf-8-sig", newline="") as f:
                rows = [(i, r) for i, r in enumerate(csv.reader(f), 1)]
        except UnicodeDecodeError as e:
            raise ProfileError(f"{path.name} 無法用 {encoding or 'utf-8'} 編碼讀取，請在設定檔修改 encoding") from e

    for i, r in rows:
        if any(isinstance(c, str) and c.strip() == header_marker for c in r):
            header = [str(c).strip() if c is not None else "" for c in r]
            return i, header, [(j, list(rr)) for j, rr in rows if j > i]
    raise ProfileError(f"{path.name} 裡找不到表頭「{header_marker}」，請確認設定檔的 header_marker")


def _column_index(header: list[str], mapping: dict, path: Path) -> dict[str, int]:
    index = {}
    for std, raw in mapping.items():
        if raw not in header:
            raise ProfileError(f"{path.name} 沒有欄位「{raw}」（對應 {std}）。實際欄位：{[h for h in header if h]}")
        index[std] = header.index(raw)
    return index


def _is_blank(row: list) -> bool:
    return all(c is None or (isinstance(c, str) and not c.strip()) for c in row)


def _cell(row: list, i: int):
    return row[i] if i < len(row) else None


# ---------------------------------------------------------------------------
# ERP 與銀行
# ---------------------------------------------------------------------------


def clean_erp(cfg: dict, base: Path = ROOT) -> CleanResult:
    path = base / cfg["file"]
    _, header, rows = _read_table(path, cfg["header_marker"], cfg.get("encoding"))
    col = _column_index(header, cfg["columns"], path)
    skip_ids = set(cfg.get("skip_doc_ids") or [])
    exclude_memo = set(cfg.get("exclude_memo") or [])

    records, rejected, excluded, skipped = [], [], [], 0
    for row_no, row in rows:
        if _is_blank(row):
            skipped += 1
            continue
        doc_id = str(_cell(row, col["doc_id"]) or "").strip()
        if doc_id in skip_ids:
            skipped += 1
            continue
        raw_name = str(_cell(row, col["counterparty"]) or "")
        memo = str(_cell(row, col["memo"]) or "").strip()
        try:
            if not doc_id:
                raise ParseError("單號空白")
            rec = {
                "doc_id": doc_id,
                "date": parse_date(_cell(row, col["date"]), cfg["date_formats"]),
                "amount": parse_amount(_cell(row, col["amount"])),
                "counterparty": normalize_name(raw_name),
                "memo": memo,
                "source": "erp",
                "row_no": row_no,
                "raw_counterparty": raw_name.strip(),
                "summary": "",
            }
        except ParseError as e:
            rejected.append({"source": "erp", "row_no": row_no, "reason": str(e), "raw": row})
            continue
        if memo in exclude_memo:
            excluded.append({**rec, "reason": f"備註為「{memo}」"})
            continue
        records.append(rec)
    return CleanResult(_frame(records), rejected, excluded, skipped)


def clean_bank(cfg: dict, base: Path = ROOT) -> CleanResult:
    path = base / cfg["file"]
    _, header, rows = _read_table(path, cfg["header_marker"], cfg.get("encoding"))
    col = _column_index(header, cfg["columns"], path)
    noise = cfg.get("memo_noise") or []

    records, rejected, skipped = [], [], 0
    for row_no, row in rows:
        if _is_blank(row):
            skipped += 1
            continue
        memo = str(_cell(row, col["memo"]) or "").strip()
        try:
            doc_id = str(_cell(row, col["doc_id"]) or "").strip()
            if not doc_id:
                raise ParseError("交易序號空白")
            credit, debit = _cell(row, col["credit"]), _cell(row, col["debit"])
            has_credit = credit not in (None, "") and str(credit).strip() != ""
            has_debit = debit not in (None, "") and str(debit).strip() != ""
            if has_credit == has_debit:
                raise ParseError("存入與支出必須剛好一欄有值")
            amount = parse_amount(credit) if has_credit else -parse_amount(debit)
            records.append({
                "doc_id": doc_id,
                "date": parse_date(_cell(row, col["date"]), cfg["date_formats"]),
                "amount": amount,
                "counterparty": extract_counterparty(memo, noise),
                "memo": memo,
                "source": "bank",
                "row_no": row_no,
                "raw_counterparty": memo,
                "summary": str(_cell(row, col["summary"]) or "").strip() if "summary" in col else "",
            })
        except ParseError as e:
            rejected.append({"source": "bank", "row_no": row_no, "reason": str(e), "raw": row})
    return CleanResult(_frame(records), rejected, [], skipped)


def _frame(records: list[dict]) -> pd.DataFrame:
    df = pd.DataFrame(records, columns=STANDARD_COLUMNS + AUDIT_COLUMNS)
    df["amount"] = df["amount"].astype("int64")
    return df


def load_profile(name_or_path: str) -> dict:
    p = Path(name_or_path)
    if not p.suffix:
        p = PROFILE_DIR / f"{name_or_path}.yaml"
    with p.open(encoding="utf-8") as f:
        return yaml.safe_load(f)


def clean_all(profile: dict, base: Path = ROOT) -> tuple[CleanResult, CleanResult]:
    return clean_erp(profile["erp"], base), clean_bank(profile["bank"], base)


def main() -> None:
    parser = argparse.ArgumentParser(description="清理 ERP 匯出檔與銀行對帳單")
    parser.add_argument("--profile", required=True, help="profiles/ 底下的設定檔名稱，例如 xinhe")
    args = parser.parse_args()
    profile = load_profile(args.profile)
    erp, bank = clean_all(profile)
    print(f"{profile['company']}")
    print(f"  ERP：{erp.summary()}，金額合計 {erp.records['amount'].sum():,} 元")
    credits = bank.records[bank.records["amount"] > 0]
    print(f"  銀行：{bank.summary()}，其中存入 {len(credits)} 筆、合計 {credits['amount'].sum():,} 元")
    for r in erp.rejected + bank.rejected:
        print(f"  ✗ {r['source']} 第 {r['row_no']} 列：{r['reason']}")


if __name__ == "__main__":
    main()
