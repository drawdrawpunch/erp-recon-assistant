"""看一眼新檔案：前幾列原始內容、可能的表頭列、可讀的編碼。只讀不改。

    python .claude/skills/erp-recon-assistant/scripts/peek.py path/to/file.xlsx
    python .claude/skills/erp-recon-assistant/scripts/peek.py path/to/bank.csv --rows 12
"""
import argparse
import csv
from pathlib import Path

import _common  # noqa: F401
from openpyxl import load_workbook

ENCODINGS = ["utf-8-sig", "cp950", "big5hkscs", "utf-16"]


def read_rows(path: Path, n: int):
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        ws = load_workbook(path, data_only=True).active
        return None, [list(r) for _, r in zip(range(n), ws.iter_rows(values_only=True))]
    for enc in ENCODINGS:
        try:
            with path.open(encoding=enc, newline="") as f:
                rows = [r for _, r in zip(range(n), csv.reader(f))]
            return enc, rows
        except UnicodeDecodeError:
            continue
    raise SystemExit(f"{path.name}：試過 {ENCODINGS} 都無法讀取")


def main():
    p = argparse.ArgumentParser()
    p.add_argument("file")
    p.add_argument("--rows", type=int, default=10)
    args = p.parse_args()
    path = Path(args.file)
    enc, rows = read_rows(path, args.rows)
    print(f"檔案：{path.name}" + (f"（可用編碼：{enc}）" if enc else "（Excel）"))
    widest = max((sum(c not in (None, "") for c in r) for r in rows), default=0)
    for i, r in enumerate(rows, 1):
        filled = sum(c not in (None, "") for c in r)
        tag = "  ← 可能是表頭" if filled == widest and all(isinstance(c, str) for c in r if c not in (None, "")) else ""
        print(f"第 {i:>2} 列：{[c for c in r]}{tag}")


if __name__ == "__main__":
    main()
