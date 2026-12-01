"""Skill 腳本共用：讓 `python skill/scripts/xxx.py` 從專案根目錄執行時找得到 recon 套件。"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
