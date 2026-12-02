"""Skill 腳本共用：從專案根目錄執行時，讓腳本找得到 recon 套件。

往上找到含有 pyproject.toml 的資料夾就是專案根目錄，所以 Skill 資料夾搬到哪裡都能用。
"""
import sys
from pathlib import Path

ROOT = next(p for p in Path(__file__).resolve().parents if (p / "pyproject.toml").exists())
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
