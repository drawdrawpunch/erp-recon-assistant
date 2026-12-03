# 模擬資料

這個資料夾的檔案全部由 [`data/generator/generate.py`](../generator/generate.py) 以固定 seed 生成，用來示範與測試對帳流程。

**聲明**：檔案中的公司名稱（例如「鑫和五金有限公司」、各客戶名稱）、英文戶名、個人姓名、單號、金額與銀行帳號，
皆為程式隨機組合的虛構資料，與任何真實公司或個人無關；如有雷同，純屬巧合。
資料中的「未付款」「不明款項」等狀態僅為測試情境，不代表任何真實交易。

| 檔案 | 內容 |
|---|---|
| `erp_export.xlsx` | 虛構公司「鑫和五金」2026 年 11 月銷貨收款明細（刻意做髒的格式） |
| `bank_statement.csv` | 同期銀行存提紀錄（Big5 編碼） |
| `ground_truth.csv` | 標準答案：每個案例的 ERP 單號、銀行序號與例外類型 |
| `variant_b/` | 第二家虛構公司「立泰塑膠」，欄位與格式完全不同 |

重新生成：

```bash
python -m data.generator.generate
python -m data.generator.generate --variant B
```
