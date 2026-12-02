# ERP 對帳助手（erp-recon-assistant）

台灣中小企業的應收帳款對帳工具：輸入 ERP 匯出檔與銀行對帳單，輸出對帳結果、待確認清單與稽核紀錄。
這是作品集 Demo，全程只用程式生成的模擬資料，不碰任何真實公司資料。

## 核心原則（不可違反）

1. **AI 只負責「理解」，不負責「計算」。**
   - AI（Claude Skill）只做兩件事：提出欄位對應、為對不上的項目寫可能原因。
   - 所有清理、換算、加總、比對都由 Python 確定性程式完成。AI 產出的內容永遠不能改動任何金額。
2. **每一筆結果都可追查。** 每個配對都要記錄用了哪條規則、依據哪些欄位、信心等級。
3. **不確定就交給人。** 規則無法確定的項目一律標為「待人確認」，不自動修正、不猜。
4. **可重現。** 隨機數固定 seed；同樣輸入永遠得到同樣輸出。
5. **資料不出本機。** 程式不呼叫任何外部 API。

## 技術選擇

- Python 3.11+、pandas、openpyxl、rapidfuzz、pyyaml、pytest
- 使用者介面文字、報表、說明一律用繁體中文；程式碼與變數名稱用英文
- 金額一律以「整數元」處理（新台幣無小數），禁止用 float 儲存金額

## 標準欄位（standard schema）

所有輸入在清理後都轉成以下欄位：

| 欄位 | 型別 | 說明 |
|---|---|---|
| `doc_id` | str | ERP 單號或銀行交易序號 |
| `date` | date | 西元日期 |
| `amount` | int | 金額（元），收款為正 |
| `counterparty` | str | 客戶名稱（已正規化） |
| `memo` | str | 備註原文 |
| `source` | str | `erp` 或 `bank` |

## 專案結構

```
data/generator/generate.py   # 生成模擬資料（含標準答案）
data/sample/                 # 生成的模擬資料（可提交）
profiles/                    # 每家公司的欄位對應設定（YAML）
recon/clean.py               # 清理與標準化
recon/match.py               # 比對規則
recon/report.py              # 依模板輸出報表與稽核紀錄
templates/                   # 報表模板
.claude/skills/erp-recon-assistant/  # Claude Skill（SKILL.md + scripts/）：欄位對應 + 例外說明，Claude Code 會自動載入
eval/evaluate.py             # 對照標準答案計算準確率
tests/
```

## 工作方式

- 每完成一步：跑 `pytest`、更新 README 的進度、`git commit`。
- 修改比對規則時，必須跑 `eval/evaluate.py` 並在 commit 訊息附上準確率變化。
- 不確定需求時先問，不要自己假設業務規則。
