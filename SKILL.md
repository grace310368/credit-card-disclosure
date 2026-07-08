---
name: credit-card-disclosure
description: 當使用者要抓取、整理、回補、同步或維護台灣銀行信用卡官方揭露資料時使用。高優先觸發詞包含：銀行局信用卡公開資料.xlsx、信用卡資料表20260706.xlsx、信用卡資料更新、信用卡追蹤表、run_all_banks.py、update_credit_card_workbook.py、銀行局信用卡重要資訊揭露、JCIC 平均每人持卡張數、歷史資料(年+月)、市場總計、流通卡數、有效卡數、當月發卡數、當月停卡數、當月簽帳金額、循環信用餘額、未到期分期付款餘額、當月預借現金金額、轉帳卡簽帳金額、補舊月份、補空白、改信用卡腳本、改 README、改 SKILL.md，以及中信/富邦/國泰/玉山/台新/星展/聯邦/永豐/一銀/遠銀等銀行信用卡揭露需求。若主題是信用卡推薦、權益比較、申辦資格或行銷文案，通常不要使用本 skill。
---

# Credit Card Disclosure Skill

處理 **台灣銀行信用卡官方揭露資料** 的抓取、彙整、回寫新版 Excel、舊月份回補，以及相關腳本與文件維護。

## 目前預設工作簿

- `銀行局信用卡公開資料.xlsx`

> 注意：新版資料模型已不再以舊版 `信用卡資料彙總.xlsx` 的三張 sheet 結構為主。

---

## 什麼情況要用這個 skill

只要使用者需求符合以下任一情況，就應觸發：

- 更新 `銀行局信用卡公開資料.xlsx`
- 檢查或修改新版信用卡揭露 Excel 結構
- 抓取或整理各銀行信用卡官方揭露數據
- 回補指定月份或補 Excel 空白
- 更新市場總計、銀行局公式列、JCIC 平均每人持卡張數
- 維護本資料夾中的信用卡腳本、`README.md`、`SKILL.md`
- 評估哪些腳本需改、哪些不用改

常見關鍵欄位：

- 流通卡數
- 有效卡數
- 當月發卡數
- 當月停卡數
- 循環信用餘額
- 未到期分期付款餘額
- 當月簽帳金額
- 當月預借現金金額
- 逾期三個月以上比率
- 逾期六個月以上比率
- 備抵呆帳提足率
- 當月轉銷呆帳金額
- 當年度累計轉銷呆帳金額
- 當月轉帳卡簽帳金額
- 平均每人持卡張數
- 市場總計

常見銀行：

- 中信 / CTBC
- 富邦 / 北富邦
- 國泰
- 玉山
- 台新
- 星展 / DBS
- 聯邦
- 永豐
- 一銀
- 遠銀

---

## 不要用這個 skill 的情況

通常不要用於：

- 信用卡推薦
- 卡片權益比較
- 回饋排行
- 申辦資格說明
- 行銷文案
- 與本資料夾信用卡揭露流程無關的通用問題

---

## 標準執行流程（每月更新一輪）

> 直接照這個順序做，不要自己重新設計流程，也不要嘗試直接下載金管會 ZIP（見「常見卡點與 fallback」）。

整體策略是「**先抓最新、以抓到的資料年月為準寫入，再回補更早缺漏，最後統一算 JCIC 與公式**」：

1. **抓 10 家銀行資料**，各自輸出 JSON：
   `python creditcardinfo/Script/<bank>_creditcard_disclosure.py --month <民國月>`
   - bank = `ctbc / fubon / cathay / esun / taishin / dbs / ubot / sinopac / firstbank / feib`
   - 逐支執行、各產一個 JSON（不要一次全帶，原因見「常見卡點」的檔案數限制）。
   - 月份格式一律 `115年05月`。若不指定 `--month`，各家會回傳自己最新可得的月份。
2. **合併成 summary JSON**（`run_all_banks.py` 的格式：results 陣列 + counts），存成 `out/summary_<yyyymm>.json`。
3. **一條龍回寫**（建議做法）：
   ```
   python creditcardinfo/Script/update_credit_card_workbook.py \
     --workbook 銀行局信用卡公開資料.xlsx \
     --summary out/summary_<yyyymm>.json
   ```
   **不帶 `--month`、不加 `--skip-*`**，這支主控腳本會自動依序完成：
   1. 由各家 `data_month` **自動推定目標月份**（取最新月；見下方「自動月份與多月份政策」）
   2. 把該月各家銀行資料寫入 `歷史資料(年+月)` 月 block
   3. **銀行局回補**：往前掃 `--lookback-months`（預設 24）找仍空白的更早月份，去銀行局補齊，並修復當月 Top5/Top10 公式
   4. **市場總計**：資料補齊後重算 `市場總計(銀行局)` 與 `銀行局` 列
   5. **JCIC 平均每人持卡張數**：最後統一回補
   6. 年度資料完整時自動整理年度
4. **驗證**：用 openpyxl 讀回該 `YYYYMM` 的 13 列 block，確認 10 家銀行 + `市場總計(銀行局)` + `銀行局` + `財團法人金融聯合徵信中心` 都已寫入。

### 自動月份與多月份政策

- 未指定 `--month` 時，`update_credit_card_workbook.py` 會由 summary 的各家 `data_month` **取最新月份**當本次目標月。
- 各家銀行公布時間不一時（例如多數已出 `115年05月`、少數仍停在 `115年04月`）：
  - 以**最新月**為目標月寫入；
  - 公布較慢、月份較舊的銀行**不會被貼到最新月 block**，該格維持空白並在 warnings 中列出，
    交由步驟 3 的銀行局回補補齊。

## 執行前必檢查

- [ ] **目標月份**已確認（`115年05月` 格式）；不指定就讓腳本取「最新已發布月」。
- [ ] **中信（CTBC）本機來源檔**已就位：`ctbc_creditcard_disclosure.py` 不會上網抓，
      需要本機 `中信信用卡<YYYYMM>.xlsx`，放到腳本會掃描的路徑（如 `creditcardinfo/input/`）。
      **缺這個檔，ctbc 一定回 `status: failed`** —— 先請使用者上傳，不要繼續往下跑。
- [ ] 目標月份的官方資料**確實已發布**：未發布的月抓回來會是 HTML 錯誤頁而非資料。

---

## 目前資料模型的關鍵事實

### 1. 新版工作簿是單一工作表模型

新版報表已改為 **單一工作表** 為主，而不是舊版三張 sheet：

- 舊版：`信用卡` / `原始資料(月)` / `原始資料(年)`
- 新版：單一 sheet，目標名稱是 `歷史資料(年+月)`

### 2. 工作簿名稱與工作表名稱

目前統一以以下名稱為準：

- 預設工作簿：`銀行局信用卡公開資料.xlsx`
- 主要工作表：`歷史資料(年+月)`
- 新報表實際檔名可見：`信用卡資料表20260706.xlsx`

因此在分析、改碼或寫文件時：

- 不要直接假設舊版 sheet 一定存在
- 應以 `歷史資料(年+月)` 作為新版正式工作表名稱
- 不再沿用舊版三張 sheet 命名邏輯

### 3. 新版欄位結構

新版報表約 33 欄，前幾欄包含：

- `YYYYMM`
- `年度`
- `月份`
- `Rank`
- `Item`

其餘資料欄與衍生欄包含：

- 流通卡數
- 有效卡數
- 當月發卡數
- 當月停卡數
- 循環信用餘額
- 未到期分期付款餘額
- 當月簽帳金額
- 當月預借現金金額
- 逾期三個月以上比率
- 逾期六個月以上比率
- 備抵呆帳提足率
- 當月轉銷呆帳金額
- 當年度累計轉銷呆帳金額
- 當月轉帳卡簽帳金額
- 平均每人持卡張數
- 市場總計
- TOP 5 / TOP 10 各種占比欄

### 4. 新版 block 結構

每個年月或年度 total 都是 **固定 13 列一組**：

1. 10 家銀行
2. `市場總計(銀行局)`
3. `銀行局`
4. `財團法人金融聯合徵信中心`

因此新版定位方式應該是：

- 先找 `YYYYMM` 或年月 block
- 再找 block 內對應 `Item` 列
- 不再是舊版「月份在欄、指標在列」的模型

### 5. 年度完整性與公式策略

- `update_credit_card_workbook.py` 先用年度完整性檢查判斷某年 1–12 月是否齊全
- 年度整理只有在完整時才會自動觸發
- 年度 `銀行局` 公式優先複製模板；找不到模板時才 fallback 直接寫入計算值
- `run_bank_bureau_bank_backfill.py` 只負責月資料 backfill 與月公式修復，不負責年度整理

### 6. 中信（CTBC）百分比欄位特別注意

中信的抓取腳本若是在解析 Excel 來源時看到以下欄位：

- `逾期三個月以上帳款占應收帳款餘額(含催收款)之比率`
- `逾期六個月以上帳款占應收帳款餘額(含催收款)之比率`
- `備抵呆帳提足率`

一定要先確認來源值是「顯示用百分比」還是「已經是 decimal ratio」。

- 若來源是 `17%` 這種顯示字串，內部應先正規化成 `0.17`。
- 若 Excel raw value 已是 `0.17` 且格式為百分比，**不要再乘 100**。
- 任何在解析階段把這些欄位放大成 `17`、`85659` 這種值的做法都代表理解不一致，應先修正 parser。


---

## 哪些部分不用改

### 1. 10 家銀行抓取腳本本體

以下腳本目前看起來 **不用因為新報表格式而修改**：

- `creditcardinfo/Script/ctbc_creditcard_disclosure.py`
- `creditcardinfo/Script/fubon_creditcard_disclosure.py`
- `creditcardinfo/Script/cathay_creditcard_disclosure.py`
- `creditcardinfo/Script/esun_creditcard_disclosure.py`
- `creditcardinfo/Script/taishin_creditcard_disclosure.py`
- `creditcardinfo/Script/dbs_creditcard_disclosure.py`
- `creditcardinfo/Script/ubot_creditcard_disclosure.py`
- `creditcardinfo/Script/sinopac_creditcard_disclosure.py`
- `creditcardinfo/Script/firstbank_creditcard_disclosure.py`
- `creditcardinfo/Script/feib_creditcard_disclosure.py`

原因：

- 這些腳本負責從銀行官網抓資料
- 輸出標準 metrics JSON
- 不直接依賴舊 workbook 的 sheet 結構

### 2. `run_all_banks.py` 核心抓取邏輯

- `creditcardinfo/Script/run_all_banks.py`

目前看起來 **核心抓取流程大致不用改**，但文件說明需要更新。

原因：

- 它不直接寫 Excel
- 主要負責彙整各銀行 JSON
- 已能輸出新版工作簿可用的扁平欄位

已確認可扁平化或輸出的欄位包含：

- `circulating_cards`
- `valid_cards`
- `new_cards_this_month`
- `cancelled_cards_this_month`
- `signed_amount_million`
- `revolving_balance_million`
- `installment_balance_not_yet_due_million`
- `cash_advance_amount_million`
- `overdue_3m_ratio_percent`
- `overdue_6m_ratio_percent`
- `allowance_coverage_ratio_percent`
- `charge_off_amount_this_month_million`
- `charge_off_amount_ytd_million`
- `debit_card_signed_amount_million`

結論：

- 新報表的資料來源層大致已足夠
- 主要問題在於 **如何回寫新版 Excel block 結構**

---

## 目前腳本分工

### 1. `update_credit_card_workbook.py`

- `creditcardinfo/Script/update_credit_card_workbook.py`

目前職責：

- 以 `歷史資料(年+月)` 為主要工作表
- 以 `YYYYMM` / 年月 block 定位
- 將 `run_all_banks.py` 的 summary JSON 寫入月 block
- 可委派市場總計、JCIC、銀行局 backfill 腳本
- 當某年度 1–12 月資料完整時，自動整理成年資料
- 亦支援 `--annual-only` 單獨執行年度整理

### 2. `run_market_total.py`

- `creditcardinfo/Script/run_market_total.py`

目前職責：

- 依 `YYYYMM` 找到對應月份 block
- 更新 `市場總計(銀行局)` 那一列
- 更新 `銀行局` 那一列的 `市場總計` 欄位
- 支援 lookback / backfill / workbook fallback

### 3. `jcic_avg_cards_update.py`

- `creditcardinfo/Script/jcic_avg_cards_update.py`

目前職責：

- 以 `歷史資料(年+月)` 為目標工作表
- 依年月 block 定位 `財團法人金融聯合徵信中心` 列
- 回寫 `平均每人持卡張數`
- 支援 base month window backfill

### 4. `run_bank_bureau_bank_backfill.py`

- `creditcardinfo/Script/run_bank_bureau_bank_backfill.py`

目前職責：

- 用銀行局 ZIP / XLSX 補 10 家銀行舊月份空白
- 直接回補 `歷史資料(年+月)` 中指定月份 block
- 修復 `銀行局` 列的 Top5 / Top10 公式
- 不再處理 `原始資料(月)` / `信用卡` / 年度同步
- 不再負責 `市場總計(銀行局)` 或 `銀行局.市場總計` 更新

---

## README / SKILL 已同步更新的重點

目前文件已統一反映以下新版現況：

- 預設工作簿為 `銀行局信用卡公開資料.xlsx`
- 主要工作表為 `歷史資料(年+月)`
- 不再把舊版三張 sheet 當成預設模型
- 明確標示四支主要回寫腳本的目前分工
- 說明新版月 block、backfill、市場總計、JCIC、年度整理的責任分界

---

## 執行與判讀上的新規則

### 1. 不要再預設舊版三張 sheet 一定存在

回答、寫程式、改文件時，不要再把以下視為預設前提：

- `信用卡`
- `原始資料(月)`
- `原始資料(年)`

### 2. 不要再用舊版「月份在欄」思維設計邏輯

新版應以：

- `YYYYMM`
- `年度`
- `月份`
- `Item`
- block 內列位置

作為主要定位方式。

### 3. `run_all_banks.py` 仍是資料來源層，不是 Excel 回寫層

典型理解應改成：

1. 各銀行腳本抓資料
2. `run_all_banks.py` 整理成標準 JSON / 扁平欄位
3. workbook 更新腳本把資料回寫到新版單一 sheet block

### 4. 若需求涉及公式列，需分清兩類資料

新版 block 中至少有兩類非單純抓值列：

- `市場總計(銀行局)`：屬回寫結果列
- `銀行局`：屬公式或對照列
- `財團法人金融聯合徵信中心`：屬 JCIC 補值列

因此不能只做單純資料貼值，還要考慮公式列與保留列。

---

## 給模型的 trigger 提醒

當使用者提到以下任一內容，應優先觸發本 skill：

- `銀行局信用卡公開資料.xlsx`
- `信用卡資料表20260706.xlsx`
- `歷史資料(年+月)`
- `run_all_banks.py`
- `update_credit_card_workbook.py`
- `run_market_total.py`
- `jcic_avg_cards_update.py`
- `run_bank_bureau_bank_backfill.py`
- 銀行局信用卡重要資訊揭露
- JCIC 平均每人持卡張數
- 市場總計
- 補舊月份 / 補空白 / 回補
- 修改 `README.md` / `SKILL.md` / 信用卡腳本

若需求涉及本資料夾的信用卡揭露流程，優先用本 skill；不要等使用者精確講出完整術語。

---

## 修改時要避免的過時說法

以下敘述在新版工作簿情境下都不應直接沿用：

- 預設工作簿是 `信用卡資料彙總.xlsx`
- 主要工作表是 `信用卡 / 原始資料(月) / 原始資料(年)`
- 月份一定在欄、指標一定在列
- 市場總計腳本只要找月份欄與固定 row 即可
- JCIC 腳本只要找「平均每人持卡張數」那一列即可
- 回補腳本仍以 `原始資料(月)` 為主
- 年度同步仍沿用舊版三表模型
- `--target-row` / `--jcic-target-row` 只保留作為相容舊參數；新版 block 定位不依賴它們

### 7. 中信（CTBC）來源檔的固定順序規則

`中信信用卡資料.xlsx` 的 14 個項目目前順序穩定，應優先依以下固定順序抓取，不要再用「最後一個數字」或列順序猜測欄位：

1. 流通卡數
2. 有效卡數
3. 當月發卡數
4. 當月停卡數
5. 循環信用餘額
6. 當月簽帳金額
7. 當月預借現金金額
8. 逾期三個月以上帳款占應收帳款餘額(含催收款)之比率
9. 逾期六個月以上帳款占應收帳款餘額(含催收款)之比率
10. 備抵呆帳提足率
11. 當月轉銷呆帳金額
12. 當年度累計轉銷呆帳金額
13. 未到期分期付款餘額
14. 當月轉帳卡簽帳金額

只要原始檔仍保持這個版型，就應固定使用這個對照順序。

---

## 常見卡點與 fallback

以下是實務上最容易卡住、繞路的點，處理前先看過：

1. **執行工具常有 input_files 檔案數上限（如 10 個）**：不要一次帶
   「`run_all_banks.py` + 10 支腳本 + 共用模組」一起跑，會直接被擋。
   → 改成「逐支銀行腳本各跑一次、各產一個 JSON」，最後再合併 summary。

2. **`__pycache__` / `.pyc` 可能觸發「拒絕覆寫」**（`Refusing to overwrite ... .pyc`）：
   → 執行前設環境變數 `PYTHONDONTWRITEBYTECODE=1`，且**不要**把 `.pyc` 塞進 input_files
     （會再撞檔案數上限）。必要時先清空 `creditcardinfo/Script/__pycache__/`。

3. **不要假設執行時的 cwd 就是 repo root**（可能是暫存資料夾）：
   → 一律用 **repo-relative 路徑**呼叫腳本（`creditcardinfo/Script/xxx.py`）；
     不要靠「檔案已被複製到 cwd」直接用檔名執行，那會 `No such file or directory`。

4. **不要自己直連下載金管會 ZIP**：URL 含中文需先 `quote()`、憑證可能
   `CERTIFICATE_VERIFY_FAILED`、未發布月會回 HTML 導致 `BadZipFile`。
   資料抓取一律交給各銀行腳本 / 銀行局回補腳本，不要重造下載邏輯。

5. **subprocess 的中文 stdout 可能亂碼**：驗證結果請直接用 openpyxl 讀回工作簿確認，
   不要只依賴 stdout 印出的 JSON 判斷成功與否。

6. **讀大工作簿避免逐格掃描**：`歷史資料(年+月)` 上千列，逐格讀可能逾時；
   鎖定目標 `YYYYMM` 的 block 範圍再讀，或直接解 XML，不要整表 cell-by-cell 掃。
