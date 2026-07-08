# creditcardinfo 維運說明

本資料夾用來抓取台灣多家銀行信用卡官方揭露資料，並維護新版工作簿：`銀行局信用卡公開資料.xlsx`。

> 這份 README 以 **新版報表結構** 為準，整理目前實際分工與維運方式：
>
> - 哪些部分是資料抓取層
> - 哪些部分是 Excel 回寫層
> - 哪些文件段落是舊版對照／過時說法提醒
>
> 若程式碼或舊資料仍保留舊版三張 sheet 痕跡，請把它視為 **相容舊資料的歷史包袱**，不要再把舊結構當成新規格。

---

## 先看這 8 件事

1. 預設工作簿是：`銀行局信用卡公開資料.xlsx`
2. 主要工作表名稱是：`歷史資料(年+月)`
3. 新版報表是 **單一工作表模型**，不是舊版三張 sheet
4. 每個年月或年度資料區塊是 **固定 13 列一組**
5. 10 家銀行抓取腳本本體目前大致 **不用因新報表格式而修改**
6. `run_all_banks.py` 仍是**資料抓取 / JSON 彙整層**，不直接寫 Excel
7. 目前 Excel 回寫層已分工為：
   - `update_credit_card_workbook.py`：寫月 block，並在年度 1–12 月完整時自動整理成年資料
   - `run_market_total.py`：更新 `市場總計(銀行局)` 與 `銀行局.市場總計`
   - `jcic_avg_cards_update.py`：更新 `財團法人金融聯合徵信中心 / 平均每人持卡張數`
   - `run_bank_bureau_bank_backfill.py`：回補 10 家銀行舊月份空白，並修復 `銀行局` Top5/Top10 公式
8. 新版目前已支援：
   - 月資料回寫
   - 市場總計回寫
   - JCIC 回寫
   - 舊月份 backfill
   - 年資料自動整理

---

## 目錄重點

### 主要腳本

- `Script/update_credit_card_workbook.py`：工作簿更新主控；寫入月 block，並在當年度 1–12 月完整時自動整理成年資料
- `Script/run_all_banks.py`：批次執行各銀行腳本，輸出 JSON 彙整結果
- `Script/run_market_total.py`：更新 `市場總計(銀行局)` 列，並同步更新 `銀行局` 列的 `市場總計`
- `Script/jcic_avg_cards_update.py`：更新 `財團法人金融聯合徵信中心` 列的 `平均每人持卡張數`
- `Script/run_bank_bureau_bank_backfill.py`：用銀行局逐家銀行資料回補舊月份 10 家銀行缺漏，並修復 `銀行局` Top5/Top10 公式

### 主要檔案

- `銀行局信用卡公開資料.xlsx`
- `SKILL.md`
- `README.md`

---

## 支援銀行

固定 10 家：

| bank_key | 銀行名稱 |
|---|---|
| `ctbc` | 中國信託商業銀行 |
| `fubon` | 台北富邦銀行 |
| `cathay` | 國泰世華銀行 |
| `esun` | 玉山銀行 |
| `taishin` | 台新銀行 |
| `dbs` | 星展銀行 |
| `ubot` | 聯邦銀行 |
| `sinopac` | 永豐銀行 |
| `firstbank` | 第一銀行 |
| `feib` | 遠東商銀 |

---

## 新版工作簿結構

### 工作簿與工作表

- 預設工作簿：`銀行局信用卡公開資料.xlsx`
- 主要工作表：`歷史資料(年+月)`

### 欄位結構

新版報表共有約 33 欄，前幾欄包含：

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

### Block 結構

每個年月或年度 total 都是 **固定 13 列一組**：

1. 10 家銀行
2. `市場總計(銀行局)`
3. `銀行局`
4. `財團法人金融聯合徵信中心`

### 這代表什麼

新版邏輯應改成：

- 先用 `YYYYMM` 定位區塊
- 再用 `Item` 定位該 block 內的列
- 針對對應欄位回寫資料、公式或補值

**不要再用舊版「月份在欄、指標在列」的設計思維。**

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

- 這些腳本的責任是從銀行官網抓資料
- 再轉成標準 metrics JSON
- 它們不直接依賴舊 workbook 的 sheet 結構

### 2. `run_all_banks.py` 核心抓取邏輯

- `creditcardinfo/Script/run_all_banks.py`

這支目前看起來 **核心抓取流程大致不用改**，但文件敘述要更新。

原因：

- 它不直接寫 Excel
- 只負責彙整各銀行 JSON
- 已能輸出新版工作簿可用的多數扁平欄位

目前已確認可扁平化的欄位包含：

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

- 新報表需要的資料來源層大致已夠
- 主要問題在 **怎麼回寫新版 Excel**

---

## 目前腳本分工

### 1. `update_credit_card_workbook.py`

- `creditcardinfo/Script/update_credit_card_workbook.py`

目前職責：

- 以 `歷史資料(年+月)` 為主要工作表
- 以 `YYYYMM` / `Item` / 13-row block 為定位基礎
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

## README / SKILL.md 已同步更新的重點

目前文件已統一反映以下新版現況：

- 預設工作簿為 `銀行局信用卡公開資料.xlsx`
- 主要工作表為 `歷史資料(年+月)`
- 不再把舊版三張 sheet 當成預設模型
- 明確標示四支主要回寫腳本的目前分工
- 說明新版月 block、backfill、市場總計、JCIC、年度整理的責任分界

---

## 實際流程

### 流程 A：抓各銀行資料

```bash
python creditcardinfo/Script/run_all_banks.py --banks all --month 115年04月
```

用途：

- 跑 10 家銀行子腳本
- 輸出 JSON 到 stdout
- 若指定 `--json-output`，另存 JSON 檔

### 流程 B：回寫新版工作簿

目前新版主流程已可使用：

```bash
python creditcardinfo/Script/update_credit_card_workbook.py \
  --summary out/banks_11504.json \
  --month 115年04月 \
  --workbook 銀行局信用卡公開資料.xlsx
```

用途：

- 依 `YYYYMM` 找到指定月份 block
- 更新 10 家銀行對應列
- 視需要委派：
  - JCIC 補值
  - 市場總計更新
  - 銀行局逐家銀行 backfill
- 維持 `銀行局` 與 `財團法人金融聯合徵信中心` 列的正確性
- 若該年度 1–12 月資料完整，會自動整理成年資料

---

## `run_all_banks.py` 與新版工作簿的接軌方式

目前 `run_all_banks.py` 已調整為：

- **保留** `results[].metrics` 巢狀欄位，供除錯與追溯
- **同時補出扁平欄位**，可作為新版工作簿回寫輸入來源

### 每家銀行結果常見欄位

- `bank`
- `bank_key`
- `bank_name`
- `status`
- `data_month`
- `base_date`
- `metrics`
- `metrics_units`
- `metrics_source_units`
- `notes`
- `errors`
- `source`
- `captured_at`
- `steps`
- `_runner`

### 已知重要扁平欄位

- `circulating_cards`
- `valid_cards`
- `new_cards_this_month`
- `cancelled_cards_this_month`
- `signed_amount_thousand`
- `signed_amount_million`
- `revolving_balance_thousand`
- `revolving_balance_million`
- `installment_balance_not_yet_due_million`
- `cash_advance_amount_million`
- `overdue_3m_ratio_percent`
- `overdue_6m_ratio_percent`
- `allowance_coverage_ratio_percent`
- `charge_off_amount_this_month_million`
- `charge_off_amount_ytd_million`
- `debit_card_signed_amount_thousand`
- `debit_card_signed_amount_million`
- `status`
- `data_month`
- `base_date`
- `notes`
- `failure_reason`
- `source_type`
- `source_url`
- `error_count`

### 金額標準化

`run_all_banks.py` 會把：

- `signed_amount_thousand` → `signed_amount_million`
- `revolving_balance_thousand` → `revolving_balance_million`

也會保留原始仟元欄位，供追溯與除錯。

---

## 建議維運流程

### 日常月更新

1. 先跑 `run_all_banks.py`
2. 檢查 JSON 結果與失敗銀行
3. 確認 summary JSON 內容完整
4. 再執行 workbook 回寫腳本
5. 檢查指定 `YYYYMM` block 的：
   - 10 家銀行資料列
   - `市場總計(銀行局)`
   - `銀行局`
   - `財團法人金融聯合徵信中心`
6. 檢查各比率 / 占比 / 公式欄是否正確

### 補舊月份 / 回補缺漏

適合情境：

- 銀行官網已查不到舊資料
- 舊月份有空白
- 需要以銀行局揭露資料補足歷史區塊

目前做法：

- 使用 `run_bank_bureau_bank_backfill.py` 直接回補 `歷史資料(年+月)` 的指定月份 block
- 補 10 家銀行資料空白
- 修復 `銀行局` 列的 Top5 / Top10 公式
- 不再沿用舊版 `原始資料(月)` / `信用卡` / 年度同步 模型

---

## 修改文件或程式時要避免的過時說法

以下說法在新版工作簿情境下都不準，請避免：

- 預設工作簿是 `信用卡資料彙總.xlsx`
- 主要工作表是 `信用卡 / 原始資料(月) / 原始資料(年)`
- 月份一定在欄、指標一定在列
- 市場總計腳本只要找月份欄與固定 row 即可
- JCIC 腳本只要找 `平均每人持卡張數` 那一列即可
- 回補腳本仍以 `原始資料(月)` 為主
- 年度同步仍沿用舊版三表模型
- 主控腳本會自動執行 `run_all_banks.py`
- `--summary` 支援 `summary.xlsx`
- `--target-row` / `--jcic-target-row` 只保留作為相容舊參數；新版 block 定位不依賴它們

---

## 維護時建議一起檢查的檔案

若要調整這套流程，建議一起檢查：

- `README.md`
- `SKILL.md`
- `Script/update_credit_card_workbook.py`
- `Script/run_all_banks.py`
- `Script/run_market_total.py`
- `Script/jcic_avg_cards_update.py`
- `Script/run_bank_bureau_bank_backfill.py`

---

## 結論

目前這個專案的關鍵不是「重新抓資料」，而是：

- 保留既有 10 家銀行抓取能力
- 延續 `run_all_banks.py` 的 JSON / 扁平欄位輸出
- 把 Excel 回寫層全面改成 **新版單一工作表 `歷史資料(年+月)` 的 block 模型**

簡單說：

- **抓取層大致夠用**
- **回寫層一定要重構**
- **README / SKILL.md 必須同步改成新版說法**


## 中信（CTBC）特殊來源說明

`中信信用卡資料.xlsx` 的 14 個項目目前順序穩定，CTBC 解析腳本應優先依固定順序抓取：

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

如果原始檔版型未變，這段不應再靠列順序猜測，也不應用最後一個數字碰運氣。
