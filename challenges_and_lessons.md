# 學習挑戰整合筆記 — SQL / Excel / Pandas

由零開始學 SQL、Excel、Pandas 期間,遇到過嘅主要難關同學識嘅嘢,整合喺呢度,方便隨時翻查。

---

## 一、SQL 執行次序(全部混淆嘅根源)

**寫法次序**:`SELECT → FROM → WHERE → GROUP BY → HAVING → ORDER BY`

**實際執行次序**:`FROM → JOIN → WHERE → GROUP BY → HAVING → SELECT → ORDER BY`

呢個分別解釋咗以下幾乎所有撞板位:

- `WHERE` 唔可以用 `COUNT()`/`SUM()` 等彙整函數 → 因為 WHERE 喺分組(GROUP BY)之前執行,彙整結果仲未計出嚟
- `HAVING` 先可以用彙整函數 → 因為 HAVING 喺分組之後執行
- `WHERE` 唔可以直接篩選 Window Function(`ROW_NUMBER()`)算出嚟嘅結果 → Window Function 喺 SELECT 階段先計,WHERE 執行時仲未存在,所以要分層(subquery/CTE)先做到

**記口訣**:諗住呢個順序,就知邊樣嘢喺邊個位置得唔得。

---

## 二、GROUP BY 相關

- `GROUP BY` 之後,SELECT 入面**淨係可以有**:分組欄位 + 彙整函數(COUNT/SUM/AVG),唔可以夾雜其他個別欄位(例如 `name`)
- `GROUP BY` 本身唔做「加總」,佢淨係做「分組」;真正計數/加總嘅係彙整函數
- `GROUP BY` 應該用 **ID**(例如 customer_id)嚟分組,唔好用 `name` —— 因為現實可能有撞名情況
- 淨係想「攞晒唔重複嘅類別」(唔使計數),`GROUP BY`(冇彙整函數)同 `SELECT DISTINCT` 效果一樣

---

## 三、NULL 嘅正確處理

- `NULL` 唔係一個文字值(唔可以寫 `= 'Null'`、`= 'NaN'`)
- 判斷 NULL,一定要用 `IS NULL` / `IS NOT NULL`,唔可以用 `=`/`!=`
- LEFT JOIN 完之後,冇 match 到嘅欄位會變 NULL —— 呢個特性可以用嚟搵「冇交易記錄」、「冇被覆核過」等客戶

---

## 四、LIKE 同萬用字元

- SQL:`LIKE '%關鍵字%'`(含有)、`NOT LIKE '%關鍵字%'`(唔含有)—— `%` 代表任何文字
- Excel/Sheets:萬用字元係 `*`(唔係 `%`),寫法係 `"*關鍵字*"`
- `!=`/`<>` 係「完全唔等於成個值」,同「唔含有某段文字」係兩回事,唔可以混用

---

## 五、Window Function vs GROUP BY(核心分別)

- **GROUP BY**:將多行「摺埋」做一行,睇唔返個別記錄
- **Window Function**(`ROW_NUMBER() OVER (...)`):保留晒每一行,淨係加多一欄「呢一行嘅排名/位置」,行數唔變
- 想「每組保留晒個別客戶,但知道邊個排第幾」→ 用 Window Function,唔可以用 GROUP BY
- 想用 WHERE 篩選 Window Function 嘅結果 → 一定要分層(subquery / CTE),因為 WHERE 喺 SELECT(Window Function計算階段)之前執行

---

## 六、分層 Query(Subquery / CTE)嘅固定框架

```sql
-- Subquery 寫法
SELECT * FROM (
    SELECT ..., ROW_NUMBER() OVER (...) AS rn
    FROM ...
)
WHERE rn = 條件

-- CTE 寫法(效果一樣,更易讀)
WITH temp_name AS (
    SELECT ..., ROW_NUMBER() OVER (...) AS rn
    FROM ...
)
SELECT * FROM temp_name
WHERE rn = 條件
```

判斷幾時要分層:諗住「我係咪想用 WHERE 篩選一個計算出嚟嘅欄(尤其係 Window Function)?」如果係,就要分層。

---

## 七、條件式加總(Conditional Aggregation)

```sql
SUM(CASE WHEN 條件 THEN 1 ELSE 0 END)
```

將「符合條件」轉做1、「唔符合」轉做0,再加埋 = 計「符合條件嘅行有幾多」。用嚟做百分比/比例分析(例如 escalation rate)好有用。

「曾經發生過某件事」嘅判斷,用 `> 0`,唔好用 `= 1`(因為可能發生咗唔止一次)。

---

## 八、Pandas `[]` vs `()`

- `[]`:用嚟「揀嘢」(揀欄、揀符合條件嘅行)
- `()`:跟喺函數/method後面,用嚟「做動作」(`.sum()`, `.groupby()`, `.mean()`)
- `==`/`>` 等比較運算子:用嚟「問問題/比較」,答案係 True/False,唔係「攞嘢」

`df[df['col'] == 值]` 入面,入面嗰句計出一堆 True/False,出面嗰個 `df[...]` 先係「攞返符合嘅行」。

---

## 九、Excel 一對一 vs 一對多

- **XLOOKUP/VLOOKUP**:一對一查找,一個客戶有多筆交易時,淨係攞到「第一個 match」,唔會展開晒
- **SUMIF/SUMIFS/COUNTIF/COUNTIFS**:可以處理一對多,自動將所有 match 到嘅記錄加總/計數
- 想計「每個客戶嘅交易總額」→ 用 SUMIF,唔可以用 XLOOKUP

---

## 十、Excel 常見錯誤同修正

| 錯誤 | 原因 | 修正 |
|---|---|---|
| `#VALUE!` | 加總範圍同條件範圍嘅起點/行數唔一致(常見於混用 Table 格式 `Table[欄]` 同一般範圍 `A2:A301`) | 統一用返一種範圍寫法 |
| SUMIFS 條件寫 `="值"` | 條件唔使加多個 `=`,SUMIFS 預設就係「等於」 | 直接寫 `"值"` 就夠 |
| `Customers[customer_id]` 喺 Google Sheets 出錯 | Google Sheets 對 Structured References(Table語法)支援唔及 Excel 完整 | 改用一般範圍 `A:A`, `A2` |
| COUNTIFS 想做「或者」邏輯 | COUNTIFS 冇原生 OR | 用兩條 COUNTIF/COUNTIFS 相加 |
| IFERROR 冚唔到 COUNTIF 答 0 | COUNTIF/SUMIFS 搵唔到嘢係答 0(合法答案),唔係報錯 | 想自訂顯示文字,要用普通 `IF(COUNTIF(...)=0, "文字", ...)`,唔係 IFERROR |

---

## 十一、業界習慣 vs 「行得到」

好多錯誤寫法,SQLite / Google Sheets 都「寬容」畀你行到、甚至啱啱好撞中正確答案(例如 `SELECT` 夾雜彙整函數同未分組欄位),但呢啲寫法喺其他資料庫(MySQL, PostgreSQL, Excel Structured References)未必得。

**原則**:「行得到」唔等於「寫法穩陣」,學嘢嗰陣盡量跟業界標準寫法,唔好靠工具寬容。

---

*此筆記整合自 SQL/Excel/Pandas 自學練習過程,涵蓋由零基礎到可應付 Junior Data Analyst 技術面試嘅主要知識點。*
