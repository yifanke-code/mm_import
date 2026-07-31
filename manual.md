# mm_input.py 和 mm_txt2xlsx.py 使用手冊

## 概述

本手冊說明如何使用兩個主要工具進行個人財務交易導入和處理：
- **mm_txt2xlsx.py** — 將銀行/信用卡文本格式轉換為標準化格式
- **mm_input.py** — PyQt6 GUI 應用，提供交易導入和映射表編輯功能

---

## mm_txt2xlsx.py — 文本轉換工具

### 功能說明

將銀行對帳單或信用卡帳單的文本格式自動轉換為標準化的交易記錄，自動完成：
- 日期解析
- 金額提取與正負號處理
- 自動分類（基於交易備註）
- 收入/支出判斷
- 輸出為 TSV 和 Excel 格式

### 使用步驟

#### 1. 準備輸入文件

在 `w:/mm_import/` 目錄下建立 `import.txt` 文件，格式如下：

```
交易日期 入帳日期 交易說明 金額
11/15 11/15 COSTCO #2345 1,500
11/16 11/16 STARBUCKS 150
11/20 11/20 SALARY DEPOSIT -50,000
```

**文件格式要求：**
- 每筆交易佔一行
- 日期格式：`MM/DD`（交易日期 入帳日期）
- 交易說明與金額用空格分隔
- 金額格式：
  - 正數 = 支出
  - 負數 = 收入
  - 可包含逗號分隔符（會自動移除）

#### 2. 執行轉換

```powershell
python mm_txt2xlsx.py
```

#### 3. 查看結果

轉換完成後，系統將自動生成兩個文件：
- **import.tsv** — 製表符分隔格式（主要輸出）
- **import.xlsx** — Excel 備份格式

### 自動處理規則

#### Account（帳戶）
- **自動設定為：** 「星展信用卡」（無需輸入）

#### Category（分類）
- **自動查找方式：** 在交易說明中搜尋 `account_replacement.xlsx` 的「科目」表中的關鍵詞
- **示例：**
  - 交易說明包含「COSTCO」→ 自動分類為「食物」
  - 交易說明包含「STARBUCKS」→ 自動分類為「飲食」
  - 查無匹配 → 分類為「其他」

#### Amount（金額）
- 總是儲存為正數
- 負號由 Income/Expense 欄位標示

#### Income/Expense（收支類型）
- 正數金額 → 「Expense」（支出）
- 負數金額 → 「Income」（收入），自動轉為正數，分類設為「其他」
- 零金額 → 「Expense」，分類設為「其他」

#### 輸出欄位

| 欄位 | 說明 | 自動填充 |
|------|------|---------|
| Date | 交易日期（MM/DD 格式） | ✓ |
| Account | 帳戶名稱 | ✓（星展信用卡） |
| Category | 交易分類 | ✓（基於備註查找） |
| Subcategory | 子分類 | - |
| Note | 原始交易說明 | ✓ |
| Amount | 金額（正數） | ✓ |
| Income/Expense | 交易類型 | ✓ |
| Description | 描述 | - |

---

## mm_input.py — GUI 交易導入應用

### 啟動應用

```powershell
python mm_input.py
```

應用將打開一個 PyQt6 視窗，分為兩個主要區域。

### 區域一：交易導入（上半部分）

#### 輸入欄位

1. **Date（日期）**
   - 每行輸入一個日期
   - 格式：`YYYY/MM/DD` 或 `M/D`
   - 示例：
     ```
     2026/11/15
     2026/11/16
     2026/11/20
     ```

2. **Note（備註/說明）**
   - 對應日期的交易說明
   - 每行一筆交易
   - 示例：
     ```
     COSTCO #2345 購物
     STARBUCKS 早餐飲料
     SALARY 薪資入帳
     ```

3. **Amount（金額）**
   - 交易金額
   - 每行一個金額
   - 格式：正數表示支出，負數表示收入
   - 示例：
     ```
     1500
     150
     -50000
     ```

4. **Category（分類）下拉選單**
   - 從 `credit_card.list` 加載的分類列表
   - 新增的所有交易共用此分類
   - 選項包括：其他、食物、飲食、購物等

#### 使用步驟

1. 在三個文本框中輸入對應的數據（每行一筆）
2. 從 Category 下拉選單選擇分類
3. 點擊「Export import.xlsx」按鈕
4. 交易記錄將追加到 `import.xlsx`

**重要說明：**
- 三個輸入框的行數必須相同（日期、備註、金額數量需相等）
- 所有導入的交易將共用選中的分類

### 區域二：映射表編輯（下半部分）

此區域用於編輯 `account_replacement.xlsx` 的查找表。

#### 使用步驟

1. **選擇欄位**
   - Category 下拉選單：選擇要編輯的欄位
   - 可選項：其他、紅利、食物、飲食、購物等

2. **新增對應值**
   - 在文本框中輸入新的關鍵詞
   - 示例：輸入「STARBUCKS」並選擇「飲食」分類
   - 點擊「Add」按鈕

3. **保存變更**
   - 點擊「Export mapping table」按鈕
   - 變更將保存到 `account_replacement.xlsx`

#### 映射表結構

映射表 `account_replacement.xlsx` 包含三個 Sheet：

| Sheet | 說明 | 用途 |
|-------|------|------|
| 帳戶 | 帳戶別名映射 | mm_import.py 中查找標準帳戶名 |
| 科目 | 分類關鍵詞 | mm_txt2xlsx.py 中自動分類 |
| Note | 備註映射 | 保留備用 |

**科目 Sheet 範例結構：**
```
其他   食物    飲食    購物
       COSTCO  STARBUCKS  AMAZON
       家樂福  便利店      MOMO
```

---

## 工作流程示例

### 場景：導入信用卡帳單

#### 步驟 1：文本轉換（mm_txt2xlsx.py）

1. 從銀行取得帳單文本，保存為 `import.txt`
2. 執行 `python mm_txt2xlsx.py`
3. 檢視生成的 `import.tsv` 確認結果

#### 步驟 2：手動調整（mm_input.py）

如果需要修正或補充交易：

1. 啟動 `python mm_input.py`
2. 在交易導入區域輸入新交易
3. 選擇適當分類
4. 點擊「Export import.xlsx」

#### 步驟 3：更新映射表

如果發現新的交易關鍵詞需要分類：

1. 在映射表編輯區域選擇分類
2. 輸入新的關鍵詞
3. 點擊「Add」新增
4. 點擊「Export mapping table」保存
5. 下次執行 `mm_txt2xlsx.py` 時自動套用新規則

---

## 常見問題

### Q1：執行 mm_txt2xlsx.py 出現編碼錯誤
**A：** 確保 `import.txt` 使用 UTF-8 編碼。在編輯器中另存為 UTF-8 格式。

### Q2：自動分類不正確
**A：** 
1. 檢查映射表 `account_replacement.xlsx` 的「科目」Sheet
2. 確認交易說明中包含關鍵詞
3. 若需要新增規則，使用 mm_input.py 的映射編輯功能

### Q3：三個輸入框行數不相等時發生錯誤
**A：** 確保日期、備註、金額的行數完全相同。使用文本編輯器確認每框的行數。

### Q4：修改映射表後沒有生效
**A：** 
1. 確認已點擊「Export mapping table」按鈕
2. 重新執行 mm_txt2xlsx.py 時會套用新規則

### Q5：負數金額的交易如何處理
**A：** 
- **mm_txt2xlsx.py**：自動識別為收入，金額轉為正數，分類設為「其他」
- **mm_input.py**：可在 Amount 框中輸入負數

---

## 檔案位置參考

| 檔案 | 位置 | 說明 |
|------|------|------|
| mm_txt2xlsx.py | 專案根目錄 | 文本轉換工具 |
| mm_input.py | 專案根目錄 | GUI 應用 |
| import.txt | `w:/mm_import/` | 輸入文本（待轉換） |
| import.tsv | `w:/mm_import/` | 輸出結果（製表符格式） |
| import.xlsx | `w:/mm_import/` | 輸出結果（Excel 備份） |
| account_replacement.xlsx | `w:/` | 映射表（帳戶、分類、備註） |
| credit_card.list | `w:/mm_import/` | 分類列表 |

---

## 版本資訊

- **Python 版本：** 3.7+
- **依賴套件：**
  - pandas ≥ 1.3.0
  - numpy ≥ 1.21.0
  - PyQt6 ≥ 6.0.0
  - openpyxl ≥ 3.0.0

安裝依賴：
```powershell
pip install -r requirements.txt
```

---

## 技術支援

如遇到問題，請檢查：
1. Python 版本和依賴套件是否正確安裝
2. 檔案編碼是否為 UTF-8
3. 檔案路徑是否正確（Windows 使用 `w:/` 路徑）
4. 映射表 `account_replacement.xlsx` 是否存在且格式正確
