撰寫一python code, with pyQt6 as UI
python code: mm_input.py


database資料欄位如下，
Date	Account	Category	Subcategory	Note	Amount	Income/Expense	Description


針對Date, Note, Amount三欄，進行輸入
輸入欄位為多行文字
例如輸入3行，表示將新增3筆資料


將相對同一行的資料，組合成一個record放入database中，對應到相同的column name

Category欄位則為combolist、list選項來自credit_card.list
一旦選定，則所有新增的record, Category資料都相同

增加一button "Export import.xlsx"
將資料庫內容輸出檔案: import.xlsx
欄位順位保持Date	Account	Category	Subcategory	Note	Amount	Income/Expense	Description


UI下半部則為另一個功能

read account_replacement.xlsx 做為   mapping table 的database


add a combolist UI, 來選擇mapping table 的欄位名稱  list內容如下：
	其他	紅利	食物	稅賦	交通通訊	文化娛樂	家居	服飾	美容	健康保險	教育	禮物	薪金	津貼

利用一個text field UI, 來輸入的文字
旁邊加上"add" button, 按了add後
此文字會被加入mapping table中，放在對應欄位名稱的最下方

加上一個"export mapping table" button,
按了後，會輸出mapping table到account_replacement.xlsx


