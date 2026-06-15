#!/usr/local/bin/python3

from pathlib import Path
from datetime import datetime as dt
import re
import shutil
import sys
import os
import pandas as pd
import numpy as np

# 設定路徑
if os.name=='nt':
    rpath=Path('w:/')
else:
    rpath=Path('/volume1/aria2')

# 加載lookup表
fn_mapping = rpath / 'account_replacement.xlsx'
df_acc = pd.read_excel(fn_mapping, sheet_name='帳戶')
dft_acc = df_acc.to_dict()

df_cat = pd.read_excel(fn_mapping, sheet_name='科目')
dft_cat = df_cat.to_dict()

df_note = pd.read_excel(fn_mapping, sheet_name='Note')
dft_note = df_note.to_dict()

def ret_key(dft, string):
    """查找字符串對應的標準鍵值"""
    for f in dft:
        mylist = set(list(dft[f].values()))
        if np.nan in mylist:
            mylist.remove(np.nan)
        if string in mylist:
            return f
    return string

def ret_keyinnote(dft, string):
    """在笔记中查找分类匹配"""
    for f in dft:
        mylist = set(list(dft[f].values()))
        if np.nan in mylist:
            mylist.remove(np.nan)
        for k in mylist:
            if string.find(str(k)) != -1:
                return f
    return string

# 讀取import.txt文件
fn_txt = rpath / 'mm_import' / 'import.txt'
with open(fn_txt, 'r', encoding='utf-8') as fp:
    txt = fp.read()
    print("讀取文件內容：")
    print(txt)

# 初始化DataFrame
df = pd.DataFrame({
    'Date': [],
    'Account': [],
    'Category': [],
    'Subcategory': [],
    'Note': [],
    'Amount': [],
    'Income/Expense': [],
    'Description': []
})

# 解析文本
txt = txt.replace('<Samsung Pay>\n', '')
items = re.findall(r"(\d+/\d+/\d+)\s+(\d+/\d+/\d+)\s([^\n]+)", txt)
print(f"\n找到 {len(items)} 筆交易記錄")

# 處理每筆交易
for i, v in enumerate(items):
    print(f"\n處理記錄 {i}: {v}")

    # 提取金額
    k = v[2]
    k = k.replace(',', '')
    ks = re.findall(r"(-?\d+)", k)
    amount = float(ks[-1]) if ks else 0

    # 初始化行數據
    note = v[2]

    # 固定Account為"星展信用卡"
    account = '星展信用卡'

    # 根據note查找分類
    category = ret_keyinnote(dft_cat, note)

    # 金額為0時分類設為"其他"
    if amount == 0:
        category = '其他'

    # 處理負數（表示收入）
    ie = 'Expense'
    if amount < 0:
        amount = -amount
        ie = 'Income'
        category = '其他'
    elif ie != 'Income':
        ie = 'Expense'
    else:
        category = '其他'

    row_data = [v[1], account, category, '', note, amount, ie, '']
    df.loc[len(df)] = row_data
    print(f"  Date: {v[1]}, Account: {account}, Category: {category}, Amount: {amount}, I/E: {ie}")

# 輸出到import.tsv
p_tsv = rpath / 'mm_import' / 'import.tsv'
df.to_csv(p_tsv, index=False, sep='\t')
print(f"\n已輸出到 {p_tsv}")

# 同時輸出到import.xlsx（備份）
p_xlsx = rpath / 'mm_import' / 'import.xlsx'
df.to_excel(p_xlsx, index=False)
print(f"已輸出到 {p_xlsx}")

print("\n完成！")
