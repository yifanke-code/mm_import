#!/usr/local/bin/python3

from pathlib import Path
from datetime import datetime as dt
import re
import shutil
import sys,os

import pandas as pd
import numpy as np

if os.name=='nt':
    rpath=Path('w:/')
else:
    rpath=Path('/volume1/aria2')
fn=rpath / 'account_replacement.xlsx'
df=pd.read_excel(fn,sheet_name='帳戶')
dft=df.to_dict()
df=pd.read_excel(fn,sheet_name='科目')
dft_km=df.to_dict()
df=pd.read_excel(fn,sheet_name='Note')
dft_note=df.to_dict()

def ret_key(dft,string):
    #print(dft)
    #string=string.upper()
    for f in dft:
        mylist=set(list(dft[f].values()))
        #print(mylist)
        if np.nan in mylist:
            mylist.remove(np.nan)
        #print(mylist)
        if string in mylist:
            return f
            #print(f)
    return string
    
def ret_keyinnote(dft,string):
    #print(dft)
    #string=string.upper()
    for f in dft:
        mylist=set(list(dft[f].values()))
        if np.nan in mylist:
            mylist.remove(np.nan)
        for k in mylist:
        #print(mylist)
            #k=str(k).strip()
            if string.find(str(k)) !=-1: 
                return f
    return string

argc=len(sys.argv)
argv_=re.findall(r"'([^']+)'",str(sys.argv))

df_e=pd.DataFrame({'Date':[],'Account':[],'Category':[],'Subcategory':[],'Note':[],'Amount':[],'Income/Expense':[],'Description':[]})

p=rpath/'mm_import'/'import_template.xlsx'
df_e.to_excel(p,index=False)



if argc==1:

    p=rpath/'mm_import'/'import.xlsx'
    df=pd.read_excel(p,thousands=',')
    acc=input('account keyword:')
    replace={'mma':'永豐信用卡','ctbc':'中國信託卡','dbs':'星展信用卡','esun':'玉山信用卡','cathay':'國泰世華卡','cath':'國泰世華卡'}
    for f in replace:    
        if acc==f:
            acc=replace[f]
            
    df['Account']=ret_key(dft,acc)

    df['Category']='其他'
    
    #df['Income/Expense']='Expense'
    df['Amount']=df['Amount'].astype(float)
    dft=df.to_dict()
    for i,it in enumerate(dft['Date']):
        #print(i) 
        dft['Note'][i]=dft['Note'][i].strip()
        
        dft['Category'][i]=ret_keyinnote(dft_km,dft['Note'][i])
        if dft['Amount'][i]==0:
            dft['Category'][i]='其他'
            
        if dft['Amount'][i]<0 :
            dft['Amount'][i]=-dft['Amount'][i]
            dft['Income/Expense'][i]='Income'
            dft['Category'][i]='其他'
            #print(dft['Income/Expense'][i])
        else:

            if dft['Income/Expense'][i]!='Income':
                dft['Income/Expense'][i]='Expense'
            else:
                dft['Category'][i]='其他'
        
       

    df=pd.DataFrame(dft)            
        
    df.to_csv(p.parent/'import.tsv', index=False,sep ='\t')
    #shutil.move(p.parent/'import.csv',p.parent/'import.tsv')
    df.to_excel(p,index=False)
else:
    if argc!=5:  # 手動加入一筆到import_daily.xlsx
        quit()

    p=rpath/'import_daily.xlsx'
    p=rpath/'mm_import'/'import_daily.tsv'
    if p.exists():
        df_daily=pd.read_excel(p)
    else:
        df_daily=df_e.copy()
    t=dt.now()
    amount=float(argv_[3])
    if amount<0:
        ie='Income'
        amount=-amount
    else:
        ie='Expense'
    df_daily.loc[len(df_daily)]=[str(t.year)+'/'+str(t.month)+'/'+str(t.day),ret_key(dft,argv_[1]),ret_key(dft_km,argv_[2]),'',ret_key(dft_note,argv_[4]),amount,ie,'']    
    df_daily.to_excel(p,index=False)
    df_daily.to_csv(p_tsv,index=False,sep ='\t')