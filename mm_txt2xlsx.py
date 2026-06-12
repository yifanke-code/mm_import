#!/usr/local/bin/python3

from pathlib import Path
from datetime import datetime as dt
import re
import shutil
import sys
import copy
import pandas as pd
import numpy as np




fn=Path('/volume1/aria2/mm_import/import.txt')
with open(fn,'r') as fp:
    txt=fp.read()
    print(txt)


df=pd.DataFrame({'Date':[],'Account':[],'Category':[],'Subcategory':[],'Note':[],'Amount':[],'Income/Expense':[],'Description':[]})
p=Path('/volume1/aria2/mm_import/import.xlsx')
txt.replace('<Samsung Pay>\n','')
items=re.findall(r"(\d+/\d+/\d+)\s+(\d+/\d+/\d+)\s([^\n]+)",txt)
print(items)
for i,v in enumerate(items):
    print(i,v)
    k=v[2]
    k=k.replace(',','')
    ks=re.findall(r"(-?\d+)",k)
    i_new=[v[1],'','','',v[2],ks[-1],'','']
    df.loc[len(df)]=i_new


df.to_excel(p,index=False)
df.to_csv(p.parent/'import.tsv', index=False,sep ='\t')
quit()
