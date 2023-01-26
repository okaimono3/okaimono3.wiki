csvマージ

Welcome to the okaimono3 wiki!
# -*- coding: utf-8 -*-
"""
Spyder Editor

This is a temporary script file.
"""

import pandas as pd
import glob
import openpyxl
from openpyxl.styles.fonts import Font

# パスで指定したファイルの一覧をリスト形式で取得. （ここでは一階層下のtestファイル以下）
csv_files = glob.glob('*.csv')

#読み込むファイルのリストを表示
for a in csv_files:
    print(a)

#csvファイルの中身を追加していくリストを用意
data_list = []
filename_list = [csv_files]

#読み込むファイルのリストを走査
for file in csv_files:
    data_list.append(pd.read_csv(file, encoding="utf-8", header=4, usecols=[4,5]))

#リストを全て行方向に結合
#axis=0:行方向に結合, sort
df = pd.concat(data_list, axis=0)

out = "total1.xlsx"
df.to_excel(out, encoding="utf-8",index=True)
wb = openpyxl.load_workbook(out)
ws = wb['Sheet1']
 
font = Font(bold=False,name="Meiryo UI", size=14)
 
for row in ws.iter_rows():
    for cell in row:
        ws[cell.coordinate].font = font
wb.save(out)