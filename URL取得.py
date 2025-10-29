import pandas as pd
from googleapiclient.discovery import build # APIへのアクセスにつかう
import tkinter as tk
from tkinter import filedialog
import openpyxl
import requests
from openpyxl.styles import Font
import time

# カスタム検索エンジンID
CUSTOM_SEARCH_ENGINE_ID = ""
# API キー
API_KEY = ""

# ダイアログを表示せずにバックグラウンドで動作させる
root = tk.Tk()
root.withdraw()

# Excelファイルを選択（読み込み用）
file_path = filedialog.askopenfilename(
    title="読み込むExcelファイルを選択してください",
    filetypes=[('Excel Files', '*.xlsx *.xls')]
)

# ファイルが選ばれたら読み込み
if file_path:
    df = pd.read_excel(file_path)
    print("読み込み成功！")
else:
    print("ファイルが選択されませんでした。")


d_list = []
# 「名称」列を上から順に出力
for title, palace, subject, name1, name2  in zip(df['名称'], df['所在地'], df['電話番号'], df['開設者氏名'], df['管理者氏名']):

    # 検索するキーワード
    query = title

    # APIでやりとりするためのリソースを構築
    search = build(
        "customsearch", 
        "v1", 
        developerKey = API_KEY
    )

    # Google Custom Search から結果を取得(検索結果の2つ目だけ)
    result = search.cse().list(
                    q = query,
                    cx = CUSTOM_SEARCH_ENGINE_ID,
                    lr = 'lang_ja',
                    num = 2,
                    start = 1
                ).execute()

    links = [item['link'] for item in result.get('items', [])]
    d_list.append([title] + links + [palace, subject, name1, name2] )

    time.sleep(1)
        
# excelファイルに書き出し
df = pd.DataFrame(d_list, columns=['名称', 'URL1', 'URL2', '所在地', '電話番号', '開設者氏名', '管理者氏名'])
filename = input("保存するExcelファイル名を入力してください（拡張子なしでOK）: ")
if not filename.endswith('.xlsx'):
    filename += '.xlsx'

df.to_excel(filename, index=False)

#ハイパーリンク追加
wb = openpyxl.load_workbook(f'{filename}') # Excelファイルの読み込み
ws = wb.active
url_columns = ['URL1', 'URL2']

# 先頭行から列番号を取得（例：A=1, B=2, ...）
header = [cell.value for cell in ws[1]]
col_indices = {col_name: header.index(col_name) + 1 for col_name in url_columns}

# # ハイパーリンクのスタイル（青・下線）
hyperlink_font = Font(color='0000FF', underline='single')

# 2行目以降に対して処理
for row in ws.iter_rows(min_row=2):
    for col_name in url_columns:
        col_idx = col_indices[col_name]
        cell = row[col_idx - 1]
        url = cell.value
        if url and isinstance(url, str) and url.startswith('http'):
            cell.hyperlink = url
            cell.font = hyperlink_font  

wb.save(f'{filename}')
print(f"{filename} に保存しました！")

















