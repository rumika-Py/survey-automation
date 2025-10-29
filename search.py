import requests
from bs4 import BeautifulSoup
import tkinter as tk
from tkinter import filedialog
import pandas as pd
import re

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
number = 1
# 「URL」列を
for index, row in df.iterrows():
    title = row["名称"]
    url = row["URL1"]
    place = row["所在地"]
    subject = row["電話番号"]
    name1 = row["開設者氏名"]
    name2 = row["管理者氏名"]
    result = ""
    found_any = False

    try:
        r = requests.get(url, timeout=10)
        soup = BeautifulSoup(r.content, 'lxml')
        
        
        # A社
        keywords = ['AAAA', 'AAAA']
        pattern = "|".join(re.escape(word) for word in keywords)
        if re.search(pattern, str(soup)):
            print("A社見つかりました。")
            result = "A社"

            if re.search('template', str(soup)):
                print("テンプレート")
                result = "テンプレート"
                
            if re.search('professional', str(soup)):
                print("プロフェッショナル")
                result = "プロフェッショナル"


        # B社
        if re.search('BBBB', str(soup)):
            print("B社見つかりました。")
            result = "B社"

        # C社
        if re.search('CCCC', str(soup)):
            print("C社見つかりました。")
            result = "C社"
            
        # 自作
        keywords = ['XXXX', 'XXXXX']
        pattern = "|".join(re.escape(word) for word in keywords)
        if re.search(pattern, str(soup)):
            print("自作見つかりました。")
            result = "自作"
        
        if not result:
            print("該当なし")
            

    except Exception as e:
        print(f"[ERROR] URL取得失敗 ({url}) - {e}")
        


    d = {
    'URL': url,
    '会社': result,
    '備考': "",
    '名称': title,
    '所在地': place,
    '電話番号': subject,
    '開設者氏名': name1,
    '管理者氏名': name2,

    }

    d_list.append(d)
    print(number)
    number += 1


df = pd.DataFrame(d_list)
filename = input("保存するExcelファイル名を入力してください（拡張子なしでOK）: ")
if not filename.endswith('.xlsx'):
    filename += '.xlsx'

df.to_excel(filename, index=False)



    
