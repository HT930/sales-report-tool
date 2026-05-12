#!/usr/bin/python3
"""
テスト用サンプルデータ生成スクリプト
data/ フォルダに2つのサンプルExcelファイルを作成します。
"""

import os
import random
from datetime import date, timedelta

import pandas as pd

DATA_DIR = "data"
os.makedirs(DATA_DIR, exist_ok=True)

random.seed(42)

担当者一覧 = ["山田 太郎", "佐藤 花子", "鈴木 一郎", "田中 美咲", "高橋 健"]
商品一覧 = [
    ("ノートPC", 98000),
    ("モニター", 45000),
    ("キーボード", 8500),
    ("マウス", 3200),
    ("USBハブ", 2800),
    ("Webカメラ", 12000),
    ("ヘッドセット", 15000),
]


def generate_sheet(start_date: date, num_rows: int) -> pd.DataFrame:
    rows = []
    for i in range(num_rows):
        day = start_date + timedelta(days=random.randint(0, 13))
        person = random.choice(担当者一覧)
        product, base_price = random.choice(商品一覧)
        qty = random.randint(1, 5)
        price = base_price + random.randint(-500, 500)
        rows.append({
            "日付": day,
            "担当者名": person,
            "商品名": product,
            "数量": qty,
            "単価": price,
        })
    return pd.DataFrame(rows).sort_values("日付").reset_index(drop=True)


# ファイル1: 4月分
df1 = generate_sheet(date(2025, 4, 1), 30)
path1 = os.path.join(DATA_DIR, "日報_2025年4月.xlsx")
with pd.ExcelWriter(path1, engine="openpyxl") as writer:
    df1.to_excel(writer, sheet_name="日報", index=False)
print(f"作成: {path1}")

# ファイル2: 5月分
df2 = generate_sheet(date(2025, 5, 1), 25)
path2 = os.path.join(DATA_DIR, "日報_2025年5月.xlsx")
with pd.ExcelWriter(path2, engine="openpyxl") as writer:
    df2.to_excel(writer, sheet_name="日報", index=False)
print(f"作成: {path2}")

print("\nサンプルデータの生成が完了しました。")
print("次に python sales_report.py を実行してください。")
