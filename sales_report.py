#!/usr/bin/python3
"""
売上日報 自動集計ツール
data/ フォルダ内のExcelファイルを読み込み、集計レポートを生成します。
"""

import os
import glob
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

# フォルダパス設定
DATA_DIR = "data"
OUTPUT_DIR = "output"

# スタイル定数
HEADER_FILL = PatternFill(start_color="2F4F8F", end_color="2F4F8F", fill_type="solid")
HEADER_FONT = Font(name="メイリオ", bold=True, color="FFFFFF", size=11)
SUBHEADER_FILL = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
SUBHEADER_FONT = Font(name="メイリオ", bold=True, size=10)
BODY_FONT = Font(name="メイリオ", size=10)
BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
CENTER = Alignment(horizontal="center", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")


def load_data(data_dir: str) -> pd.DataFrame:
    """
    data/ フォルダ内の全Excelファイルを読み込み、結合したDataFrameを返す。
    ファイルが存在しない場合は None を返す。
    """
    xlsx_files = glob.glob(os.path.join(data_dir, "*.xlsx"))

    if not xlsx_files:
        print(f"エラー: '{data_dir}' フォルダにExcelファイル(.xlsx)が見つかりません。")
        print("data/ フォルダに日報Excelファイルを配置してから再実行してください。")
        return None

    print(f"{len(xlsx_files)} 件のExcelファイルを読み込みます...")

    frames = []
    for path in sorted(xlsx_files):
        try:
            df = pd.read_excel(path, sheet_name="日報", engine="openpyxl")
            frames.append(df)
            print(f"  ✓ {os.path.basename(path)} ({len(df)} 行)")
        except Exception as e:
            print(f"  ✗ {os.path.basename(path)} の読み込みに失敗しました: {e}")

    if not frames:
        print("エラー: 有効なデータが1件もありません。")
        return None

    combined = pd.concat(frames, ignore_index=True)

    # 必須列の確認
    required_cols = ["日付", "担当者名", "商品名", "数量", "単価"]
    missing = [c for c in required_cols if c not in combined.columns]
    if missing:
        print(f"エラー: 以下の列が見つかりません: {missing}")
        return None

    return combined


def aggregate(df: pd.DataFrame) -> dict:
    """
    売上金額を計算し、各種集計を行って辞書で返す。
    """
    # 売上金額 = 数量 × 単価
    df = df.copy()
    df["売上金額"] = df["数量"] * df["単価"]

    # 日付を日付型に変換（文字列として渡された場合に対応）
    df["日付"] = pd.to_datetime(df["日付"]).dt.date

    # --- サマリー ---
    summary = {
        "総売上 (円)": int(df["売上金額"].sum()),
        "総件数": int(len(df)),
        "平均単価 (円)": round(df["単価"].mean(), 1),
        "集計期間": f"{df['日付'].min()} ～ {df['日付'].max()}",
        "担当者数": int(df["担当者名"].nunique()),
        "商品種類数": int(df["商品名"].nunique()),
    }

    # --- 日別集計 ---
    daily = (
        df.groupby("日付")["売上金額"]
        .sum()
        .reset_index()
        .rename(columns={"売上金額": "売上合計"})
        .sort_values("日付")
    )

    # --- 担当者別 ---
    by_person = (
        df.groupby("担当者名")
        .agg(売上合計=("売上金額", "sum"), 件数=("売上金額", "count"))
        .reset_index()
        .sort_values("売上合計", ascending=False)
    )

    # --- 商品別 ---
    by_product = (
        df.groupby("商品名")
        .agg(売上合計=("売上金額", "sum"), 数量合計=("数量", "sum"))
        .reset_index()
        .sort_values("売上合計", ascending=False)
    )

    return {
        "summary": summary,
        "daily": daily,
        "by_person": by_person,
        "by_product": by_product,
    }


def _apply_header(ws, row: int, col_start: int, headers: list):
    """列ヘッダーを書き込み、スタイルを適用する。"""
    for i, header in enumerate(headers, start=col_start):
        cell = ws.cell(row=row, column=i, value=header)
        cell.font = SUBHEADER_FONT
        cell.fill = SUBHEADER_FILL
        cell.border = BORDER
        cell.alignment = CENTER


def _write_title(ws, title: str):
    """シートタイトルを書き込む。"""
    cell = ws.cell(row=1, column=1, value=title)
    cell.font = Font(name="メイリオ", bold=True, size=14, color="2F4F8F")
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28


def write_summary_sheet(ws, summary: dict):
    """サマリーシートを作成する。"""
    _write_title(ws, "売上サマリー")

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 28

    headers = ["項目", "値"]
    _apply_header(ws, 3, 1, headers)

    for row_idx, (key, value) in enumerate(summary.items(), start=4):
        # 項目名
        cell_key = ws.cell(row=row_idx, column=1, value=key)
        cell_key.font = BODY_FONT
        cell_key.border = BORDER
        cell_key.alignment = Alignment(horizontal="left", vertical="center")

        # 値（数値は右寄せ・カンマ区切り）
        cell_val = ws.cell(row=row_idx, column=2, value=value)
        cell_val.font = BODY_FONT
        cell_val.border = BORDER
        if isinstance(value, (int, float)):
            cell_val.alignment = RIGHT
            cell_val.number_format = "#,##0"
        else:
            cell_val.alignment = Alignment(horizontal="left", vertical="center")

        # 交互に背景色を付ける
        if row_idx % 2 == 0:
            bg = PatternFill(start_color="F2F7FF", end_color="F2F7FF", fill_type="solid")
            cell_key.fill = bg
            cell_val.fill = bg


def write_daily_sheet(ws, daily: pd.DataFrame):
    """日別集計シートを作成する。"""
    _write_title(ws, "日別集計")

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 18

    headers = ["日付", "売上合計 (円)"]
    _apply_header(ws, 3, 1, headers)

    for row_idx, (_, row) in enumerate(daily.iterrows(), start=4):
        date_cell = ws.cell(row=row_idx, column=1, value=str(row["日付"]))
        date_cell.font = BODY_FONT
        date_cell.border = BORDER
        date_cell.alignment = CENTER

        val_cell = ws.cell(row=row_idx, column=2, value=int(row["売上合計"]))
        val_cell.font = BODY_FONT
        val_cell.border = BORDER
        val_cell.alignment = RIGHT
        val_cell.number_format = "#,##0"

        if row_idx % 2 == 0:
            bg = PatternFill(start_color="F2F7FF", end_color="F2F7FF", fill_type="solid")
            date_cell.fill = bg
            val_cell.fill = bg

    # 合計行
    total_row = len(daily) + 4
    total_label = ws.cell(row=total_row, column=1, value="合計")
    total_label.font = Font(name="メイリオ", bold=True, size=10)
    total_label.border = BORDER
    total_label.alignment = CENTER
    total_label.fill = SUBHEADER_FILL

    total_val = ws.cell(
        row=total_row, column=2, value=int(daily["売上合計"].sum())
    )
    total_val.font = Font(name="メイリオ", bold=True, size=10)
    total_val.border = BORDER
    total_val.alignment = RIGHT
    total_val.number_format = "#,##0"
    total_val.fill = SUBHEADER_FILL


def write_person_sheet(ws, by_person: pd.DataFrame):
    """担当者別シートを作成する。"""
    _write_title(ws, "担当者別集計")

    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 10

    headers = ["担当者名", "売上合計 (円)", "件数"]
    _apply_header(ws, 3, 1, headers)

    for row_idx, (_, row) in enumerate(by_person.iterrows(), start=4):
        cells = [
            ws.cell(row=row_idx, column=1, value=row["担当者名"]),
            ws.cell(row=row_idx, column=2, value=int(row["売上合計"])),
            ws.cell(row=row_idx, column=3, value=int(row["件数"])),
        ]
        for cell in cells:
            cell.font = BODY_FONT
            cell.border = BORDER
        cells[0].alignment = Alignment(horizontal="left", vertical="center")
        cells[1].alignment = RIGHT
        cells[1].number_format = "#,##0"
        cells[2].alignment = CENTER

        if row_idx % 2 == 0:
            bg = PatternFill(start_color="F2F7FF", end_color="F2F7FF", fill_type="solid")
            for cell in cells:
                cell.fill = bg


def write_product_sheet(ws, by_product: pd.DataFrame):
    """商品別シートを作成する。"""
    _write_title(ws, "商品別集計")

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 12

    headers = ["商品名", "売上合計 (円)", "数量合計"]
    _apply_header(ws, 3, 1, headers)

    for row_idx, (_, row) in enumerate(by_product.iterrows(), start=4):
        cells = [
            ws.cell(row=row_idx, column=1, value=row["商品名"]),
            ws.cell(row=row_idx, column=2, value=int(row["売上合計"])),
            ws.cell(row=row_idx, column=3, value=int(row["数量合計"])),
        ]
        for cell in cells:
            cell.font = BODY_FONT
            cell.border = BORDER
        cells[0].alignment = Alignment(horizontal="left", vertical="center")
        cells[1].alignment = RIGHT
        cells[1].number_format = "#,##0"
        cells[2].alignment = CENTER

        if row_idx % 2 == 0:
            bg = PatternFill(start_color="F2F7FF", end_color="F2F7FF", fill_type="solid")
            for cell in cells:
                cell.fill = bg


def write_chart_sheet(ws, daily: pd.DataFrame):
    """
    グラフシートに日別売上の棒グラフを作成する。
    グラフ描画用にデータをシート上に書き出してから BarChart を生成する。
    """
    _write_title(ws, "日別売上グラフ")

    # グラフ用データをシートに書き込む（非表示領域に配置）
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 18

    # ヘッダー
    ws.cell(row=3, column=1, value="日付")
    ws.cell(row=3, column=2, value="売上合計")

    for i, (_, row) in enumerate(daily.iterrows(), start=4):
        ws.cell(row=i, column=1, value=str(row["日付"]))
        ws.cell(row=i, column=2, value=int(row["売上合計"]))

    data_rows = len(daily)

    # BarChart の設定
    chart = BarChart()
    chart.type = "col"
    chart.title = "日別売上グラフ"
    chart.y_axis.title = "売上合計 (円)"
    chart.x_axis.title = "日付"
    chart.style = 10
    chart.width = 22
    chart.height = 14

    # データ参照（B4:B(4+data_rows-1)）
    data_ref = Reference(ws, min_col=2, min_row=3, max_row=3 + data_rows)
    cats_ref = Reference(ws, min_col=1, min_row=4, max_row=3 + data_rows)

    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    # グラフをシートに貼り付け（D3セルを起点）
    ws.add_chart(chart, "D3")


def create_output_workbook(aggregated: dict, output_path: str):
    """
    集計結果を元に出力Excelファイルを作成する。
    """
    wb = Workbook()

    # デフォルトシートを「サマリー」として使用
    ws_summary = wb.active
    ws_summary.title = "サマリー"
    write_summary_sheet(ws_summary, aggregated["summary"])

    # 日別集計
    ws_daily = wb.create_sheet("日別集計")
    write_daily_sheet(ws_daily, aggregated["daily"])

    # 担当者別
    ws_person = wb.create_sheet("担当者別")
    write_person_sheet(ws_person, aggregated["by_person"])

    # 商品別
    ws_product = wb.create_sheet("商品別")
    write_product_sheet(ws_product, aggregated["by_product"])

    # グラフ
    ws_chart = wb.create_sheet("グラフ")
    write_chart_sheet(ws_chart, aggregated["daily"])

    wb.save(output_path)


def main():
    # 出力フォルダがなければ作成
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    print("=" * 50)
    print("  売上日報 自動集計ツール")
    print("=" * 50)

    # データ読み込み
    df = load_data(DATA_DIR)
    if df is None:
        return

    print(f"\n合計 {len(df)} 行のデータを読み込みました。")

    # 集計処理
    print("\n集計中...")
    aggregated = aggregate(df)

    # 出力ファイル名（実行日付を付与）
    today = datetime.now().strftime("%Y%m%d")
    output_filename = f"売上レポート_{today}.xlsx"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    # Excelファイル生成
    print("Excelレポートを生成中...")
    create_output_workbook(aggregated, output_path)

    print(f"\n✓ 完了: {output_path} を出力しました。")
    print("\n【サマリー】")
    for key, val in aggregated["summary"].items():
        if isinstance(val, (int, float)):
            print(f"  {key}: {val:,.1f}" if isinstance(val, float) else f"  {key}: {val:,}")
        else:
            print(f"  {key}: {val}")
    print("=" * 50)


if __name__ == "__main__":
    main()
