#!/usr/bin/env python3
"""
整合 table/ 資料夾內的六份小遊戲完成名單 (.xlsx) 為單一統計表格。

輸出欄位：
1. 電子郵件（統一轉小寫並去除前後空白）
2. 名稱
3~8. 各小遊戲表格被記錄的次數
9. 完成總數
10. 抽獎權重（每個小遊戲 0.1，6 個都完成為 0.6）
"""

import argparse
import glob
import os
from openpyxl.utils import get_column_letter
import pandas as pd


def merge_game_tables(input_dir="table", output_path="merged_participants.xlsx"):
    xlsx_files = sorted(glob.glob(os.path.join(input_dir, "*.xlsx")))
    if not xlsx_files:
        raise FileNotFoundError(f"在 '{input_dir}' 找不到任何 .xlsx 檔案")

    game_names = []
    records = []

    for path in xlsx_files:
        game_name = os.path.splitext(os.path.basename(path))[0]
        game_names.append(game_name)
        df = pd.read_excel(path)

        if "電子郵件" not in df.columns or "名稱" not in df.columns:
            raise ValueError(f"{path} 缺少必要欄位 '電子郵件' 或 '名稱'")

        sub = pd.DataFrame({
            "電子郵件": df["電子郵件"].astype(str).str.strip().str.lower(),
            "名稱": df["名稱"].astype(str).str.strip(),
            "game": game_name,
        })
        sub = sub[sub["電子郵件"] != ""]
        records.append(sub)

    all_df = pd.concat(records, ignore_index=True)

    # 取得每個信箱對應的姓名
    name_map = all_df.groupby("電子郵件")["名稱"].first()

    # 計算每人在每個 table 中被記錄的次數
    counts = (
        all_df.pivot_table(
            index="電子郵件",
            columns="game",
            aggfunc="size",
            fill_value=0,
        )
        .reindex(columns=game_names, fill_value=0)
    )

    result = counts.copy()
    result.insert(0, "名稱", name_map)
    result.reset_index(inplace=True)

    # 統計完成總數與抽獎權重（每完成 1 個小遊戲 = 0.1）
    result["完成總數"] = result[game_names].sum(axis=1)
    result["抽獎權重"] = (result["完成總數"] * 0.1).round(1)

    # 依完成總數由高到低、信箱由 A 到 Z 排序，確保順序固定可重現
    result = result.sort_values(
        by=["完成總數", "電子郵件"],
        ascending=[False, True],
    ).reset_index(drop=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        result.to_excel(writer, index=False, sheet_name="參與者統計")
        ws = writer.sheets["參與者統計"]
        for idx, col_cells in enumerate(ws.columns, start=1):
            max_len = max(len(str(c.value or "")) for c in col_cells)
            col_letter = get_column_letter(idx)
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 40)

    print(f"整合完成：{len(result)} 位不重複參與者，已輸出至 {output_path}")
    print("各表格紀錄筆數：")
    for g in game_names:
        print(f"  - {g}: {int(result[g].sum())} 筆")
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="整合小遊戲名單 Excel 檔案")
    parser.add_argument("--input-dir", default="table", help="來源資料夾（預設: table）")
    parser.add_argument(
        "--output",
        default="merged_participants.xlsx",
        help="輸出檔名（預設: merged_participants.xlsx）",
    )
    args = parser.parse_args()
    merge_game_tables(args.input_dir, args.output)
