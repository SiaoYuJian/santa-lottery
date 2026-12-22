#!/usr/bin/env python3
"""
極簡公平抽獎核心程式（不放回加權隨機抽樣）。

抽獎規則：
1. 每個小遊戲權重為 0.1，完成 6 個為 0.6（數學上等同於完成幾關即有幾張抽獎券）。
2. 使用當前系統時間 (time.time_ns()) 作為 Random Seed，確保亂數且可事後重現驗證。
3. 每抽出 1 位中獎者後立即從獎池移除（不重複中獎），抽滿 30 位後停止。
"""

import argparse
from datetime import datetime
import random
import time
from openpyxl.utils import get_column_letter
import pandas as pd


def load_participants(xlsx_path):
    """從整合後的 Excel 載入參與者清單。"""
    df = pd.read_excel(xlsx_path)
    required = {"電子郵件", "名稱", "完成總數", "抽獎權重"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"Excel 缺少必要欄位: {missing}")

    participants = []
    for _, row in df.iterrows():
        participants.append({
            "email": str(row["電子郵件"]).strip(),
            "name": str(row["名稱"]).strip(),
            "games_completed": int(row["完成總數"]),
            "weight": round(float(row["抽獎權重"]), 4),
        })
    return participants


def draw_winners(participants, count=30, seed=None):
    """
    依權重不放回抽出指定數量的中獎者。

    Args:
        participants: 參與者字典清單（須含 weight 欄位）
        count: 中獎名額（預設 30）
        seed: 亂數種子；若為 None 則使用當前時間 time.time_ns()

    Returns:
        (seed, winners)
    """
    if seed is None:
        seed = time.time_ns()

    rng = random.Random(seed)
    pool = [p for p in participants if p["weight"] > 0]
    winners = []

    for rank in range(1, min(count, len(pool)) + 1):
        weights = [p["weight"] for p in pool]
        winner = rng.choices(pool, weights=weights, k=1)[0]
        pool.remove(winner)
        winners.append({"rank": rank, **winner})

    return seed, winners


def export_winners_xlsx(winners, output_target, seed, drawn_at, total_participants):
    """將中獎名單與抽獎驗證資訊匯出至 Excel (.xlsx)。"""
    winners_df = pd.DataFrame(
        [
            {
                "名次": w["rank"],
                "電子郵件": w["email"],
                "名稱": w["name"],
                "完成總數": w["games_completed"],
                "抽獎權重": w["weight"],
            }
            for w in winners
        ],
        columns=["名次", "電子郵件", "名稱", "完成總數", "抽獎權重"],
    )

    summary_df = pd.DataFrame(
        [
            {"項目": "抽獎時間", "內容": drawn_at},
            {"項目": "Random Seed (time_ns)", "內容": str(seed)},
            {"項目": "總參加人數", "內容": total_participants},
            {"項目": "中獎名額", "內容": len(winners)},
            {"項目": "抽獎規則", "內容": "每完成 1 個小遊戲權重 +0.1，依權重不放回抽出，抽滿即止"},
        ],
        columns=["項目", "內容"],
    )

    with pd.ExcelWriter(output_target, engine="openpyxl") as writer:
        winners_df.to_excel(writer, index=False, sheet_name="中獎名單")
        summary_df.to_excel(writer, index=False, sheet_name="抽獎紀錄摘要")

        for sheet_name in ("中獎名單", "抽獎紀錄摘要"):
            ws = writer.sheets[sheet_name]
            for idx, col_cells in enumerate(ws.columns, start=1):
                max_len = max(len(str(c.value or "")) for c in col_cells)
                col_letter = get_column_letter(idx)
                ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 48)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="執行或重現驗證 Santa 小遊戲抽獎")
    parser.add_argument("--input", default="merged_participants.xlsx", help="參加者名單 Excel")
    parser.add_argument("--count", type=int, default=30, help="中獎名額（預設 30）")
    parser.add_argument("--seed", type=int, default=None, help="指定 Random Seed（省略則使用當前時間）")
    parser.add_argument("--output", default=None, help="輸出中獎名單 .xlsx 路徑（可選）")
    args = parser.parse_args()

    participants = load_participants(args.input)
    seed, winners = draw_winners(participants, count=args.count, seed=args.seed)
    drawn_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    print(f"總參加人數: {len(participants)} | 中獎名額: {len(winners)}")
    print(f"抽獎時間: {drawn_at}")
    print(f"Random Seed: {seed}")
    print("-" * 60)
    for w in winners:
        print(f"#{w['rank']:02d} | {w['name']} | {w['email']} | 完成 {w['games_completed']} 關 (權重 {w['weight']})")

    if args.output:
        export_winners_xlsx(winners, args.output, seed, drawn_at, len(participants))
        print(f"\n已匯出中獎名單至: {args.output}")
